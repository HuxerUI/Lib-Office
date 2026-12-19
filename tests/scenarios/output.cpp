#include "../test_support.h"
#include <huxerui/paint.h>
#include <huxerui/print.h>

using namespace huxerui;
using namespace huxerui::office;

namespace {

TEST_CASE("An immutable print job still paginates and draws after the original is cleared", "[scenario][export][O03-01]") {
  const print::PageGeometry paper{.paper_size = {595, 842}, .printable_area = {36, 36, 523, 770}};
  for (const auto& doc : {OfficeDocument::CreateWord("Text"), OfficeDocument::CreateWorkbook("Data"),
                          OfficeDocument::CreatePresentation("Slides")}) {
    OfficeController editor(doc);
    if (editor.Format() == DocumentFormat::Xlsx) REQUIRE(editor.Spreadsheet().EditCell(1, 1, "before"));
    auto job = editor.BuildPrintableDocument();
    const auto before = job.paginate(paper);
    REQUIRE(before.Succeeded());
    REQUIRE_FALSE(before->empty());
    if (editor.Format() == DocumentFormat::Pptx) REQUIRE(editor.Presentation().AddSlide("extra"));
    editor.Clear();
    auto pages = job.paginate(paper);
    REQUIRE(pages.Succeeded());
    REQUIRE(pages->size() == before->size());
    for (const auto& page : pages.Value()) {
      Drawing drawing;
      PaintContext paint(drawing, {0, 0, 595, 842});
      page(paint);
      paint.Finish();
      CHECK_FALSE(drawing.Commands().empty());
    }
  }
}

TEST_CASE("Handout grids have the correct final partial page", "[scenario][export][O03-04]") {
  auto deck = OfficeDocument::CreatePresentation("First");
  for (int i = 2; i <= 7; ++i) REQUIRE(deck.AddSlide("Page " + std::to_string(i)));
  for (unsigned per_page : {0, 2, 4, 6}) {
    CAPTURE(per_page);
    auto pdf = OfficeExporter::ToPdf(deck, {.handout_slides_per_page = per_page});
    REQUIRE(pdf.Succeeded());
    const std::string_view data(reinterpret_cast<const char*>(pdf->data()), pdf->size());
    std::size_t count = 0;
    for (auto pos = data.find("/Type /Page "); pos != std::string_view::npos; pos = data.find("/Type /Page ", pos + 1)) ++count;
    CHECK(count == (per_page ? (7 + per_page - 1) / per_page : 7));
  }
}

TEST_CASE("Slide PNG headers use requested dimensions with documented lower bounds", "[scenario][export][O03-07]") {
  const auto deck = OfficeDocument::CreatePresentation("Raster");
  for (auto [width, height] : {std::pair{0u, 0u}, {1u, 240u}, {320u, 180u}, {485u, 239u}}) {
    auto png = OfficeExporter::SlideToPng(deck, 0, width, height);
    REQUIRE(png.Succeeded());
    REQUIRE(png->size() >= 24);
    auto read32 = [&](int offset) {
      unsigned value = 0;
      for (int i = 0; i < 4; ++i) value = (value << 8) | std::to_integer<unsigned>(png->at(offset + i));
      return value;
    };
    CHECK(read32(12) == 0x49484452);
    CHECK(read32(16) == std::max(160u, width));
    CHECK(read32(20) == std::max(90u, height));
  }
  CHECK_FALSE(OfficeExporter::SlideToPng(deck, 1).Succeeded());
  CHECK_FALSE(OfficeExporter::SlideToPng(OfficeDocument::CreateWord(), 0).Succeeded());
}

TEST_CASE("Word chunk overlap preserves UTF-8, heading ancestry, and streaming stop positions", "[scenario][export][O02-01][O02-02][O02-03][O02-06][O02-08]") {
  auto doc = OfficeDocument::CreateWord("Report");
  const std::string sentence = std::string(181, 'x') + "混合文本🙂";
  for (int i = 0; i < 3; ++i) {
    REQUIRE(doc.AppendParagraph("Repeated", 3));
    REQUIRE(doc.AppendParagraph(sentence));
    REQUIRE(doc.AppendParagraph("English"));
  }
  auto bytes = doc.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto package = OfficePackage::Open(bytes.Value());
  REQUIRE(package.Succeeded());
  CHECK(DocumentChunker::EstimateTokens("") == 0);
  CHECK(DocumentChunker::EstimateTokens(sentence) > DocumentChunker::EstimateTokens("short"));
  for (std::size_t overlap : {0, 1, 4, 8, 4096}) {
    DocumentChunker chunker({.max_chars = 8, .overlap_chars = overlap, .include_context_header = false});
    const auto chunks = chunker.Chunk(doc);
    REQUIRE(chunks.size() > 2);
    CHECK(chunks.size() <= 10);
    std::size_t index = 0;
    for (const auto& chunk : chunks) {
      CAPTURE(index, overlap, chunk.text);
      CHECK(chunk.index == index);
      ++index;
      CHECK(chunk.total_chunks == chunks.size());
      CHECK(chunk.char_count == chunk.markdown.size());
      CHECK(chunk.estimated_tokens == DocumentChunker::EstimateTokens(chunk.markdown));
      REQUIRE_FALSE(chunk.text.empty());
      CHECK((static_cast<unsigned char>(chunk.text.front()) & 0xC0) != 0x80);
      if (chunk.text.find("English") != std::string::npos) {
        CHECK(chunk.heading_path == std::vector<std::string>{"Report", "Repeated"});
        if (overlap == 4) CHECK(chunk.text.starts_with("🙂"));
      }
    }
    index = 0;
    REQUIRE(chunker.StreamChunks(package.Value(), [&](const DocumentChunk& chunk) {
      CHECK(chunk.total_chunks == 0);
      CHECK(chunk.source_locator == chunks.at(index).source_locator);
      return ++index < 2;
    }).Succeeded());
    CHECK(index == 2);
  }
}

TEST_CASE("Chunk flags describe inline math and grouped slide content", "[scenario][export][O02-07]") {
  auto doc = OfficeDocument::CreateWord("Math");
  doc.AsWord()->blocks.at(0).paragraph.math_expressions.push_back("x+2");
  const auto chunks = DocumentChunker().Chunk(doc);
  REQUIRE(chunks.size() == 1);
  CHECK(chunks.front().has_formula);
  CHECK_FALSE(chunks.front().has_image);
  auto deck = OfficeDocument::CreatePresentation("Group");
  SlideElement group{.kind = SlideElementKind::Group};
  group.children.push_back({.kind = SlideElementKind::Picture});
  group.children.push_back({.kind = SlideElementKind::TextBox, .paragraphs = {doc.AsWord()->blocks.at(0).paragraph}});
  group.children.emplace_back().table = OfficeTable{};
  deck.AsPresentation()->slides.at(0).elements.push_back(std::move(group));
  const auto content = DocumentChunker().Chunk(deck);
  REQUIRE(content.size() == 1);
  CHECK(content.front().has_image);
  CHECK(content.front().has_table);
  CHECK(content.front().has_formula);
}

TEST_CASE("Sparse worksheets escape Markdown and stream the same delimited text", "[scenario][export][O01-03][O01-06][O01-07][O01-08]") {
  OfficeController editor(OfficeDocument::CreateWorkbook());
  auto sheet = editor.Spreadsheet();
  REQUIRE(sheet.EditCell(1, 1, "a\\|b\nc"));
  REQUIRE(sheet.EditCell(1, 4, "outside"));
  REQUIRE(sheet.EditCell(4, 2, "a;\"b\""));
  const auto md = editor.ExportMarkdown({.max_rows_per_sheet = 1, .max_cols_per_sheet = 2});
  CHECK(md.find("a\\\\\\|b<br>c") != std::string::npos);
  CHECK(md.find("outside") == std::string::npos);
  CHECK(editor.ExportJson() == OfficeExporter::ToJson(*editor.Document()));
  CHECK(editor.ExportMarkdown() == OfficeExporter::ToMarkdown(*editor.Document()));
  auto data = editor.SaveToBytes();
  REQUIRE(data.Succeeded());
  auto package = OfficePackage::Open(data.Value());
  REQUIRE(package.Succeeded());
  auto reader = package->OpenWorkbookReader();
  REQUIRE(reader.Succeeded());
  const auto full = reader->ReadSheet(0);
  REQUIRE(full.Succeeded());
  for (char separator : {',', ';', '\t'}) {
    for (bool crlf : {true, false}) {
      const CsvOptions options{.delimiter = separator, .use_crlf = crlf};
      std::string streamed;
      auto output = OutputStream::FromWriter([&](std::span<const std::byte> part) {
        streamed.append(reinterpret_cast<const char*>(part.data()), part.size());
        return IoResult<void>::Success();
      });
      REQUIRE(OfficeExporter::StreamCsv(reader.Value(), 0, output, options).Succeeded());
      CHECK(streamed == OfficeExporter::SheetToCsv(full.Value(), options));
    }
  }
}

} // namespace
