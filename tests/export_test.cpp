#include "test_support.h"

#include <filesystem>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

bool Has(std::string_view text, std::string_view value) {
  return text.find(value) != std::string_view::npos;
}

OfficeParagraph Paragraph(std::string text) {
  return OfficeParagraph{.runs = {OfficeRun{.text = std::move(text)}}};
}

void CheckComments(const OfficeDocument& doc) {
  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  if (!saved.Succeeded()) return;
  auto opened = OfficePackage::Open(std::move(saved.Value()));
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return;
  auto parsed = opened.Value().ReadDocument();
  EXPECT(parsed.Succeeded());
  if (!parsed.Succeeded()) return;
  const auto& imported = parsed.Value();

  for (bool include : {false, true}) {
    const auto md = OfficeExporter::ToMarkdown(imported, {.include_comments = include});
    const auto plain = OfficeExporter::ToPlainText(imported, {.include_comments = include});
    EXPECT(Has(md, "Review marker") == include);
    EXPECT(Has(plain, "Review marker") == include);
    EXPECT(md.find("Review marker") == md.rfind("Review marker"));
    DocumentChunker chunker({.include_comments = include});
    const auto chunks = chunker.Chunk(imported);
    std::string locator;
    for (const auto& chunk : chunks) {
      EXPECT(chunk.total_chunks == chunks.size());
      if (!Has(chunk.text, "Review marker")) continue;
      EXPECT(locator.empty());
      locator = chunk.source_locator;
      EXPECT(Has(locator, "comment=") && Has(chunk.markdown, "Review marker"));
    }
    EXPECT(!locator.empty() == include);
    std::size_t count = 0;
    std::size_t matches = 0;
    auto result = chunker.StreamChunks(opened.Value(), [&](const DocumentChunk& chunk) {
      EXPECT(chunk.index == count && chunk.total_chunks == 0);
      ++count;
      if (Has(chunk.text, "Review marker")) {
        ++matches;
        EXPECT(chunk.source_locator == locator && Has(chunk.markdown, "Review marker"));
        EXPECT(chunk.char_count == chunk.markdown.size());
      }
      return true;
    });
    EXPECT(result.Succeeded() && matches == (include ? 1u : 0u));
    count = 0;
    result = chunker.StreamChunks(opened.Value(), [&](const DocumentChunk&) {
      ++count;
      return false;
    });
    EXPECT(result.Succeeded() && count == 1);
  }
}

void TestWordSections() {
  auto doc = OfficeDocument::CreateWord("Body");
  auto& word = *doc.AsWord();
  word.header_text = "Running header";
  word.headers_footers.push_back(HeaderFooter{.paragraphs = {Paragraph(word.header_text)}});
  word.first_page_header_text = "Cover heading";
  word.even_page_footer_text = "Even footer";
  word.footer_text = "Running footer";
  word.footnotes.push_back(Footnote{.id = "4", .paragraphs = {Paragraph("Foot marker")}});
  word.endnotes.push_back(Footnote{.id = "9", .is_endnote = true, .paragraphs = {Paragraph("End marker")}});
  word.comments.push_back(OfficeComment{.author = "Ada", .text = "Review marker", .replies = {"Reply marker"}});

  for (bool include : {false, true}) {
    const auto md = OfficeExporter::ToMarkdown(doc, {.include_headers_footers = include,
        .include_comments = include, .include_footnotes = !include});
    const auto plain = OfficeExporter::ToPlainText(doc, {.include_headers_footers = include,
        .include_comments = include, .include_footnotes = !include});
    for (const auto* text : {&md, &plain}) {
      EXPECT(Has(*text, "Running header") == include);
      EXPECT(text->find("Running header") == text->rfind("Running header"));
      EXPECT(Has(*text, "Running footer") == include);
      EXPECT(Has(*text, "Cover heading") == include);
      EXPECT(Has(*text, "Even footer") == include);
      EXPECT(Has(*text, "Reply marker") == include);
      EXPECT(Has(*text, "Foot marker") != include);
      EXPECT(Has(*text, "End marker") != include);
    }
  }
  CheckComments(doc);
  OfficeController editor(std::move(doc));
  EXPECT(editor.Word().SetHeaderFooter("", "Updated", false));
  const auto changed = editor.ExportMarkdown({.include_headers_footers = true});
  EXPECT(!Has(changed, "Running header") && Has(changed, "Updated"));
  EXPECT(editor.Undo());
  EXPECT(Has(editor.ExportMarkdown({.include_headers_footers = true}), "Running header"));
}

void TestMediaOptions() {
  auto doc = OfficeDocument::CreateWord();
  doc.Media().push_back(MediaAsset{.id = "picture", .part_path = "word/media/img.png", .filename = "img.png",
      .content_type = "image/png", .alt_text = "Logo", .byte_size = 42, .width_pt = 28.0});
  doc.AsWord()->blocks.push_back(DocumentBlock{.kind = BlockKind::Image, .image_id = "picture"});
  EXPECT(Has(OfficeExporter::ToMarkdown(doc), "![Logo](word/media/img.png)"));
  EXPECT(!Has(OfficeExporter::ToMarkdown(doc, {.include_image_placeholders = false}), "!["));
  const auto json = OfficeExporter::ToJson(doc, {.pretty = false, .include_metadata = false});
  EXPECT(Has(json, "\"media_manifest\":[{"));
  EXPECT(Has(json, "\"byte_size\":42") && Has(json, "\"width_pt\":28"));
  EXPECT(!Has(json, "\"bytes\""));
  EXPECT(!Has(OfficeExporter::ToJson(doc, {.include_media_manifest = false}), "\"media_manifest\""));
}

std::vector<DocumentChunk> CheckChunkPaths(const OfficeDocument& doc, bool include) {
  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  if (!saved.Succeeded()) return {};
  auto opened = OfficePackage::Open(std::move(saved.Value()));
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return {};
  auto parsed = opened.Value().ReadDocument();
  EXPECT(parsed.Succeeded());
  if (!parsed.Succeeded()) return {};
  DocumentChunker chunker({.max_chars = 128, .overlap_chars = include ? 4u : 0u,
      .include_context_header = include, .repeat_table_headers = include, .include_speaker_notes = include});
  auto chunks = chunker.Chunk(parsed.Value());
  std::size_t count = 0;
  auto result = chunker.StreamChunks(opened.Value(), [&](const DocumentChunk& chunk) {
    if (count >= chunks.size()) {
      EXPECT(false);
      return false;
    }
    auto expected = chunks[count++];
    EXPECT(expected.total_chunks == chunks.size());
    expected.total_chunks = 0;
    EXPECT(chunk == expected);
    EXPECT(Has(chunk.markdown, "[Context: ") == include);
    return true;
  });
  EXPECT(result.Succeeded() && count == chunks.size());
  count = 0;
  result = chunker.StreamChunks(opened.Value(), [&](const DocumentChunk&) {
    ++count;
    return false;
  });
  EXPECT(result.Succeeded() && count == 1);
  return chunks;
}

void TestNestedStyles() {
  auto paragraph = Paragraph("Linked text");
  paragraph.runs.front().hyperlink = "https://example.com/link";
  auto doc = OfficeDocument::CreateWord();
  doc.AsWord()->blocks.push_back(DocumentBlock{.kind = BlockKind::TextBox, .textbox_paragraphs = {paragraph}});
  auto deck = OfficeDocument::CreatePresentation();
  SlideElement group{.kind = SlideElementKind::Group};
  group.children.push_back(SlideElement{.kind = SlideElementKind::TextBox, .paragraphs = {paragraph}});
  deck.AsPresentation()->slides.front().elements.push_back(std::move(group));
  for (const auto* source : {&doc, &deck}) {
    EXPECT(!Has(OfficeExporter::ToJson(*source), "https://example.com/link"));
    EXPECT(Has(OfficeExporter::ToJson(*source, {.include_styles = true}), "https://example.com/link"));
  }
}

void TestChunkOptions() {
  auto doc = OfficeDocument::CreateWord("Scope");
  doc.AppendParagraph(std::string(82, 'a') + "TAIL");
  doc.AppendParagraph(std::string(80, 'b'));
  auto book = OfficeDocument::CreateWorkbook();
  DocumentBlock table{.kind = BlockKind::Table};
  for (std::uint32_t i = 0; i < 5; ++i) {
    std::string value = i ? std::string(75, 'X') + std::to_string(i) : "Column";
    book.SetCellInput(0, i + 3, 1, value);
    OfficeTableRow row;
    OfficeTableCell cell;
    cell.paragraphs.push_back(Paragraph(value));
    if (!i) cell.paragraphs.front().runs.front().hyperlink = "https://example.com/table";
    row.cells.push_back(std::move(cell));
    table.table.rows.push_back(std::move(row));
  }
  doc.AsWord()->blocks.push_back(std::move(table));
  auto sparse = OfficeDocument::CreateWorkbook();
  sparse.SetCellInput(0, 7, 1, "Header");
  auto deck = OfficeDocument::CreatePresentation("Summary");
  EXPECT(deck.SetSlideNotes(0, "Presenter"));

  for (bool include : {false, true}) {
    EXPECT(Has(OfficeExporter::ToJson(doc, {.include_styles = include}), "https://example.com/table") == include);
    EXPECT(Has(OfficeExporter::ToJson(deck, {.include_styles = include}), "\"note_paragraphs\"") == include);
    const auto word = CheckChunkPaths(doc, include);
    const auto sheets = CheckChunkPaths(book, include);
    EXPECT(word.size() == 6 && sheets.size() == 4);
    if (word.size() == 6 && sheets.size() == 4) {
      EXPECT(Has(word[1].text, "TAIL") == include);
      EXPECT(Has(word[1].markdown, "[Context: Scope]") == include);
      for (std::size_t i = 0; i < sheets.size(); ++i) {
        for (const auto* chunk : {&word[i + 2], &sheets[i]}) {
          EXPECT(chunk->has_table);
          EXPECT(Has(chunk->markdown, "Column") == (!i || include));
          EXPECT(Has(chunk->markdown, "XXX" + std::to_string(i + 1)));
        }
      }
    }
    const auto single = CheckChunkPaths(sparse, include);
    EXPECT(single.size() == 1 && Has(single[0].source_locator, "rows=7..7"));
    const auto slides = CheckChunkPaths(deck, include);
    EXPECT(slides.size() == 1 && Has(slides[0].text, "Presenter") == include);
  }
}

} // namespace

TEST_CASE("Export: Chunk options", "[export]") { TestChunkOptions(); }
TEST_CASE("Export: Nested styles", "[export]") { TestNestedStyles(); }
TEST_CASE("Export: Word sections and running headers/footers", "[export][word]") { TestWordSections(); }
TEST_CASE("Export: Media manifest and image placeholders", "[export]") { TestMediaOptions(); }

TEST_CASE("Export: CSV, Markdown, PDF vector, hyperlinks, encryption, and malformed UTF-8", "[export][pdf][crypto]") {
  auto book = OfficeDocument::CreateWorkbook();
  book.SetCellInput(0, 1, 1, "First");
  book.SetCellInput(0, 1, 2, "Hello, \"World\"");
  book.SetCellInput(0, 2, 1, "Line1\nLine2");
  book.SetCellInput(0, 2, 2, "42");
  book.AsWorkbook()->sheets.front().MutableCellAt(1, 1)->comment = "Review marker";
  EXPECT(Has(OfficeExporter::ToPlainText(book, {.include_comments = true}), "Review marker"));
  CheckComments(book);

  // Verify RFC 4180 SheetToCsv and StreamCsv parity
  const std::string csv = OfficeExporter::SheetToCsv(book.AsWorkbook()->sheets.front());
  EXPECT(csv == "First,\"Hello, \"\"World\"\"\"\n\"Line1\nLine2\",42\n");
  auto xlsx_bytes = book.SaveToBytes();
  EXPECT(xlsx_bytes.Succeeded());
  auto pkg = OfficePackage::Open(xlsx_bytes.Value());
  EXPECT(pkg.Succeeded());
  auto wb_reader = pkg.Value().OpenWorkbookReader();
  EXPECT(wb_reader.Succeeded());
  std::string streamed_csv;
  auto out_stream = OutputStream::FromWriter([&](std::span<const std::byte> data) -> IoResult<void> {
    streamed_csv.append(reinterpret_cast<const char*>(data.data()), data.size());
    return IoResult<void>::Success();
  });
  auto csv_res = OfficeExporter::StreamCsv(wb_reader.Value(), 0, out_stream);
  EXPECT(csv_res.Succeeded() && streamed_csv == csv);

  auto deck = OfficeDocument::CreatePresentation("Summary");
  auto& slide = deck.AsPresentation()->slides.front();
  slide.comments.push_back(OfficeComment{.author = "Ada", .text = "Review marker"});
  CheckComments(deck);
  slide.elements.push_back(SlideElement{.kind = SlideElementKind::Picture, .image_id = "photo", .alt_text = "Travel"});
  EXPECT(Has(OfficeExporter::ToMarkdown(deck), "![Travel](photo)"));
  EXPECT(!Has(OfficeExporter::ToMarkdown(deck, {.include_image_placeholders = false}), "!["));

  // Phase 4: Native Vector PDF 1.4 export across Word, Spreadsheet, and Presentation
  {
    auto pdf_word = OfficeDocument::CreateWord("Quarterly Report");
    pdf_word.Metadata().creator = "Harven";
    pdf_word.AsWord()->header_text = "Confidential Header";
    pdf_word.AsWord()->footer_text = "HuxerUI Office";
    pdf_word.AsWord()->blocks.push_back(DocumentBlock{
        .kind = BlockKind::Paragraph,
        .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Executive Summary"}}, .heading_level = 1},
    });
    pdf_word.AsWord()->blocks.push_back(DocumentBlock{
        .kind = BlockKind::Paragraph,
        .paragraph = OfficeParagraph{
            .runs = {OfficeRun{.text = "Energy formula:"}},
            .math_expressions = {"E = mc^2"},
        },
    });
    OfficeChart wch{.kind = ChartKind::Bar, .title = "Growth", .categories = {"Q1", "Q2"}, .values = {10.0, 25.0}};
    pdf_word.AsWord()->blocks.push_back(DocumentBlock{.kind = BlockKind::Chart, .chart = wch});

    auto word_pdf = OfficeExporter::ToPdf(pdf_word);
    EXPECT(word_pdf.Succeeded() && word_pdf.Value().size() > 300);
    std::string wp_str(reinterpret_cast<const char*>(word_pdf.Value().data()), word_pdf.Value().size());
    EXPECT(wp_str.rfind("%PDF-1.4\n", 0) == 0);
    EXPECT(Has(wp_str, "%%EOF"));
    EXPECT(Has(wp_str, "/Type /Page"));
    EXPECT(Has(wp_str, "/Type /Outlines"));
    EXPECT(Has(wp_str, "/Filter /FlateDecode"));

    // Verify controller ExportPdf atomic disk write
    OfficeController ctrl(pdf_word);
    auto tmp_pdf = std::filesystem::temp_directory_path() / "huxerui_office_test_phase4.pdf";
    File pdf_file(tmp_pdf.string());
    EXPECT(ctrl.ExportPdf(pdf_file).Succeeded());
    EXPECT(std::filesystem::exists(tmp_pdf) && std::filesystem::file_size(tmp_pdf) == word_pdf.Value().size());
    std::error_code ec;
    std::filesystem::remove(tmp_pdf, ec);

    // Phase 5: CJK TrueType/CIDFontType2 subsetting + real RGBA PNG & JPEG Image XObjects
    {
      auto cjk_word = OfficeDocument::CreateWord("季度工作汇报");
      cjk_word.AsWord()->blocks.push_back(DocumentBlock{
          .kind = BlockKind::Paragraph,
          .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "一、核心指标汇总"}}, .heading_level = 1},
      });
      cjk_word.AsWord()->blocks.push_back(DocumentBlock{
          .kind = BlockKind::Paragraph,
          .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "支持中文与 English 混排矢量导出，并嵌入真图与透明通道。"}}},
      });
      // Minimal valid 1x1 RGBA semi-transparent red PNG (70 bytes)
      static constexpr unsigned char kRgbaPng[] = {
          0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
          0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
          0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
          0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4, 0x89,
          0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54,
          0x78, 0x9C, 0x63, 0xF8, 0xCF, 0xC0, 0xD0, 0x00, 0x00, 0x04, 0x81, 0x01, 0x80,
          0x2C, 0x55, 0xCE, 0xB0,
          0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
      };
      Bytes png_bytes(sizeof(kRgbaPng));
      std::memcpy(png_bytes.data(), kRgbaPng, sizeof(kRgbaPng));
      cjk_word.Media().push_back(MediaAsset{
          .id = "img_rgba", .part_path = "word/media/rgba.png", .content_type = "image/png",
          .byte_size = png_bytes.size(), .bytes = std::move(png_bytes),
      });
      cjk_word.AsWord()->blocks.push_back(DocumentBlock{
          .kind = BlockKind::Image, .image_id = "img_rgba", .image_caption = "示意图",
      });
      auto cjk_pdf = OfficeExporter::ToPdf(cjk_word);
      EXPECT(cjk_pdf.Succeeded());
      std::string cp_str(reinterpret_cast<const char*>(cjk_pdf.Value().data()), cjk_pdf.Value().size());
      EXPECT(cp_str.rfind("%PDF-1.4\n", 0) == 0 && Has(cp_str, "%%EOF"));
      EXPECT(Has(cp_str, "/Subtype /Image") && Has(cp_str, "/XObject") && Has(cp_str, "/SMask"));
      // On hosts with a system TrueType CJK font (macOS/Windows/Linux desktop), verify compact CIDFontType2 subset
      if (Has(cp_str, "/Subtype /Type0")) {
        EXPECT(Has(cp_str, "/Subtype /CIDFontType2"));
        EXPECT(Has(cp_str, "/Encoding /Identity-H"));
        EXPECT(Has(cp_str, "/ToUnicode"));
        EXPECT(Has(cp_str, "/FontFile2"));
        EXPECT(cjk_pdf.Value().size() < 250 * 1024);
      }
    }

    // Spreadsheet PDF export
    auto sheet_pdf = OfficeExporter::ToPdf(book);
    EXPECT(sheet_pdf.Succeeded());
    std::string sp_str(reinterpret_cast<const char*>(sheet_pdf.Value().data()), sheet_pdf.Value().size());
    EXPECT(sp_str.rfind("%PDF-1.4\n", 0) == 0 && Has(sp_str, "%%EOF") && Has(sp_str, "/Type /Outlines"));

    // Presentation PDF export (16:9 slide geometry + expanded vector shapes)
    deck.AsPresentation()->slides.front().elements.push_back(SlideElement{
        .kind = SlideElementKind::Shape, .shape_kind = SlideShapeKind::Star5,
        .x_pt = 120.0, .y_pt = 140.0, .width_pt = 120.0, .height_pt = 120.0,
        .fill_rgb = "FDE68A", .stroke_rgb = "D97706",
        .hyperlink = "https://huxerui.dev/slides",
    });
    auto deck_pdf = OfficeExporter::ToPdf(deck);
    EXPECT(deck_pdf.Succeeded());
    std::string dp_str(reinterpret_cast<const char*>(deck_pdf.Value().data()), deck_pdf.Value().size());
    EXPECT(dp_str.rfind("%PDF-1.4\n", 0) == 0 && Has(dp_str, "%%EOF") && Has(dp_str, "/MediaBox [0 0 960 540]"));
    EXPECT(Has(dp_str, "/Subtype /Link") && Has(dp_str, "https://huxerui.dev/slides"));

    // Milestone 4: Clickable Word URI + TOC internal GoTo annotations, Latin TTF subsetting, and AES-256 PDF encryption
    {
      auto link_word = OfficeDocument::CreateWord("Interactive Spec");
      link_word.AsWord()->blocks.push_back(DocumentBlock{
          .kind = BlockKind::Toc,
          .toc = OfficeToc{
              .title = "Contents",
              .show_page_numbers = true,
              .entries = {OfficeTocEntry{.level = 1, .title = "Architecture", .page_number = 1}},
          },
      });
      link_word.AsWord()->blocks.push_back(DocumentBlock{
          .kind = BlockKind::Paragraph,
          .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Architecture"}}, .heading_level = 1},
      });
      link_word.AsWord()->blocks.push_back(DocumentBlock{
          .kind = BlockKind::Paragraph,
          .paragraph = OfficeParagraph{
              .runs = {OfficeRun{.text = "Visit HuxerUI Docs", .hyperlink = "https://huxerui.dev/docs"}},
          },
      });
      auto link_pdf = OfficeExporter::ToPdf(link_word, PdfExportOptions{.embed_latin_font = true});
      EXPECT(link_pdf.Succeeded());
      std::string lp_str(reinterpret_cast<const char*>(link_pdf.Value().data()), link_pdf.Value().size());
      EXPECT(Has(lp_str, "/Annots ["));
      EXPECT(Has(lp_str, "/Subtype /Link"));
      EXPECT(Has(lp_str, "/S /URI /URI (https://huxerui.dev/docs)"));
      EXPECT(Has(lp_str, "/S /GoTo /D ["));
      if (Has(lp_str, "HUXLAT+")) {
        EXPECT(Has(lp_str, "/Subtype /CIDFontType2") && Has(lp_str, "/FontFile2"));
      }

      // Spreadsheet clickable hyperlink annotation
      auto link_book = OfficeDocument::CreateWorkbook("Links");
      link_book.SetCellInput(0, 1, 1, "Open Portal");
      link_book.AsWorkbook()->sheets[0].MutableCellAt(1, 1)->hyperlink = "https://huxerui.dev/sheet";
      auto sb_pdf = OfficeExporter::ToPdf(link_book);
      EXPECT(sb_pdf.Succeeded());
      std::string sb_str(reinterpret_cast<const char*>(sb_pdf.Value().data()), sb_pdf.Value().size());
      EXPECT(Has(sb_str, "/Subtype /Link") && Has(sb_str, "https://huxerui.dev/sheet"));

      // ISO 32000-2 V=5 R=6 AES-256-CBC PDF encryption & restricted permissions
      PdfExportOptions enc_opts;
      enc_opts.user_password = "User#2026";
      enc_opts.owner_password = "Owner#2026";
      enc_opts.allow_print = false;
      enc_opts.allow_copy = false;
      enc_opts.allow_modify = false;
      auto enc_pdf = OfficeExporter::ToPdf(link_word, enc_opts);
      EXPECT(enc_pdf.Succeeded());
      std::string ep_str(reinterpret_cast<const char*>(enc_pdf.Value().data()), enc_pdf.Value().size());
      EXPECT(ep_str.rfind("%PDF-1.7\n", 0) == 0);
      EXPECT(Has(ep_str, "/Filter /Standard /V 5 /R 6 /Length 256"));
      EXPECT(Has(ep_str, "/CFM /AESV3 /Length 32"));
      EXPECT(Has(ep_str, "/Encrypt ") && Has(ep_str, "/ID [") && Has(ep_str, "/Perms <"));
      EXPECT(Has(ep_str, "/P -3904 "));
      // Plaintext URI must be encrypted, not exposed raw inside the encrypted PDF
      EXPECT(!Has(ep_str, "https://huxerui.dev/docs"));

      // Malformed UTF-8 bytes must not throw during JSON / Chunk JSON export
      auto bad_utf8_doc = OfficeDocument::CreateWord("Bad\xFFUtf8");
      bad_utf8_doc.AppendParagraph("Valid prefix \xFE\xFF suffix");
      const std::string safe_json = OfficeExporter::ToJson(bad_utf8_doc);
      EXPECT(!safe_json.empty() && Has(safe_json, "Valid prefix"));
      const auto safe_chunks = DocumentChunker().Chunk(bad_utf8_doc);
      const std::string safe_chunk_json = DocumentChunker::ToJson(safe_chunks);
      EXPECT(!safe_chunk_json.empty());

      // Malformed CFBF container with cyclic FAT must fail gracefully (no hang/OOM)
      Bytes bad_cfbf(1536, std::byte{0});
      const std::uint8_t sig[8] = {0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
      for (std::size_t i = 0; i < 8; ++i) bad_cfbf[i] = std::byte{sig[i]};
      bad_cfbf[30] = std::byte{9}; // sector shift = 9 (512B)
      // DIFAT[0] = 0 -> FAT at sector 0 -> sector 0 points to 0 (self-loop!)
      ParseOptions bad_opts;
      bad_opts.open.password = "test";
      auto bad_res = OfficeDocument::Open(bad_cfbf, bad_opts);
      EXPECT(!bad_res.Succeeded());
    }
  }
}

} // namespace office_test
