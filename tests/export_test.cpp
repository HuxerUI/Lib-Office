#include "test_support.h"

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

void RunExportTests() {
  TestChunkOptions();
  TestNestedStyles();
  TestWordSections();
  TestMediaOptions();
  auto book = OfficeDocument::CreateWorkbook();
  book.SetCellInput(0, 1, 1, "First");
  book.AsWorkbook()->sheets.front().MutableCellAt(1, 1)->comment = "Review marker";
  EXPECT(Has(OfficeExporter::ToPlainText(book, {.include_comments = true}), "Review marker"));
  CheckComments(book);

  auto deck = OfficeDocument::CreatePresentation("Summary");
  auto& slide = deck.AsPresentation()->slides.front();
  slide.comments.push_back(OfficeComment{.author = "Ada", .text = "Review marker"});
  CheckComments(deck);
  slide.elements.push_back(SlideElement{.kind = SlideElementKind::Picture, .image_id = "photo", .alt_text = "Travel"});
  EXPECT(Has(OfficeExporter::ToMarkdown(deck), "![Travel](photo)"));
  EXPECT(!Has(OfficeExporter::ToMarkdown(deck, {.include_image_placeholders = false}), "!["));
}

} // namespace office_test
