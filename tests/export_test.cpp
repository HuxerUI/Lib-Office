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

} // namespace

void RunExportTests() {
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
