#pragma once

/// @file
/// @brief Structured Markdown, plain-text, JSON, CSV, and RAG/LLM chunk exporters for Lib-Office.
///
/// Include <huxerui/office/export.h> (or <huxerui/office.h>) and link HuxerUI::Office.
/// Export an OfficeDocument directly or use StreamCsv() and StreamChunks() with an open reader
/// or package. Memory requirements depend on the format-specific reader.

#include <cstddef>
#include <functional>
#include <span>
#include <string>
#include <string_view>
#include <vector>

#include <huxerui/file.h>
#include <huxerui/stream.h>

#include <huxerui/office/document.h>
#include <huxerui/office/package.h>

namespace huxerui::office {

/// @brief Options controlling GitHub-Flavored Markdown output in OfficeExporter::ToMarkdown().
struct MarkdownOptions {
  /// Prepend a YAML frontmatter block containing format, title, and author metadata.
  bool include_frontmatter = false;
  /// Include Word headers and footers, including first-page and even-page variants and tables.
  bool include_headers_footers = false;
  /// Include review comments and replies for the document, visible sheets and exported slides.
  bool include_comments = true;
  /// Append Word footnotes and endnotes with their note identifiers.
  bool include_footnotes = true;
  /// Include PowerPoint speaker notes as blockquotes under each slide.
  bool include_speaker_notes = true;
  /// Render Word tracked insertions and deletions inline.
  bool include_tracked_changes = true;
  /// Include hidden and veryHidden XLSX worksheets.
  bool include_hidden_sheets = false;
  /// Include hidden PPTX slides.
  bool include_hidden_slides = false;
  /// Emit Markdown image links for inline Word images, image blocks and slide pictures.
  bool include_image_placeholders = true;
  /// Maximum rows emitted per worksheet table.
  std::size_t max_rows_per_sheet = 10'000;
  /// Maximum columns emitted per worksheet table.
  std::size_t max_cols_per_sheet = 256;

  bool operator==(const MarkdownOptions&) const = default;
};

/// @brief Options controlling normalized UTF-8 text extraction in OfficeExporter::ToPlainText().
struct PlainTextOptions {
  /// Include Word headers and footers, including first-page and even-page variants and tables.
  bool include_headers_footers = false;
  /// Include review comments and replies with author and anchor information when available.
  bool include_comments = false;
  /// Append Word footnotes and endnotes with their note identifiers.
  bool include_footnotes = true;
  /// Include PowerPoint speaker notes.
  bool include_speaker_notes = true;
  /// Include tracked deletion runs from Word documents.
  bool include_deletions = false;
  /// Include hidden XLSX worksheets.
  bool include_hidden_sheets = false;
  /// Include hidden PPTX slides.
  bool include_hidden_slides = false;
  /// Delimiter inserted between adjacent table or worksheet cells on the same row.
  std::string table_cell_separator = "\t";

  bool operator==(const PlainTextOptions&) const = default;
};

/// @brief Options controlling RFC 8259 JSON serialization in OfficeExporter::ToJson().
struct JsonOptions {
  /// Emit indented multi-line JSON when true, or compact single-line JSON when false.
  bool pretty = true;
  /// Indentation width in spaces when pretty is true.
  std::size_t indent_spaces = 2;
  /// Include the "metadata" object in the serialized output.
  bool include_metadata = true;
  /// Emit the media_manifest array with asset identifiers, paths, MIME types, sizes and available dimensions.
  /// Binary payloads are omitted even if ParseOptions::extract_media_bytes was enabled.
  bool include_media_manifest = true;
  /// Include bold, italic and hyperlink attributes for Word and slide text runs, including
  /// paragraphs in table cells, text boxes, grouped shapes and speaker notes.
  bool include_styles = false;
  /// Maximum populated rows serialized per worksheet.
  std::size_t max_rows_per_sheet = 50'000;

  bool operator==(const JsonOptions&) const = default;
};

/// @brief Options controlling RFC 4180 CSV export in OfficeExporter::SheetToCsv() and StreamCsv().
struct CsvOptions {
  /// Field separator character (defaults to ',').
  char delimiter = ',';
  /// Emit blank lines for rows with no populated cells when true.
  bool include_empty_trailing_rows = false;
  /// Terminate lines with CRLF ("\r\n") when true, or LF ("\n") when false.
  bool use_crlf = false;

  bool operator==(const CsvOptions&) const = default;
};

/// @brief Options controlling native vector PDF 1.4 export in OfficeExporter::ToPdf() and ExportPdf().
struct PdfExportOptions {
  /// Use landscape orientation (swapping page_width_pt and page_height_pt for Word/Spreadsheet).
  bool landscape = false;
  /// Portrait page width in typographic points (default A4: 595.3 pt).
  double page_width_pt = 595.3;
  /// Portrait page height in typographic points (default A4: 841.9 pt).
  double page_height_pt = 841.9;
  /// Uniform page margin in typographic points (default 54 pt = 0.75 in).
  double margin_pt = 54.0;
  /// Emit clickable PDF /Outlines bookmarks for Word headings, worksheets, and slides.
  bool include_bookmarks = true;
  /// Render running headers, footers, and page numbers.
  bool include_headers_footers = true;
  /// Draw spreadsheet cell gridlines.
  bool include_gridlines = true;
  /// Embed a subsetted TrueType/CIDFontType2 font for CJK and Unicode text when available.
  bool embed_cjk_font = true;
  /// Embed subsetted TrueType/CIDFontType2 fonts for Latin text (Regular/Bold/Italic/Mono) when available.
  bool embed_latin_font = false;
  /// Emit clickable PDF /Annots link annotations for external URLs and internal TOC links.
  bool include_hyperlinks = true;
  /// Optional explicit path to a TrueType (.ttf/.ttc) font file; auto-detected when empty.
  std::string font_path;
  /// Optional user password required to open the exported PDF (enables ISO 32000-2 AES-256-CBC V=5 R=6 encryption).
  std::string user_password;
  /// Optional owner password for unrestricted permissions (defaults to user_password when empty).
  std::string owner_password;
  /// Permission flag allowing high-resolution printing when PDF encryption is enabled.
  bool allow_print = true;
  /// Permission flag allowing text and graphics extraction/copying when PDF encryption is enabled.
  bool allow_copy = true;
  /// Permission flag allowing document modification when PDF encryption is enabled.
  bool allow_modify = true;
  /// For Presentation exports: 0 = full single slide per page; 2, 4, or 6 = multi-slide handout grid per page.
  std::uint32_t handout_slides_per_page = 0;

  bool operator==(const PdfExportOptions&) const = default;
};

/// @brief Structure-aware chunking parameters for DocumentChunker.
struct ChunkOptions {
  /// Soft upper bound on UTF-8 byte length per emitted chunk (minimum effective value 128).
  std::size_t max_chars = 2000;
  /// UTF-8 bytes carried across paragraph splits within a Word section, without splitting code points.
  std::size_t overlap_chars = 160;
  /// Prepend the active structural breadcrumb ("[Context: Section > Subsection]") to each chunk.
  bool include_context_header = true;
  /// Repeat the first row of a Word table or worksheet when its rows span multiple chunks.
  bool repeat_table_headers = true;
  /// Include PowerPoint speaker notes in slide chunks.
  bool include_speaker_notes = true;
  /// Emit a separate chunk per review thread in Chunk() and StreamChunks().
  /// Comment locators identify the document, worksheet or slide and a one-based comment ordinal.
  bool include_comments = false;
  /// Include hidden worksheets and hidden slides when chunking.
  bool include_hidden_content = false;

  bool operator==(const ChunkOptions&) const = default;
};

/// @brief A single structure-aware document slice tailored for RAG indexing and Agent/LLM context windows.
struct DocumentChunk {
  /// Stable chunk identifier within the chunking pass (for example, "docx_chunk_1").
  std::string chunk_id;
  /// 0-based sequential chunk ordinal.
  std::size_t index = 0;
  /// Total chunks produced when returned by DocumentChunker::Chunk(); zero during streaming.
  std::size_t total_chunks = 0;
  /// Stable source citation (for example, "docx:blocks=1..4", "xlsx:sheet=Revenue,rows=2..40", or "pptx:slide=2").
  std::string source_locator;
  /// Active heading, sheet, or slide breadcrumb path for this chunk.
  std::vector<std::string> heading_path;
  /// Plain UTF-8 text payload.
  std::string text;
  /// Markdown-formatted payload with structural context and tables preserved.
  std::string markdown;
  /// Byte length of markdown.
  std::size_t char_count = 0;
  /// Heuristic LLM token estimate for mixed Latin/CJK UTF-8 text.
  std::size_t estimated_tokens = 0;
  /// True when the chunk contains tabular data.
  bool has_table = false;
  /// True when the chunk references an embedded image.
  bool has_image = false;
  /// True when the chunk includes spreadsheet formula cells.
  bool has_formula = false;

  bool operator==(const DocumentChunk&) const = default;
};

/// @brief Structured exporter converting OfficeDocument values and streaming readers to text formats.
class OfficeExporter final {
public:
  /// @brief Renders an OfficeDocument to GitHub-Flavored Markdown.
  /// @param doc Source document.
  /// @param options Formatting and truncation options.
  /// @return UTF-8 Markdown string.
  static std::string ToMarkdown(const OfficeDocument& doc, MarkdownOptions options = {});

  /// @brief Extracts normalized UTF-8 plain text suitable for search and full-text indexing.
  /// @param doc Source document.
  /// @param options Inclusion and separator options.
  /// @return UTF-8 plain text string.
  static std::string ToPlainText(const OfficeDocument& doc, PlainTextOptions options = {});

  /// @brief Serializes an OfficeDocument to an RFC 8259 compliant UTF-8 JSON string.
  /// @param doc Source document.
  /// @param options Formatting and field inclusion options.
  /// @return UTF-8 JSON text.
  static std::string ToJson(const OfficeDocument& doc, JsonOptions options = {});

  /// @brief Exports one in-memory Worksheet to RFC 4180 CSV.
  /// @param sheet Source worksheet.
  /// @param options Delimiter and line-ending options.
  /// @return UTF-8 CSV text.
  static std::string SheetToCsv(const Worksheet& sheet, CsvOptions options = {});

  /// @brief Streams a worksheet directly from a WorkbookReader into a HuxerUI OutputStream as CSV.
  ///
  /// The caller remains responsible for closing out after a successful call.
  /// @param reader Open workbook reader.
  /// @param sheet_index 0-based worksheet index.
  /// @param out Open synchronous destination stream.
  /// @param options Delimiter and line-ending options.
  /// @return Success or OfficeError on archive or stream write failure.
  static OfficeResult<void> StreamCsv(const WorkbookReader& reader,
                                      std::size_t sheet_index,
                                      OutputStream& out,
                                      CsvOptions options = {});

  /// @brief Renders an OfficeDocument into a standards-compliant multi-page vector PDF 1.4 byte buffer.
  /// @param doc Source Word, Spreadsheet, or Presentation document.
  /// @param options Page geometry, bookmarks, and visual rendering options.
  /// @return Encoded PDF bytes or OfficeError.
  static OfficeResult<Bytes> ToPdf(const OfficeDocument& doc, PdfExportOptions options = {});

  /// @brief Exports an OfficeDocument directly to a PDF file on disk using atomic replacement.
  /// @param doc Source Word, Spreadsheet, or Presentation document.
  /// @param destination Target PDF file.
  /// @param options Page geometry, bookmarks, and visual rendering options.
  /// @return Success or OfficeError on render or filesystem write failure.
  static OfficeResult<void> ExportPdf(const OfficeDocument& doc,
                                      const File& destination,
                                      PdfExportOptions options = {});

  /// @brief Rasterizes one presentation slide to a 32-bit RGBA PNG image buffer (via stb_image_write).
  /// @param doc Source Presentation document.
  /// @param slide_index 0-based index into Presentation::slides.
  /// @param width_px Output PNG width in pixels (clamped to 160..3840).
  /// @param height_px Output PNG height in pixels (clamped to 90..2160).
  /// @return Encoded PNG bytes or OfficeError.
  static OfficeResult<Bytes> SlideToPng(const OfficeDocument& doc,
                                        std::size_t slide_index,
                                        std::uint32_t width_px = 1280,
                                        std::uint32_t height_px = 720);

  /// @brief Exports one presentation slide directly to a PNG image file on disk.
  /// @param doc Source Presentation document.
  /// @param slide_index 0-based index into Presentation::slides.
  /// @param destination Target PNG file.
  /// @param width_px Output PNG width in pixels (clamped to 160..3840).
  /// @param height_px Output PNG height in pixels (clamped to 90..2160).
  /// @return Success or OfficeError.
  static OfficeResult<void> ExportSlideToPng(const OfficeDocument& doc,
                                             std::size_t slide_index,
                                             const File& destination,
                                             std::uint32_t width_px = 1280,
                                             std::uint32_t height_px = 720);
};

/// @brief Structure-aware chunker for RAG indexing, citations, and Agent/LLM tool outputs.
/// @code{.cpp}
/// auto document = huxerui::office::OfficeDocument::CreateWord("Project notes");
/// document.AppendParagraph("Review the release checklist.");
/// huxerui::office::DocumentChunker chunker({.max_chars = 2000, .repeat_table_headers = true});
/// auto chunks = chunker.Chunk(document);
/// std::string json_payload = huxerui::office::DocumentChunker::ToJson(chunks);
/// @endcode
class DocumentChunker final {
public:
  explicit DocumentChunker(ChunkOptions options = {});

  /// @brief Splits an in-memory OfficeDocument into structure-aware chunks.
  /// @param doc Source document.
  /// @return Ordered vector of DocumentChunk values with total_chunks populated.
  std::vector<DocumentChunk> Chunk(const OfficeDocument& doc) const;

  /// @brief Delivers one chunk at a time using the format-specific package reader.
  /// @param package Open OOXML package.
  /// @param on_chunk Callback invoked for each chunk; return false to stop early.
  /// @return Success after completing or stopping traversal, or OfficeError.
  OfficeResult<void> StreamChunks(const OfficePackage& package,
                                  std::function<bool(DocumentChunk)> on_chunk) const;

  /// @brief Serializes a span of DocumentChunk values to an RFC 8259 JSON payload.
  /// @param chunks Chunks to serialize.
  /// @param pretty Emit indented JSON when true, or compact JSON when false.
  /// @return UTF-8 JSON string containing "total_chunks" and "chunks".
  static std::string ToJson(std::span<const DocumentChunk> chunks, bool pretty = true);

  /// @brief Estimates LLM token count for mixed Latin and CJK UTF-8 text.
  /// @param utf8_text Input UTF-8 string.
  /// @return Approximate token count.
  static std::size_t EstimateTokens(std::string_view utf8_text) noexcept;

private:
  ChunkOptions options_;
};

} // namespace huxerui::office
