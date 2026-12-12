#pragma once

/// @file
/// @brief Structured Markdown, plain-text, JSON, CSV, and RAG/LLM chunk exporters for Lib-Office.
///
/// Include <huxerui/office/export.h> (or <huxerui/office.h>) and link HuxerUI::Office.
/// OfficeExporter and DocumentChunker support both in-memory OfficeDocument values and
/// constant-memory streaming directly from an open OfficePackage or WorkbookReader.

#include <cstddef>
#include <functional>
#include <span>
#include <string>
#include <string_view>
#include <vector>

#include <huxerui/stream.h>

#include <huxerui/office/model.h>
#include <huxerui/office/package.h>

namespace huxerui::office {

/// @brief Options controlling GitHub-Flavored Markdown output in OfficeExporter::ToMarkdown().
struct MarkdownOptions {
  /// Prepend a YAML frontmatter block containing format, title, and author metadata.
  bool include_frontmatter = false;
  /// Include DOCX headers and footers.
  bool include_headers_footers = false;
  /// Append review comments after the document body.
  bool include_comments = true;
  /// Append Word footnotes and endnotes.
  bool include_footnotes = true;
  /// Include PowerPoint speaker notes as blockquotes under each slide.
  bool include_speaker_notes = true;
  /// Render Word tracked insertions and deletions inline.
  bool include_tracked_changes = true;
  /// Include hidden and veryHidden XLSX worksheets.
  bool include_hidden_sheets = false;
  /// Include hidden PPTX slides.
  bool include_hidden_slides = false;
  /// Emit Markdown image placeholders (![alt](part_path)) for embedded media.
  bool include_image_placeholders = true;
  /// Maximum rows emitted per worksheet table.
  std::size_t max_rows_per_sheet = 10'000;
  /// Maximum columns emitted per worksheet table.
  std::size_t max_cols_per_sheet = 256;

  bool operator==(const MarkdownOptions&) const = default;
};

/// @brief Options controlling normalized UTF-8 text extraction in OfficeExporter::ToPlainText().
struct PlainTextOptions {
  /// Include DOCX headers and footers.
  bool include_headers_footers = false;
  /// Include review comments.
  bool include_comments = false;
  /// Include Word footnotes and endnotes.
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
  /// Include the embedded media manifest array when media assets exist.
  bool include_media_manifest = true;
  /// Include per-run inline style attributes (bold, italic, hyperlinks) inside paragraphs.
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

/// @brief Structure-aware chunking parameters for DocumentChunker.
struct ChunkOptions {
  /// Soft upper bound on UTF-8 byte length per emitted chunk (minimum effective value 128).
  std::size_t max_chars = 2000;
  /// Trailing overlap carried between consecutive chunks within the same section.
  std::size_t overlap_chars = 160;
  /// Prepend the active structural breadcrumb ("[Context: Section > Subsection]") to each chunk.
  bool include_context_header = true;
  /// Repeat table and worksheet column header rows on every split chunk for accurate LLM comprehension.
  bool repeat_table_headers = true;
  /// Include PowerPoint speaker notes in slide chunks.
  bool include_speaker_notes = true;
  /// Include review comments in emitted chunks.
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
                                      huxerui::OutputStream& out,
                                      CsvOptions options = {});
};

/// @brief Structure-aware chunker for RAG indexing, citations, and Agent/LLM tool outputs.
/// @code{.cpp}
/// huxerui::office::DocumentChunker chunker({.max_chars = 2000, .repeat_table_headers = true});
/// auto chunks = chunker.Chunk(document);
/// std::string json_payload = huxerui::office::DocumentChunker::ToJson(chunks);
/// @endcode
class DocumentChunker final {
public:
  /// @brief Constructs a chunker configured with the supplied sizing and context options.
  /// @param options Chunk sizing, overlap, and header-repetition settings.
  explicit DocumentChunker(ChunkOptions options = {});

  /// @brief Splits an in-memory OfficeDocument into structure-aware chunks.
  /// @param doc Source document.
  /// @return Ordered vector of DocumentChunk values with total_chunks populated.
  std::vector<DocumentChunk> Chunk(const OfficeDocument& doc) const;

  /// @brief Streams structure-aware chunks directly from an open OfficePackage with bounded memory.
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
