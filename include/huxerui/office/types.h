#pragma once

/// @file
/// @brief Shared format identifiers, error categories, metadata, and operation options for Lib-Office.
///
/// Include <huxerui/office/types.h> (or the umbrella <huxerui/office.h>) and link HuxerUI::Office.
/// Operational failures across package opening, streaming, parsing, and serialization use OfficeResult<T>,
/// an alias of huxerui::Result<T, OfficeError>.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include <huxerui/data.h>
#include <huxerui/stream.h>

namespace huxerui::office {

/// @brief Supported OpenXML (ECMA-376) document package formats.
enum class DocumentFormat {
  /// Format could not be identified as DOCX, XLSX, or PPTX.
  Unknown,
  /// WordprocessingML document (.docx).
  Docx,
  /// SpreadsheetML workbook (.xlsx).
  Xlsx,
  /// PresentationML deck (.pptx).
  Pptx,
};

/// @brief Authoring suite inferred from OOXML extended/custom properties and XML namespaces.
enum class DocumentProducer {
  /// Producer metadata is absent or unrecognized.
  Unknown,
  /// Microsoft Word, Excel, or PowerPoint.
  MicrosoftOffice,
  /// Kingsoft WPS Office (Writer / Spreadsheets / Presentation).
  WpsOffice,
  /// LibreOffice or Apache OpenOffice.
  LibreOffice,
  /// Google Docs, Sheets, or Slides export.
  GoogleDocs,
  /// Apple Pages, Numbers, or Keynote export.
  AppleIWork,
  /// Generated or re-saved by HuxerUI Lib-Office.
  LibOffice,
};

/// @brief Portable failure categories for container, XML, format, and I/O operations.
enum class OfficeErrorCode {
  /// A caller supplied an empty path, out-of-range index, or incompatible document state.
  InvalidArgument,
  /// The requested local file does not exist.
  FileNotFound,
  /// Reading from or writing to the underlying file or HuxerUI stream failed.
  IoError,
  /// The input is not a valid ZIP archive, is truncated, or failed checksum verification.
  InvalidArchive,
  /// A ZIP entry uses a compression method unsupported by the archive backend.
  UnsupportedCompression,
  /// The document is password-protected (OLE2 EncryptedPackage or encrypted ZIP entry).
  EncryptedDocument,
  /// The input is a legacy binary OLE2 Office file (.doc, .xls, or .ppt) rather than OOXML.
  LegacyBinaryFormat,
  /// The ZIP package is not a DOCX, XLSX, or PPTX document, or does not match the requested reader.
  UnsupportedFormat,
  /// An OOXML part contains malformed XML or lacks a required root element.
  InvalidXml,
  /// A required OPC part (such as [Content_Types].xml or a referenced worksheet) is absent.
  MissingRequiredPart,
  /// An entry count, part byte size, or cell materialization limit was exceeded.
  LimitExceeded,
  /// Serializing an OfficeDocument to XML or packaging it into a ZIP failed.
  SerializationError,
};

/// @brief Operational failure returned in the error branch of OfficeResult<T>.
///
/// Inspect code for programmatic handling. message and part_path are diagnostics for logging or UI display;
/// their wording is not a stable programmatic identifier.
struct OfficeError {
  /// Portable failure category.
  OfficeErrorCode code = OfficeErrorCode::InvalidArchive;
  /// Human-readable diagnostic message.
  std::string message;
  /// Canonical OPC part path associated with the failure, or empty for container-level errors.
  std::string part_path;
  /// Underlying HuxerUI SDK I/O error when the failure originated from a File or stream call.
  std::optional<IoError> io_error;

  bool operator==(const OfficeError&) const = default;
};

/// @brief Owned success value or OfficeError using the HuxerUI Result contract.
///
/// Check Succeeded() before calling Value() or Error().
/// @tparam T Owned success payload, or void when success carries no value.
template <class T>
using OfficeResult = Result<T, OfficeError>;

/// @brief Lightweight container classification returned by OfficePackage::Probe().
///
/// Probing inspects container magic bytes and package metadata without parsing full document XML.
struct ProbeResult {
  /// Detected OOXML format, or DocumentFormat::Unknown for encrypted, legacy, or unrecognized inputs.
  DocumentFormat format = DocumentFormat::Unknown;
  /// True when the input opened as a valid ZIP archive.
  bool is_zip_container = false;
  /// True when the input starts with an OLE2 Compound File Binary header.
  bool is_ole2_compound = false;
  /// True when an OLE2 container carries EncryptionInfo/EncryptedPackage markers.
  bool is_encrypted = false;
  /// Short diagnostic description of the probed container.
  std::string detail;

  bool operator==(const ProbeResult&) const = default;
};

/// @brief Authoring application metadata detected from docProps/app.xml and docProps/custom.xml.
struct ProducerInfo {
  /// Classified authoring suite.
  DocumentProducer producer = DocumentProducer::Unknown;
  /// Raw Application string from docProps/app.xml, when present.
  std::string application;
  /// Raw AppVersion string from docProps/app.xml, when present.
  std::string app_version;
  /// Raw KSOProductBuildVer property written by WPS Office, when present.
  std::string kso_product_build;
  /// True when WPS/Kingsoft custom properties or extension markers were observed.
  bool has_wps_extensions = false;

  bool operator==(const ProducerInfo&) const = default;
};

/// @brief Dublin Core, Extended (App), and Custom OOXML document properties.
///
/// String fields remain empty when the corresponding property is absent from the package.
struct DocumentMetadata {
  /// Document title (dc:title).
  std::string title;
  /// Document subject (dc:subject).
  std::string subject;
  /// Original author (dc:creator).
  std::string creator;
  /// Last modifying user (cp:lastModifiedBy).
  std::string last_modified_by;
  /// Free-form summary or comments (dc:description).
  std::string description;
  /// Comma- or space-separated keywords (cp:keywords).
  std::string keywords;
  /// Document category (cp:category).
  std::string category;
  /// BCP-47 language tag (dc:language).
  std::string language;
  /// Creation timestamp string in W3CDTF/ISO-8601 form (dcterms:created).
  std::string created;
  /// Last modification timestamp string (dcterms:modified).
  std::string modified;
  /// Revision counter string (cp:revision).
  std::string revision;
  /// Authoring application name (app:Application).
  std::string application;
  /// Authoring application version (app:AppVersion).
  std::string app_version;
  /// Organization or company name (app:Company).
  std::string company;
  /// Page count declared in app.xml, when present.
  std::optional<std::uint64_t> declared_pages;
  /// Word count declared in app.xml, when present.
  std::optional<std::uint64_t> declared_words;
  /// Slide count declared in app.xml, when present.
  std::optional<std::uint64_t> declared_slides;
  /// Ordered name-value pairs read from docProps/custom.xml.
  std::vector<std::pair<std::string, std::string>> custom_properties;

  bool operator==(const DocumentMetadata&) const = default;
};

/// @brief Container-level limits and compatibility toggles for OfficePackage::Open().
struct OpenOptions {
  /// Maximum ZIP entries accepted in one package. Exceeding this returns LimitExceeded.
  std::uint64_t max_entries = 200'000;
  /// Maximum uncompressed bytes allowed for a single random-access XML or media part (default 128 MiB).
  /// Streaming readers such as WorkbookReader::StreamRows() bypass this cap via chunked inflation.
  std::uint64_t max_part_bytes = 128ull << 20;
  /// Normalize Windows backslashes, allow case-insensitive OPC part lookup, and tolerate missing
  /// [Content_Types].xml overrides commonly produced by WPS Office and third-party generators.
  bool wps_compatibility_mode = true;
  /// Optional UTF-8 password used to decrypt ECMA-376 Agile (4.4) or Standard (2.2/3.2/4.2) encrypted containers.
  std::string password;

  bool operator==(const OpenOptions&) const = default;
};

/// @brief Options controlling DOM materialization in OfficePackage::ReadDocument() and OfficeDocument::Open().
struct ParseOptions {
  /// Container open limits and compatibility behavior.
  OpenOptions open;
  /// Cell limit per worksheet or across all Word tables. Larger inputs can yield a partial model.
  /// Use WorkbookReader::StreamRows() for workbooks exceeding this budget.
  std::size_t max_cells = 1'000'000;
  /// Copy raw image/media bytes into MediaAsset::bytes. Metadata is populated regardless of this flag.
  /// With extraction off, documents containing embedded videos retain their package for playback and saving.
  bool extract_media_bytes = false;
  /// Evaluate Excel/WPS number, date, currency, and percentage formats into OfficeCell::formatted_value.
  bool evaluate_number_formats = true;
  /// Parse DOCX section headers and footers.
  bool include_headers_footers = true;
  /// Parse DOCX, XLSX, and PPTX review comments.
  bool include_comments = true;
  /// Parse DOCX footnotes and endnotes.
  bool include_footnotes = true;
  /// Parse DOCX tracked insertions (w:ins) and deletions (w:del).
  bool include_tracked_changes = true;
  /// Retain hidden worksheets, hidden slides, hidden rows, and vanished text runs in the parsed DOM.
  bool include_hidden_content = true;

  bool operator==(const ParseOptions&) const = default;
};

/// @brief Row-window and formatting options for WorkbookReader::ReadSheet().
struct SheetReadOptions {
  /// 1-based inclusive starting worksheet row index.
  std::uint32_t start_row = 1;
  /// Maximum populated rows to read; zero reads through the end of the worksheet.
  std::uint32_t max_rows = 0;
  /// Apply Excel/WPS number and date formatting to populate OfficeCell::formatted_value.
  bool evaluate_number_formats = true;
  /// Include rows marked hidden="1" in the returned Worksheet.
  bool include_hidden_rows = true;

  bool operator==(const SheetReadOptions&) const = default;
};

/// @brief Packaging options for OfficeDocument::Save() and SaveToBytes().
struct WriteOptions {
  /// Compress XML parts using DEFLATE when true, or store uncompressed when false.
  bool compress = true;
  /// Populate docProps/app.xml with "HuxerUI Lib-Office" when DocumentMetadata::application is empty.
  bool set_default_producer = true;
  /// Optional UTF-8 password to encrypt the saved OOXML container using ECMA-376 Agile Encryption (AES-256-CBC + SHA-512).
  std::string password;

  bool operator==(const WriteOptions&) const = default;
};

/// @brief Options controlling RFC 4180 CSV/TSV import in OfficeDocument::OpenCsv() and SpreadsheetController::ImportCsv().
struct CsvImportOptions {
  /// Field delimiter character; '\0' auto-detects ',', '\t', or ';'.
  char delimiter = '\0';
  /// Target worksheet tab name (defaults to "Sheet1" when empty).
  std::string sheet_name;
  /// Trim leading and trailing ASCII whitespace around unquoted cell values.
  bool trim_whitespace = false;
  /// When true, cells beginning with '=' are parsed and evaluated as spreadsheet formulas; false treats them as literal text.
  bool interpret_formulas = false;

  bool operator==(const CsvImportOptions&) const = default;
};

/// @brief Options controlling Markdown-to-Word conversion in OfficeDocument::CreateWordFromMarkdown().
struct MarkdownImportOptions {
  /// Optional document title stored in DocumentMetadata::title (defaults to first H1 heading or file stem when empty).
  std::string title;
  /// Convert $...$ and $$...$$ LaTeX math into Word OfficeParagraph::math_expressions (MicroTeX).
  bool parse_math = true;
  /// Convert GFM footnotes ([^id]) into native WordDocument::footnotes and footnote reference runs.
  bool parse_footnotes = true;
  /// Convert GFM task list items (- [x] / - [ ]) into interactive Word CheckBox content controls.
  bool parse_task_lists = true;
  /// Convert GitHub admonition callouts (> [!NOTE], TIP, WARNING, etc.) into shaded callout paragraphs.
  bool parse_admonitions = true;

  bool operator==(const MarkdownImportOptions&) const = default;
};

/// @brief Matching behavior for OfficeDocument::Search() and OfficeController::SetSearchQuery().
struct SearchOptions {
  /// Perform case-sensitive matching when true; ASCII case-insensitive matching when false.
  bool case_sensitive = false;
  /// Require matches to align on word boundaries when true.
  bool whole_word = false;
  /// Interpret query as an ECMAScript regular expression when true.
  bool use_regex = false;
  /// Interpret '*' (any sequence) and '?' (any single character) wildcards when true and use_regex is false.
  bool use_wildcards = false;
  /// Search and replace Excel formula expressions without the leading '='.
  /// Displayed formula results remain searchable but cannot be edited directly.
  bool search_formulas = true;
  /// Include PowerPoint speaker notes in search and replacement.
  bool search_notes = true;
  /// Include comment bodies and individual replies in search and replacement.
  /// Only comments loaded into the document model are available.
  bool search_comments = false;
  /// Upper bound on returned matches.
  std::size_t max_matches = 2000;

  bool operator==(const SearchOptions&) const = default;
};

/// @brief Text source of a search result, independent of its document location.
enum class SearchMatchKind {
  /// Document content, including searchable formulas and speaker notes.
  Content,
  /// A review comment or cell note.
  Comment,
  /// One message in a comment thread.
  CommentReply,
};

/// @brief A single hit returned by OfficeDocument::Search().
///
/// The coordinate fields populated depend on the document format: block_index for DOCX,
/// sheet_index/row/col for XLSX, and slide_index for PPTX.
struct SearchMatch {
  /// Human-readable location string, such as "docx:block=3", "xlsx:Summary!C12", or "pptx:slide=2".
  std::string locator;
  /// Excerpt around the matching text suitable for list display.
  std::string snippet;
  /// Zero-based DOCX block index, absent for comments without a valid anchor and other formats.
  std::optional<std::size_t> block_index;
  /// 0-based XLSX worksheet index.
  std::size_t sheet_index = 0;
  /// One-based XLSX row, or zero when the cell address is unknown.
  std::uint32_t row = 0;
  /// One-based XLSX column, or zero when the cell address is unknown.
  std::uint32_t col = 0;
  /// 0-based PPTX slide index.
  std::size_t slide_index = 0;
  /// Identifies which text to display or replace at this location.
  SearchMatchKind kind = SearchMatchKind::Content;
  /// Zero-based index in the document, worksheet or slide comments vector.
  /// Absent for content and notes stored only in OfficeCell::comment.
  std::optional<std::size_t> comment_index;
  /// Zero-based index in OfficeComment::replies for a CommentReply match.
  std::size_t reply_index = 0;

  bool operator==(const SearchMatch&) const = default;
};

/// @brief Aggregate structural and text counts computed by OfficeDocument::Stats().
struct DocumentStats {
  /// Estimated word count (ASCII word tokens plus individual CJK/non-ASCII codepoints).
  std::size_t word_count = 0;
  /// UTF-8 byte length of extracted plain text.
  std::size_t character_count = 0;
  /// Top-level paragraph count in a Word document.
  std::size_t paragraph_count = 0;
  /// Top-level table count in a Word document.
  std::size_t table_count = 0;
  /// Worksheet count in a workbook.
  std::size_t sheet_count = 0;
  /// Populated cell count across all worksheets.
  std::size_t cell_count = 0;
  /// Slide count in a presentation.
  std::size_t slide_count = 0;
  /// Embedded media asset count.
  std::size_t media_count = 0;
  /// Total review comments across the document.
  std::size_t comment_count = 0;
  /// Total tracked insertions and deletions in a Word document.
  std::size_t tracked_change_count = 0;

  bool operator==(const DocumentStats&) const = default;
};

/// @brief Returns a stable lowercase name for a DocumentFormat ("docx", "xlsx", "pptx", or "unknown").
/// @param format Format enum value to describe.
/// @return Static lowercase string view.
std::string_view FormatName(DocumentFormat format) noexcept;

/// @brief Returns a display name for a DocumentProducer (for example, "WPS Office").
/// @param producer Producer enum value to describe.
/// @return Static display string view.
std::string_view ProducerName(DocumentProducer producer) noexcept;

/// @brief Returns a stable identifier string for an OfficeErrorCode.
/// @param code Error category to describe.
/// @return Static identifier string view.
std::string_view ErrorCodeName(OfficeErrorCode code) noexcept;

} // namespace huxerui::office
