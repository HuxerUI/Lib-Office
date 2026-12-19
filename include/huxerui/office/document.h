#pragma once

/// @file
/// @brief Owned, editable documents for DOCX, XLSX and PPTX files.
///
/// Include <huxerui/office/document.h> or <huxerui/office.h> and link HuxerUI::Office.
/// A document has at most one payload. Use AsWord(), AsWorkbook() or AsPresentation() to inspect it.

#include <memory>
#include <span>
#include <variant>

#include <huxerui/file.h>
#include <huxerui/task.h>
#include <huxerui/office/presentation/model.h>
#include <huxerui/office/spreadsheet/model.h>
#include <huxerui/office/word/model.h>

namespace huxerui::office {

namespace internal {
class PackageImpl;
struct VideoAccess;
} // namespace internal

/// @brief Owned, editable OOXML document container supporting DOCX, XLSX, and PPTX.
///
/// Use Open() or OpenAsync() to parse an existing file or memory buffer, or CreateWord(), CreateWorkbook(),
/// and CreatePresentation() to author a new document from scratch. For huge files that should not be
/// materialized wholly in memory, open an OfficePackage and use its streaming readers instead.
/// @code{.cpp}
/// auto doc = huxerui::office::OfficeDocument::CreateWord("Quarterly Report");
/// doc.AppendParagraph("Executive Summary", 2);
/// doc.AppendParagraph("Revenue grew 21% year-over-year.");
/// auto saved = doc.Save(huxerui::File("report.docx"));
/// @endcode
class OfficeDocument final {
public:
  /// @brief Creates an empty document with DocumentFormat::Unknown.
  OfficeDocument() = default;

  /// @brief Opens and parses a local OOXML file synchronously on the calling thread.
  /// @param file Existing local .docx, .xlsx, or .pptx file.
  /// @param options Parse limits and feature toggles.
  /// @return Parsed OfficeDocument or OfficeError.
  static OfficeResult<OfficeDocument> Open(const File& file, ParseOptions options = {});

  /// @brief Parses an in-memory OOXML package synchronously on the calling thread.
  /// @param bytes Borrowed ZIP bytes for the duration of the call.
  /// @param options Parse limits and feature toggles.
  /// @return Parsed OfficeDocument or OfficeError.
  static OfficeResult<OfficeDocument> Open(std::span<const std::byte> bytes, ParseOptions options = {});

  /// @brief Opens and parses a local OOXML file asynchronously on a HuxerUI worker thread.
  /// @param file Local file path retained by the task.
  /// @param options Parse limits and feature toggles.
  /// @return Task yielding the parsed OfficeDocument or OfficeError on the application thread.
  static Task<OfficeResult<OfficeDocument>> OpenAsync(File file, ParseOptions options = {});

  /// @brief Reads and parses a picker- or provider-owned FileReference asynchronously.
  /// @param file Retained FileReference with read permission (desktop, Android, iOS, or Web).
  /// @param options Parse limits and feature toggles.
  /// @return Task yielding the parsed OfficeDocument or OfficeError on the application thread.
  static Task<OfficeResult<OfficeDocument>> OpenAsync(FileReference file,
                                                      ParseOptions options = {});

  /// @brief Imports a local RFC 4180 CSV or TSV file into a single-sheet XLSX OfficeDocument.
  /// @param file Existing local .csv or .tsv file.
  /// @param options Delimiter, trimming, and formula interpretation options.
  /// @return Parsed workbook OfficeDocument or OfficeError.
  static OfficeResult<OfficeDocument> OpenCsv(const File& file, CsvImportOptions options = {});

  /// @brief Parses UTF-8 RFC 4180 CSV or TSV text into a single-sheet XLSX OfficeDocument.
  /// @param csv_text Raw UTF-8 CSV or TSV text (optional UTF-8 BOM supported).
  /// @param options Delimiter, trimming, and formula interpretation options.
  /// @return Parsed workbook OfficeDocument or OfficeError.
  static OfficeResult<OfficeDocument> OpenCsv(std::string_view csv_text, CsvImportOptions options = {});

  /// @brief Reads and imports a picker- or provider-owned CSV/TSV FileReference asynchronously.
  /// @param file Retained FileReference with read permission.
  /// @param options Delimiter, trimming, and formula interpretation options.
  /// @return Task yielding the imported workbook OfficeDocument or OfficeError on the application thread.
  static Task<OfficeResult<OfficeDocument>> OpenCsvAsync(FileReference file,
                                                         CsvImportOptions options = {});

  /// @brief Creates a new empty Word document seeded with a level-1 title heading.
  /// @param title Initial document title stored in metadata and the first heading block.
  /// @return New OfficeDocument with DocumentFormat::Docx.
  static OfficeDocument CreateWord(std::string title = "Untitled Document");

  /// @brief Converts CommonMark/GFM Markdown text into a structured Word (.docx) OfficeDocument.
  /// @param markdown UTF-8 Markdown source text (optional UTF-8 BOM supported).
  /// @param options Conversion options for title, LaTeX math, footnotes, task lists, and admonitions.
  /// @return Constructed Word OfficeDocument or OfficeError.
  static OfficeResult<OfficeDocument> CreateWordFromMarkdown(std::string_view markdown,
                                                             MarkdownImportOptions options = {});

  /// @brief Reads a local Markdown file and converts it into a structured Word (.docx) OfficeDocument.
  /// @param file Existing local .md file.
  /// @param options Conversion options for title, LaTeX math, footnotes, task lists, and admonitions.
  /// @return Constructed Word OfficeDocument or OfficeError.
  static OfficeResult<OfficeDocument> CreateWordFromMarkdown(const File& file,
                                                             MarkdownImportOptions options = {});

  /// @brief Creates a new workbook seeded with one empty worksheet named "Sheet1".
  /// @param title Initial workbook title stored in metadata.
  /// @return New OfficeDocument with DocumentFormat::Xlsx.
  static OfficeDocument CreateWorkbook(std::string title = "Untitled Workbook");

  /// @brief Creates a new 16:9 presentation seeded with one title slide.
  /// @param title Initial presentation title stored in metadata and slide 1.
  /// @return New OfficeDocument with DocumentFormat::Pptx.
  static OfficeDocument CreatePresentation(std::string title = "Untitled Presentation");

  /// @brief Identifies the document format.
  /// @return Detected format, or DocumentFormat::Unknown when empty.
  DocumentFormat Format() const noexcept;

  /// @brief Inspects the authoring application.
  /// @return Authoring suite information associated with this document.
  const ProducerInfo& Producer() const noexcept { return producer_; }

  /// @brief Edits the authoring application.
  /// @return Authoring suite information associated with this document.
  ProducerInfo& Producer() noexcept { return producer_; }

  /// @brief Accesses the document properties.
  /// @return Properties of the current document.
  const DocumentMetadata& Metadata() const noexcept { return metadata_; }

  /// @brief Edits the document properties.
  /// @return Properties of the current document.
  DocumentMetadata& Metadata() noexcept { return metadata_; }

  /// @brief Accesses the read-only Word payload.
  /// @return Borrowed pointer, or nullptr when the document has a different format.
  const WordDocument* AsWord() const noexcept { return std::get_if<WordDocument>(&content_); }

  /// @brief Accesses the mutable Word payload.
  /// @return Borrowed pointer, or nullptr when the document has a different format.
  WordDocument* AsWord() noexcept { return std::get_if<WordDocument>(&content_); }

  /// @brief Accesses the read-only Workbook payload.
  /// @return Borrowed pointer, or nullptr when the document has a different format.
  const Workbook* AsWorkbook() const noexcept { return std::get_if<Workbook>(&content_); }

  /// @brief Accesses the mutable Workbook payload.
  /// @return Borrowed pointer, or nullptr when the document has a different format.
  Workbook* AsWorkbook() noexcept { return std::get_if<Workbook>(&content_); }

  /// @brief Accesses the read-only Presentation payload.
  /// @return Borrowed pointer, or nullptr when the document has a different format.
  const Presentation* AsPresentation() const noexcept { return std::get_if<Presentation>(&content_); }

  /// @brief Accesses the mutable Presentation payload.
  /// @return Borrowed pointer, or nullptr when the document has a different format.
  Presentation* AsPresentation() noexcept { return std::get_if<Presentation>(&content_); }

  /// @brief Accesses the media manifest.
  /// @return Embedded asset records, including raw data when extraction was requested.
  const std::vector<MediaAsset>& Media() const noexcept { return media_; }

  /// @brief Edits the media manifest.
  /// @return Embedded asset records, including raw data when extraction was requested.
  std::vector<MediaAsset>& Media() noexcept { return media_; }

  /// @brief Looks up a media asset by its document-local identifier.
  /// @param id Asset identifier such as "media_1".
  /// @return Pointer to the matching MediaAsset, or nullptr if absent.
  const MediaAsset* FindMedia(std::string_view id) const noexcept;

  /// @brief Searches document content and optionally review comments.
  ///
  /// With search_comments enabled, each matching comment and reply yields a separate hit
  /// after the content of its document, worksheet or slide. Cell notes are counted once.
  /// @param query Nonempty UTF-8 substring to search for.
  /// @param options Case sensitivity, scope, and result cap options.
  /// @return Ordered matches up to options.max_matches.
  std::vector<SearchMatch> Search(std::string_view query, SearchOptions options = {}) const;

  /// @brief Computes word, character, paragraph, table, sheet, cell, slide, and review counts.
  /// @return Aggregate statistics snapshot.
  DocumentStats Stats() const;

  /// @brief Builds a concise single-line summary describing format, producer, and primary counts.
  /// @return Human-readable UTF-8 summary string.
  std::string Summary() const;

  /// @brief Replaces the plain text of a Word paragraph block while preserving its leading run style.
  /// @param block_index 0-based index into AsWord()->blocks.
  /// @param text Replacement UTF-8 text.
  /// @return True when block_index named a Paragraph block and was updated.
  bool SetParagraphText(std::size_t block_index, std::string text);

  /// @brief Appends a new paragraph or heading block to the end of the Word document.
  /// @param text UTF-8 text of the new block.
  /// @param heading_level Heading depth 1..6, or 0 for body text.
  /// @return 0-based index of the newly appended block, or std::nullopt for a different document format.
  std::optional<std::size_t> AppendParagraph(std::string text, std::uint32_t heading_level = 0);

  /// @brief Accepts all tracked changes (removes deletions, keeps insertions as normal text).
  /// @return True if one or more tracked changes were resolved.
  bool AcceptAllTrackedChanges();

  /// @brief Rejects all tracked changes (removes insertions, restores deletions as normal text).
  /// @return True if one or more tracked changes were resolved.
  bool RejectAllTrackedChanges();

  /// @brief Updates a spreadsheet cell from user input and recalculates sheet formulas.
  /// @param sheet_index 0-based worksheet index.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @param input Plain literal or "=FORMULA" text.
  /// @return True when sheet_index was valid and the cell was updated.
  bool SetCellInput(std::size_t sheet_index, std::uint32_t row, std::uint32_t col, std::string_view input);

  /// @brief Appends a new empty worksheet to the workbook.
  /// @param name Tab name, or empty to generate "SheetN".
  /// @return 0-based index of the newly added worksheet, or std::nullopt for a different document format.
  std::optional<std::size_t> AddWorksheet(std::string name);

  /// @brief Renames an existing worksheet tab.
  /// @param sheet_index 0-based worksheet index.
  /// @param new_name Nonempty UTF-8 tab name.
  /// @return True when sheet_index and new_name were valid.
  bool RenameWorksheet(std::size_t sheet_index, std::string new_name);

  /// @brief Appends a new slide to the presentation.
  /// @param title Optional slide title (defaults to "Slide N").
  /// @param body Optional initial body paragraph text.
  /// @return 0-based index of the new slide, or std::nullopt for a different document format.
  std::optional<std::size_t> AddSlide(std::string title = {}, std::string body = {});

  /// @brief Deletes a slide when more than one slide exists and renumbers remaining slides.
  /// @param slide_index 0-based slide index to remove.
  /// @return True when the slide was removed.
  bool DeleteSlide(std::size_t slide_index);

  /// @brief Moves a slide to a new 0-based position and renumbers all slides.
  /// @param from_index Current 0-based slide index.
  /// @param to_index Destination 0-based slide index.
  /// @return True when both indices were valid and distinct.
  bool MoveSlide(std::size_t from_index, std::size_t to_index);

  /// @brief Updates the title of a slide and its Title placeholder if present.
  /// @param slide_index 0-based slide index.
  /// @param title Replacement UTF-8 title.
  /// @return True when slide_index was valid.
  bool SetSlideTitle(std::size_t slide_index, std::string title);

  /// @brief Replaces the primary body text of a slide (splitting lines into paragraphs).
  /// @param slide_index 0-based slide index.
  /// @param body_text Multi-line UTF-8 body text.
  /// @return True when slide_index was valid.
  bool SetSlideBodyText(std::size_t slide_index, std::string body_text);

  /// @brief Replaces the speaker notes of a slide.
  /// @param slide_index 0-based slide index.
  /// @param notes_text UTF-8 speaker notes text; empty clears notes.
  /// @return True when slide_index was valid.
  bool SetSlideNotes(std::size_t slide_index, std::string notes_text);

  /// @brief Serializes this document into an in-memory OOXML ZIP package (.docx, .xlsx, or .pptx).
  /// @param options Packaging options.
  /// @return Owned ZIP archive bytes or OfficeError.
  OfficeResult<Bytes> SaveToBytes(WriteOptions options = {}) const;

  /// @brief Serializes and writes this document to a local file synchronously.
  /// @param destination Target file path. Missing parent directories are created as needed.
  /// @param options Packaging options.
  /// @return Success or OfficeError.
  OfficeResult<void> Save(const File& destination, WriteOptions options = {}) const;

  /// @brief Serializes on a worker thread and writes this document asynchronously.
  /// @param destination Target file path retained by the task.
  /// @param options Packaging options.
  /// @return Task yielding success or OfficeError on the application thread.
  Task<OfficeResult<void>> SaveAsync(File destination, WriteOptions options = {}) const;

  /// @brief Writes an OOXML package to an existing writable file reference.
  ///
  /// A local path is replaced atomically while the reference retains its access grant. For a provider
  /// without a path, the task stages the package in the application's temporary directory and calls
  /// FileReference::ReplaceWithAsync(). Provider replacement can leave partial content on failure.
  /// @param destination Writable file reference retained through completion. No picker is presented.
  /// @param options Packaging and encryption options.
  /// @return Task yielding success or OfficeError for an invalid target, serialization failure or I/O error.
  Task<OfficeResult<void>> SaveAsync(FileReference destination, WriteOptions options = {}) const;

  bool operator==(const OfficeDocument& other) const {
    return content_ == other.content_ && producer_ == other.producer_ && metadata_ == other.metadata_ &&
           media_ == other.media_;
  }

private:
  friend class OfficePackage;
  friend class internal::PackageImpl;
  friend struct internal::VideoAccess;
  std::variant<std::monostate, WordDocument, Workbook, Presentation> content_;
  ProducerInfo producer_;
  DocumentMetadata metadata_;
  std::vector<MediaAsset> media_;
  std::shared_ptr<internal::PackageImpl> media_source_;
};

} // namespace huxerui::office
