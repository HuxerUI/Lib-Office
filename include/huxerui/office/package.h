#pragma once

/// @file
/// @brief Low-memory random-access and streaming OOXML package readers for large DOCX, XLSX, and PPTX files.
///
/// Include <huxerui/office/package.h> (or <huxerui/office.h>) and link HuxerUI::Office.
/// Opening a local File with OfficePackage::Open() indexes the ZIP Central Directory directly from disk
/// via HuxerUI::Archive without loading document XML payloads into memory. Use WorkbookReader::StreamRows(),
/// WordReader::StreamBlocks(), and PresentationReader::ReadSlide() for bounded-memory processing of large files.

#include <cstddef>
#include <cstdint>
#include <functional>
#include <memory>
#include <span>
#include <string>
#include <string_view>
#include <vector>

#include <huxerui/data.h>
#include <huxerui/file.h>
#include <huxerui/task.h>

#include <huxerui/office/model.h>
#include <huxerui/office/types.h>

namespace huxerui::office {

namespace internal {
class PackageState;
} // namespace internal

/// @brief Move-only streaming block reader for large WordprocessingML (.docx) packages.
///
/// Obtain an instance from OfficePackage::OpenWordReader(). The reader retains the underlying package state
/// and may outlive the OfficePackage that created it.
class WordReader final {
public:
  WordReader(const WordReader&) = delete;
  WordReader& operator=(const WordReader&) = delete;
  WordReader(WordReader&&) noexcept;
  WordReader& operator=(WordReader&&) noexcept;
  ~WordReader();

  /// @brief Streams top-level paragraphs, tables, textboxes, and breaks in reading order.
  /// @param on_block Callback invoked for each block; return false to stop traversal early.
  /// @return Success after completing or stopping traversal, or OfficeError on XML/archive failure.
  OfficeResult<void> StreamBlocks(std::function<bool(const DocumentBlock&)> on_block) const;

private:
  friend class OfficePackage;
  explicit WordReader(std::shared_ptr<internal::PackageState> state);
  std::shared_ptr<internal::PackageState> state_;
};

/// @brief Move-only streaming and row-slice reader for large SpreadsheetML (.xlsx) workbooks.
///
/// Obtain an instance from OfficePackage::OpenWorkbookReader(). Opening loads workbook metadata,
/// shared strings, and number formats once, then reads or streams worksheet XML parts on demand.
class WorkbookReader final {
public:
  WorkbookReader(const WorkbookReader&) = delete;
  WorkbookReader& operator=(const WorkbookReader&) = delete;
  WorkbookReader(WorkbookReader&&) noexcept;
  WorkbookReader& operator=(WorkbookReader&&) noexcept;
  ~WorkbookReader();

  /// @brief Lists worksheet summaries in workbook tab order without parsing worksheet cell payloads.
  /// @return Ordered worksheet metadata descriptors.
  std::vector<SheetSummary> Sheets() const;

  /// @brief Reads an entire worksheet or a bounded row slice into a Worksheet value.
  /// @param sheet_index 0-based index corresponding to Sheets().
  /// @param options Optional starting row, maximum row count, and formatting toggles.
  /// @return Populated Worksheet or OfficeError.
  OfficeResult<Worksheet> ReadSheet(std::size_t sheet_index, SheetReadOptions options = {}) const;

  /// @brief Streams populated rows incrementally using chunked ZIP decompression and streaming XML scanning.
  ///
  /// Memory usage remains bounded regardless of worksheet size, bypassing OpenOptions::max_part_bytes.
  /// @param sheet_index 0-based index corresponding to Sheets().
  /// @param on_row Callback invoked for each populated SheetRow; return false to stop early.
  /// @param evaluate_number_formats Apply Excel/WPS number and date formatting when true.
  /// @return Success after completing or stopping traversal, or OfficeError.
  OfficeResult<void> StreamRows(std::size_t sheet_index,
                                std::function<bool(const SheetRow&)> on_row,
                                bool evaluate_number_formats = true) const;

private:
  friend class OfficePackage;
  struct Impl;
  explicit WorkbookReader(std::shared_ptr<Impl> impl);
  std::shared_ptr<Impl> impl_;
};

/// @brief Move-only lazy slide reader for PresentationML (.pptx) decks.
///
/// Obtain an instance from OfficePackage::OpenPresentationReader(). Individual slides and their
/// linked speaker notes and comments are parsed only when requested by ReadSlide().
class PresentationReader final {
public:
  PresentationReader(const PresentationReader&) = delete;
  PresentationReader& operator=(const PresentationReader&) = delete;
  PresentationReader(PresentationReader&&) noexcept;
  PresentationReader& operator=(PresentationReader&&) noexcept;
  ~PresentationReader();

  /// @brief Returns the number of slides declared in ppt/presentation.xml.
  std::size_t SlideCount() const noexcept;

  /// @brief Returns the slide canvas width in typographic points.
  double SlideWidthPt() const noexcept;

  /// @brief Returns the slide canvas height in typographic points.
  double SlideHeightPt() const noexcept;

  /// @brief Lists slide metadata descriptors without parsing individual slide XML parts.
  /// @return Ordered slide summaries.
  std::vector<SlideSummary> SlideSummaries() const;

  /// @brief Parses and returns one slide together with its speaker notes and comments.
  /// @param slide_index 0-based index in [0, SlideCount()).
  /// @return Parsed Slide or OfficeError.
  OfficeResult<Slide> ReadSlide(std::size_t slide_index) const;

private:
  friend class OfficePackage;
  struct Impl;
  explicit PresentationReader(std::shared_ptr<Impl> impl);
  std::shared_ptr<Impl> impl_;
};

/// @brief Move-only handle to an open OOXML OPC package backed by HuxerUI::Archive.
///
/// Supports O(1) random access to parts, full DOM materialization via ReadDocument(), and low-memory
/// streaming access via OpenWordReader(), OpenWorkbookReader(), and OpenPresentationReader().
/// @code{.cpp}
/// auto pkg = huxerui::office::OfficePackage::Open(huxerui::File("large.xlsx"));
/// if (pkg.Succeeded()) {
///   auto wb = pkg.Value().OpenWorkbookReader();
///   // Stream rows without loading the full workbook into RAM.
/// }
/// @endcode
class OfficePackage final {
public:
  OfficePackage(const OfficePackage&) = delete;
  OfficePackage& operator=(const OfficePackage&) = delete;
  OfficePackage(OfficePackage&&) noexcept;
  OfficePackage& operator=(OfficePackage&&) noexcept;
  ~OfficePackage();

  /// @brief Probes a local file to identify DOCX/XLSX/PPTX, encrypted OOXML, or legacy OLE2 formats.
  /// @param file Local file to inspect.
  /// @return ProbeResult or an I/O / container OfficeError.
  static OfficeResult<ProbeResult> Probe(const huxerui::File& file);

  /// @brief Probes an in-memory buffer to identify its Office container format.
  /// @param bytes Borrowed container bytes for the duration of the call.
  /// @return ProbeResult describing the detected container.
  static ProbeResult Probe(std::span<const std::byte> bytes);

  /// @brief Opens a local OOXML file directly from disk without copying the entire archive into RAM.
  /// @param file Existing local file whose contents must remain unchanged while open.
  /// @param options Entry count, per-part byte limits, and WPS compatibility settings.
  /// @return Open OfficePackage or OfficeError.
  static OfficeResult<OfficePackage> Open(const huxerui::File& file, OpenOptions options = {});

  /// @brief Opens an OOXML package from owned memory, transferring byte ownership into the package.
  /// @param bytes Owned ZIP archive bytes.
  /// @param options Entry count, per-part byte limits, and WPS compatibility settings.
  /// @return Open OfficePackage or OfficeError.
  static OfficeResult<OfficePackage> Open(huxerui::Bytes bytes, OpenOptions options = {});

  /// @brief Opens an OOXML package by copying a borrowed byte span into owned storage.
  /// @param bytes Borrowed ZIP archive bytes.
  /// @param options Entry count, per-part byte limits, and WPS compatibility settings.
  /// @return Open OfficePackage or OfficeError.
  static OfficeResult<OfficePackage> Open(std::span<const std::byte> bytes, OpenOptions options = {});

  /// @brief Opens a local OOXML file asynchronously on a HuxerUI worker thread.
  /// @param file Local file path retained by the task.
  /// @param options Container open options.
  /// @return Task yielding an open OfficePackage or OfficeError on the application thread.
  static huxerui::Task<OfficeResult<OfficePackage>> OpenAsync(huxerui::File file, OpenOptions options = {});

  /// @brief Reads and opens a picker- or provider-owned FileReference asynchronously.
  /// @param file Retained FileReference with read permission.
  /// @param options Container open options.
  /// @return Task yielding an open OfficePackage or OfficeError on the application thread.
  static huxerui::Task<OfficeResult<OfficePackage>> OpenAsync(huxerui::FileReference file,
                                                              OpenOptions options = {});

  /// @brief Returns the detected OOXML document format.
  DocumentFormat Format() const noexcept;

  /// @brief Returns authoring suite details inferred from package properties.
  const ProducerInfo& Producer() const noexcept;

  /// @brief Returns Dublin Core, extended, and custom metadata parsed on open.
  const DocumentMetadata& Metadata() const noexcept;

  /// @brief Lists canonical forward-slash OPC part paths present in the archive.
  /// @return Non-directory part paths in archive order.
  std::vector<std::string> PartNames() const;

  /// @brief Reads raw decompressed bytes for a single OPC part in O(1) time.
  /// @param part_path Canonical or WPS-style relative part path.
  /// @return Owned part bytes or OfficeError (including LimitExceeded if larger than max_part_bytes).
  OfficeResult<huxerui::Bytes> ReadPart(std::string_view part_path) const;

  /// @brief Materializes the entire package into an editable OfficeDocument DOM synchronously.
  /// @param options Parse limits and feature toggles.
  /// @return Parsed OfficeDocument or OfficeError.
  OfficeResult<OfficeDocument> ReadDocument(ParseOptions options = {}) const;

  /// @brief Materializes the entire package into an OfficeDocument asynchronously on a worker thread.
  /// @param options Parse limits and feature toggles.
  /// @return Task yielding the parsed OfficeDocument or OfficeError on the application thread.
  huxerui::Task<OfficeResult<OfficeDocument>> ReadDocumentAsync(ParseOptions options = {}) const;

  /// @brief Opens a streaming block reader for a DOCX package.
  /// @return WordReader, or UnsupportedFormat when Format() != DocumentFormat::Docx.
  OfficeResult<WordReader> OpenWordReader() const;

  /// @brief Opens a streaming and row-slice reader for an XLSX package.
  /// @return WorkbookReader, or UnsupportedFormat when Format() != DocumentFormat::Xlsx.
  OfficeResult<WorkbookReader> OpenWorkbookReader() const;

  /// @brief Opens a lazy per-slide reader for a PPTX package.
  /// @return PresentationReader, or UnsupportedFormat when Format() != DocumentFormat::Pptx.
  OfficeResult<PresentationReader> OpenPresentationReader() const;

private:
  explicit OfficePackage(std::shared_ptr<internal::PackageState> state);
  std::shared_ptr<internal::PackageState> state_;
};

} // namespace huxerui::office
