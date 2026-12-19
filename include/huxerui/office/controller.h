#pragma once

/// @file
/// @brief Office session lifecycle, history, search, clipboard and shared UI state.
///
/// Include <huxerui/office/controller.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Use Word(), Spreadsheet() and Presentation() for format-specific commands. Copies share session state.

#include <functional>
#include <source_location>

#include <huxerui/office/export.h>
#include <huxerui/office/print.h>
#include <huxerui/office/presentation/controller.h>
#include <huxerui/office/spreadsheet/controller.h>
#include <huxerui/office/word/controller.h>

namespace huxerui::office {

namespace internal {
struct ControllerAccess;
} // namespace internal

/// @brief Built-in starter documents.
enum class DocumentTemplate : std::uint8_t {
  /// Untitled Word document.
  BlankWord,
  /// Word report with headings and a running header.
  BusinessReport,
  /// Workbook with example amounts and totals.
  BudgetSheet,
  /// Presentation with a master and sample slides.
  PitchDeck,
};

/// @brief Visual chrome and desk theme mode across Office surfaces.
enum class OfficeThemeMode : std::uint8_t {
  /// Classic bright Office chrome and light canvas desk.
  Light = 0,
  /// High-contrast dark slate chrome and charcoal canvas desk.
  Dark = 1,
  /// Soft sage-green eye-protection chrome and reading paper tint.
  EyeCare = 2,
};

/// @brief Responsive chrome density and breakpoint override for Office views.
enum class OfficeLayoutMode : std::uint8_t {
  /// Follows HuxerUI's active ViewportClass (Expanded >= 840dp, Medium 600-840dp, Compact < 600dp).
  Auto = 0,
  /// Full desktop layout with tabbed Ribbon, permanent sidebars, and desktop status bar.
  Expanded = 1,
  /// Tablet or split-screen layout with single-row adaptive toolbar and modal overlay drawers.
  Medium = 2,
  /// Phone layout with compact top bar, bottom 5-action bar, half-screen bottom sheets, and touch surfaces.
  Compact = 3,
};

/// @brief Entry describing a recently opened or created Office document for the Backstage view.
struct RecentDocumentEntry {
  /// Document display title.
  std::string title;
  /// Optional local file path or template label.
  std::string path;
  /// Document format.
  DocumentFormat format = DocumentFormat::Docx;

  bool operator==(const RecentDocumentEntry&) const = default;
};

/// @brief Copyable handle to a shared interactive Office document session.
///
/// Copies share the same underlying session state. When created via UseOfficeController(), mutations increment
/// a reactive HuxerUI revision state so subscribed views recompose automatically. Handle methods are const
/// so controllers can be captured by value in non-mutable UI event callbacks. Invoke UI-bound mutations on
/// the application thread.
/// @code{.cpp}
/// using namespace huxerui::office;
/// OfficeController session(OfficeDocument::CreateWorkbook("Budget"));
/// auto sheet = session.Spreadsheet();
/// if (sheet.EditCell(1, 1, "100")) {
///   session.Undo();
/// }
/// session.Load(OfficeDocument::CreateWord("Summary"));
/// session.Word().AddParagraph("Budget review");
/// @endcode
class OfficeController final {
public:
  OfficeController();

  /// @brief Starts an independent session with a clean document and empty history.
  /// @param initial_doc Document to own in the session.
  explicit OfficeController(OfficeDocument initial_doc);

  bool operator==(const OfficeController& other) const noexcept { return impl_ == other.impl_; }

  /// @brief Accesses the Word editor for this session.
  /// @return Word editing commands sharing this session's document and history.
  WordController Word() const { return WordController(impl_); }

  /// @brief Accesses the spreadsheet editor for this session.
  /// @return Spreadsheet commands sharing this session's active sheet and history.
  SpreadsheetController Spreadsheet() const { return SpreadsheetController(impl_); }

  /// @brief Accesses the slide editor for this session.
  /// @return Presentation commands sharing this session's active slide and history.
  PresentationController Presentation() const { return PresentationController(impl_); }

  /// @brief Replaces the session document, clears Undo/Redo history, and resets navigation state.
  /// @param doc Owned document to load.
  /// @param display_name Optional tab or window title; falls back to doc.Metadata().title.
  void Load(OfficeDocument doc, std::string display_name = {}) const;

  /// @brief Creates an independent OfficeController session wired to this controller's reactive UI scope.
  /// @return New empty OfficeController suitable for dynamic multi-tab document hosts.
  OfficeController CreateSession() const;

  /// @brief Attaches a package and loads a working snapshot for interactive display.
  /// The snapshot limits each sheet and the combined Word tables to 250,000 cells.
  /// @param package Shared open package, or nullptr to clear the session.
  /// @param display_name Optional display title.
  /// @return Success after loading or clearing. A read error leaves the document and history intact.
  OfficeResult<void> LoadStreamingPackage(std::shared_ptr<OfficePackage> package,
                                          std::string display_name = {}) const;

  /// @brief Releases the loaded document, streaming package, search matches, and history.
  void Clear() const;

  /// @brief Checks whether a document has been loaded.
  /// @return True when a document is attached.
  bool HasDocument() const;

  /// @brief Checks the saved state of the document.
  /// @return True when the session tracks unsaved changes.
  bool IsDirty() const;

  /// @brief Checks how the current document was opened.
  /// @return True while the session retains a streaming package.
  bool IsStreamingMode() const;

  /// @brief Identifies the document format.
  /// @return Detected format, or DocumentFormat::Unknown when empty.
  DocumentFormat Format() const;

  /// @brief Returns the session display title.
  /// @return Current file label, or an empty string for a cleared session.
  std::string DisplayName() const;

  /// @brief Subscribes the current composition scope to session changes.
  /// @return Revision observed by the current composition scope.
  std::uint64_t Revision() const;

  /// @brief Inspects the currently loaded document without copying it.
  /// @return Borrowed document pointer, or nullptr when empty. Reacquire it after edits, undo, redo or load.
  const OfficeDocument* Document() const;

  /// @brief Computes current document statistics.
  /// @return Aggregate counts, all zero if the session is empty.
  DocumentStats Stats() const;

  /// @brief Checks whether the previous document snapshot can be restored.
  /// @return True when the undo stack is nonempty.
  bool CanUndo() const;

  /// @brief Checks whether an undone edit can be reapplied.
  /// @return True when the redo stack is nonempty.
  bool CanRedo() const;

  /// @brief Returns the number of available undo snapshots.
  /// @return Current undo stack depth.
  std::size_t UndoCount() const;

  /// @brief Returns the number of available redo snapshots.
  /// @return Current redo stack depth.
  std::size_t RedoCount() const;

  /// @brief Restores the previous document snapshot.
  /// @return True when an undo step was applied.
  bool Undo() const;

  /// @brief Re-applies the most recently undone snapshot.
  /// @return True when a redo step was applied.
  bool Redo() const;

  /// @brief Executes a batch of controller mutations atomically as a single undoable transaction.
  ///
  /// Mutations performed inside fn are coalesced into one undo snapshot and one revision notification.
  /// If fn returns false or throws an exception, all changes are rolled back to the pre-transaction state.
  /// Nested transactions are supported; rollback restores the nested scope without affecting committed outer work.
  /// @param fn Callback performing mutations and returning true to commit or false to roll back.
  /// @return True when the transaction committed, or false when rolled back or no document is loaded.
  bool RunTransaction(const std::function<bool()>& fn) const;

  /// @brief Serializes the active document to an in-memory OOXML ZIP package.
  /// @param options Packaging options.
  /// @return Owned ZIP bytes or OfficeError.
  OfficeResult<Bytes> SaveToBytes(WriteOptions options = {}) const;

  /// @brief Saves the active document to a local file synchronously and clears IsDirty() on success.
  /// @param destination Target file path.
  /// @param options Packaging options.
  /// @return Success or OfficeError.
  OfficeResult<void> Save(const File& destination, WriteOptions options = {}) const;

  /// @brief Saves asynchronously and clears IsDirty() only if the saved document and password are still current.
  /// @param destination Target file path retained by the task.
  /// @param options Packaging options.
  /// @return Task yielding success or OfficeError on the application thread.
  Task<OfficeResult<void>> SaveAsync(File destination, WriteOptions options = {}) const;

  /// @brief Saves the current document through a writable file reference without showing a picker.
  ///
  /// Uses the same local or provider replacement semantics as OfficeDocument::SaveAsync(FileReference, WriteOptions).
  /// IsDirty() is cleared only if the write succeeds and the saved document and password are still current.
  /// @param destination Writable file reference retained by the task.
  /// @param options Packaging options. An empty password uses the session password.
  /// @return Task yielding success or OfficeError on the application thread.
  Task<OfficeResult<void>> SaveAsync(FileReference destination, WriteOptions options = {}) const;

  /// @brief Returns the active session encryption password, or empty when unprotected.
  /// @return Current UTF-8 password applied automatically when saving without an explicit WriteOptions::password.
  std::string DocumentPassword() const;

  /// @brief Checks whether the active session has a document encryption password configured.
  /// @return True when a nonempty password is set for saving.
  bool IsPasswordProtected() const;

  /// @brief Configures or clears the session encryption password used on save.
  /// @param password UTF-8 password to protect the saved container, or empty to remove protection.
  void SetDocumentPassword(std::string password) const;

  /// @brief Exports the active document to GitHub-Flavored Markdown, or empty when unloaded.
  /// @param options Formatting and inclusion rules for Markdown.
  /// @return Markdown text, or an empty string if no document is loaded.
  std::string ExportMarkdown(MarkdownOptions options = {}) const;

  /// @brief Exports the active document to RFC 8259 JSON, or empty when unloaded.
  /// @param options JSON fields and indentation settings.
  /// @return Serialized JSON, or an empty string if no document is loaded.
  std::string ExportJson(JsonOptions options = {}) const;

  /// @brief Chunks the active document for RAG/Agent ingestion, or empty when unloaded.
  /// @param options Chunk size, context and content settings.
  /// @return Chunks in document order, or an empty vector for an empty session.
  std::vector<DocumentChunk> BuildLlmChunks(ChunkOptions options = {}) const;

  /// @brief Builds a paginated PrintableDocument for HuxerUI::Print from the active session.
  /// @return Snapshot with a pagination callback for the active format and worksheet.
  print::PrintableDocument BuildPrintableDocument() const;

  /// @brief Builds recommended PrintOptions for the active session document.
  /// @return Print settings derived from the current document and display name.
  print::PrintOptions DefaultPrintOptions() const;

  /// @brief Returns the current zoom factor clamped to [0.5, 3.0].
  /// @return Current scale factor. A value of 1.0 means 100%.
  float Zoom() const;

  /// @brief Sets the zoom factor, clamping to [0.5, 3.0].
  /// @param scale Desired scale factor (1.0 = 100%).
  void SetZoom(float scale) const;

  /// @brief Increases zoom by 10%.
  void ZoomIn() const;

  /// @brief Decreases zoom by 10%.
  void ZoomOut() const;

  /// @brief Resets zoom to 100% (1.0F).
  void ResetZoom() const;

  /// @brief Returns the active visual theme mode (Light, Dark, or EyeCare).
  /// @return Current workspace palette.
  OfficeThemeMode ThemeMode() const;

  /// @brief Switches the active visual theme mode across Ribbon, Status Bar, Inspector, and Canvas.
  /// @param mode Palette used by the editing surfaces.
  void SetThemeMode(OfficeThemeMode mode) const;

  /// @brief Returns the active responsive layout mode override (Auto follows HuxerUI ViewportClass).
  /// @return Current layout mode policy.
  OfficeLayoutMode LayoutMode() const;

  /// @brief Sets the responsive layout mode override (Auto, Expanded, Medium, or Compact).
  /// @param mode Desired layout mode policy.
  void SetLayoutMode(OfficeLayoutMode mode) const;

  /// @brief Returns whether Compact (phone) mode is currently in active editing mode vs reading mode.
  /// @return True when editing controls and touch keyboard editing are enabled in Compact layout.
  bool CompactEditMode() const;

  /// @brief Switches Compact (phone) mode between reading mode (false) and active editing mode (true).
  /// @param editing True to enable interactive editing on Compact surfaces.
  void SetCompactEditMode(bool editing) const;

  /// @brief Returns whether the Backstage File overlay is currently open.
  /// @return True when the File overlay is open.
  bool BackstageOpen() const;

  /// @brief Opens or closes the Backstage File overlay.
  /// @param open True to show the File overlay, false to return to the document.
  void SetBackstageOpen(bool open) const;

  /// @brief Returns whether the interactive vector Print Preview surface is open.
  /// @return True when Print Preview is displayed.
  bool PrintPreviewOpen() const;

  /// @brief Opens or closes the interactive vector Print Preview surface.
  /// @param open True to display Print Preview, false to return to editing.
  void SetPrintPreviewOpen(bool open) const;

  /// @brief Returns whether the Ribbon command tray is collapsed to maximize canvas space.
  /// @return True when only the Ribbon tab strip is shown.
  bool RibbonCollapsed() const;

  /// @brief Collapses or expands the Ribbon command tray.
  /// @param collapsed True to collapse the command tray.
  void SetRibbonCollapsed(bool collapsed) const;

  /// @brief Returns whether Format Painter is locked for continuous multi-application.
  /// @return True when Format Painter remains active after applying once.
  bool FormatPainterLocked() const;

  /// @brief Enables or disables continuous sticky Format Painter lock.
  /// @param locked True to keep Format Painter active across multiple applications.
  void SetFormatPainterLocked(bool locked) const;

  /// @brief Returns the list of recently opened or created documents (most recent first).
  /// @return Most recent entries first, limited to twelve.
  std::vector<RecentDocumentEntry> RecentDocuments() const;

  /// @brief Records a document entry in the session recent-documents list (deduplicated, capped at 12).
  /// @param title UTF-8 title to display.
  /// @param path Local path or template key used to identify a recent document.
  /// @param format File format shown beside the recent document.
  void RecordRecentDocument(std::string title, std::string path, DocumentFormat format) const;

  /// @brief Clears the session recent-documents list.
  void ClearRecentDocuments() const;

  /// @brief Creates a pre-populated document from a built-in starter template.
  /// @param template_id Built-in document to create.
  /// @return An independent editable document initialized with the selected template.
  static OfficeDocument CreateDocumentFromTemplate(DocumentTemplate template_id);

  /// @brief Returns the active search query string.
  /// @return Active UTF-8 search text.
  std::string SearchQuery() const;

  /// @brief Returns the active search scope, matching rules and result limit.
  /// @return Matching rules used to build SearchMatches().
  SearchOptions ActiveSearchOptions() const;

  /// @brief Updates the search query, refreshes matches, and focuses the first match.
  /// @param query UTF-8 query string; empty clears search results.
  /// @param options Search behavior flags.
  void SetSearchQuery(std::string query, SearchOptions options = {}) const;

  /// @brief Returns all current search matches.
  /// @return A copy of the matches in document order.
  std::vector<SearchMatch> SearchMatches() const;

  /// @brief Returns the 0-based index of the currently focused search match.
  /// @return Zero-based index. Check SearchMatches() for an empty result before indexing.
  std::size_t ActiveSearchMatchIndex() const;

  /// @brief Advances focus to the next search match, wrapping around at the end.
  void NextSearchMatch() const;

  /// @brief Moves focus to the previous search match, wrapping around at the start.
  void PrevSearchMatch() const;

  /// @brief Replaces only the currently focused search match with replacement and advances to the next match.
  /// A comment or reply hit changes only that message, leaving the anchored content intact.
  /// @param replacement Text to substitute for the current search result.
  /// @return True if the current match could be replaced.
  bool ReplaceCurrentSearchMatch(std::string_view replacement) const;

  /// @brief Replaces all occurrences of find_text with replacement across the active document.
  /// @param find_text Nonempty UTF-8 search substring.
  /// @param replacement Replacement UTF-8 string.
  /// @param options Matching rules. Set search_comments to include comments and replies.
  ///                max_matches limits search results only.
  /// @return Number of occurrences replaced.
  std::size_t ReplaceAll(std::string_view find_text, std::string_view replacement,
                         SearchOptions options = {}) const;

  /// @brief Returns plain text of the currently selected text range, paragraph, cell, or slide.
  /// @return UTF-8 clipboard text, or an empty string if nothing can be copied.
  std::string CopySelectionText() const;

  /// @brief Cuts the currently selected text range, paragraph, or active cell and returns its plain text.
  /// @return Text copied before deletion, or an empty string when nothing can be cut.
  std::string CutSelectionText() const;

  /// @brief Pastes plain text into the currently selected range, paragraph, cell, or slide.
  /// @param text UTF-8 content to insert.
  /// @return True when the active editor accepted the text.
  bool PasteTextAtSelection(std::string_view text) const;

  /// @brief Pastes styled runs from the internal rich clipboard when plain text matches, else plain text.
  /// @param fallback_plain_text Clipboard text used if the internal rich content cannot be applied.
  /// @param plain_only Ignore the internal rich clipboard and paste the supplied text.
  /// @return True if styled content or the plain text fallback was pasted.
  bool PasteRichAtSelection(std::string_view fallback_plain_text, bool plain_only = false) const;

  /// @brief Returns true when the internal clipboard holds styled rich-text runs.
  /// @return True when styled Word content is available to paste.
  bool HasRichClipboard() const;

  /// @brief Copies font and paragraph formatting from the currently selected block (Format Painter).
  /// @return True if the selection supplied a style to the format painter.
  bool CopyFormatFromSelection() const;

  /// @brief Applies previously copied Format Painter formatting onto the currently selected block.
  /// @return True when a previously copied style was applied.
  bool ApplyCopiedFormatToSelection() const;

  /// @brief Returns true when Format Painter currently holds a copied format style.
  /// @return True if the format painter contains a style.
  bool HasCopiedFormat() const;

  /// @brief Exports the currently loaded document to a vector PDF 1.4 byte buffer.
  /// @param options Page geometry and PDF export options.
  /// @return Encoded PDF bytes or OfficeError when no document is loaded.
  OfficeResult<Bytes> ExportPdfToBytes(PdfExportOptions options = {}) const;

  /// @brief Exports the currently loaded document directly to a PDF file.
  /// @param destination Target PDF file.
  /// @param options Page geometry and PDF export options.
  /// @return Success or OfficeError.
  OfficeResult<void> ExportPdf(const File& destination, PdfExportOptions options = {}) const;

  /// @brief Saves an atomic auto-recovery draft snapshot to disk without clearing IsDirty().
  /// @param draft_file Target recovery draft file path.
  /// @return Success or OfficeError when no document is loaded or write fails.
  OfficeResult<void> SaveRecoveryDraft(const File& draft_file) const;

  /// @brief Restores a previously saved auto-recovery draft into this controller and marks the session dirty.
  /// @param draft_file Recovery draft file to restore.
  /// @param display_name Optional display title for the recovered document.
  /// @return Success or OfficeError when opening fails.
  OfficeResult<void> RestoreRecoveryDraft(const File& draft_file, std::string display_name = {}) const;

  /// @brief Returns true when a non-empty auto-recovery draft file exists at draft_file.
  /// @param draft_file Recovery draft file path to check.
  /// @return True if a recoverable draft file exists.
  static bool HasRecoveryDraft(const File& draft_file) noexcept;

  /// @brief Deletes an auto-recovery draft file from disk if present.
  /// @param draft_file Recovery draft file path to remove.
  /// @return True if the file was removed.
  static bool ClearRecoveryDraft(const File& draft_file) noexcept;

private:
  friend OfficeController UseOfficeController(const std::source_location& location);
  friend struct internal::ControllerAccess;
  friend class SpreadsheetController;

  explicit OfficeController(std::shared_ptr<internal::ControllerImpl> impl) : impl_(std::move(impl)) {}

  std::shared_ptr<internal::ControllerImpl> impl_;
};

/// @brief Composition hook returning a retained OfficeController bound to the caller's composition scope.
///
/// Must be called during HuxerUI composition. The returned handle shares state across recompositions
/// until the enclosing scope unmounts.
/// @param location Call-site identity used to distinguish multiple controllers within one composition scope.
/// @return Retained OfficeController handle.
OfficeController UseOfficeController(const std::source_location& location = std::source_location::current());

} // namespace huxerui::office
