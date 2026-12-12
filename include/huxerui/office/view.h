#pragma once

/// @file
/// @brief Interactive Office session controller, events, and composable HuxerUI views for DOCX, XLSX, and PPTX.
///
/// Include <huxerui/office/view.h> (or <huxerui/office.h>) and link HuxerUI::Office.
/// Create a retained controller in composition with UseOfficeController() and pass it to OfficeView() or to
/// individual Word, Spreadsheet, Presentation, and workstation chrome views to assemble a full WPS-style shell.

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <source_location>
#include <string>
#include <string_view>
#include <vector>

#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/state.h>
#include <huxerui/task.h>
#include <huxerui/view.h>

#include <huxerui/office/export.h>
#include <huxerui/office/model.h>
#include <huxerui/office/package.h>

namespace huxerui::office {

namespace internal {
struct ControllerAccess;
} // namespace internal

/// @brief Layout mode used by WordCanvasView.
enum class WordLayoutMode {
  /// Renders document blocks inside centered A4-width paper cards.
  PageLayout,
  /// Renders document blocks as a continuous responsive flow.
  WebFlow,
};

/// @brief Aggregate numeric metrics computed over the active spreadsheet CellSelection.
struct SelectionMetrics {
  /// Number of nonempty cells in the selection.
  std::size_t non_empty_count = 0;
  /// Number of cells with numeric values in the selection.
  std::size_t numeric_count = 0;
  /// Sum of numeric values in the selection.
  double sum = 0.0;
  /// Arithmetic mean of numeric values, or zero when numeric_count is zero.
  double average = 0.0;
  /// Minimum numeric value, or zero when numeric_count is zero.
  double min_value = 0.0;
  /// Maximum numeric value, or zero when numeric_count is zero.
  double max_value = 0.0;

  bool operator==(const SelectionMetrics&) const = default;
};

/// @brief Typed HuxerUI events emitted by interactive Office views.
struct OfficeEvents {
  /// Emitted when a user activates an inline document hyperlink.
  struct LinkActivated : huxerui::Event<void(std::string_view)> {};
  /// Emitted when the active spreadsheet cell or range selection changes.
  struct CellSelected : huxerui::Event<void(const CellSelection&)> {};
  /// Emitted after a spreadsheet cell value or formula is committed.
  struct CellEdited : huxerui::Event<void(std::uint32_t, std::uint32_t, std::string_view)> {};
  /// Emitted when the active worksheet index changes.
  struct SheetChanged : huxerui::Event<void(std::size_t)> {};
  /// Emitted when the active presentation slide index changes.
  struct SlideChanged : huxerui::Event<void(std::size_t)> {};
  /// Emitted when a heading is chosen in WordOutlineView.
  struct OutlineSelected : huxerui::Event<void(std::size_t)> {};
  /// Emitted after any mutation that modifies document contents.
  struct DocumentChanged : huxerui::Event<void()> {};
};

/// @brief Copyable handle to a shared interactive Office document session.
///
/// Copies share the same underlying session state. When created via UseOfficeController(), mutations increment
/// a reactive HuxerUI revision state so subscribed views recompose automatically. Handle methods are const
/// so controllers can be captured by value in non-mutable UI event callbacks. Invoke UI-bound mutations on
/// the application thread.
/// @code{.cpp}
/// auto ctrl = huxerui::office::UseOfficeController();
/// return huxerui::Column {
///   huxerui::office::OfficeSearchBar(ctrl),
///   huxerui::office::OfficeView(ctrl),
///   huxerui::office::OfficeStatusBar(ctrl),
/// };
/// @endcode
class OfficeController final {
public:
  OfficeController();

  /// @brief Constructs a controller pre-loaded with an initial OfficeDocument.
  /// @param initial_doc Document to own in the session.
  explicit OfficeController(OfficeDocument initial_doc);

  bool operator==(const OfficeController& other) const noexcept { return state_ == other.state_; }

  /// @brief Replaces the session document, clears Undo/Redo history, and resets navigation state.
  /// @param doc Owned document to load.
  /// @param display_name Optional tab or window title; falls back to doc.Metadata().title.
  void Load(OfficeDocument doc, std::string display_name = {}) const;

  /// @brief Attaches a streaming OfficePackage and loads a bounded working snapshot for interactive display.
  /// @param package Shared open package, or nullptr to clear the session.
  /// @param display_name Optional display title.
  void LoadStreamingPackage(std::shared_ptr<OfficePackage> package, std::string display_name = {}) const;

  /// @brief Releases the loaded document, streaming package, search matches, and history.
  void Clear() const;

  /// @brief Returns true when a document is currently loaded.
  bool HasDocument() const;
  /// @brief Returns true when unsaved edits have been made since Load() or the last Save().
  bool IsDirty() const;
  /// @brief Returns true when the session was opened through LoadStreamingPackage().
  bool IsStreamingMode() const;
  /// @brief Returns the loaded document format, or DocumentFormat::Unknown when empty.
  DocumentFormat Format() const;
  /// @brief Returns the session display title.
  std::string DisplayName() const;
  /// @brief Returns a monotonic revision counter and subscribes the current composition scope.
  std::uint64_t Revision() const;

  /// @brief Borrows the current OfficeDocument for read-only inspection, or nullptr when empty.
  const OfficeDocument* Document() const;
  /// @brief Computes current document statistics.
  DocumentStats Stats() const;

  /// @brief Returns true when at least one Undo snapshot is available.
  bool CanUndo() const;
  /// @brief Returns true when at least one Redo snapshot is available.
  bool CanRedo() const;
  /// @brief Restores the previous document snapshot.
  /// @return True when an undo step was applied.
  bool Undo() const;
  /// @brief Re-applies the most recently undone snapshot.
  /// @return True when a redo step was applied.
  bool Redo() const;

  /// @brief Serializes the active document to an in-memory OOXML ZIP package.
  /// @param options Packaging options.
  /// @return Owned ZIP bytes or OfficeError.
  OfficeResult<huxerui::Bytes> SaveToBytes(WriteOptions options = {}) const;

  /// @brief Saves the active document to a local file synchronously and clears IsDirty() on success.
  /// @param destination Target file path.
  /// @param options Packaging options.
  /// @return Success or OfficeError.
  OfficeResult<void> Save(const huxerui::File& destination, WriteOptions options = {}) const;

  /// @brief Saves the active document asynchronously on a worker thread and clears IsDirty() on success.
  /// @param destination Target file path retained by the task.
  /// @param options Packaging options.
  /// @return Task yielding success or OfficeError on the application thread.
  huxerui::Task<OfficeResult<void>> SaveAsync(huxerui::File destination, WriteOptions options = {}) const;

  /// @brief Exports the active document to GitHub-Flavored Markdown, or empty when unloaded.
  std::string ExportMarkdown(MarkdownOptions options = {}) const;
  /// @brief Exports the active document to RFC 8259 JSON, or empty when unloaded.
  std::string ExportJson(JsonOptions options = {}) const;
  /// @brief Chunks the active document for RAG/Agent ingestion, or empty when unloaded.
  std::vector<DocumentChunk> BuildLlmChunks(ChunkOptions options = {}) const;

  /// @brief Returns the current zoom factor clamped to [0.5, 3.0].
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

  /// @brief Returns the active search query string.
  std::string SearchQuery() const;
  /// @brief Updates the search query, refreshes matches, and focuses the first match.
  /// @param query UTF-8 query string; empty clears search results.
  /// @param options Search behavior flags.
  void SetSearchQuery(std::string query, SearchOptions options = {}) const;
  /// @brief Returns all current search matches.
  std::vector<SearchMatch> SearchMatches() const;
  /// @brief Returns the 0-based index of the currently focused search match.
  std::size_t ActiveSearchMatchIndex() const;
  /// @brief Advances focus to the next search match, wrapping around at the end.
  void NextSearchMatch() const;
  /// @brief Moves focus to the previous search match, wrapping around at the start.
  void PrevSearchMatch() const;

  /// @brief Returns the active Word layout mode (PageLayout or WebFlow).
  WordLayoutMode WordMode() const;
  /// @brief Switches Word layout mode.
  void SetWordMode(WordLayoutMode mode) const;
  /// @brief Returns whether review comments are displayed.
  bool ShowComments() const;
  /// @brief Toggles review comment visibility.
  void SetShowComments(bool show) const;
  /// @brief Returns whether tracked insertions and deletions are shown inline.
  bool ShowTrackedChanges() const;
  /// @brief Toggles inline tracked-change markup visibility.
  void SetShowTrackedChanges(bool show) const;
  /// @brief Returns the 0-based index of the currently selected Word block.
  std::size_t SelectedBlockIndex() const;
  /// @brief Selects a Word block by 0-based index.
  void SelectBlock(std::size_t block_index) const;
  /// @brief Builds the heading outline for the active Word document.
  std::vector<OutlineItem> WordOutline() const;
  /// @brief Edits the text of a Word paragraph block, recording an Undo snapshot.
  /// @param block_index 0-based block index.
  /// @param new_text Replacement UTF-8 text.
  /// @return True when the paragraph was modified.
  bool EditParagraphText(std::size_t block_index, std::string new_text) const;
  /// @brief Appends a new paragraph or heading block, recording an Undo snapshot.
  /// @param text UTF-8 block text.
  /// @param heading_level Heading depth 1..6, or 0 for body text.
  /// @return 0-based index of the appended block.
  std::size_t AddParagraph(std::string text, std::uint32_t heading_level = 0) const;
  /// @brief Toggles bold styling on all runs in the currently selected Word paragraph.
  bool ToggleSelectedParagraphBold() const;
  /// @brief Toggles italic styling on all runs in the currently selected Word paragraph.
  bool ToggleSelectedParagraphItalic() const;
  /// @brief Toggles underline styling on all runs in the currently selected Word paragraph.
  bool ToggleSelectedParagraphUnderline() const;
  /// @brief Toggles strikethrough styling on all runs in the currently selected Word paragraph.
  bool ToggleSelectedParagraphStrike() const;
  /// @brief Sets horizontal alignment on the currently selected Word paragraph.
  bool SetSelectedParagraphAlign(ParagraphAlign align) const;
  /// @brief Sets the heading level (0 for Normal, 1..6 for Heading 1..6) of the selected Word paragraph.
  bool SetSelectedParagraphHeading(std::uint32_t level) const;
  /// @brief Toggles bullet or numbered list formatting on the selected Word paragraph.
  bool ToggleSelectedParagraphList(bool ordered) const;
  /// @brief Sets the text color (6-digit RGB hex without '#', or empty to reset) on the selected paragraph.
  bool SetSelectedParagraphColor(std::string color_rgb) const;
  /// @brief Adjusts the font size of the selected Word paragraph by delta_pt.
  bool AdjustSelectedParagraphFontSize(double delta_pt) const;
  /// @brief Inserts a structured table after the selected Word block, recording an Undo snapshot.
  std::size_t InsertTable(std::size_t rows = 3, std::size_t cols = 3) const;
  /// @brief Inserts a hard page break after the selected Word block, recording an Undo snapshot.
  std::size_t InsertPageBreak() const;
  /// @brief Deletes the currently selected Word block when more than one block exists.
  bool DeleteSelectedBlock() const;
  /// @brief Accepts all tracked changes in the Word document, recording an Undo snapshot.
  bool AcceptAllTrackedChanges() const;
  /// @brief Rejects all tracked changes in the Word document, recording an Undo snapshot.
  bool RejectAllTrackedChanges() const;

  /// @brief Returns the 0-based active worksheet index.
  std::size_t ActiveSheetIndex() const;
  /// @brief Switches the active worksheet and resets cell selection to A1.
  /// @param sheet_index 0-based worksheet index.
  void SetActiveSheet(std::size_t sheet_index) const;
  /// @brief Returns the active cell or range selection.
  CellSelection ActiveCellSelection() const;
  /// @brief Selects a single cell by 1-based coordinates.
  void SelectCell(std::uint32_t row, std::uint32_t col) const;
  /// @brief Selects a rectangular range by 1-based inclusive coordinates.
  void SelectRange(std::uint32_t start_row, std::uint32_t start_col,
                   std::uint32_t end_row, std::uint32_t end_col) const;
  /// @brief Returns formula-bar text ("=FORMULA" or display text) for the anchor cell.
  std::string ActiveFormulaBarText() const;
  /// @brief Computes SUM, AVERAGE, MIN, MAX, and COUNT across the active selection.
  SelectionMetrics ActiveSelectionMetrics() const;
  /// @brief Returns whether cell gridlines are visible in SpreadsheetGridView.
  bool ShowGridLines() const;
  /// @brief Toggles cell gridline visibility.
  void SetShowGridLines(bool show) const;
  /// @brief Edits a cell on the active worksheet, recalculates formulas, and records an Undo snapshot.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @param input Plain literal or "=FORMULA" text.
  /// @return True when the cell was updated.
  bool EditCell(std::uint32_t row, std::uint32_t col, std::string_view input) const;
  /// @brief Commits formula-bar input into the currently selected anchor cell.
  bool CommitFormulaBar(std::string_view input) const;
  /// @brief Appends a new worksheet and activates it, recording an Undo snapshot.
  std::size_t AddSheet(std::string name) const;
  /// @brief Renames the active worksheet tab, recording an Undo snapshot.
  bool RenameActiveSheet(std::string new_name) const;
  /// @brief Inserts a blank row at the active anchor row, recording an Undo snapshot.
  bool InsertRowAtSelection() const;
  /// @brief Clears the value and formula of the active anchor cell, recording an Undo snapshot.
  bool ClearActiveCell() const;
  /// @brief Inserts a "=SUM(...)" formula summing numeric cells directly above the active anchor cell.
  bool AutoSumActiveCell() const;

  /// @brief Returns the 0-based active slide index.
  std::size_t ActiveSlideIndex() const;
  /// @brief Switches the active slide by 0-based index.
  void SetActiveSlide(std::size_t slide_index) const;
  /// @brief Advances to the next slide when not already on the last slide.
  void NextSlide() const;
  /// @brief Moves to the previous slide when not already on the first slide.
  void PrevSlide() const;
  /// @brief Returns whether the speaker notes panel is shown.
  bool ShowSpeakerNotes() const;
  /// @brief Toggles speaker notes panel visibility.
  void SetShowSpeakerNotes(bool show) const;
  /// @brief Appends a new slide and selects it, recording an Undo snapshot.
  std::size_t AddSlide(std::string title = "New Slide", std::string body = {}) const;
  /// @brief Deletes the active slide when more than one slide exists, recording an Undo snapshot.
  bool DeleteActiveSlide() const;
  /// @brief Moves the active slide by delta (-1 for up, +1 for down), recording an Undo snapshot.
  bool MoveActiveSlide(int delta) const;
  /// @brief Updates the active slide's title, recording an Undo snapshot.
  bool EditActiveSlideTitle(std::string title) const;
  /// @brief Updates the active slide's body text, recording an Undo snapshot.
  bool EditActiveSlideBody(std::string body_text) const;
  /// @brief Updates the active slide's speaker notes, recording an Undo snapshot.
  bool EditActiveSlideNotes(std::string notes_text) const;

private:
  friend OfficeController UseOfficeController(const std::source_location& location);
  friend struct internal::ControllerAccess;
  struct StateData;
  std::shared_ptr<StateData> state_;
};

/// @brief Composition hook returning a retained OfficeController bound to the caller's composition scope.
///
/// Must be called during HuxerUI composition. The returned handle shares state across recompositions
/// until the enclosing scope unmounts.
/// @param location Call-site identity used to distinguish multiple controllers within one composition scope.
/// @return Retained OfficeController handle.
OfficeController UseOfficeController(const std::source_location& location = std::source_location::current());

/// @brief Display and editing options for WordCanvasView().
struct WordViewOptions {
  /// Show inline paragraph editing controls when true; read-only display when false.
  bool editable = true;
  /// Show the horizontal centimeter ruler above the A4 paper canvas in PageLayout mode.
  bool show_ruler = true;
  /// Base page card width in logical DIPs at 100% zoom in PageLayout mode.
  float page_width = 794.0F;

  bool operator==(const WordViewOptions&) const = default;
};

/// @brief Display and grid geometry options for SpreadsheetGridView().
struct SpreadsheetViewOptions {
  /// Enable interactive cell editing controls when true.
  bool editable = true;
  /// Base row height in logical DIPs at 100% zoom.
  float row_height = 30.0F;
  /// Base data column width in logical DIPs at 100% zoom.
  float default_col_width = 124.0F;
  /// Base row-number header column width in logical DIPs at 100% zoom.
  float row_header_width = 52.0F;
  /// Minimum virtualized rows shown even on sparse or empty sheets.
  std::uint32_t min_display_rows = 40;
  /// Minimum columns shown even on sparse or empty sheets.
  std::uint32_t min_display_cols = 12;

  bool operator==(const SpreadsheetViewOptions&) const = default;
};

/// @brief Display and editing options for Presentation views inside OfficeView().
struct PresentationViewOptions {
  /// Enable live slide title, body, notes, and slide-deck structure editing when true.
  bool editable = true;
  /// Include SlideThumbnailListView beside SlideStageView when true.
  bool show_thumbnails = true;
  /// Include SlideNotesView below SlideStageView when true and enabled on the controller.
  bool show_notes = true;

  bool operator==(const PresentationViewOptions&) const = default;
};

/// @brief Aggregate view options passed to OfficeView().
struct OfficeViewOptions {
  /// Word surface options.
  WordViewOptions word;
  /// Spreadsheet surface options.
  SpreadsheetViewOptions spreadsheet;
  /// Presentation surface options.
  PresentationViewOptions presentation;

  bool operator==(const OfficeViewOptions&) const = default;
};

/// @brief Renders the primary workspace view matching controller.Format() (Word, Spreadsheet, or Presentation).
/// @param controller Active session controller created with UseOfficeController().
/// @param options Per-format layout and editing options.
/// @return Composed HuxerUI View filling available space.
[[huxerui::composable]]
huxerui::View OfficeView(OfficeController controller, OfficeViewOptions options = {});

/// @brief Renders a virtualized Word surface with A4 PageLayout or WebFlow mode and optional inline editing.
/// @param controller Active Word session controller.
/// @param options Page width and editing flags.
/// @return Composed Word canvas View.
[[huxerui::composable]]
huxerui::View WordCanvasView(OfficeController controller, WordViewOptions options = {});

/// @brief Renders a clickable document heading outline sidebar synchronized with WordCanvasView().
/// @param controller Active Word session controller.
/// @return Composed outline sidebar View.
[[huxerui::composable]]
huxerui::View WordOutlineView(OfficeController controller);

/// @brief Renders the active cell address box and editable "fx" formula bar for a spreadsheet session.
/// @param controller Active spreadsheet session controller.
/// @param editable Enable formula editing and row insertion controls when true.
/// @return Composed formula bar View.
[[huxerui::composable]]
huxerui::View SpreadsheetFormulaBar(OfficeController controller, bool editable = true);

/// @brief Renders a virtualized spreadsheet grid supporting large row counts, column/row headers, and selection.
/// @param controller Active spreadsheet session controller.
/// @param options Grid geometry and editing options.
/// @return Composed spreadsheet grid View.
[[huxerui::composable]]
huxerui::View SpreadsheetGridView(OfficeController controller, SpreadsheetViewOptions options = {});

/// @brief Renders the bottom worksheet tab bar with an optional add-sheet action.
/// @param controller Active spreadsheet session controller.
/// @param allow_add Show the "+ Sheet" button when true.
/// @return Composed tab bar View.
[[huxerui::composable]]
huxerui::View SpreadsheetTabBar(OfficeController controller, bool allow_add = true);

/// @brief Renders the left numbered slide thumbnail navigator with optional add, delete, and reorder controls.
/// @param controller Active presentation session controller.
/// @param editable Show deck structure buttons when true.
/// @return Composed slide thumbnail sidebar View.
[[huxerui::composable]]
huxerui::View SlideThumbnailListView(OfficeController controller, bool editable = true);

/// @brief Renders the aspect-ratio slide stage canvas displaying and editing title, body shapes, and tables.
/// @param controller Active presentation session controller.
/// @param editable Enable inline title and body editors when true.
/// @return Composed slide stage View.
[[huxerui::composable]]
huxerui::View SlideStageView(OfficeController controller, bool editable = true);

/// @brief Renders the bottom speaker notes panel for the active slide.
/// @param controller Active presentation session controller.
/// @param editable Allow editing and saving speaker notes when true.
/// @return Composed speaker notes View.
[[huxerui::composable]]
huxerui::View SlideNotesView(OfficeController controller, bool editable = true);

/// @brief Renders a WPS/Office-style tabbed Ribbon command bar adapting to controller.Format().
/// @param controller Active session controller.
/// @return Composed Ribbon View with Home, Insert, Layout, Review, and View tabs.
[[huxerui::composable]]
huxerui::View OfficeRibbonView(OfficeController controller);

/// @brief Renders a live search bar displaying match counts and Previous/Next navigation controls.
/// @param controller Active session controller.
/// @return Composed search bar View.
[[huxerui::composable]]
huxerui::View OfficeSearchBar(OfficeController controller);

/// @brief Renders a bottom status bar with format/dirty state, document or selection metrics, and zoom controls.
/// @param controller Active session controller.
/// @return Composed status bar View.
[[huxerui::composable]]
huxerui::View OfficeStatusBar(OfficeController controller);

/// @brief Renders a tabbed right-hand inspector showing metadata, comments/revisions, Markdown, JSON, and LLM chunks.
/// @param controller Active session controller.
/// @return Composed inspector drawer View.
[[huxerui::composable]]
huxerui::View OfficeInspectorView(OfficeController controller);

} // namespace huxerui::office
