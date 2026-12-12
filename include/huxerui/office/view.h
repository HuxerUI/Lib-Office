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
#include <tuple>
#include <vector>

#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/print.h>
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

/// @brief Active Word Header & Footer editing target.
enum class HeaderFooterEditTarget : std::uint8_t {
  /// Normal body editing mode.
  None = 0,
  /// Active Header editing mode (body dimmed, contextual Header & Footer tools active).
  Header,
  /// Active Footer editing mode (body dimmed, contextual Header & Footer tools active).
  Footer,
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

/// @brief Directed UTF-16 selection range across Word paragraphs or table cells.
struct WordSelection {
  /// 0-based active (focus) Word block index.
  std::size_t block_index = 0;
  /// Inclusive start offset in UTF-16 code units within block_index when single-block.
  std::size_t utf16_start = 0;
  /// Exclusive end offset in UTF-16 code units within block_index when single-block.
  std::size_t utf16_end = 0;
  /// Directed selection anchor block index.
  std::size_t anchor_block = 0;
  /// Directed selection anchor offset in UTF-16 code units.
  std::size_t anchor_utf16 = 0;
  /// Directed selection active (focus) block index.
  std::size_t focus_block = 0;
  /// Directed selection active (focus) offset in UTF-16 code units.
  std::size_t focus_utf16 = 0;
  /// True when both anchor and focus reside within a Word table block.
  bool in_table_cell = false;
  /// 0-based anchor table row when in_table_cell is true.
  std::size_t anchor_row = 0;
  /// 0-based anchor table column when in_table_cell is true.
  std::size_t anchor_col = 0;
  /// 0-based focus table row when in_table_cell is true.
  std::size_t focus_row = 0;
  /// 0-based focus table column when in_table_cell is true.
  std::size_t focus_col = 0;

  /// Returns true when at least one character, cell boundary, or paragraph break is selected.
  bool HasRange() const noexcept {
    if (in_table_cell && anchor_block == focus_block) {
      return anchor_row != focus_row || anchor_col != focus_col || anchor_utf16 != focus_utf16;
    }
    return anchor_block != focus_block || anchor_utf16 != focus_utf16 || utf16_start < utf16_end;
  }

  /// Returns the ordered (block, utf16_offset) start endpoint.
  std::pair<std::size_t, std::size_t> OrderedStart() const noexcept {
    if (anchor_block < focus_block) return {anchor_block, anchor_utf16};
    if (focus_block < anchor_block) return {focus_block, focus_utf16};
    return {anchor_block, std::min(anchor_utf16, focus_utf16)};
  }

  /// Returns the ordered (block, utf16_offset) end endpoint.
  std::pair<std::size_t, std::size_t> OrderedEnd() const noexcept {
    if (anchor_block > focus_block) return {anchor_block, anchor_utf16};
    if (focus_block > anchor_block) return {focus_block, focus_utf16};
    return {anchor_block, std::max(anchor_utf16, focus_utf16)};
  }

  /// Returns ordered (row, col, utf16) start endpoint when in_table_cell is true.
  std::tuple<std::size_t, std::size_t, std::size_t> OrderedTableStart() const noexcept {
    const auto a = std::make_tuple(anchor_row, anchor_col, anchor_utf16);
    const auto f = std::make_tuple(focus_row, focus_col, focus_utf16);
    return (a <= f) ? a : f;
  }

  /// Returns ordered (row, col, utf16) end endpoint when in_table_cell is true.
  std::tuple<std::size_t, std::size_t, std::size_t> OrderedTableEnd() const noexcept {
    const auto a = std::make_tuple(anchor_row, anchor_col, anchor_utf16);
    const auto f = std::make_tuple(focus_row, focus_col, focus_utf16);
    return (a >= f) ? a : f;
  }

  bool operator==(const WordSelection&) const = default;
};

/// @brief Host callbacks wired into OfficeRibbonView's File menu and shortcut actions.
struct OfficeRibbonCallbacks {
  /// Triggered when the user selects Open from the File menu.
  std::function<void()> on_open;
  /// Triggered when the user selects Save As from the File menu.
  std::function<void()> on_save_as;
  /// Triggered when the user creates a new blank Word, Spreadsheet, or Presentation document.
  std::function<void(DocumentFormat)> on_new_document;
  /// Triggered when the user selects Print (falls back to built-in PrintService when empty).
  std::function<void()> on_print;
};

/// @brief Builds a paginated vector PrintableDocument for HuxerUI::Print from any OfficeDocument.
/// @param doc Source Word, Spreadsheet, or Presentation document.
/// @param active_sheet_index Active worksheet index when doc is a workbook.
/// @return PrintableDocument ready for PrintService::ShowDialogAsync() or SubmitAsync().
print::PrintableDocument BuildPrintableDocument(const OfficeDocument& doc,
                                                         std::size_t active_sheet_index = 0);

/// @brief Builds recommended PrintOptions (title, paper size, orientation) for an OfficeDocument.
/// @param doc Source Office document.
/// @param display_name Optional fallback job title.
/// @return Pre-populated PrintOptions.
print::PrintOptions DefaultPrintOptions(const OfficeDocument& doc, std::string display_name = {});

/// @brief Typed HuxerUI events emitted by interactive Office views.
struct OfficeEvents {
  /// Emitted when a user activates an inline document hyperlink.
  struct LinkActivated : Event<void(std::string_view)> {};
  /// Emitted when the active spreadsheet cell or range selection changes.
  struct CellSelected : Event<void(const CellSelection&)> {};
  /// Emitted after a spreadsheet cell value or formula is committed.
  struct CellEdited : Event<void(std::uint32_t, std::uint32_t, std::string_view)> {};
  /// Emitted when the active worksheet index changes.
  struct SheetChanged : Event<void(std::size_t)> {};
  /// Emitted when the active presentation slide index changes.
  struct SlideChanged : Event<void(std::size_t)> {};
  /// Emitted when a heading is chosen in WordOutlineView.
  struct OutlineSelected : Event<void(std::size_t)> {};
  /// Emitted after any mutation that modifies document contents.
  struct DocumentChanged : Event<void()> {};
};

/// @brief Aggregated Word font/character settings applied atomically by ApplySelectedFontSettings().
struct FontSettings {
  std::string font_family;
  double font_size_pt = 11.0;
  bool bold = false;
  bool italic = false;
  bool underline = false;
  bool strikethrough = false;
  bool superscript = false;
  bool subscript = false;
  std::string color_rgb;
  std::string highlight;
  double char_spacing_pt = 0.0;
  int char_scale_percent = 100;

  bool operator==(const FontSettings&) const = default;
};

/// @brief Aggregated Word table formatting properties applied by ApplyTableProperties().
struct TableProperties {
  ParagraphAlign align = ParagraphAlign::Left;
  double width_percent = 100.0;
  double cell_padding_pt = 5.4;
  TableBorderPreset border_preset = TableBorderPreset::All;
  TableBorderSides custom_borders;
  double border_width_pt = 0.5;
  std::string border_color_rgb;
  bool banded_rows = true;
  bool header_row = false;
  bool rows_cant_split = false;

  bool operator==(const TableProperties&) const = default;
};

/// @brief Aggregated Word paragraph formatting parameters applied atomically by ApplySelectedParagraphSettings().
struct ParagraphSettings {
  /// Horizontal alignment.
  ParagraphAlign align = ParagraphAlign::Left;
  /// Outline / heading level (0 = Body Text, 1..6 = Heading 1..6).
  std::uint32_t outline_level = 0;
  /// Left indentation in typographic points.
  double indent_left_pt = 0.0;
  /// Right indentation in typographic points.
  double indent_right_pt = 0.0;
  /// First-line (>0) or hanging (<0) indentation in typographic points.
  double first_line_indent_pt = 0.0;
  /// Space before paragraph in typographic points.
  double space_before_pt = 0.0;
  /// Space after paragraph in typographic points.
  double space_after_pt = 0.0;
  /// Line spacing multiplier (for example, 1.0, 1.15, 1.5, 2.0).
  double line_spacing = 1.15;
  /// Optional 6-digit RGB shading hex without '#', or empty for transparent.
  std::string shading_rgb;
  /// Force a page break immediately before this paragraph.
  bool page_break_before = false;
  /// Keep this paragraph together with the following paragraph.
  bool keep_with_next = false;
  /// Keep all lines of this paragraph on the same page.
  bool keep_lines_together = false;
  /// Prevent orphan/widow single lines across page boundaries.
  bool widow_control = true;
  /// Custom tab stops in ascending position order.
  std::vector<TabStop> tab_stops;

  bool operator==(const ParagraphSettings&) const = default;
};

/// @brief Visual chrome and desk theme mode across Office surfaces.
enum class OfficeThemeMode : std::uint8_t {
  Light = 0,   ///< Classic bright Office chrome and light canvas desk.
  Dark = 1,    ///< High-contrast dark slate chrome and charcoal canvas desk.
  EyeCare = 2, ///< Soft sage-green eye-protection chrome and reading paper tint.
};

/// @brief Word Page Layout multi-page viewing mode.
enum class WordPageViewMode : std::uint8_t {
  SinglePage = 0, ///< Vertical single-column A4 page stream.
  FitWidth = 1,   ///< Auto-fit page width cleanly to the viewport width.
  DualPage = 2,   ///< Side-by-side two-page spread when viewport width permits.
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

  /// @brief Creates an independent OfficeController session wired to this controller's reactive UI scope.
  /// @return New empty OfficeController suitable for dynamic multi-tab document hosts.
  OfficeController CreateSession() const;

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
  OfficeResult<Bytes> SaveToBytes(WriteOptions options = {}) const;

  /// @brief Saves the active document to a local file synchronously and clears IsDirty() on success.
  /// @param destination Target file path.
  /// @param options Packaging options.
  /// @return Success or OfficeError.
  OfficeResult<void> Save(const File& destination, WriteOptions options = {}) const;

  /// @brief Saves the active document asynchronously on a worker thread and clears IsDirty() on success.
  /// @param destination Target file path retained by the task.
  /// @param options Packaging options.
  /// @return Task yielding success or OfficeError on the application thread.
  Task<OfficeResult<void>> SaveAsync(File destination, WriteOptions options = {}) const;

  /// @brief Exports the active document to GitHub-Flavored Markdown, or empty when unloaded.
  std::string ExportMarkdown(MarkdownOptions options = {}) const;
  /// @brief Exports the active document to RFC 8259 JSON, or empty when unloaded.
  std::string ExportJson(JsonOptions options = {}) const;
  /// @brief Chunks the active document for RAG/Agent ingestion, or empty when unloaded.
  std::vector<DocumentChunk> BuildLlmChunks(ChunkOptions options = {}) const;
  /// @brief Builds a paginated PrintableDocument for HuxerUI::Print from the active session.
  print::PrintableDocument BuildPrintableDocument() const;
  /// @brief Builds recommended PrintOptions for the active session document.
  print::PrintOptions DefaultPrintOptions() const;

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

  /// @brief Returns the active visual theme mode (Light, Dark, or EyeCare).
  OfficeThemeMode ThemeMode() const;
  /// @brief Switches the active visual theme mode across Ribbon, Status Bar, Inspector, and Canvas.
  void SetThemeMode(OfficeThemeMode mode) const;
  /// @brief Returns the active Word page layout viewing mode (SinglePage, FitWidth, or DualPage).
  WordPageViewMode WordPageView() const;
  /// @brief Switches the Word page layout viewing mode.
  void SetWordPageView(WordPageViewMode mode) const;
  /// @brief Returns whether the Backstage File overlay is currently open.
  bool BackstageOpen() const;
  /// @brief Opens or closes the Backstage File overlay.
  void SetBackstageOpen(bool open) const;
  /// @brief Returns the list of recently opened or created documents (most recent first).
  std::vector<RecentDocumentEntry> RecentDocuments() const;
  /// @brief Records a document entry in the session recent-documents list (deduplicated, capped at 12).
  void RecordRecentDocument(std::string title, std::string path, DocumentFormat format) const;
  /// @brief Clears the session recent-documents list.
  void ClearRecentDocuments() const;
  /// @brief Creates a pre-populated document from a built-in starter template ("blank_word", "business_report", "budget_sheet", "pitch_deck").
  static OfficeDocument CreateDocumentFromTemplate(std::string_view template_id);

  /// @brief Returns the active search query string.
  std::string SearchQuery() const;
  /// @brief Returns the active search options (case, whole word, regex, wildcards).
  SearchOptions ActiveSearchOptions() const;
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
  /// @brief Replaces only the currently focused search match with replacement and advances to the next match.
  bool ReplaceCurrentSearchMatch(std::string_view replacement) const;
  /// @brief Replaces all occurrences of find_text with replacement across the active document.
  /// @param find_text Nonempty UTF-8 search substring.
  /// @param replacement Replacement UTF-8 string.
  /// @param options Matching options.
  /// @return Number of occurrences replaced.
  std::size_t ReplaceAll(std::string_view find_text, std::string_view replacement,
                         SearchOptions options = {}) const;

  /// @brief Returns plain text of the currently selected text range, paragraph, cell, or slide.
  std::string CopySelectionText() const;
  /// @brief Cuts the currently selected text range, paragraph, or active cell and returns its plain text.
  std::string CutSelectionText() const;
  /// @brief Pastes plain text into the currently selected range, paragraph, cell, or slide.
  bool PasteTextAtSelection(std::string_view text) const;
  /// @brief Pastes styled runs from the internal rich clipboard when plain text matches, else plain text.
  bool PasteRichAtSelection(std::string_view fallback_plain_text, bool plain_only = false) const;
  /// @brief Returns true when the internal clipboard holds styled rich-text runs.
  bool HasRichClipboard() const;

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
  /// @brief Returns whether the Word horizontal centimeter ruler is visible.
  bool ShowRuler() const;
  /// @brief Toggles visibility of the Word horizontal centimeter ruler.
  void SetShowRuler(bool show) const;
  /// @brief Returns whether non-printing formatting marks (pilcrows, page/section break lines) are shown.
  bool ShowFormattingMarks() const;
  /// @brief Toggles visibility of non-printing formatting marks in WordCanvasView.
  void SetShowFormattingMarks(bool show) const;
  /// @brief Returns whether edits record tracked insertions/deletions.
  bool TrackChangesRecording() const;
  /// @brief Enables or disables recording Word edits as tracked changes.
  void SetTrackChangesRecording(bool enabled) const;
  /// @brief Returns the 0-based index of the currently selected Word block.
  std::size_t SelectedBlockIndex() const;
  /// @brief Selects a Word block by 0-based index.
  void SelectBlock(std::size_t block_index) const;
  /// @brief Returns the active UTF-16 selection range across one or more Word paragraph blocks.
  WordSelection ActiveWordSelection() const;
  /// @brief Updates the active UTF-16 selection range inside a single Word paragraph without bumping Undo history.
  void SetWordSelection(std::size_t block_index, std::size_t utf16_start, std::size_t utf16_end) const;
  /// @brief Updates a directed selection range potentially spanning multiple Word paragraph blocks.
  void SetWordRangeSelection(std::size_t anchor_block, std::size_t anchor_utf16,
                             std::size_t focus_block, std::size_t focus_utf16) const;
  /// @brief Replaces the active Word selection (single- or cross-paragraph) with UTF-8 text, preserving run styles.
  bool ReplaceWordSelection(std::string_view replacement) const;
  /// @brief Returns the 1-based page number containing the active Word caret.
  std::size_t ActiveWordPage() const;
  /// @brief Returns the laid-out physical page count of the active Word document (>= 1).
  std::size_t WordPageCount() const;
  /// @brief Returns the effective character run formatting at the active Word caret or selection.
  OfficeRun ActiveWordRunStyle() const;
  /// @brief Returns the pending typing style active at a collapsed Word caret, if any.
  std::optional<OfficeRun> PendingTypingStyle() const;
  /// @brief Sets or clears the pending typing style applied to newly typed text at a collapsed caret.
  void SetPendingTypingStyle(std::optional<OfficeRun> style) const;
  /// @brief Enables or disables live caret typing mode (empty-selection formatting updates pending style).
  void SetTypingCaretMode(bool active) const;
  /// @brief Splits a Word paragraph at a UTF-16 offset (Enter key), preserving run styling into a new paragraph.
  /// @return 0-based index of the newly inserted paragraph, or block_index on failure.
  std::size_t SplitParagraphAt(std::size_t block_index, std::size_t utf16_offset) const;
  /// @brief Merges block_index into the preceding paragraph (Backspace at start of paragraph).
  /// @return New UTF-16 caret offset in the merged paragraph, or std::nullopt when merge is not possible.
  std::optional<std::size_t> MergeParagraphWithPrevious(std::size_t block_index) const;
  /// @brief Returns the active (row, col) inside the currently selected Word table block.
  std::pair<std::size_t, std::size_t> SelectedTableCell() const;
  /// @brief Selects a Word table block and records the active (row, col) cell for contextual Table Tools.
  void SelectTableCell(std::size_t block_index, std::size_t row, std::size_t col) const;
  /// @brief Updates a directed UTF-16 selection range inside one or more cells of a Word table.
  void SetTableCellSelection(std::size_t block_index, std::size_t anchor_row, std::size_t anchor_col,
                             std::size_t anchor_utf16, std::size_t focus_row, std::size_t focus_col,
                             std::size_t focus_utf16) const;
  /// @brief Replaces a UTF-16 text range inside a Word table cell while preserving run styles and multi-paragraph structure.
  bool ReplaceTableCellRange(std::size_t block_index, std::size_t row, std::size_t col,
                             std::size_t utf16_start, std::size_t utf16_end, std::string_view replacement) const;
  /// @brief Builds the heading outline for the active Word document.
  std::vector<OutlineItem> WordOutline() const;
  /// @brief Edits the text of a Word paragraph block, recording an Undo snapshot.
  /// @param block_index 0-based block index.
  /// @param new_text Replacement UTF-8 text.
  /// @return True when the paragraph was modified.
  bool EditParagraphText(std::size_t block_index, std::string new_text) const;
  /// @brief Inserts a new empty paragraph directly after block_index and selects it.
  std::size_t InsertParagraphAfter(std::size_t block_index, std::string text = {}) const;
  /// @brief Edits the text of a specific Word table cell, recording an Undo snapshot.
  bool EditTableCellText(std::size_t block_index, std::size_t row, std::size_t col, std::string new_text) const;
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
  /// @brief Toggles superscript styling on the currently selected Word paragraph.
  bool ToggleSelectedParagraphSuperscript() const;
  /// @brief Toggles subscript styling on the currently selected Word paragraph.
  bool ToggleSelectedParagraphSubscript() const;
  /// @brief Sets the font family name on all runs in the currently selected Word paragraph.
  bool SetSelectedParagraphFontFamily(std::string family) const;
  /// @brief Sets an explicit font size in points on all runs in the selected Word paragraph.
  bool SetSelectedParagraphFontSize(double size_pt) const;
  /// @brief Sets the highlight color hex (or empty to clear) on all runs in the selected paragraph.
  bool SetSelectedParagraphHighlight(std::string highlight_rgb) const;
  /// @brief Sets paragraph background shading hex (or empty to clear) on the selected paragraph.
  bool SetSelectedParagraphShading(std::string shading_rgb) const;
  /// @brief Applies a blockquote callout style to the selected Word paragraph.
  bool SetSelectedParagraphQuoteStyle() const;
  /// @brief Applies a monospace code block style to the selected Word paragraph.
  bool SetSelectedParagraphCodeStyle() const;
  /// @brief Toggles checklist formatting on the selected Word paragraph.
  bool ToggleSelectedParagraphChecklist() const;
  /// @brief Copies font and paragraph formatting from the currently selected block (Format Painter).
  bool CopyFormatFromSelection() const;
  /// @brief Applies previously copied Format Painter formatting onto the currently selected block.
  bool ApplyCopiedFormatToSelection() const;
  /// @brief Returns true when Format Painter currently holds a copied format style.
  bool HasCopiedFormat() const;
  /// @brief Clears direct font, highlight, color, shading, and list formatting on the selected paragraph.
  bool ClearSelectedParagraphFormatting() const;
  /// @brief Sets horizontal alignment on the currently selected Word paragraph.
  bool SetSelectedParagraphAlign(ParagraphAlign align) const;
  /// @brief Adjusts left indentation of the selected Word paragraph by delta_pt points.
  bool AdjustSelectedParagraphIndent(double delta_pt) const;
  /// @brief Sets explicit left and first-line indentation in points on the selected Word paragraph.
  bool SetSelectedParagraphIndent(double left_indent_pt, double first_line_indent_pt) const;
  /// @brief Sets explicit vertical spacing before and after the selected Word paragraph in points.
  bool SetSelectedParagraphSpacing(double space_before_pt, double space_after_pt) const;
  /// @brief Sets pagination flags (page break before, keep with next) on the selected Word paragraph.
  bool SetSelectedParagraphPagination(bool page_break_before, bool keep_with_next) const;
  /// @brief Toggles the checked state ([ ] <-> [x]) of a Word checklist paragraph block.
  bool ToggleParagraphChecklistChecked(std::size_t block_index) const;
  /// @brief Promotes or demotes the nesting level (0..3) of a Word list paragraph.
  bool AdjustSelectedParagraphListLevel(int delta) const;
  /// @brief Applies or removes a hyperlink URL on the active Word text selection (or inserts one when collapsed).
  bool SetSelectionHyperlink(std::string url, std::string display_label = {}) const;
  /// @brief Sets the line spacing multiplier (for example, 1.0, 1.15, 1.5, 2.0) on the selected paragraph.
  bool SetSelectedParagraphLineSpacing(double spacing) const;
  /// @brief Applies complete paragraph alignment, indentation, spacing, shading, outline level, and pagination in one Undo step.
  bool ApplySelectedParagraphSettings(const ParagraphSettings& settings) const;
  /// @brief Replaces the custom tab stops of the selected Word paragraph, sorted by position.
  bool SetSelectedParagraphTabStops(std::vector<TabStop> stops) const;
  /// @brief Adds a tab stop at position_pt (replacing one within 2pt) on the selected Word paragraph.
  bool AddSelectedParagraphTabStop(double position_pt, TabAlign align = TabAlign::Left) const;
  /// @brief Removes the tab stop nearest to position_pt within tolerance_pt on the selected Word paragraph.
  bool RemoveSelectedParagraphTabStop(double position_pt, double tolerance_pt = 6.0) const;
  /// @brief Sets the heading level (0 for Normal, 1..6 for Heading 1..6) of the selected Word paragraph.
  bool SetSelectedParagraphHeading(std::uint32_t level) const;
  /// @brief Toggles bullet or numbered list formatting on the selected Word paragraph.
  bool ToggleSelectedParagraphList(bool ordered) const;
  /// @brief Sets the text color (6-digit RGB hex without '#', or empty to reset) on the selected paragraph.
  bool SetSelectedParagraphColor(std::string color_rgb) const;
  /// @brief Adjusts the font size of the selected Word paragraph by delta_pt.
  bool AdjustSelectedParagraphFontSize(double delta_pt) const;
  /// @brief Applies complete font family, size, style, color, highlight, spacing, and scale in one Undo step.
  bool ApplySelectedFontSettings(const FontSettings& settings) const;
  /// @brief Sets page margins on the primary Word section in points.
  bool SetWordPageMargins(double left_right_pt, double top_bottom_pt) const;
  /// @brief Sets independent left and right page margins on the primary Word section in points.
  bool SetWordPageMarginsLR(double left_pt, double right_pt) const;
  /// @brief Sets page dimensions in points (for example, A4 595.3x841.9, Letter 612x792, A3 841.9x1190.6).
  bool SetWordPageSize(double width_pt, double height_pt) const;
  /// @brief Toggles Portrait and Landscape orientation on the primary Word section.
  bool ToggleWordPageOrientation() const;
  /// @brief Sets diagonal watermark text across Word pages, or empty to remove watermark.
  bool SetWordWatermark(std::string watermark_text) const;
  /// @brief Sets page paper background RGB hex (or empty for default white).
  bool SetWordPageColor(std::string page_color_rgb) const;
  /// @brief Updates running header/footer text and page-number visibility on the Word document.
  bool SetWordHeaderFooter(std::string header_text, std::string footer_text, bool show_page_numbers) const;
  /// @brief Returns the active Word Header/Footer edit target (None, Header, or Footer).
  HeaderFooterEditTarget WordHeaderFooterEditMode() const;
  /// @brief Enters or exits Word Header/Footer editing mode.
  void SetWordHeaderFooterEditMode(HeaderFooterEditTarget target) const;
  /// @brief Configures Word Header/Footer layout options (different first/even pages, page number format, alignments).
  bool SetWordHeaderFooterOptions(bool different_first_page, bool different_odd_even,
                                  PageNumberFormat page_num_format, ParagraphAlign header_align,
                                  ParagraphAlign footer_align, ParagraphAlign page_num_align) const;
  /// @brief Updates header/footer text for a specific variant ("default", "first", or "even").
  bool SetWordVariantHeaderFooter(std::string_view variant, std::string header_text, std::string footer_text) const;
  /// @brief Sets the Word page column count hint (1, 2, or 3).
  bool SetWordColumns(std::uint32_t columns) const;
  /// @brief Inserts a numbered footnote anchored at the active Word caret/block.
  std::size_t InsertFootnote(std::string text) const;
  /// @brief Updates the text of an existing footnote by 0-based index.
  bool EditFootnote(std::size_t footnote_index, std::string text) const;
  /// @brief Deletes an existing footnote by 0-based index.
  bool DeleteFootnote(std::size_t footnote_index) const;
  /// @brief Inserts a SectionBreak after the selected Word block with its own PageSetup (orientation, columns).
  std::size_t InsertSectionBreak(bool next_page = true, bool landscape = false, std::uint32_t columns = 1) const;
  /// @brief Generates and inserts (or updates in-place) a structured Table of Contents block from document headings.
  std::size_t InsertTableOfContents(std::string title = {}, std::uint32_t max_level = 3,
                                    bool show_page_numbers = true) const;
  /// @brief Rebuilds all structured Table of Contents blocks in the active Word document from current headings.
  bool UpdateTableOfContents() const;
  /// @brief Updates title, heading depth (1..6), and page-number visibility on a structured Table of Contents block.
  bool ConfigureTableOfContents(std::size_t block_index, std::string title, std::uint32_t max_level,
                                bool show_page_numbers) const;
  /// @brief Inserts a structured table after the selected Word block, recording an Undo snapshot.
  std::size_t InsertTable(std::size_t rows = 3, std::size_t cols = 3) const;
  /// @brief Inserts a new row above or below row_index inside a Word table block.
  bool InsertTableRow(std::size_t block_index, std::size_t row_index, bool below = true) const;
  /// @brief Deletes a row inside a Word table block when more than one row exists.
  bool DeleteTableRow(std::size_t block_index, std::size_t row_index) const;
  /// @brief Inserts a new column left or right of col_index inside a Word table block.
  bool InsertTableColumn(std::size_t block_index, std::size_t col_index, bool right = true) const;
  /// @brief Deletes a column inside a Word table block when more than one column exists.
  bool DeleteTableColumn(std::size_t block_index, std::size_t col_index) const;
  /// @brief Sets the background RGB hex (or empty to clear) on one Word table cell.
  bool SetTableCellFill(std::size_t block_index, std::size_t row, std::size_t col, std::string fill_rgb) const;
  /// @brief Sets text alignment on one Word table cell.
  bool SetTableCellAlign(std::size_t block_index, std::size_t row, std::size_t col, ParagraphAlign align) const;
  /// @brief Toggles header-row emphasis on the first row of a Word table block.
  bool ToggleTableHeaderRow(std::size_t block_index) const;
  /// @brief Toggles alternating zebra-row shading on a Word table block.
  bool ToggleTableBandedRows(std::size_t block_index) const;
  /// @brief Toggles interior and exterior grid borders on a Word table block.
  bool ToggleTableBorders(std::size_t block_index) const;
  /// @brief Merges a rectangular range of cells [r0..r1] x [c0..c1] in a Word table block.
  bool MergeTableCells(std::size_t block_index, std::size_t r0, std::size_t c0,
                       std::size_t r1, std::size_t c1) const;
  /// @brief Merges the currently selected multi-cell range inside a Word table block.
  bool MergeSelectedTableCells(std::size_t block_index) const;
  /// @brief Unmerges a merged cell back to individual cells, or splits a 1x1 cell into two columns.
  bool SplitTableCell(std::size_t block_index, std::size_t row, std::size_t col) const;
  /// @brief Resizes a column width in typographic points inside a Word table block.
  bool ResizeTableColumn(std::size_t block_index, std::size_t col, double width_pt) const;
  /// @brief Resizes a row minimum height in typographic points inside a Word table block.
  bool ResizeTableRow(std::size_t block_index, std::size_t row, double min_height_pt) const;
  /// @brief Equalizes all column widths across the printable width on a Word table block.
  bool DistributeTableColumnsEvenly(std::size_t block_index) const;
  /// @brief Sets vertical content alignment on one or more selected Word table cells.
  bool SetTableCellVerticalAlign(std::size_t block_index, std::size_t row, std::size_t col,
                                 TableVerticalAlign valign) const;
  /// @brief Sets the border style preset and optional border RGB hex on a Word table block.
  bool SetTableBorderPreset(std::size_t block_index, TableBorderPreset preset,
                            std::string border_color_rgb = {}) const;
  /// @brief Sets individual border edges, line width, and optional RGB color on a Word table block.
  bool SetTableCustomBorders(std::size_t block_index, TableBorderSides sides, double border_width_pt = 0.5,
                             std::string border_color_rgb = {}) const;
  /// @brief Applies complete table alignment, width, cell padding, borders, and row-split flags in one Undo step.
  bool ApplyTableProperties(std::size_t block_index, const TableProperties& props) const;
  /// @brief Transforms ASCII letter casing ("upper", "lower", "title") on the selected Word paragraph.
  bool TransformSelectedParagraphCase(std::string_view mode) const;
  /// @brief Inserts an embedded PNG/JPEG image block after the selected Word block.
  std::size_t InsertImage(Bytes encoded_bytes, std::string filename,
                          std::string caption = {}, std::string content_type = "image/png") const;
  /// @brief Adjusts an image block's display width percentage (25..100).
  bool ResizeImageBlock(std::size_t block_index, double width_percent) const;
  /// @brief Updates the caption text beneath an image block.
  bool SetImageBlockCaption(std::size_t block_index, std::string caption) const;
  /// @brief Sets the text wrapping / placement mode of a Word image block.
  bool SetImageBlockWrapMode(std::size_t block_index, ImageWrapMode mode) const;
  /// @brief Inserts an embedded/linked video player block after the selected Word block.
  std::size_t InsertVideo(std::string title, std::string source_path, std::string duration = "01:30") const;
  /// @brief Inserts an embedded visual data chart block after the selected Word block.
  std::size_t InsertChart(ChartKind kind, std::string title,
                          std::vector<std::string> categories, std::vector<double> values) const;
  /// @brief Updates the chart visualization kind (Bar, Line, Pie) of an existing Word chart block.
  bool SetWordChartKind(std::size_t block_index, ChartKind kind) const;
  /// @brief Resizes the display height in typographic points (100..480) of a Word chart block.
  bool ResizeChartBlock(std::size_t block_index, double height_pt) const;
  /// @brief Updates title, chart kind, categories, and values of an embedded Word chart block.
  bool EditChartBlockData(std::size_t block_index, std::string title, ChartKind kind,
                          std::vector<std::string> categories, std::vector<double> values) const;
  /// @brief Replaces a UTF-16 text range inside a Word TextBox block while preserving run styles.
  bool ReplaceTextBoxRange(std::size_t block_index, std::size_t utf16_start, std::size_t utf16_end,
                           std::string_view replacement) const;
  /// @brief Inserts a formatted hyperlink paragraph after the selected Word block.
  std::size_t InsertHyperlink(std::string label, std::string url) const;
  /// @brief Inserts a horizontal divider line after the selected Word block.
  std::size_t InsertHorizontalRule() const;
  /// @brief Inserts a callout/text box after the selected Word block, recording an Undo snapshot.
  std::size_t InsertTextBox(std::string text = "Key callout text") const;
  /// @brief Inserts a hard page break after the selected Word block, recording an Undo snapshot.
  std::size_t InsertPageBreak() const;
  /// @brief Appends a review comment to the active Word document.
  bool AddWordComment(std::string author, std::string text) const;
  /// @brief Appends a reply to an existing Word review comment by 0-based index.
  bool ReplyToWordComment(std::size_t comment_index, std::string author, std::string reply_text) const;
  /// @brief Toggles the resolved status on an existing Word review comment.
  bool ToggleWordCommentResolved(std::size_t comment_index) const;
  /// @brief Deletes an existing Word review comment by 0-based index.
  bool DeleteWordComment(std::size_t comment_index) const;
  /// @brief Deletes the currently selected Word block when more than one block exists.
  bool DeleteSelectedBlock() const;
  /// @brief Accepts a single tracked change by 0-based index.
  bool AcceptTrackedChange(std::size_t change_index) const;
  /// @brief Rejects a single tracked change by 0-based index.
  bool RejectTrackedChange(std::size_t change_index) const;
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
  /// @brief Parses an A1 cell or range address (for example, "C12" or "B2:D5") and selects it.
  bool SelectCellByAddress(std::string_view a1_or_range) const;
  /// @brief Sets or clears (when comment_text is empty) a review comment on the active anchor cell.
  bool SetActiveCellComment(std::string author, std::string comment_text) const;
  /// @brief Pastes clipboard content into the active spreadsheet selection using mode ("values", "formulas", "format").
  bool PasteSpecialAtSelection(std::string_view clipboard_text, std::string_view mode) const;
  /// @brief Selects a rectangular range by 1-based inclusive coordinates.
  void SelectRange(std::uint32_t start_row, std::uint32_t start_col,
                   std::uint32_t end_row, std::uint32_t end_col) const;
  /// @brief Moves the active cell selection by (d_row, d_col), clamped to >= 1.
  void MoveCellSelection(int d_row, int d_col) const;
  /// @brief Returns formula-bar text ("=FORMULA" or display text) for the anchor cell.
  std::string ActiveFormulaBarText() const;
  /// @brief Computes SUM, AVERAGE, MIN, MAX, and COUNT across the active selection.
  SelectionMetrics ActiveSelectionMetrics() const;
  /// @brief Returns whether cell gridlines are visible in SpreadsheetGridView.
  bool ShowGridLines() const;
  /// @brief Toggles cell gridline visibility.
  void SetShowGridLines(bool show) const;
  /// @brief Returns whether the top formula bar is visible in Spreadsheet views.
  bool ShowFormulaBar() const;
  /// @brief Toggles top formula bar visibility.
  void SetShowFormulaBar(bool show) const;
  /// @brief Returns whether spreadsheet cells display raw formulas instead of evaluated values.
  bool ShowFormulas() const;
  /// @brief Toggles displaying raw formulas inside spreadsheet grid cells.
  void SetShowFormulas(bool show) const;
  /// @brief Returns whether the first row of the active worksheet is frozen.
  bool IsTopRowFrozen() const;
  /// @brief Toggles freezing the first row of the active worksheet.
  bool ToggleFreezeTopRow() const;
  /// @brief Returns whether the first column of the active worksheet is frozen.
  bool IsFirstColumnFrozen() const;
  /// @brief Toggles freezing the first column of the active worksheet.
  bool ToggleFreezeFirstColumn() const;
  /// @brief Auto-fills target range from source range with arithmetic series, suffix patterns, or shifted formulas.
  bool AutoFillRange(std::uint32_t src_r0, std::uint32_t src_c0, std::uint32_t src_r1, std::uint32_t src_c1,
                     std::uint32_t dst_r0, std::uint32_t dst_c0, std::uint32_t dst_r1, std::uint32_t dst_c1) const;
  /// @brief Resizes a worksheet column width in logical pixels (clamped 36..480).
  bool ResizeSheetColumn(std::uint32_t col, double width_pt) const;
  /// @brief Resizes a worksheet row height in logical pixels (clamped 18..240).
  bool ResizeSheetRow(std::uint32_t row, double height_pt) const;
  /// @brief Auto-fits a worksheet column width to its widest cell display text.
  bool AutoFitSheetColumn(std::uint32_t col) const;
  /// @brief Auto-fits a worksheet row height to its wrapped or multiline cell content.
  bool AutoFitSheetRow(std::uint32_t row) const;
  /// @brief Splits delimited text in the active selection's column across adjacent columns to the right.
  std::size_t SplitSelectionTextToColumns(std::string_view delimiter) const;
  /// @brief Attaches a dropdown list validation rule to the active selection (empty list clears overlapping rules).
  bool SetSelectionDataValidation(std::vector<std::string> allowed_values) const;
  /// @brief Returns allowed dropdown values for (row, col), or empty when unconstrained.
  std::vector<std::string> CellValidationOptions(std::uint32_t row, std::uint32_t col) const;
  /// @brief Defines or updates a named range in Workbook::defined_names.
  bool DefineNamedRange(std::string name, std::string reference) const;
  /// @brief Removes a defined name from Workbook::defined_names.
  bool RemoveNamedRange(std::string_view name) const;
  /// @brief Sets the print area of the active worksheet (empty clears it).
  bool SetActiveSheetPrintArea(std::string a1_range) const;
  /// @brief Returns whether the active selection overlaps a merged cell range.
  bool IsActiveSelectionMerged() const;
  /// @brief Merges & centers the active multi-cell selection, or unmerges overlapping merged ranges.
  bool ToggleMergeAndCenterSelection() const;
  /// @brief Sets cell borders on the active selection ("all", "outer", "bottom", "none").
  bool SetActiveCellBorders(std::string_view preset, std::string border_rgb = {}) const;
  /// @brief Sets vertical text alignment on all cells in the active selection.
  bool SetActiveCellVerticalAlign(TableVerticalAlign valign) const;
  /// @brief Increases (+1) or decreases (-1) displayed decimal places on numeric cells in the active selection.
  bool AdjustActiveCellDecimals(int delta) const;
  /// @brief Returns whether header AutoFilter dropdowns are enabled on the active worksheet.
  bool IsAutoFilterEnabled() const;
  /// @brief Toggles AutoFilter on Row 1 of the active worksheet (clears active row filters when disabled).
  bool ToggleAutoFilter() const;
  /// @brief Filters rows >= 2 on the active worksheet by allowed display values for a column (empty clears filter).
  bool ApplyColumnFilter(std::uint32_t col, std::vector<std::string> allowed_values) const;
  /// @brief Collects sorted distinct display values in rows >= 2 for the given 1-based column.
  std::vector<std::string> DistinctColumnValues(std::uint32_t col) const;
  /// @brief Adds a conditional formatting rule covering the active selection.
  bool AddConditionalFormatRule(ConditionalRuleKind kind, double threshold = 0.0,
                                std::string fill_rgb = {}, std::string text_rgb = {}) const;
  /// @brief Clears all conditional formatting rules on the active worksheet.
  bool ClearConditionalFormatRules() const;
  /// @brief Sets or clears the six-digit RGB hex tab color on the active worksheet.
  bool SetActiveSheetTabColor(std::string rgb) const;
  /// @brief Edits a cell on the active worksheet, recalculates formulas, and records an Undo snapshot.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @param input Plain literal or "=FORMULA" text.
  /// @return True when the cell was updated.
  bool EditCell(std::uint32_t row, std::uint32_t col, std::string_view input) const;
  /// @brief Commits formula-bar input into the currently selected anchor cell.
  bool CommitFormulaBar(std::string_view input) const;
  /// @brief Toggles bold styling on all cells in the active spreadsheet selection.
  bool ToggleActiveCellBold() const;
  /// @brief Toggles italic styling on all cells in the active spreadsheet selection.
  bool ToggleActiveCellItalic() const;
  /// @brief Toggles underline styling on all cells in the active spreadsheet selection.
  bool ToggleActiveCellUnderline() const;
  /// @brief Sets font family override on all cells in the active spreadsheet selection.
  bool SetActiveCellFontFamily(std::string family) const;
  /// @brief Sets font size override in points on all cells in the active spreadsheet selection.
  bool SetActiveCellFontSize(double size_pt) const;
  /// @brief Sets the background fill RGB hex (or empty to clear) on the active spreadsheet selection.
  bool SetActiveCellFillColor(std::string fill_rgb) const;
  /// @brief Sets the text RGB hex (or empty to reset) on the active spreadsheet selection.
  bool SetActiveCellTextColor(std::string text_rgb) const;
  /// @brief Sets horizontal alignment on the active spreadsheet selection.
  bool SetActiveCellAlign(ParagraphAlign align) const;
  /// @brief Toggles text wrapping on the active spreadsheet selection.
  bool ToggleActiveCellWrapText() const;
  /// @brief Applies a named Office cell style ("normal", "good", "bad", "neutral", "accent", "total", "heading") to the selection.
  bool ApplyActiveCellStylePreset(std::string_view preset) const;
  /// @brief Applies a preset number format ("general", "currency", "cny", "percent", "comma", "fixed2") to the selection.
  bool FormatActiveCellNumber(std::string_view preset) const;
  /// @brief Appends a new worksheet and activates it, recording an Undo snapshot.
  std::size_t AddSheet(std::string name) const;
  /// @brief Duplicates the active worksheet and activates the copy.
  std::size_t DuplicateActiveSheet() const;
  /// @brief Deletes the active worksheet when more than one sheet exists.
  bool DeleteActiveSheet() const;
  /// @brief Renames the active worksheet tab, recording an Undo snapshot.
  bool RenameActiveSheet(std::string new_name) const;
  /// @brief Inserts a blank row at the active anchor row, recording an Undo snapshot.
  bool InsertRowAtSelection() const;
  /// @brief Deletes the active anchor row and shifts rows below up by one.
  bool DeleteRowAtSelection() const;
  /// @brief Inserts a blank column at the active anchor column and shifts cells right by one.
  bool InsertColumnAtSelection() const;
  /// @brief Deletes the active anchor column and shifts cells left by one.
  bool DeleteColumnAtSelection() const;
  /// @brief Removes duplicate data rows below row 1 in the active worksheet.
  std::size_t RemoveDuplicateRows() const;
  /// @brief Creates an embedded worksheet chart from the active selection or leading numeric columns.
  bool InsertChartFromSelection(ChartKind kind) const;
  /// @brief Removes an embedded chart from the active worksheet by 0-based index.
  bool RemoveSheetChart(std::size_t chart_index) const;
  /// @brief Repositions a floating embedded chart on the active worksheet canvas.
  bool MoveSheetChart(std::size_t chart_index, double x_pt, double y_pt) const;
  /// @brief Resizes a floating embedded chart on the active worksheet canvas.
  bool ResizeSheetChart(std::size_t chart_index, double width_pt, double height_pt) const;
  /// @brief Updates title, kind, source range, categories, and values of an embedded worksheet chart.
  bool EditSheetChart(std::size_t chart_index, std::string title, ChartKind kind, std::string source_range,
                      std::vector<std::string> categories, std::vector<double> values) const;
  /// @brief Re-reads categories and numeric values for an embedded worksheet chart from an A1 cell range.
  bool RefreshSheetChartFromRange(std::size_t chart_index, std::string_view range_ref) const;
  /// @brief Changes the chart kind (Bar, Line, Pie) of an embedded worksheet chart.
  bool SetSheetChartKind(std::size_t chart_index, ChartKind kind) const;
  /// @brief Updates data-label and legend visibility on an embedded worksheet chart.
  bool SetSheetChartDisplayOptions(std::size_t chart_index, bool show_data_labels, bool show_legend) const;
  /// @brief Appends an additional numeric series to an embedded worksheet chart.
  bool AddSheetChartSeries(std::size_t chart_index, ChartSeries series) const;
  /// @brief Sorts rows below row 1 in the active worksheet by the active anchor column.
  bool SortActiveSheetByColumn(bool ascending) const;
  /// @brief Sorts rows below row 1 by primary and secondary 1-based columns.
  bool SortActiveSheetMultiColumn(std::uint32_t primary_col, bool primary_asc,
                                  std::uint32_t secondary_col, bool secondary_asc) const;
  /// @brief Hides the rows intersecting the active selection.
  bool HideActiveRow() const;
  /// @brief Unhides all hidden rows in the active worksheet.
  bool UnhideAllRows() const;
  /// @brief Hides the columns intersecting the active selection.
  bool HideActiveColumn() const;
  /// @brief Unhides all hidden columns in the active worksheet.
  bool UnhideAllColumns() const;
  /// @brief Updates active formula-bar draft state for click-to-insert cell reference picking.
  void SetFormulaEditingDraft(bool active, std::string draft) const;
  /// @brief Returns true when clicking a grid cell should append its A1 reference to the active formula draft.
  bool IsFormulaReferencePickActive() const;
  /// @brief Returns the active formula-bar draft string when editing a formula.
  std::string ActiveFormulaDraft() const;
  /// @brief Appends a cell or range reference (for example, "B2" or "B2:B4") into the active formula draft.
  bool AppendFormulaReference(std::string_view ref) const;
  /// @brief Clears the value and formula of the active anchor cell, recording an Undo snapshot.
  bool ClearActiveCell() const;
  /// @brief Inserts a "=SUM(...)" formula summing numeric cells directly above the active anchor cell.
  bool AutoSumActiveCell() const;
  /// @brief Inserts "=FN(top:above)" ("SUM", "AVERAGE", "COUNT", "MIN", "MAX") at the active anchor cell.
  bool InsertFunctionAtActiveCell(std::string_view fn_name) const;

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
  /// @brief Duplicates the active slide and inserts the copy directly after it.
  std::size_t DuplicateActiveSlide() const;
  /// @brief Deletes the active slide when more than one slide exists, recording an Undo snapshot.
  bool DeleteActiveSlide() const;
  /// @brief Moves the active slide by delta (-1 for up, +1 for down), recording an Undo snapshot.
  bool MoveActiveSlide(int delta) const;
  /// @brief Sets the layout name on the active slide ("Title Slide", "Title & Content", "Two Column", "Blank").
  bool SetActiveSlideLayout(std::string layout_name) const;
  /// @brief Adds a new text box element to the active slide.
  bool AddTextBoxToActiveSlide(std::string text = "New callout box") const;
  /// @brief Adds a structured table element to the active slide.
  bool AddTableToActiveSlide(std::size_t rows = 3, std::size_t cols = 3) const;
  /// @brief Inserts a row inside a table element on the active slide.
  bool InsertSlideTableRow(std::size_t element_index, std::size_t row_index, bool below = true) const;
  /// @brief Deletes a row inside a table element on the active slide.
  bool DeleteSlideTableRow(std::size_t element_index, std::size_t row_index) const;
  /// @brief Inserts a column inside a table element on the active slide.
  bool InsertSlideTableColumn(std::size_t element_index, std::size_t col_index, bool right = true) const;
  /// @brief Deletes a column inside a table element on the active slide.
  bool DeleteSlideTableColumn(std::size_t element_index, std::size_t col_index) const;
  /// @brief Sets or clears the fill RGB hex color on a cell inside a slide table element.
  bool SetSlideTableCellFill(std::size_t element_index, std::size_t row, std::size_t col, std::string fill_rgb) const;
  /// @brief Merges a rectangular cell range [r0..r1] x [c0..c1] inside a slide table element.
  bool MergeSlideTableCells(std::size_t element_index, std::size_t r0, std::size_t c0,
                            std::size_t r1, std::size_t c1) const;
  /// @brief Edits a cell inside a table element on the active slide.
  bool EditActiveSlideTableCell(std::size_t element_index, std::size_t row, std::size_t col, std::string text) const;
  /// @brief Adds an embedded PNG/JPEG picture element to the active slide.
  bool AddImageToActiveSlide(Bytes encoded_bytes, std::string filename,
                             std::string caption = {}, std::string content_type = "image/png") const;
  /// @brief Adds a video media player element to the active slide.
  bool AddVideoToActiveSlide(std::string title, std::string source_path, std::string duration = "02:15") const;
  /// @brief Adds a visual data chart element to the active slide.
  bool AddChartToActiveSlide(ChartKind kind, std::string title) const;
  /// @brief Updates title, chart kind, categories, values, and data-label visibility of a slide chart element.
  bool EditSlideChart(std::size_t element_index, std::string title, ChartKind kind,
                      std::vector<std::string> categories, std::vector<double> values,
                      bool show_data_labels = false) const;
  /// @brief Changes the chart kind of a chart element on the active slide.
  bool SetSlideChartKind(std::size_t element_index, ChartKind kind) const;
  /// @brief Removes an element by index from the active slide.
  bool RemoveSlideElement(std::size_t element_index) const;
  /// @brief Returns the 0-based index of the currently selected element on the active slide, if any.
  std::optional<std::size_t> SelectedSlideElementIndex() const;
  /// @brief Selects (or deselects when nullopt) an element on the active slide.
  void SelectSlideElement(std::optional<std::size_t> element_index) const;
  /// @brief Returns all 0-based selected element indices on the active slide (supports multi-select).
  std::vector<std::size_t> SelectedSlideElements() const;
  /// @brief Sets the multi-selection list of element indices on the active slide.
  void SetSelectedSlideElements(std::vector<std::size_t> indices) const;
  /// @brief Translates a group of slide elements by (dx_pt, dy_pt) in a single Undo step.
  bool MoveSlideElementsBy(const std::vector<std::size_t>& indices, double dx_pt, double dy_pt) const;
  /// @brief Deletes all currently selected elements on the active slide in a single Undo step.
  bool RemoveSelectedSlideElements() const;
  /// @brief Aligns or distributes selected elements ("left", "center", "right", "top", "middle", "bottom", "distribute_h", "distribute_v").
  bool AlignSelectedSlideElements(std::string_view mode) const;
  /// @brief Sets the clockwise rotation angle in degrees on a slide element.
  bool RotateSlideElement(std::size_t element_index, double rotation_deg) const;
  /// @brief Rotates all currently selected slide elements by delta_deg degrees in a single Undo step.
  bool RotateSelectedSlideElementsBy(double delta_deg) const;
  /// @brief Moves an element forward (+1) or backward (-1) by one z-order step on the active slide.
  bool StepSlideElementZ(std::size_t element_index, bool forward) const;
  /// @brief Toggles the hidden state on the active slide.
  bool ToggleActiveSlideHidden() const;
  /// @brief Updates the freeform position and size (in slide points) of an element on the active slide.
  bool MoveResizeSlideElement(std::size_t element_index, double x_pt, double y_pt,
                              double width_pt, double height_pt) const;
  /// @brief Moves an element to the top (to_front=true) or bottom (to_front=false) of the slide z-order.
  bool ReorderSlideElementZ(std::size_t element_index, bool to_front) const;
  /// @brief Duplicates an element on the active slide with a small diagonal offset and selects the copy.
  bool DuplicateSlideElement(std::size_t element_index) const;
  /// @brief Adds a styled geometric vector shape (Rectangle, RoundedRect, Ellipse, ArrowRight, Badge) to the active slide.
  bool AddShapeToActiveSlide(SlideShapeKind kind, std::string text = {},
                             std::string fill_rgb = {}, std::string stroke_rgb = {}) const;
  /// @brief Updates plain text inside a slide element (syncing slide.title when editing a Title element).
  bool EditSlideElementText(std::size_t element_index, std::string text) const;
  /// @brief Updates visual styling (fill, stroke, text color, font size, alignment) on a slide element.
  bool StyleSlideElement(std::size_t element_index,
                         std::optional<std::string> fill_rgb = std::nullopt,
                         std::optional<std::string> stroke_rgb = std::nullopt,
                         std::optional<std::string> text_rgb = std::nullopt,
                         std::optional<double> font_size_pt = std::nullopt,
                         std::optional<ParagraphAlign> align = std::nullopt) const;
  /// @brief Updates advanced visual appearance (opacity, drop shadow, dashed stroke, gradient, borderless) on selected slide elements.
  bool SetSelectedSlideElementAppearance(std::optional<double> opacity = std::nullopt,
                                         std::optional<bool> has_shadow = std::nullopt,
                                         std::optional<bool> dashed_stroke = std::nullopt,
                                         std::optional<std::string> gradient_end_rgb = std::nullopt,
                                         std::optional<bool> borderless = std::nullopt) const;
  /// @brief Toggles bold text formatting across paragraphs of the currently selected slide elements.
  bool ToggleSelectedSlideElementBold() const;
  /// @brief Toggles italic text formatting across paragraphs of the currently selected slide elements.
  bool ToggleSelectedSlideElementItalic() const;
  /// @brief Toggles underline text formatting across paragraphs of the currently selected slide elements.
  bool ToggleSelectedSlideElementUnderline() const;
  /// @brief Toggles bulleted or numbered list markers across paragraphs of the currently selected slide elements.
  bool ToggleSelectedSlideElementBullets(bool ordered = false) const;
  /// @brief Groups two or more currently selected slide elements so they move together as one logical unit.
  bool GroupSelectedSlideElements() const;
  /// @brief Ungroups all logical groups intersecting the current slide element selection.
  bool UngroupSelectedSlideElements() const;
  /// @brief Moves a slide directly from from_index to to_index (for thumbnail drag-to-reorder).
  bool MoveSlideTo(std::size_t from_index, std::size_t to_index) const;
  /// @brief Sets the transition effect name ("none", "fade", "push", "wipe", "zoom") on the active slide.
  bool SetActiveSlideTransition(std::string transition) const;
  /// @brief Sets a custom slide background RGB hex (or empty to follow theme) on the active slide.
  bool SetActiveSlideBackground(std::string background_rgb) const;
  /// @brief Switches presentation aspect ratio between 16:9 widescreen and 4:3 standard.
  bool SetPresentationAspectRatio(bool widescreen_16_9) const;
  /// @brief Returns whether PowerPoint Slide Sorter grid mode is active.
  bool SlideSorterMode() const;
  /// @brief Toggles PowerPoint Slide Sorter grid overview mode.
  void SetSlideSorterMode(bool enabled) const;
  /// @brief Updates the active slide's title, recording an Undo snapshot.
  bool EditActiveSlideTitle(std::string title) const;
  /// @brief Updates the active slide's body text, recording an Undo snapshot.
  bool EditActiveSlideBody(std::string body_text) const;
  /// @brief Updates the active slide's speaker notes, recording an Undo snapshot.
  bool EditActiveSlideNotes(std::string notes_text) const;
  /// @brief Returns the active presentation theme identifier ("wps_coral", "office_blue", "emerald", "midnight", "minimal").
  std::string PresentationTheme() const;
  /// @brief Sets the active presentation visual theme.
  bool SetPresentationTheme(std::string theme_id) const;
  /// @brief Returns whether presentation slideshow mode is active.
  bool IsPresenting() const;
  /// @brief Enters or exits distraction-free presentation slideshow mode.
  void SetPresenting(bool presenting) const;
  /// @brief Sets the click-step entrance animation on all currently selected slide elements.
  bool SetSelectedSlideElementAnimation(EntranceAnimation anim) const;
  /// @brief Updates presentation-wide Slide Master settings (logo, header, footer, colors, slide numbers).
  bool UpdateSlideMaster(SlideMaster master) const;
  /// @brief Returns whether slideshow Presenter View (next-slide preview, notes, timer) is enabled.
  bool PresenterViewMode() const;
  /// @brief Enables or disables slideshow Presenter View.
  void SetPresenterViewMode(bool enabled) const;

private:
  friend OfficeController UseOfficeController(const std::source_location& location);
  friend struct internal::ControllerAccess;
  struct StateData;
  std::shared_ptr<StateData> state_;
};

/// @brief Registers Lib-Office's underlying platform integrations (HuxerUI::Print and HuxerUI::Media).
///
/// Add this hook once to AppOptions::application_hooks in applications that use OfficeView().
/// @param context Application context receiving platform service registrations.
void Install(ApplicationContext& context);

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
View OfficeView(OfficeController controller, OfficeViewOptions options = {});

/// @brief Renders a rich Word editor surface with A4 PageLayout or WebFlow mode, interactive ruler,
/// cross-paragraph/table selection, embedded media/charts, tracked changes, and context menus.
/// @param controller Active Word session controller.
/// @param options Page width, ruler, and editing flags.
/// @return Composed Word canvas View.
View WordCanvasView(OfficeController controller, WordViewOptions options = {});

/// @brief Renders a clickable document heading outline sidebar synchronized with WordCanvasView().
/// @param controller Active Word session controller.
/// @return Composed outline sidebar View.
View WordOutlineView(OfficeController controller);

/// @brief Renders the active cell address box and editable "fx" formula bar with click-to-insert cell references.
/// @param controller Active spreadsheet session controller.
/// @param editable Enable formula editing and row insertion controls when true.
/// @return Composed formula bar View.
View SpreadsheetFormulaBar(OfficeController controller, bool editable = true);

/// @brief Renders a canvas-virtualized spreadsheet grid with draggable scrollbars, fill handle, frozen panes,
/// merged cells, conditional formatting, AutoFilter, hide/unhide rows/cols, and floating charts.
/// @param controller Active spreadsheet session controller.
/// @param options Grid geometry and editing options.
/// @return Composed spreadsheet grid View.
View SpreadsheetGridView(OfficeController controller, SpreadsheetViewOptions options = {});

/// @brief Renders the bottom worksheet tab bar with rename, color, duplicate, delete, and add-sheet actions.
/// @param controller Active spreadsheet session controller.
/// @param allow_add Show the "+ Sheet" button when true.
/// @return Composed tab bar View.
View SpreadsheetTabBar(OfficeController controller, bool allow_add = true);

/// @brief Renders the left numbered slide thumbnail navigator with drag-to-reorder, add, duplicate, and delete controls.
/// @param controller Active presentation session controller.
/// @param editable Show deck structure buttons when true.
/// @return Composed slide thumbnail sidebar View.
View SlideThumbnailListView(OfficeController controller, bool editable = true);

/// @brief Renders the freeform slide stage canvas supporting shapes, tables, media, charts, marquee multi-select,
/// alignment guides, rotation handles, in-place text/table editing, Slide Sorter, and presentation mode.
/// @param controller Active presentation session controller.
/// @param editable Enable interactive stage editing when true.
/// @return Composed slide stage View.
View SlideStageView(OfficeController controller, bool editable = true);

/// @brief Renders the bottom speaker notes panel for the active slide.
/// @param controller Active presentation session controller.
/// @param editable Allow editing and saving speaker notes when true.
/// @return Composed speaker notes View.
View SlideNotesView(OfficeController controller, bool editable = true);

/// @brief Renders a WPS/Office-style tabbed Ribbon command bar adapting to controller.Format().
/// @param controller Active session controller.
/// @param callbacks Optional File-menu callbacks for Open, Save As, New Document, and Print.
/// @return Composed Ribbon View with Home, Insert, Layout, Review, View, and contextual tabs.
View OfficeRibbonView(OfficeController controller, OfficeRibbonCallbacks callbacks = {});

/// @brief Renders a live Find & Replace bar with match counts, Previous/Next navigation, and Replace/Replace All actions.
/// @param controller Active session controller.
/// @return Composed search bar View.
View OfficeSearchBar(OfficeController controller);

/// @brief Renders a bottom status bar with format/dirty state, document or selection metrics, and zoom controls.
/// @param controller Active session controller.
/// @return Composed status bar View.
View OfficeStatusBar(OfficeController controller);

/// @brief Renders a tabbed right-hand inspector showing metadata, comments/revisions, Markdown, JSON, and LLM chunks.
/// @param controller Active session controller.
/// @return Composed inspector drawer View.
View OfficeInspectorView(OfficeController controller);

} // namespace huxerui::office
