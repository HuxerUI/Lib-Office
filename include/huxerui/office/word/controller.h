#pragma once

/// @file
/// @brief Word selections, rich text editing, tables and page settings.
///
/// Include <huxerui/office/word/controller.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Read selections in UTF-16 code units. Text supplied to editing commands uses UTF-8.
/// Character formatting affects the selected text. In typing caret mode with a collapsed selection,
/// it changes the style for subsequent input without adding a document undo entry.

#include <algorithm>
#include <memory>
#include <tuple>
#include <unordered_map>
#include <utility>

#include <huxerui/office/word/model.h>

namespace huxerui::office {

namespace internal {
struct ControllerImpl;
} // namespace internal

/// @brief Capitalization of the selected text.
enum class TextCase : std::uint8_t {
  /// Convert letters to uppercase.
  Upper,
  /// Convert letters to lowercase.
  Lower,
  /// Capitalize the first letter of each word.
  Title,
};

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

  /// @brief Returns true when at least one character, cell boundary, or paragraph break is selected.
  /// @return True if the selection spans text, blocks or table cells.
  bool HasRange() const noexcept {
    if (in_table_cell && anchor_block == focus_block) {
      return anchor_row != focus_row || anchor_col != focus_col || anchor_utf16 != focus_utf16;
    }
    return anchor_block != focus_block || anchor_utf16 != focus_utf16 || utf16_start < utf16_end;
  }

  /// @brief Returns the ordered (block, utf16_offset) start endpoint.
  /// @return Earlier block index and UTF-16 offset.
  std::pair<std::size_t, std::size_t> OrderedStart() const noexcept {
    if (anchor_block < focus_block) return {anchor_block, anchor_utf16};
    if (focus_block < anchor_block) return {focus_block, focus_utf16};
    return {anchor_block, std::min(anchor_utf16, focus_utf16)};
  }

  /// @brief Returns the ordered (block, utf16_offset) end endpoint.
  /// @return Later block index and UTF-16 offset.
  std::pair<std::size_t, std::size_t> OrderedEnd() const noexcept {
    if (anchor_block > focus_block) return {anchor_block, anchor_utf16};
    if (focus_block > anchor_block) return {focus_block, focus_utf16};
    return {anchor_block, std::max(anchor_utf16, focus_utf16)};
  }

  /// @brief Returns ordered (row, col, utf16) start endpoint when in_table_cell is true.
  /// @return Earlier row, column and UTF-16 offset.
  std::tuple<std::size_t, std::size_t, std::size_t> OrderedTableStart() const noexcept {
    const auto a = std::make_tuple(anchor_row, anchor_col, anchor_utf16);
    const auto f = std::make_tuple(focus_row, focus_col, focus_utf16);
    return (a <= f) ? a : f;
  }

  /// @brief Returns ordered (row, col, utf16) end endpoint when in_table_cell is true.
  /// @return Later row, column and UTF-16 offset.
  std::tuple<std::size_t, std::size_t, std::size_t> OrderedTableEnd() const noexcept {
    const auto a = std::make_tuple(anchor_row, anchor_col, anchor_utf16);
    const auto f = std::make_tuple(focus_row, focus_col, focus_utf16);
    return (a >= f) ? a : f;
  }

  bool operator==(const WordSelection&) const = default;
};

/// @brief Aggregated Word font/character settings applied atomically by ApplyFontSettings().
struct FontSettings {
  /// Font family name.
  std::string font_family;
  /// Font size in points.
  double font_size_pt = 11.0;
  /// Use bold weight.
  bool bold = false;
  /// Use italic text.
  bool italic = false;
  /// Draw an underline.
  bool underline = false;
  /// Draw a line through the text.
  bool strikethrough = false;
  /// Raise the baseline.
  bool superscript = false;
  /// Lower the baseline.
  bool subscript = false;
  /// Foreground color as RGB hex digits.
  std::string color_rgb;
  /// Text highlight color, or empty to clear highlighting.
  std::string highlight;
  /// Additional character spacing in points.
  double char_spacing_pt = 0.0;
  /// Horizontal text scale as a percentage of normal width.
  int char_scale_percent = 100;

  bool operator==(const FontSettings&) const = default;
};

/// @brief Aggregated Word table formatting properties applied by ApplyTableProperties().
struct TableProperties {
  /// Horizontal table alignment.
  ParagraphAlign align = ParagraphAlign::Left;
  /// Table width as a percentage of the available text width.
  double width_percent = 100.0;
  /// Internal padding in points.
  double cell_padding_pt = 5.4;
  /// Set of edges to draw.
  TableBorderPreset border_preset = TableBorderPreset::All;
  /// Individual edges for TableBorderPreset::Custom.
  TableBorderSides custom_borders;
  /// Line weight of visible borders in points.
  double border_width_pt = 0.5;
  /// Border color as RGB hex digits.
  std::string border_color_rgb;
  /// Alternate the shading of body rows.
  bool banded_rows = true;
  /// Style the first row as a header.
  bool header_row = false;
  /// Keep each row together across page breaks.
  bool rows_cant_split = false;

  bool operator==(const TableProperties&) const = default;
};

/// @brief Aggregated Word paragraph formatting parameters applied atomically by ApplyParagraphSettings().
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

/// @brief Word Page Layout multi-page viewing mode.
enum class WordPageViewMode : std::uint8_t {
  /// Vertical single-column A4 page stream.
  SinglePage = 0,
  /// Auto-fit page width cleanly to the viewport width.
  FitWidth = 1,
  /// Side-by-side two-page spread when viewport width permits.
  DualPage = 2,
};

/// @brief Zero-based paragraph block and UTF-16 offset.
struct WordPosition {
  /// Zero-based block index.
  std::size_t block = 0;
  /// Offset in UTF-16 code units within the paragraph.
  std::size_t utf16 = 0;
};

/// @brief Zero-based table cell and UTF-16 offset within its text.
struct TableTextPosition {
  /// Zero-based row index.
  std::size_t row = 0;
  /// Zero-based column index.
  std::size_t col = 0;
  /// Offset in UTF-16 code units.
  std::size_t utf16 = 0;
};

/// @brief Section-wide header, footer and page number settings.
struct HeaderFooterOptions {
  /// Use a distinct first page.
  bool different_first_page = false;
  /// Use different headers and footers on odd and even pages.
  bool different_odd_even = false;
  /// Numbering style for displayed page numbers.
  PageNumberFormat page_number_format = PageNumberFormat::SlashTotal;
  /// Horizontal alignment of header text.
  ParagraphAlign header_align = ParagraphAlign::Right;
  /// Horizontal alignment of footer text.
  ParagraphAlign footer_align = ParagraphAlign::Left;
  /// Horizontal alignment of the page number.
  ParagraphAlign page_number_align = ParagraphAlign::Right;
};

/// @brief Word commands on a shared Office session.
/// Index-producing edits return a zero-based index on success and std::nullopt on failure.
/// Commands operate on the current document, including after OfficeController::Load().
/// Invoke mutations on the application thread when bound to a view.
/// @code{.cpp}
/// using namespace huxerui::office;
/// OfficeController session(OfficeDocument::CreateWord("Notes"));
/// auto word = session.Word();
/// if (auto block = word.AddParagraph("Review draft")) {
///   word.SetSelection(*block, 0, 6);
///   word.ToggleBold();
/// }
/// @endcode
class WordController final {
public:
  /// @brief Returns the active Word page layout viewing mode (SinglePage, FitWidth, or DualPage).
  /// @return Current page arrangement in paginated mode.
  WordPageViewMode PageView() const;

  /// @brief Switches the Word page layout viewing mode.
  /// @param mode Page arrangement and fit policy.
  void SetPageView(WordPageViewMode mode) const;

  /// @brief Returns the active Word layout mode (PageLayout or WebFlow).
  /// @return Paginated or continuous display mode.
  WordLayoutMode LayoutMode() const;

  /// @brief Switches Word layout mode.
  /// @param mode Paginated or continuous layout.
  void SetLayoutMode(WordLayoutMode mode) const;

  /// @brief Returns whether review comments are displayed.
  /// @return True when comment display is enabled.
  bool ShowComments() const;

  /// @brief Toggles review comment visibility.
  /// @param show Display review comments.
  void SetShowComments(bool show) const;

  /// @brief Returns whether tracked insertions and deletions are shown inline.
  /// @return True when tracked insertions and deletions are visible.
  bool ShowTrackedChanges() const;

  /// @brief Toggles inline tracked-change markup visibility.
  /// @param show Display tracked insertions and deletions.
  void SetShowTrackedChanges(bool show) const;

  /// @brief Returns whether the Word horizontal centimeter ruler is visible.
  /// @return True when the ruler is enabled for paginated layout.
  bool ShowRuler() const;

  /// @brief Toggles visibility of the Word horizontal centimeter ruler.
  /// @param show True to show the control, false to hide it.
  void SetShowRuler(bool show) const;

  /// @brief Returns whether non-printing formatting marks (pilcrows, page/section break lines) are shown.
  /// @return True when nonprinting marks are visible.
  bool ShowFormattingMarks() const;

  /// @brief Toggles visibility of non-printing formatting marks in WordCanvasView.
  /// @param show Display nonprinting formatting marks.
  void SetShowFormattingMarks(bool show) const;

  /// @brief Returns whether edits record tracked insertions/deletions.
  /// @return True when edits are recorded as revisions.
  bool TrackChangesRecording() const;

  /// @brief Enables or disables recording Word edits as tracked changes.
  /// @param enabled True to enable this mode, false to turn it off.
  void SetTrackChangesRecording(bool enabled) const;

  /// @brief Returns the 0-based index of the currently selected Word block.
  /// @return Zero-based index into WordDocument::blocks.
  std::size_t SelectedBlockIndex() const;

  /// @brief Selects a Word block by 0-based index.
  /// @param block_index Zero-based index in WordDocument::blocks.
  void SelectBlock(std::size_t block_index) const;

  /// @brief Returns the active UTF-16 selection range across one or more Word paragraph blocks.
  /// @return A copy of the directed Word selection.
  WordSelection Selection() const;

  /// @brief Updates the active UTF-16 selection range inside a single Word paragraph without bumping Undo history.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param utf16_start Inclusive start offset in UTF-16 code units.
  /// @param utf16_end Exclusive end offset in UTF-16 code units.
  void SetSelection(std::size_t block_index, std::size_t utf16_start, std::size_t utf16_end) const;

  /// @brief Updates a directed selection range potentially spanning multiple Word paragraph blocks.
  /// @param anchor Fixed end of the directed selection.
  /// @param focus Moving end of the directed selection.
  void SetRangeSelection(WordPosition anchor, WordPosition focus) const;

  /// @brief Replaces the active Word selection (single- or cross-paragraph) with UTF-8 text, preserving run styles.
  /// @param replacement UTF-8 replacement text. An empty string removes the selected text.
  /// @return True if the selected text was replaced or text was inserted at the caret.
  bool ReplaceSelection(std::string_view replacement) const;

  /// @brief Returns the 1-based page number containing the active Word caret.
  /// @return One-based page number reported by the layout.
  std::size_t ActivePage() const;

  /// @brief Returns the laid-out physical page count of the active Word document (>= 1).
  /// @return Number of pages in the most recent layout.
  std::size_t PageCount() const;

  /// @brief Returns the effective character run formatting at the active Word caret or selection.
  /// @return Character properties at the selection or caret.
  OfficeRun ActiveRunStyle() const;

  /// @brief Returns the pending typing style active at a collapsed Word caret, if any.
  /// @return Pending character style, or std::nullopt to inherit the current run.
  std::optional<OfficeRun> PendingTypingStyle() const;

  /// @brief Sets or clears the pending typing style applied to newly typed text at a collapsed caret.
  /// @param style Style for newly typed text, or std::nullopt to resume inheriting the current run style.
  void SetPendingTypingStyle(std::optional<OfficeRun> style) const;

  /// @brief Enables or disables live caret typing mode (empty-selection formatting updates pending style).
  /// @param active True while the formula bar accepts cell references.
  void SetTypingCaretMode(bool active) const;

  /// @brief Splits a Word paragraph at a UTF-16 offset (Enter key), preserving run styling into a new paragraph.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param utf16_offset Offset in UTF-16 code units within the paragraph.
  /// @return 0-based index of the newly inserted paragraph, or std::nullopt on failure.
  std::optional<std::size_t> SplitParagraphAt(std::size_t block_index, std::size_t utf16_offset) const;

  /// @brief Merges block_index into the preceding paragraph (Backspace at start of paragraph).
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return New UTF-16 caret offset in the merged paragraph, or std::nullopt when merge is not possible.
  std::optional<std::size_t> MergeParagraphWithPrevious(std::size_t block_index) const;

  /// @brief Returns the active (row, col) inside the currently selected Word table block.
  /// @return Zero-based row and column of the selected cell.
  std::pair<std::size_t, std::size_t> SelectedTableCell() const;

  /// @brief Selects a Word table block and records the active (row, col) cell for contextual Table Tools.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  void SelectTableCell(std::size_t block_index, std::size_t row, std::size_t col) const;

  /// @brief Updates a directed UTF-16 selection range inside one or more cells of a Word table.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param anchor Fixed end of the directed selection.
  /// @param focus Moving end of the directed selection.
  void SetTableCellSelection(std::size_t block_index, TableTextPosition anchor, TableTextPosition focus) const;

  /// @brief Replaces a UTF-16 text range inside a Word table cell while preserving run styles and multi-paragraph structure.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param utf16_start Inclusive start offset in UTF-16 code units.
  /// @param utf16_end Exclusive end offset in UTF-16 code units.
  /// @param replacement UTF-8 replacement text. An empty string removes the selected text.
  /// @return True if the cell exists and the text edit was applied.
  bool ReplaceTableCellRange(std::size_t block_index, std::size_t row, std::size_t col,
                             std::size_t utf16_start, std::size_t utf16_end, std::string_view replacement) const;

  /// @brief Builds the heading outline for the active Word document.
  /// @return Headings in document order with their block positions.
  std::vector<OutlineItem> Outline() const;

  /// @brief Edits the text of a Word paragraph block, recording an Undo snapshot.
  /// @param block_index 0-based block index.
  /// @param new_text Replacement UTF-8 text.
  /// @return True when the paragraph was modified.
  bool EditParagraphText(std::size_t block_index, std::string new_text) const;

  /// @brief Inserts a paragraph after the specified block and selects the new paragraph.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param text UTF-8 content to insert.
  /// @return Zero-based index of the inserted block, or std::nullopt outside a Word document.
  std::optional<std::size_t> InsertParagraphAfter(std::size_t block_index, std::string text = {}) const;

  /// @brief Edits the text of a specific Word table cell, recording an Undo snapshot.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param new_text Replacement UTF-8 text.
  /// @return True if the cell exists and the text edit was applied.
  bool EditTableCellText(std::size_t block_index, std::size_t row, std::size_t col, std::string new_text) const;

  /// @brief Appends a new paragraph or heading block, recording an Undo snapshot.
  /// @param text UTF-8 block text.
  /// @param heading_level Heading depth 1..6, or 0 for body text.
  /// @return Zero-based index of the appended block, or std::nullopt outside Word.
  std::optional<std::size_t> AddParagraph(std::string text, std::uint32_t heading_level = 0) const;

  /// @brief Toggles bold for the current selection or typing style.
  /// @return True if the text or pending typing style was updated.
  bool ToggleBold() const;

  /// @brief Toggles italic for the current selection or typing style.
  /// @return True if the text or pending typing style was updated.
  bool ToggleItalic() const;

  /// @brief Toggles underline for the current selection or typing style.
  /// @return True if the text or pending typing style was updated.
  bool ToggleUnderline() const;

  /// @brief Toggles strikethrough for the current selection or typing style.
  /// @return True if the text or pending typing style was updated.
  bool ToggleStrike() const;

  /// @brief Toggles superscript for the current selection or typing style.
  /// @return True if the text or pending typing style was updated.
  bool ToggleSuperscript() const;

  /// @brief Toggles subscript for the current selection or typing style.
  /// @return True if the text or pending typing style was updated.
  bool ToggleSubscript() const;

  /// @brief Sets the typeface for the current selection or typing style.
  /// @param family Font family name.
  /// @return True if the text or pending typing style was updated.
  bool SetFontFamily(std::string family) const;

  /// @brief Sets the font size for the current selection or typing style.
  /// @param size_pt Font size in points, clamped to 5..96.
  /// @return True if the text or pending typing style was updated.
  bool SetFontSize(double size_pt) const;

  /// @brief Sets the highlight color for the current selection or typing style.
  /// @param highlight_rgb Highlight as six RGB hex digits, or an empty string to clear it.
  /// @return True if the text or pending typing style was updated.
  bool SetHighlight(std::string highlight_rgb) const;

  /// @brief Sets paragraph background shading hex (or empty to clear) on the selected paragraph.
  /// @param shading_rgb Background as six RGB hex digits, or an empty string to clear it.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetShading(std::string shading_rgb) const;

  /// @brief Applies a blockquote callout style to the selected Word paragraph.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetQuoteStyle() const;

  /// @brief Applies a monospace code block style to the selected Word paragraph.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetCodeStyle() const;

  /// @brief Toggles checklist formatting on the selected Word paragraph.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool ToggleChecklist() const;

  /// @brief Clears direct font, highlight, color, shading, and list formatting on the selected paragraph.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool ClearFormatting() const;

  /// @brief Sets horizontal alignment on the currently selected Word paragraph.
  /// @param align Horizontal alignment.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetAlign(ParagraphAlign align) const;

  /// @brief Adjusts left indentation of the selected Word paragraph by delta_pt points.
  /// @param delta_pt Signed adjustment in points.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool AdjustIndent(double delta_pt) const;

  /// @brief Sets explicit left and first-line indentation in points on the selected Word paragraph.
  /// @param left_indent_pt Left indent in points.
  /// @param first_line_indent_pt First-line offset in points. Negative values create a hanging indent.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetIndent(double left_indent_pt, double first_line_indent_pt) const;

  /// @brief Sets explicit vertical spacing before and after the selected Word paragraph in points.
  /// @param space_before_pt Space above the paragraph in points.
  /// @param space_after_pt Space below the paragraph in points.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetSpacing(double space_before_pt, double space_after_pt) const;

  /// @brief Sets pagination flags (page break before, keep with next) on the selected Word paragraph.
  /// @param page_break_before Begin the paragraph on a new page.
  /// @param keep_with_next Keep the paragraph with the following one when paginating.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetPagination(bool page_break_before, bool keep_with_next) const;

  /// @brief Toggles the checked state ([ ] <-> [x]) of a Word checklist paragraph block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return True if the block was a checklist item and its check mark was toggled.
  bool ToggleParagraphChecklistChecked(std::size_t block_index) const;

  /// @brief Promotes or demotes the nesting level (0..3) of a Word list paragraph.
  /// @param delta Signed change in nesting depth.
  /// @return True if the selected paragraph belongs to a list. The resulting level is clamped to 0..3.
  bool AdjustListLevel(int delta) const;

  /// @brief Applies or removes a hyperlink URL on the active Word text selection (or inserts one when collapsed).
  /// @param url Link destination.
  /// @param display_label Display text to insert when no text is selected.
  /// @return True if the link was inserted, changed or removed.
  bool SetSelectionHyperlink(std::string url, std::string display_label = {}) const;

  /// @brief Sets the line spacing multiplier (for example, 1.0, 1.15, 1.5, 2.0) on the selected paragraph.
  /// @param spacing Line-height multiplier.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetLineSpacing(double spacing) const;

  /// @brief Applies complete paragraph alignment, indentation, spacing, shading, outline level, and pagination in one Undo step.
  /// @param settings Formatting to apply to the selection.
  /// @return True if the selection included at least one paragraph to format.
  bool ApplyParagraphSettings(const ParagraphSettings& settings) const;

  /// @brief Replaces the custom tab stops of the selected Word paragraph, sorted by position.
  /// @param stops Replacement tab stops in points.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetTabStops(std::vector<TabStop> stops) const;

  /// @brief Adds a tab stop at position_pt (replacing one within 2pt) on the selected Word paragraph.
  /// @param position_pt Tab position in points relative to the paragraph origin.
  /// @param align Alignment of text at the stop.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool AddTabStop(double position_pt, TabAlign align = TabAlign::Left) const;

  /// @brief Removes the tab stop nearest to position_pt within tolerance_pt on the selected Word paragraph.
  /// @param position_pt Position of the tab stop to remove, in points.
  /// @param tolerance_pt Maximum distance from the requested position in points.
  /// @return True if a tab stop within the given tolerance was removed.
  bool RemoveTabStop(double position_pt, double tolerance_pt = 6.0) const;

  /// @brief Sets the heading level (0 for Normal, 1..6 for Heading 1..6) of the selected Word paragraph.
  /// @param level Heading level from one to six, or zero for body text.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetHeading(std::uint32_t level) const;

  /// @brief Toggles bullet or numbered list formatting on the selected Word paragraph.
  /// @param ordered Use numbered items when true, or bullets when false.
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool ToggleList(bool ordered) const;

  /// @brief Sets an explicit OOXML numbering format and level text template on the selected Word paragraph.
  /// @param format OOXML numFmt string (for example, "decimal", "chineseCounting", "upperRoman", "lowerLetter").
  /// @param level_text Optional OOXML lvlText template (for example, "%1.", "%1.%2.", or "%1、").
  /// @return True if the active block is a paragraph and its formatting was updated.
  bool SetListNumberFormat(std::string format, std::string level_text = {}) const;

  /// @brief Sets the foreground color for the selection or typing style.
  /// @param color_rgb Text color as six RGB hex digits.
  /// @return True if the text or pending typing style was updated.
  bool SetColor(std::string color_rgb) const;

  /// @brief Adjusts the font size of the selected Word paragraph by delta_pt.
  /// @param delta_pt Signed adjustment in points.
  /// @return True if the current Word selection or caret accepted the edit.
  bool AdjustFontSize(double delta_pt) const;

  /// @brief Applies complete font family, size, style, color, highlight, spacing, and scale in one Undo step.
  /// @param settings Formatting to apply to the selection.
  /// @return True if the text or pending typing style was updated.
  bool ApplyFontSettings(const FontSettings& settings) const;

  /// @brief Sets page margins on the primary Word section in points.
  /// @param left_right_pt Width in points of both horizontal margins.
  /// @param top_bottom_pt Height in points of both vertical margins.
  /// @return True if the settings were applied to a Word document.
  bool SetPageMargins(double left_right_pt, double top_bottom_pt) const;

  /// @brief Sets independent top, right, bottom, and left page margins on the primary Word section in one Undo step.
  /// @param top_pt Top margin in points.
  /// @param right_pt Right margin in points.
  /// @param bottom_pt Bottom margin in points.
  /// @param left_pt Left margin in points.
  /// @return True if the settings were applied to a Word document.
  bool SetPageMargins(double top_pt, double right_pt, double bottom_pt, double left_pt) const;

  /// @brief Sets independent left and right page margins on the primary Word section in points.
  /// @param left_pt Left margin in points.
  /// @param right_pt Right margin in points.
  /// @return True if the current Word selection or caret accepted the edit.
  bool SetHorizontalMargins(double left_pt, double right_pt) const;

  /// @brief Sets page dimensions in points (for example, A4 595.3x841.9, Letter 612x792, A3 841.9x1190.6).
  /// @param width_pt Requested width in points.
  /// @param height_pt Requested height in points.
  /// @return True if the settings were applied to a Word document.
  bool SetPageSize(double width_pt, double height_pt) const;

  /// @brief Toggles Portrait and Landscape orientation on the primary Word section.
  /// @return True if the settings were applied to a Word document.
  bool TogglePageOrientation() const;

  /// @brief Sets diagonal watermark text across Word pages, or empty to remove watermark.
  /// @param watermark_text Text to display, or an empty string to remove the watermark.
  /// @return True if the settings were applied to a Word document.
  bool SetWatermark(std::string watermark_text) const;

  /// @brief Sets page paper background RGB hex (or empty for default white).
  /// @param page_color_rgb Paper color as six RGB hex digits.
  /// @return True if the settings were applied to a Word document.
  bool SetPageColor(std::string page_color_rgb) const;

  /// @brief Updates running header/footer text and page-number visibility on the Word document.
  /// @param header_text Running header text.
  /// @param footer_text Running footer text.
  /// @param show_page_numbers Include page numbers when true.
  /// @return True if the settings were applied to a Word document.
  bool SetHeaderFooter(std::string header_text, std::string footer_text, bool show_page_numbers) const;

  /// @brief Returns the active Word Header/Footer edit target (None, Header, or Footer).
  /// @return Current editing target, or None when editing the document body.
  HeaderFooterEditTarget HeaderFooterEditMode() const;

  /// @brief Enters or exits Word Header/Footer editing mode.
  /// @param target Part of the page to edit. None returns focus to the body.
  void SetHeaderFooterEditMode(HeaderFooterEditTarget target) const;

  /// @brief Configures Word Header/Footer layout options (different first/even pages, page number format, alignments).
  /// @param options Header and footer variants, numbering and alignment.
  /// @return True if the settings were applied to a Word document.
  bool SetHeaderFooterOptions(HeaderFooterOptions options) const;

  /// @brief Updates header/footer text for a specific variant.
  /// @param variant Page category whose running text should change.
  /// @param header_text Running header text.
  /// @param footer_text Running footer text.
  /// @return True if the settings were applied to a Word document.
  bool SetVariantHeaderFooter(HeaderFooterVariant variant, std::string header_text, std::string footer_text) const;

  /// @brief Sets the Word page column count (1..4) for the active section.
  /// @param columns Requested number of text columns.
  /// @return True if the settings were applied to a Word document.
  bool SetColumns(std::uint32_t columns) const;

  /// @brief Configures full multi-column layout for the active section (count, gutter spacing, separator line, unequal widths).
  /// @param columns Requested number of text columns (1..4).
  /// @param spacing_pt Horizontal gutter between adjacent columns in points.
  /// @param separator Draw a vertical divider rule between columns when true.
  /// @param custom_widths_pt Optional per-column widths in points (empty uses equal widths).
  /// @return True if the settings were applied to a Word document.
  bool SetColumnLayout(std::uint32_t columns, double spacing_pt = 18.0, bool separator = false,
                       std::vector<double> custom_widths_pt = {}) const;

  /// @brief Inserts a column break after the selected Word block, recording an Undo snapshot.
  /// @return Zero-based column break block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertColumnBreak() const;

  /// @brief Adds a numbered footnote at the active block.
  /// @param text UTF-8 content to insert.
  /// @return Zero-based index for EditFootnote() and DeleteFootnote(), or std::nullopt for empty text or no Word document.
  std::optional<std::size_t> InsertFootnote(std::string text) const;

  /// @brief Updates the text of an existing footnote by 0-based index.
  /// @param footnote_index Zero-based position in WordDocument::footnotes.
  /// @param text Replacement text for the footnote.
  /// @return True if the footnote index was valid and the operation succeeded.
  bool EditFootnote(std::size_t footnote_index, std::string text) const;

  /// @brief Deletes an existing footnote by 0-based index.
  /// @param footnote_index Zero-based position in WordDocument::footnotes.
  /// @return True if the footnote index was valid and the operation succeeded.
  bool DeleteFootnote(std::size_t footnote_index) const;

  /// @brief Adds a numbered endnote at the active block, rendered at the end of the document.
  /// @param text UTF-8 endnote text.
  /// @return Zero-based index for EditEndnote() and DeleteEndnote(), or std::nullopt on failure.
  std::optional<std::size_t> InsertEndnote(std::string text) const;

  /// @brief Updates the text of an existing endnote by 0-based index.
  /// @param endnote_index Zero-based position in WordDocument::endnotes.
  /// @param text Replacement text for the endnote.
  /// @return True if the endnote index was valid and the operation succeeded.
  bool EditEndnote(std::size_t endnote_index, std::string text) const;

  /// @brief Deletes an existing endnote by 0-based index.
  /// @param endnote_index Zero-based position in WordDocument::endnotes.
  /// @return True if the endnote index was valid and the operation succeeded.
  bool DeleteEndnote(std::size_t endnote_index) const;

  /// @brief Inserts a SectionBreak after the selected Word block with its own PageSetup (orientation, columns).
  /// @param next_page Begin the section on the next page when true.
  /// @param landscape Use landscape orientation for the new section.
  /// @param columns Requested number of text columns.
  /// @return Zero-based index of the section break block, or std::nullopt outside Word.
  std::optional<std::size_t> InsertSectionBreak(bool next_page = true, bool landscape = false, std::uint32_t columns = 1) const;

  /// @brief Generates and inserts (or updates in-place) a structured Table of Contents block from document headings.
  /// @param title UTF-8 title to display.
  /// @param max_level Deepest heading level included in the table of contents.
  /// @param show_page_numbers Include page numbers when true.
  /// @return Block index of the new or updated contents table, or std::nullopt if no outline is available.
  std::optional<std::size_t> InsertTableOfContents(std::string title = {}, std::uint32_t max_level = 3,
                                                   bool show_page_numbers = true) const;

  /// @brief Rebuilds all structured Table of Contents blocks in the active Word document from current headings.
  /// @return True if an existing table of contents was refreshed.
  bool UpdateTableOfContents() const;

  /// @brief Updates title, heading depth (1..6), and page-number visibility on a structured Table of Contents block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param title UTF-8 title to display.
  /// @param max_level Deepest heading level included in the table of contents.
  /// @param show_page_numbers Include page numbers when true.
  /// @return True if the block contains a table of contents and its settings were updated.
  bool ConfigureTableOfContents(std::size_t block_index, std::string title, std::uint32_t max_level,
                                bool show_page_numbers) const;

  /// @brief Inserts a structured table after the selected Word block, recording an Undo snapshot.
  /// @param rows Initial row count, clamped to 1..20.
  /// @param cols Initial column count, clamped to 1..12.
  /// @return Zero-based table block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertTable(std::size_t rows = 3, std::size_t cols = 3) const;

  /// @brief Inserts a new row above or below row_index inside a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row_index Zero-based table row index.
  /// @param below Insert after the row when true, or before it when false.
  /// @return True if a row was added to the specified table.
  bool InsertTableRow(std::size_t block_index, std::size_t row_index, bool below = true) const;

  /// @brief Deletes a row inside a Word table block when more than one row exists.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row_index Zero-based table row index.
  /// @return False for an invalid row or when the table has only one row.
  bool DeleteTableRow(std::size_t block_index, std::size_t row_index) const;

  /// @brief Inserts a new column left or right of col_index inside a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param col_index Zero-based table column index.
  /// @param right Insert after the column when true, or before it when false.
  /// @return True if a column was added to the specified table.
  bool InsertTableColumn(std::size_t block_index, std::size_t col_index, bool right = true) const;

  /// @brief Deletes a column inside a Word table block when more than one column exists.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param col_index Zero-based table column index.
  /// @return False if the block is not a table or the table has only one column.
  bool DeleteTableColumn(std::size_t block_index, std::size_t col_index) const;

  /// @brief Sets the background RGB hex (or empty to clear) on one Word table cell.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param fill_rgb Fill color as six RGB hex digits.
  /// @return True if the target cell exists and its formatting was applied.
  bool SetTableCellFill(std::size_t block_index, std::size_t row, std::size_t col, std::string fill_rgb) const;

  /// @brief Sets text alignment on one Word table cell.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param align Horizontal alignment.
  /// @return True if the target cell exists and its formatting was applied.
  bool SetTableCellAlign(std::size_t block_index, std::size_t row, std::size_t col, ParagraphAlign align) const;

  /// @brief Toggles header-row emphasis on the first row of a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return True if the table has a first row and its header flag was toggled.
  bool ToggleTableHeaderRow(std::size_t block_index) const;

  /// @brief Marks or unmarks a specific table row as a repeating header row (<w:tblHeader/>).
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row index inside the table.
  /// @param is_header True to repeat this leading row across page breaks.
  /// @return True if the table row existed and was updated.
  bool SetTableRowHeader(std::size_t block_index, std::size_t row, bool is_header) const;

  /// @brief Configures per-cell border styles (including diagonals) and optional RGB color on a Word table cell.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param top Top edge border style.
  /// @param bottom Bottom edge border style.
  /// @param left Left edge border style.
  /// @param right Right edge border style.
  /// @param diag_down Top-left to bottom-right diagonal border style (<w:tl2br>).
  /// @param diag_up Bottom-left to top-right diagonal border style (<w:tr2bl>).
  /// @param border_rgb Optional 6-digit uppercase RGB hex without '#' (empty uses table border color).
  /// @return True if the cell existed and was updated.
  bool SetTableCellBorders(std::size_t block_index, std::size_t row, std::size_t col,
                           CellBorderStyle top, CellBorderStyle bottom,
                           CellBorderStyle left, CellBorderStyle right,
                           CellBorderStyle diag_down = CellBorderStyle::None,
                           CellBorderStyle diag_up = CellBorderStyle::None,
                           std::string border_rgb = {}) const;

  /// @brief Inserts a nested table inside an existing Word table cell.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the outer table.
  /// @param col Zero-based column within the outer table.
  /// @param nested_rows Number of rows for the nested table (clamped to 1..20).
  /// @param nested_cols Number of columns for the nested table (clamped to 1..10).
  /// @return True if the outer cell existed and the nested table was appended.
  bool InsertNestedTable(std::size_t block_index, std::size_t row, std::size_t col,
                         std::size_t nested_rows = 2, std::size_t nested_cols = 2) const;

  /// @brief Toggles alternating zebra-row shading on a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return True if the block is a table and the new style was applied.
  bool ToggleTableBandedRows(std::size_t block_index) const;

  /// @brief Toggles interior and exterior grid borders on a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return True if the block is a table and the new style was applied.
  bool ToggleTableBorders(std::size_t block_index) const;

  /// @brief Merges a rectangular range of cells in a Word table.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param range Inclusive, zero-based table cell bounds.
  /// @return True when the requested cells were merged.
  bool MergeTableCells(std::size_t block_index, TableCellRange range) const;

  /// @brief Merges the currently selected multi-cell range inside a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return True if the selection spans multiple cells in this table and the merge succeeded.
  bool MergeSelectedTableCells(std::size_t block_index) const;

  /// @brief Unmerges a merged cell back to individual cells, or splits a 1x1 cell into two columns.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @return True when the targeted cell could be split.
  bool SplitTableCell(std::size_t block_index, std::size_t row, std::size_t col) const;

  /// @brief Resizes a column width in typographic points inside a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param col Zero-based column within the table.
  /// @param width_pt Requested width in points.
  /// @return True if the column exists and its width was set.
  bool ResizeTableColumn(std::size_t block_index, std::size_t col, double width_pt) const;

  /// @brief Resizes a row minimum height in typographic points inside a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param min_height_pt Minimum row height in points.
  /// @return True if the row exists and its minimum height was set.
  bool ResizeTableRow(std::size_t block_index, std::size_t row, double min_height_pt) const;

  /// @brief Equalizes all column widths across the printable width on a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return True if the table had columns to redistribute.
  bool DistributeTableColumnsEvenly(std::size_t block_index) const;

  /// @brief Sets vertical content alignment on one or more selected Word table cells.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param valign Vertical position of the cell contents.
  /// @return True if the target cell exists and its formatting was applied.
  bool SetTableCellVerticalAlign(std::size_t block_index, std::size_t row, std::size_t col,
                                 TableVerticalAlign valign) const;

  /// @brief Sets the border style preset and optional border RGB hex on a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param preset Sides and internal separators to draw.
  /// @param border_color_rgb Optional RGB hex color for the table borders.
  /// @return True if the block is a table and the new style was applied.
  bool SetTableBorderPreset(std::size_t block_index, TableBorderPreset preset,
                            std::string border_color_rgb = {}) const;

  /// @brief Sets individual border edges, line width, and optional RGB color on a Word table block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param sides Edges and internal separators to draw.
  /// @param border_width_pt Stroke thickness in points.
  /// @param border_color_rgb Optional RGB hex color for the table borders.
  /// @return True if the block is a table and the new style was applied.
  bool SetTableCustomBorders(std::size_t block_index, TableBorderSides sides, double border_width_pt = 0.5,
                             std::string border_color_rgb = {}) const;

  /// @brief Applies complete table alignment, width, cell padding, borders, and row-split flags in one Undo step.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param props Table layout, padding and border settings to apply.
  /// @return True if the block is a table and the new style was applied.
  bool ApplyTableProperties(std::size_t block_index, const TableProperties& props) const;

  /// @brief Transforms ASCII letter casing on the selected Word paragraph.
  /// @param mode Capitalization to apply.
  /// @return True if the case conversion was applied to editable text.
  bool TransformCase(TextCase mode) const;

  /// @brief Inserts an embedded PNG/JPEG image block after the selected Word block.
  /// @param encoded_bytes Encoded image file contents, such as PNG or JPEG bytes.
  /// @param filename Original image file name including its extension.
  /// @param caption Descriptive image caption.
  /// @param content_type MIME type of the encoded image.
  /// @return Zero-based image block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertImage(Bytes encoded_bytes, std::string filename,
                                         std::string caption = {}, std::string content_type = "image/png") const;

  /// @brief Adjusts an image block's display width percentage (25..100).
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param width_percent Image width as a percentage of the available text area.
  /// @return True if the block contains an image and the edit was applied.
  bool ResizeImageBlock(std::size_t block_index, double width_percent) const;

  /// @brief Updates the caption text beneath an image block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param caption Descriptive image caption.
  /// @return True if the block contains an image and the edit was applied.
  bool SetImageBlockCaption(std::size_t block_index, std::string caption) const;

  /// @brief Sets the text wrapping / placement mode of a Word image block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param mode How nearby text flows around the image.
  /// @return True if the block contains an image and the edit was applied.
  bool SetImageBlockWrapMode(std::size_t block_index, ImageWrapMode mode) const;

  /// @brief Inserts a linked video player block after the selected Word block.
  /// @param title UTF-8 title to display.
  /// @param source_path Local file path or URL used for playback.
  /// @param duration Playback duration label for display, such as "01:30".
  /// @return Zero-based video block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertVideo(std::string title, std::string source_path, std::string duration = "01:30") const;

  /// @brief Inserts an embedded or linked video after the selected Word block.
  /// @param video Title, dimensions and MIME type. Set media_id to reuse an existing asset or
  ///              source_path to link a file or URL. Leave both empty when supplying encoded_bytes.
  /// @param encoded_bytes Complete encoded video file to embed. The document owns the new asset.
  /// @return Zero-based block index, or std::nullopt on invalid input or outside Word.
  std::optional<std::size_t> InsertVideo(OfficeVideo video, Bytes encoded_bytes = {}) const;

  /// @brief Inserts an embedded visual data chart block after the selected Word block.
  /// @param kind Chart family to display.
  /// @param title UTF-8 title to display.
  /// @param categories Category labels in display order.
  /// @param values Primary series values in category order.
  /// @return Zero-based chart block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertChart(ChartKind kind, std::string title,
                                         std::vector<std::string> categories, std::vector<double> values) const;

  /// @brief Updates the chart visualization kind (Bar, Line, Pie) of an existing Word chart block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param kind Chart family to display.
  /// @return True if the chart block was updated.
  bool SetChartKind(std::size_t block_index, ChartKind kind) const;

  /// @brief Resizes the display height in typographic points (100..480) of a Word chart block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param height_pt Requested height in points.
  /// @return True if the chart block was updated.
  bool ResizeChartBlock(std::size_t block_index, double height_pt) const;

  /// @brief Updates title, chart kind, categories, and values of an embedded Word chart block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param title UTF-8 title to display.
  /// @param kind Chart family to display.
  /// @param categories Category labels in display order.
  /// @param values Primary series values in category order.
  /// @return True if the chart block was updated.
  bool EditChartBlockData(std::size_t block_index, std::string title, ChartKind kind,
                          std::vector<std::string> categories, std::vector<double> values) const;

  /// @brief Replaces a UTF-16 text range inside a Word TextBox block while preserving run styles.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param utf16_start Inclusive start offset in UTF-16 code units.
  /// @param utf16_end Exclusive end offset in UTF-16 code units.
  /// @param replacement UTF-8 replacement text. An empty string removes the selected text.
  /// @return True if the current Word selection or caret accepted the edit.
  bool ReplaceTextBoxRange(std::size_t block_index, std::size_t utf16_start, std::size_t utf16_end,
                           std::string_view replacement) const;

  /// @brief Inserts a formatted hyperlink paragraph after the selected Word block.
  /// @param label Text displayed for the link.
  /// @param url Link destination.
  /// @return Zero-based index of the block containing the link, or std::nullopt outside Word.
  std::optional<std::size_t> InsertHyperlink(std::string label, std::string url) const;

  /// @brief Inserts a horizontal divider line after the selected Word block.
  /// @return Zero-based rule block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertHorizontalRule() const;

  /// @brief Inserts a callout/text box after the selected Word block, recording an Undo snapshot.
  /// @param text UTF-8 content to insert.
  /// @return Zero-based text box block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertTextBox(std::string text = "Key callout text") const;

  /// @brief Inserts a hard page break after the selected Word block, recording an Undo snapshot.
  /// @return Zero-based page break block index, or std::nullopt outside Word.
  std::optional<std::size_t> InsertPageBreak() const;

  /// @brief Inserts a 2D mathematical OMML equation block (LaTeX or linearized syntax), recording an Undo snapshot.
  /// @param expression LaTeX or linearized mathematical formula expression.
  /// @return Zero-based paragraph block index containing the equation, or std::nullopt on empty input or outside Word.
  std::optional<std::size_t> InsertEquation(std::string expression) const;

  /// @brief Updates an existing mathematical equation inside a Word paragraph, recording an Undo snapshot.
  /// @param block_index Zero-based paragraph block index.
  /// @param expr_index Zero-based index inside paragraph.math_expressions.
  /// @param expression Updated LaTeX or linearized mathematical expression (non-empty).
  /// @return True when the equation was updated.
  bool EditEquation(std::size_t block_index, std::size_t expr_index, std::string expression) const;

  /// @brief Removes an existing mathematical equation from a Word paragraph (removing the block if empty), recording an Undo snapshot.
  /// @param block_index Zero-based paragraph block index.
  /// @param expr_index Zero-based index inside paragraph.math_expressions.
  /// @return True when the equation was removed.
  bool DeleteEquation(std::size_t block_index, std::size_t expr_index) const;

  /// @brief Appends a review comment to the active Word document.
  /// @param author Display name of the comment author.
  /// @param text UTF-8 comment body.
  /// @return True when a comment was added to the current Word document.
  bool AddComment(std::string author, std::string text) const;

  /// @brief Appends a reply to an existing Word review comment by 0-based index.
  /// @param comment_index Zero-based position in the Word comment list.
  /// @param author Display name of the comment author.
  /// @param reply_text UTF-8 text of the reply.
  /// @return True if the referenced comment existed and the operation succeeded.
  bool ReplyToComment(std::size_t comment_index, std::string author, std::string reply_text) const;

  /// @brief Toggles the resolved status on an existing Word review comment.
  /// @param comment_index Zero-based position in the Word comment list.
  /// @return True if the referenced comment existed and the operation succeeded.
  bool ToggleCommentResolved(std::size_t comment_index) const;

  /// @brief Deletes an existing Word review comment by 0-based index.
  /// @param comment_index Zero-based position in the Word comment list.
  /// @return True if the referenced comment existed and the operation succeeded.
  bool DeleteComment(std::size_t comment_index) const;

  /// @brief Deletes the currently selected Word block when more than one block exists.
  /// @return True if a block was removed. The last block cannot be deleted.
  bool DeleteSelectedBlock() const;

  /// @brief Accepts a single tracked change by 0-based index.
  /// @param change_index Zero-based position in the tracked changes list.
  /// @return True if the referenced revision was resolved.
  bool AcceptTrackedChange(std::size_t change_index) const;

  /// @brief Rejects a single tracked change by 0-based index.
  /// @param change_index Zero-based position in the tracked changes list.
  /// @return True if the referenced revision was resolved.
  bool RejectTrackedChange(std::size_t change_index) const;

  /// @brief Accepts all tracked changes in the Word document, recording an Undo snapshot.
  /// @return True when at least one change was accepted.
  bool AcceptAllTrackedChanges() const;

  /// @brief Rejects all tracked changes in the Word document, recording an Undo snapshot.
  /// @return True when at least one change was rejected.
  bool RejectAllTrackedChanges() const;

  /// @brief Inserts a DrawingML vector shape block after the selected Word block.
  /// @param preset Preset geometry name ("rect", "roundRect", "ellipse", "triangle", "diamond", "rightArrow", "star5", "callout", "line").
  /// @param text Optional centered label text inside the shape.
  /// @param width_pt Shape width in typographic points.
  /// @param height_pt Shape height in typographic points.
  /// @param fill_rgb Six-digit RGB fill hex without '#'.
  /// @param stroke_rgb Six-digit RGB stroke hex without '#'.
  /// @return Zero-based block index of the inserted shape, or std::nullopt outside Word.
  std::optional<std::size_t> InsertShape(std::string preset, std::string text = {},
                                         double width_pt = 180.0, double height_pt = 72.0,
                                         std::string fill_rgb = "DBEAFE",
                                         std::string stroke_rgb = "2563EB") const;

  /// @brief Updates geometry, colors, or label text of an existing Word shape block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param shape Updated WordShape definition.
  /// @return True when the shape block existed and was updated.
  bool EditShape(std::size_t block_index, WordShape shape) const;

  /// @brief Configures text wrapping and floating offsets on an existing Word shape block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param wrap Wrapping / floating anchor mode.
  /// @param offset_x_pt Horizontal floating offset in points.
  /// @param offset_y_pt Vertical floating offset in points.
  /// @return True when the shape block existed and was updated.
  bool SetShapeWrap(std::size_t block_index, ImageWrapMode wrap, double offset_x_pt = 0.0,
                    double offset_y_pt = 0.0) const;

  /// @brief Inserts an interactive Word Content Control (checkbox, dropdown, date picker, or text field).
  /// @param control Content control definition.
  /// @return Zero-based block index of the inserted control, or std::nullopt outside Word.
  std::optional<std::size_t> InsertContentControl(WordContentControl control) const;

  /// @brief Toggles the checked state of a CheckBox Content Control block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @return True when the checkbox state was toggled.
  bool ToggleContentControlCheck(std::size_t block_index) const;

  /// @brief Updates the text, selected dropdown item, or date value of a Content Control block.
  /// @param block_index Zero-based index in WordDocument::blocks.
  /// @param value New UTF-8 value.
  /// @return True when the control existed and was updated.
  bool SetContentControlValue(std::size_t block_index, std::string value) const;

  /// @brief Creates or updates a named Word paragraph style and propagates it to matching paragraphs.
  /// @param style_def Style definition (style_id, font, size, color, alignment, spacing).
  /// @return True when the style was registered and applied.
  bool UpdateWordStyle(WordStyleDef style_def) const;

  /// @brief Inserts an auto-numbered caption paragraph (for example, "Figure 1: ...") with a cross-reference bookmark.
  /// @param label Sequence label such as "Figure" or "Table".
  /// @param description Descriptive text appended after the number.
  /// @return Zero-based block index of the inserted caption, or std::nullopt outside Word.
  std::optional<std::size_t> InsertCaption(std::string label, std::string description) const;

  /// @brief Inserts a dynamic cross-reference paragraph targeting a caption bookmark (for example, "_Ref_Figure_1").
  /// @param target_bookmark Bookmark anchor name to reference.
  /// @param display_prefix Optional leading text such as "See ".
  /// @return Zero-based block index of the inserted cross-reference, or std::nullopt on failure.
  std::optional<std::size_t> InsertCrossReference(std::string target_bookmark,
                                                  std::string display_prefix = "See ") const;

  /// @brief Renumbers all captions by label and refreshes all cross-reference labels across the document.
  /// @return Number of caption/cross-reference blocks updated.
  std::size_t UpdateCrossReferences() const;

  /// @brief Inserts a Mail Merge field run («field_name») into the selected Word paragraph.
  /// @param field_name Merge field identifier (for example, "CustomerName").
  /// @return True when inserted.
  bool InsertMergeField(std::string field_name) const;

  /// @brief Inserts a dynamic Word field run ("DATE", "TITLE", "AUTHOR", or "NUMWORDS") into the selected paragraph.
  /// @param field_code Field code name.
  /// @return True when inserted.
  bool InsertDynamicField(std::string field_code) const;

  /// @brief Refreshes all TOC blocks, captions, cross-references, and dynamic field runs across the Word document.
  /// @return Number of fields/blocks updated.
  std::size_t UpdateAllFields() const;

  /// @brief Extracts all unique Mail Merge field names from MERGEFIELD runs, «Field», and {{Field}} placeholders.
  /// @param template_doc Word template document.
  /// @return Unique field names in order of first appearance.
  static std::vector<std::string> ExtractMergeFields(const OfficeDocument& template_doc);

  /// @brief Executes a Mail Merge against a Word template, returning one independent document per data record.
  /// Substitutes MERGEFIELD runs, «Field», and {{Field}} tokens across body paragraphs, tables, headers/footers,
  /// content controls, and footnotes/endnotes while preserving run styling.
  /// @param template_doc Word template document.
  /// @param records Key-value data rows for each recipient/record.
  /// @return Merged Word documents, one per record.
  static std::vector<OfficeDocument> MailMerge(
      const OfficeDocument& template_doc,
      const std::vector<std::unordered_map<std::string, std::string>>& records);

  /// @brief Executes a Mail Merge and combines all records into a single multi-page Word document separated by page breaks.
  /// @param template_doc Word template document.
  /// @param records Key-value data rows.
  /// @return Single combined Word document ready for batch saving, printing, or PDF export.
  static OfficeDocument MailMergeCombined(
      const OfficeDocument& template_doc,
      const std::vector<std::unordered_map<std::string, std::string>>& records);

  /// @brief Parses an RFC 4180 CSV dataset (header row = field names) and executes MailMerge against template_doc.
  /// @param template_doc Word template document.
  /// @param csv_text UTF-8 CSV text with column headers in row 1.
  /// @return Merged Word documents, one per CSV data row.
  static std::vector<OfficeDocument> MailMergeFromCsv(const OfficeDocument& template_doc, std::string_view csv_text);

  /// @brief Compares two Word documents using the Myers O(ND) diff algorithm (dtl) and returns a redline document
  /// containing tracked insertions and deletions.
  /// @param base_doc Original baseline Word document.
  /// @param revised_doc Revised Word document.
  /// @param author Author name recorded on generated tracked changes.
  /// @return Redline OfficeDocument with inline tracked runs and WordDocument::tracked_changes populated.
  static OfficeDocument CompareDocuments(const OfficeDocument& base_doc, const OfficeDocument& revised_doc,
                                         std::string author = "Compare");

  /// @brief Returns whether the Word editor is currently split into dual independent scrolled panes.
  /// @return True when split-window view is enabled.
  bool SplitView() const;

  /// @brief Enables or disables split-window view for the Word editor.
  /// @param enabled True to display two independent scrollable panes of the same Word document.
  void SetSplitView(bool enabled) const;

private:
  friend class OfficeController;

  explicit WordController(std::shared_ptr<internal::ControllerImpl> impl) : impl_(std::move(impl)) {}

  std::shared_ptr<internal::ControllerImpl> impl_;
};

} // namespace huxerui::office
