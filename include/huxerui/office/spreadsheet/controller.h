#pragma once

/// @file
/// @brief Spreadsheet selections, editing, formatting, filtering and chart commands.
///
/// Include <huxerui/office/spreadsheet/controller.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Operations apply to the active worksheet unless a sheet index is supplied.

#include <memory>
#include <utility>

#include <huxerui/office/spreadsheet/model.h>

namespace huxerui::office {

namespace internal {
struct ControllerImpl;
} // namespace internal

/// @brief How the clipboard is applied to the active selection.
enum class PasteMode : std::uint8_t {
  /// Paste evaluated display values without formulas.
  Values,
  /// Paste formulas (with relative reference adjustment) and literals.
  Formulas,
  /// Apply cell formatting previously copied within the session.
  Format,
  /// Swap rows and columns when pasting the copied range or TSV clipboard text.
  Transpose,
};

/// @brief Borders applied to a worksheet selection.
enum class CellBorderPreset : std::uint8_t {
  /// Clear borders.
  None,
  /// Draw all four sides of every cell.
  All,
  /// Draw only the perimeter of the selection.
  Outer,
  /// Draw the lower edge of the selection.
  Bottom,
};

/// @brief Bundled cell formatting styles.
enum class CellStylePreset : std::uint8_t {
  /// Reset the preset formatting.
  Normal,
  /// Green accent for positive results.
  Good,
  /// Red accent for negative results.
  Bad,
  /// Yellow accent for neutral results.
  Neutral,
  /// Emphasized blue text.
  Accent,
  /// Emphasized totals.
  Total,
  /// High-contrast heading cells.
  Heading,
};

/// @brief Display format for numeric cells in the active selection.
enum class NumberFormatPreset : std::uint8_t {
  /// General numeric display.
  General,
  /// Dollar amounts with two decimals.
  Currency,
  /// Yuan amounts with two decimals.
  Cny,
  /// Percentage with one decimal.
  Percent,
  /// Grouped integers.
  Comma,
  /// Two decimal places.
  Fixed2,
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

/// @brief Spreadsheet commands on a shared Office session.
/// Index-producing edits return a zero-based index on success and std::nullopt on failure.
/// Commands operate on the current document, including after OfficeController::Load().
/// Invoke mutations on the application thread when bound to a view.
/// @code{.cpp}
/// using namespace huxerui::office;
/// OfficeController session(OfficeDocument::CreateWorkbook());
/// auto sheet = session.Spreadsheet();
/// sheet.EditCell(1, 1, "100");
/// sheet.AutoFill("A1", "A1:A4");
/// sheet.SelectRange({{1, 1}, {4, 1}});
/// sheet.FormatNumber(NumberFormatPreset::Currency);
/// @endcode
class SpreadsheetController final {
public:
  /// @brief Returns the 0-based active worksheet index.
  /// @return Zero-based position in Workbook::sheets.
  std::size_t ActiveSheetIndex() const;

  /// @brief Switches the active worksheet and resets cell selection to A1.
  /// @param sheet_index 0-based worksheet index.
  void SetActiveSheet(std::size_t sheet_index) const;

  /// @brief Returns the active cell or range selection.
  /// @return The anchor and focus cells in selection order.
  CellSelection ActiveCellSelection() const;

  /// @brief Selects a single cell by 1-based coordinates.
  /// @param row One-based worksheet row.
  /// @param col One-based worksheet column.
  void SelectCell(std::uint32_t row, std::uint32_t col) const;

  /// @brief Parses an A1 cell or range address (for example, "C12" or "B2:D5") and selects it.
  /// @param a1_or_range A cell, an inclusive range such as "B2:D5", or a defined name.
  /// @return True if the address resolved to a cell or range.
  bool SelectCellByAddress(std::string_view a1_or_range) const;

  /// @brief Sets or clears (when comment_text is empty) a review comment on the active anchor cell.
  /// @param author Display name of the comment author.
  /// @param comment_text Comment body, or an empty string to clear the comment.
  /// @return True if the comment was updated or cleared.
  bool SetActiveCellComment(std::string author, std::string comment_text) const;

  /// @brief Pastes clipboard content into the active spreadsheet selection using mode.
  /// @param clipboard_text Tab-separated cell text with newlines between rows. Optional when pasting internal session copy.
  /// @param mode How to interpret the pasted content.
  /// @return True if the requested content or style could be pasted.
  bool PasteSpecial(std::string_view clipboard_text, PasteMode mode) const;

  /// @brief Imports UTF-8 CSV or TSV text into a new worksheet (or replaces the active sheet if empty) and activates it.
  /// @param csv_text Raw UTF-8 CSV or TSV text.
  /// @param options Delimiter, sheet name, trimming, and formula options.
  /// @return Zero-based index of the imported worksheet, or std::nullopt outside a workbook.
  std::optional<std::size_t> ImportCsv(std::string_view csv_text, CsvImportOptions options = {}) const;

  /// @brief Selects a rectangular range by 1-based inclusive coordinates.
  /// @param range One-based anchor and focus cells, both inclusive.
  void SelectRange(CellRange range) const;

  /// @brief Moves the active cell selection by (d_row, d_col), clamped to >= 1.
  /// @param d_row Signed vertical offset in rows.
  /// @param d_col Signed horizontal offset in columns.
  void MoveCellSelection(int d_row, int d_col) const;

  /// @brief Returns formula-bar text ("=FORMULA" or display text) for the anchor cell.
  /// @return Editable formula or cell text. Empty for a blank or unavailable cell.
  std::string ActiveFormulaBarText() const;

  /// @brief Computes SUM, AVERAGE, MIN, MAX, and COUNT across the active selection.
  /// @return Summary of numeric and populated cells in the selected range.
  SelectionMetrics ActiveSelectionMetrics() const;

  /// @brief Returns whether cell gridlines are visible in SpreadsheetGridView.
  /// @return True when worksheet gridlines are visible.
  bool ShowGridLines() const;

  /// @brief Toggles cell gridline visibility.
  /// @param show True to show the control, false to hide it.
  void SetShowGridLines(bool show) const;

  /// @brief Returns whether the top formula bar is visible in Spreadsheet views.
  /// @return True when the formula bar is enabled.
  bool ShowFormulaBar() const;

  /// @brief Toggles top formula bar visibility.
  /// @param show True to show the control, false to hide it.
  void SetShowFormulaBar(bool show) const;

  /// @brief Returns whether spreadsheet cells display raw formulas instead of evaluated values.
  /// @return True when formulas are shown in place of their values.
  bool ShowFormulas() const;

  /// @brief Toggles displaying raw formulas inside spreadsheet grid cells.
  /// @param show Show formulas in place of calculated values.
  void SetShowFormulas(bool show) const;

  /// @brief Returns whether the first row of the active worksheet is frozen.
  /// @return True if the first row is frozen.
  bool IsTopRowFrozen() const;

  /// @brief Toggles freezing the first row of the active worksheet.
  /// @return True if the active sheet exists and its freeze setting was toggled.
  bool ToggleFreezeTopRow() const;

  /// @brief Returns whether the first column of the active worksheet is frozen.
  /// @return True if the first column is frozen.
  bool IsFirstColumnFrozen() const;

  /// @brief Toggles freezing the first column of the active worksheet.
  /// @return True if the active sheet exists and its freeze setting was toggled.
  bool ToggleFreezeFirstColumn() const;

  /// @brief Freezes all rows above and columns left of the active anchor cell (or unfreezes if already frozen there).
  /// @return True if the active sheet freeze panes were updated.
  bool FreezeAtActiveCell() const;

  /// @brief Clears all frozen rows and columns on the active worksheet.
  /// @return True if frozen panes were cleared.
  bool UnfreezePanes() const;

  /// @brief Auto-fills target range from source range with arithmetic series, suffix patterns, or shifted formulas.
  /// @param source Source cells whose values or formulas supply the fill pattern.
  /// @param destination Inclusive range to fill on the active worksheet.
  /// @return True when a fill was applied. Invalid addresses and identical ranges return false.
  bool AutoFill(CellRange source, CellRange destination) const;

  /// @brief Fills an A1 range from another range on the active worksheet.
  /// @param source Source cell or range in A1 notation.
  /// @param destination Destination cell or range in A1 notation.
  /// @return True when a fill was applied. Invalid addresses and identical ranges return false.
  bool AutoFill(std::string_view source, std::string_view destination) const;

  /// @brief Resizes a worksheet column width in logical pixels (clamped 36..480).
  /// @param col One-based worksheet column.
  /// @param width_pt Column width in logical pixels.
  /// @return True if the column width was set. Column zero is invalid.
  bool ResizeSheetColumn(std::uint32_t col, double width_pt) const;

  /// @brief Resizes a worksheet row height in logical pixels (clamped 18..240).
  /// @param row One-based worksheet row.
  /// @param height_pt Row height in logical pixels.
  /// @return True if the row height was set. Row zero is invalid.
  bool ResizeSheetRow(std::uint32_t row, double height_pt) const;

  /// @brief Auto-fits a worksheet column width to its widest cell display text.
  /// @param col One-based worksheet column.
  /// @return True if the column width was set. Column zero is invalid.
  bool AutoFitSheetColumn(std::uint32_t col) const;

  /// @brief Auto-fits a worksheet row height to its wrapped or multiline cell content.
  /// @param row One-based worksheet row.
  /// @return True if the row height was set. Row zero is invalid.
  bool AutoFitSheetRow(std::uint32_t row) const;

  /// @brief Splits delimited text in the active selection's column across adjacent columns to the right.
  /// @param delimiter Text that separates adjacent output fields.
  /// @return Number of rows that were split.
  std::size_t SplitSelectionTextToColumns(std::string_view delimiter) const;

  /// @brief Attaches a dropdown list validation rule to the active selection (empty list clears overlapping rules).
  /// @param allowed_values Values to allow. Pass an empty list to clear the restriction.
  /// @return True if the validation settings were applied to the active sheet.
  bool SetSelectionDataValidation(std::vector<std::string> allowed_values) const;

  /// @brief Returns allowed dropdown values for (row, col), or empty when unconstrained.
  /// @param row One-based worksheet row.
  /// @param col One-based worksheet column.
  /// @return Allowed values in dropdown order, or an empty vector for an unrestricted cell.
  std::vector<std::string> CellValidationOptions(std::uint32_t row, std::uint32_t col) const;

  /// @brief Checks whether candidate input satisfies any DataValidationRule covering (row, col).
  /// Empty inputs and formula inputs starting with '=' are always permitted.
  /// @param row One-based worksheet row.
  /// @param col One-based worksheet column.
  /// @param input Candidate cell text.
  /// @return True when valid or unconstrained; false when rejected by a list validation rule.
  bool ValidateCellValue(std::uint32_t row, std::uint32_t col, std::string_view input) const;

  /// @brief Defines or updates a named range in Workbook::defined_names.
  /// @param name Workbook name to create or replace.
  /// @param reference Worksheet reference stored for the defined name.
  /// @return True if a workbook was loaded and both the name and reference were nonempty.
  bool DefineNamedRange(std::string name, std::string reference) const;

  /// @brief Removes a defined name from Workbook::defined_names.
  /// @param name Workbook name to remove.
  /// @return True when a matching name was removed.
  bool RemoveNamedRange(std::string_view name) const;

  /// @brief Sets the print area of the active worksheet (empty clears it).
  /// @param a1_range A single rectangular A1 range or cell. Absolute references are accepted.
  /// @return False if the sheet is unavailable or the range is invalid or outside the Excel grid.
  bool SetActiveSheetPrintArea(std::string a1_range) const;

  /// @brief Returns whether the active selection overlaps a merged cell range.
  /// @return True if the selection intersects a merged range.
  bool IsActiveSelectionMerged() const;

  /// @brief Merges & centers the active multi-cell selection, or unmerges overlapping merged ranges.
  /// @return True after merging or unmerging. A single unmerged cell returns false.
  bool ToggleMergeAndCenterSelection() const;

  /// @brief Sets cell borders on the active selection.
  /// @param preset Preset to apply to the selection.
  /// @param border_rgb Optional RGB hex color for the selected borders.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetBorders(CellBorderPreset preset, std::string border_rgb = {}) const;

  /// @brief Sets cell borders on the active selection with an explicit line style (thin, medium, thick, dashed, double).
  /// @param preset Preset specifying which edges receive borders.
  /// @param style Line style to apply to the enabled edges.
  /// @param border_rgb Optional RGB hex color for the selected borders.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetBorderStyle(CellBorderPreset preset, CellBorderStyle style, std::string border_rgb = {}) const;

  /// @brief Sets diagonal borders on all cells in the active selection.
  /// @param diag_down Line style for the top-left to bottom-right diagonal.
  /// @param diag_up Line style for the bottom-left to top-right diagonal.
  /// @param border_rgb Optional RGB hex color for the diagonal borders.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetDiagonalBorders(CellBorderStyle diag_down, CellBorderStyle diag_up, std::string border_rgb = {}) const;

  /// @brief Assigns inline multi-style rich-text runs to the active anchor cell and updates its plain text.
  /// @param runs Styled text runs concatenated to form the cell display string.
  /// @return True if the active cell was updated.
  bool SetActiveCellRichRuns(std::vector<OfficeRun> runs) const;

  /// @brief Sets text rotation angle on the active selection (-90..90 degrees, or 255 for vertical stacked text).
  /// @param degrees Rotation angle in degrees.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellTextRotation(int degrees) const;

  /// @brief Sets horizontal text indentation level (0..15) on the active selection.
  /// @param level Indentation level clamped to [0, 15].
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellIndent(std::uint8_t level) const;

  /// @brief Adjusts horizontal text indentation level on the active selection by delta (clamped to [0, 15]).
  /// @param delta Signed indentation step (+1 or -1).
  /// @return True if the selected cells were formatted on the active sheet.
  bool AdjustActiveCellIndent(int delta) const;

  /// @brief Toggles shrink-to-fit text scaling on the active selection.
  /// @return True if the selected cells were formatted on the active sheet.
  bool ToggleActiveCellShrinkToFit() const;

  /// @brief Sets vertical text alignment on all cells in the active selection.
  /// @param valign Vertical position of the cell contents.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellVerticalAlign(TableVerticalAlign valign) const;

  /// @brief Increases (+1) or decreases (-1) displayed decimal places on numeric cells in the active selection.
  /// @param delta Signed change in the number of displayed decimals.
  /// @return True if a nonzero change was applied to the number format.
  bool AdjustActiveCellDecimals(int delta) const;

  /// @brief Returns whether header AutoFilter dropdowns are enabled on the active worksheet.
  /// @return True when the active sheet has an AutoFilter range.
  bool IsAutoFilterEnabled() const;

  /// @brief Toggles AutoFilter on Row 1 of the active worksheet (clears active row filters when disabled).
  /// @return True if the active sheet was available and filtering was toggled.
  bool ToggleAutoFilter() const;

  /// @brief Filters rows >= 2 on the active worksheet by allowed display values for a column (empty clears filter).
  /// @param col One-based worksheet column.
  /// @param allowed_values Values to allow. Pass an empty list to clear the restriction.
  /// @return True if an active sheet exists and the column number is positive.
  bool ApplyColumnFilter(std::uint32_t col, std::vector<std::string> allowed_values) const;

  /// @brief Collects sorted distinct display values in rows >= 2 for the given 1-based column.
  /// @param col One-based worksheet column.
  /// @return Unique filter choices for the requested column.
  std::vector<std::string> DistinctColumnValues(std::uint32_t col) const;

  /// @brief Adds a conditional formatting rule covering the active selection.
  /// @param kind Rule used to determine which cells to highlight.
  /// @param threshold Numeric comparison value for rules that use one.
  /// @param fill_rgb Fill color as six RGB hex digits.
  /// @param text_rgb Foreground color as six RGB hex digits.
  /// @return True if the rule was added to the active sheet.
  bool AddConditionalFormatRule(ConditionalRuleKind kind, double threshold = 0.0,
                                std::string fill_rgb = {}, std::string text_rgb = {}) const;

  /// @brief Clears all conditional formatting rules on the active worksheet.
  /// @return True if the sheet contained rules to remove.
  bool ClearConditionalFormatRules() const;

  /// @brief Sets or clears the six-digit RGB hex tab color on the active worksheet.
  /// @param rgb RGB hex color, or an empty string to clear the override.
  /// @return True if the active workbook accepted the change.
  bool SetActiveSheetTabColor(std::string rgb) const;

  /// @brief Edits a cell on the active worksheet, recalculates formulas, and records an Undo snapshot.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @param input Plain literal or "=FORMULA" text.
  /// @return True when the cell was updated.
  bool EditCell(std::uint32_t row, std::uint32_t col, std::string_view input) const;

  /// @brief Commits formula-bar input into the currently selected anchor cell.
  /// @param input Literal cell text or a formula starting with '='.
  /// @return True when the active cell accepted the input. A formula error is stored in the cell.
  bool CommitFormulaBar(std::string_view input) const;

  /// @brief Toggles bold styling on all cells in the active spreadsheet selection.
  /// @return True if the selected cells were formatted on the active sheet.
  bool ToggleActiveCellBold() const;

  /// @brief Toggles italic styling on all cells in the active spreadsheet selection.
  /// @return True if the selected cells were formatted on the active sheet.
  bool ToggleActiveCellItalic() const;

  /// @brief Toggles underline styling on all cells in the active spreadsheet selection.
  /// @return True if the selected cells were formatted on the active sheet.
  bool ToggleActiveCellUnderline() const;

  /// @brief Sets font family override on all cells in the active spreadsheet selection.
  /// @param family Font family name.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellFontFamily(std::string family) const;

  /// @brief Sets font size override in points on all cells in the active spreadsheet selection.
  /// @param size_pt Requested font size in points.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellFontSize(double size_pt) const;

  /// @brief Sets the background fill RGB hex (or empty to clear) on the active spreadsheet selection.
  /// @param fill_rgb Fill color as six RGB hex digits.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellFillColor(std::string fill_rgb) const;

  /// @brief Sets the text RGB hex (or empty to reset) on the active spreadsheet selection.
  /// @param text_rgb Foreground color as six RGB hex digits.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellTextColor(std::string text_rgb) const;

  /// @brief Sets horizontal alignment on the active spreadsheet selection.
  /// @param align Horizontal alignment.
  /// @return True if the selected cells were formatted on the active sheet.
  bool SetActiveCellAlign(ParagraphAlign align) const;

  /// @brief Toggles text wrapping on the active spreadsheet selection.
  /// @return True if the selected cells were formatted on the active sheet.
  bool ToggleActiveCellWrapText() const;

  /// @brief Applies a named Office cell style to the selection.
  /// @param preset Preset to apply to the selection.
  /// @return True if the selected cells were formatted on the active sheet.
  bool ApplyStyle(CellStylePreset preset) const;

  /// @brief Applies a preset number format to the selection.
  /// @param preset Preset to apply to the selection.
  /// @return True if the selected cells were formatted on the active sheet.
  bool FormatNumber(NumberFormatPreset preset) const;

  /// @brief Appends a new worksheet and activates it, recording an Undo snapshot.
  /// @param name Worksheet name, or an empty string to generate one.
  /// @return Zero-based index of the new sheet, or std::nullopt outside a workbook.
  std::optional<std::size_t> AddSheet(std::string name) const;

  /// @brief Duplicates the active worksheet and activates the copy.
  /// @return Zero-based index of the copy, or std::nullopt without an active sheet.
  std::optional<std::size_t> DuplicateActiveSheet() const;

  /// @brief Deletes the active worksheet when more than one sheet exists.
  /// @return True if the sheet was removed. The last sheet cannot be deleted.
  bool DeleteActiveSheet() const;

  /// @brief Renames the active worksheet tab, recording an Undo snapshot.
  /// @param new_name New worksheet name.
  /// @return True if an active sheet was renamed. An empty name is rejected.
  bool RenameActiveSheet(std::string new_name) const;

  /// @brief Moves a worksheet tab from from_index to to_index (0-based), updating the active sheet index.
  /// @param from_index Source 0-based worksheet index.
  /// @param to_index Destination 0-based worksheet index.
  /// @return True if both indices were valid and distinct.
  bool MoveSheet(std::size_t from_index, std::size_t to_index) const;

  /// @brief Inserts a blank row at the active anchor row, recording an Undo snapshot.
  /// @return True if the requested operation was applied to the active worksheet.
  bool InsertRowAtSelection() const;

  /// @brief Deletes the active anchor row and shifts rows below up by one.
  /// @return True if the requested operation was applied to the active worksheet.
  bool DeleteRowAtSelection() const;

  /// @brief Inserts a blank column at the active anchor column and shifts cells right by one.
  /// @return True if the requested operation was applied to the active worksheet.
  bool InsertColumnAtSelection() const;

  /// @brief Deletes the active anchor column and shifts cells left by one.
  /// @return True if the requested operation was applied to the active worksheet.
  bool DeleteColumnAtSelection() const;

  /// @brief Removes duplicate data rows below row 1 in the active worksheet.
  /// @return Number of duplicate rows removed.
  std::size_t RemoveDuplicateRows() const;

  /// @brief Creates an embedded worksheet chart from the active selection or leading numeric columns.
  /// @param kind Chart family to display.
  /// @return True if a chart was added to the active sheet.
  bool InsertChartFromSelection(ChartKind kind) const;

  /// @brief Removes an embedded chart from the active worksheet by 0-based index.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @return True if the chart was found on the active sheet and removed.
  bool RemoveSheetChart(std::size_t chart_index) const;

  /// @brief Repositions a floating embedded chart on the active worksheet canvas.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param x_pt Horizontal chart position in points.
  /// @param y_pt Vertical chart position in points.
  /// @return True if the chart exists on the active sheet and was updated.
  bool MoveSheetChart(std::size_t chart_index, double x_pt, double y_pt) const;

  /// @brief Resizes a floating embedded chart on the active worksheet canvas.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param width_pt Requested width in points.
  /// @param height_pt Requested height in points.
  /// @return True if the chart exists on the active sheet and was updated.
  bool ResizeSheetChart(std::size_t chart_index, double width_pt, double height_pt) const;

  /// @brief Updates title, kind, source range, categories, and values of an embedded worksheet chart.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param title UTF-8 title to display.
  /// @param kind Chart family to display.
  /// @param source_range Worksheet range in A1 notation.
  /// @param categories Category labels in display order.
  /// @param values Primary series values in category order.
  /// @return True if the chart exists on the active sheet and was updated.
  bool EditSheetChart(std::size_t chart_index, std::string title, ChartKind kind, std::string source_range,
                      std::vector<std::string> categories, std::vector<double> values) const;

  /// @brief Re-reads categories and numeric values for an embedded worksheet chart from an A1 cell range.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param range_ref A1 range to read, or an empty string to reuse the chart source.
  /// @return True if the source range resolved and supplied numeric chart data.
  bool RefreshSheetChartFromRange(std::size_t chart_index, std::string_view range_ref) const;

  /// @brief Changes the chart kind (Bar, Line, Pie) of an embedded worksheet chart.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param kind Chart family to display.
  /// @return True if the chart exists on the active sheet and was updated.
  bool SetSheetChartKind(std::size_t chart_index, ChartKind kind) const;

  /// @brief Updates data-label and legend visibility on an embedded worksheet chart.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param show_data_labels Show values next to the plotted points.
  /// @param show_legend Show the series legend.
  /// @return True if the chart exists on the active sheet and was updated.
  bool SetSheetChartDisplayOptions(std::size_t chart_index, bool show_data_labels, bool show_legend) const;

  /// @brief Enables or disables the linear regression trendline on an embedded worksheet chart.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param show_trendline True to render an OLS linear trendline overlay.
  /// @return True if the chart exists on the active sheet and was updated.
  bool SetSheetChartTrendline(std::size_t chart_index, bool show_trendline) const;

  /// @brief Appends an additional numeric series to an embedded worksheet chart.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param series Additional series to append to the chart.
  /// @return True if the chart exists and the new series contains values.
  bool AddSheetChartSeries(std::size_t chart_index, ChartSeries series) const;

  /// @brief Configures an extra series' per-series chart kind override and secondary-axis assignment for combo charts.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param extra_series_index Zero-based index in OfficeChart::extra_series.
  /// @param kind_override Optional per-series visualization kind (std::nullopt inherits default).
  /// @param secondary_axis True to bind the series to the right-side secondary value axis.
  /// @return True if the chart and extra series exist and were updated.
  bool SetSheetChartSeriesConfig(std::size_t chart_index, std::size_t extra_series_index,
                                 std::optional<ChartKind> kind_override, bool secondary_axis) const;

  /// @brief Sets optional primary (left) and secondary (right) value-axis titles on an embedded worksheet chart.
  /// @param chart_index Zero-based index in the active sheet's chart list.
  /// @param primary_title Primary vertical axis title (empty clears it).
  /// @param secondary_title Secondary vertical axis title (empty clears it).
  /// @return True if the chart exists on the active sheet and was updated.
  bool SetSheetChartAxisTitles(std::size_t chart_index, std::string primary_title,
                               std::string secondary_title) const;

  /// @brief Sorts rows below row 1 in the active worksheet by the active anchor column.
  /// @param ascending True for ascending order, false for descending order.
  /// @return True if the requested operation was applied to the active worksheet.
  bool SortActiveSheetByColumn(bool ascending) const;

  /// @brief Sorts rows below row 1 by primary and secondary 1-based columns.
  /// @param primary_col One-based column for the first sort key.
  /// @param primary_asc Sort the primary key in ascending order when true.
  /// @param secondary_col One-based column used to break ties.
  /// @param secondary_asc Sort the secondary key in ascending order when true.
  /// @return True if the requested operation was applied to the active worksheet.
  bool SortActiveSheetMultiColumn(std::uint32_t primary_col, bool primary_asc,
                                  std::uint32_t secondary_col, bool secondary_asc) const;

  /// @brief Hides the rows intersecting the active selection.
  /// @return True if the requested operation was applied to the active worksheet.
  bool HideActiveRow() const;

  /// @brief Unhides all hidden rows in the active worksheet.
  /// @return True if the requested operation was applied to the active worksheet.
  bool UnhideAllRows() const;

  /// @brief Hides the columns intersecting the active selection.
  /// @return True if the requested operation was applied to the active worksheet.
  bool HideActiveColumn() const;

  /// @brief Unhides all hidden columns in the active worksheet.
  /// @return True if at least one hidden column was restored.
  bool UnhideAllColumns() const;

  /// @brief Updates active formula-bar draft state for click-to-insert cell reference picking.
  /// @param active True while the formula bar accepts cell references.
  /// @param draft Current formula input, including the leading '='.
  void SetFormulaEditingDraft(bool active, std::string draft) const;

  /// @brief Returns true when clicking a grid cell should append its A1 reference to the active formula draft.
  /// @return True when clicking a cell inserts a reference in the current draft.
  bool IsFormulaReferencePickActive() const;

  /// @brief Returns the active formula-bar draft string when editing a formula.
  /// @return Pending formula input before it is committed.
  std::string ActiveFormulaDraft() const;

  /// @brief Appends a cell or range reference (for example, "B2" or "B2:B4") into the active formula draft.
  /// @param ref A1 reference to append to the pending formula.
  /// @return True if reference picking is active and a nonempty reference was appended.
  bool AppendFormulaReference(std::string_view ref) const;

  /// @brief Clears the value and formula of the active anchor cell, recording an Undo snapshot.
  /// @return True if the active worksheet accepted the command for this selection.
  bool ClearActiveCell() const;

  /// @brief Inserts a "=SUM(...)" formula summing numeric cells directly above the active anchor cell.
  /// @return True if the active worksheet accepted the command for this selection.
  bool AutoSumActiveCell() const;

  /// @brief Inserts "=FN(top:above)" at the active anchor cell.
  /// @param fn_name Spreadsheet function name, such as "SUM" or "AVERAGE".
  /// @return True if the active worksheet accepted the command for this selection.
  bool InsertFunctionAtActiveCell(std::string_view fn_name) const;

  /// @brief Increments the outline grouping level (up to 7) on rows [start_row, end_row].
  /// @param start_row Inclusive 1-based start row.
  /// @param end_row Inclusive 1-based end row.
  /// @return True when rows were grouped.
  bool GroupRows(std::uint32_t start_row, std::uint32_t end_row) const;

  /// @brief Decrements the outline grouping level on rows [start_row, end_row].
  /// @param start_row Inclusive 1-based start row.
  /// @param end_row Inclusive 1-based end row.
  /// @return True when at least one row outline level changed.
  bool UngroupRows(std::uint32_t start_row, std::uint32_t end_row) const;

  /// @brief Toggles collapsed/hidden visibility for grouped rows in [start_row, end_row].
  /// @param start_row Inclusive 1-based start row.
  /// @param end_row Inclusive 1-based end row.
  /// @return True when visibility was toggled.
  bool ToggleRowGroupCollapsed(std::uint32_t start_row, std::uint32_t end_row) const;

  /// @brief Increments the outline grouping level (up to 7) on columns [start_col, end_col].
  /// @param start_col Inclusive 1-based start column.
  /// @param end_col Inclusive 1-based end column.
  /// @return True when columns were grouped.
  bool GroupColumns(std::uint32_t start_col, std::uint32_t end_col) const;

  /// @brief Decrements the outline grouping level on columns [start_col, end_col].
  /// @param start_col Inclusive 1-based start column.
  /// @param end_col Inclusive 1-based end column.
  /// @return True when at least one column outline level changed.
  bool UngroupColumns(std::uint32_t start_col, std::uint32_t end_col) const;

  /// @brief Toggles collapsed/hidden visibility for grouped columns in [start_col, end_col].
  /// @param start_col Inclusive 1-based start column.
  /// @param end_col Inclusive 1-based end column.
  /// @return True when visibility was toggled.
  bool ToggleColGroupCollapsed(std::uint32_t start_col, std::uint32_t end_col) const;

  /// @brief Enables worksheet protection on the active sheet with an optional SHA-256 hashed password.
  /// @param password Optional UTF-8 protection password (empty enables passwordless protection).
  /// @param allow_sort Allow sorting while protected.
  /// @param allow_filter Allow AutoFilter interaction while protected.
  /// @return True when protection was enabled.
  bool ProtectActiveSheet(std::string password = {}, bool allow_sort = false, bool allow_filter = false) const;

  /// @brief Disables worksheet protection on the active sheet after verifying any configured password.
  /// @param password Password supplied to unlock protection (must match when a password was set).
  /// @return True when protection was removed; false on password mismatch or no active sheet.
  bool UnprotectActiveSheet(std::string password = {}) const;

  /// @brief Returns whether the active worksheet currently has protection enabled.
  /// @return True when worksheet protection is active.
  bool IsActiveSheetProtected() const;

  /// @brief Sets the locked and formula_hidden flags on all cells in the active selection.
  /// @param locked Lock cells against edits when sheet protection is active.
  /// @param formula_hidden Hide cell formulas in the formula bar when sheet protection is active.
  /// @return True when cell protection flags were updated.
  bool SetActiveCellLocked(bool locked, bool formula_hidden = false) const;

  /// @brief Adds an in-cell sparkline binding a data range to a target cell on the active worksheet.
  /// @param kind Line, Column, or WinLoss visualization.
  /// @param data_range A1 range containing source numeric values (for example, "B2:E2").
  /// @param target_cell Destination A1 cell coordinate (for example, "F2").
  /// @param color_rgb Optional six-digit RGB hex color without '#'.
  /// @return True when the sparkline was added.
  bool AddSparkline(SparklineKind kind, std::string data_range, std::string target_cell,
                    std::string color_rgb = "2563EB") const;

  /// @brief Removes all in-cell sparklines from the active worksheet.
  /// @return True when at least one sparkline was removed.
  bool ClearSparklines() const;

  /// @brief Configures repeating print title rows and/or columns (_xlnm.Print_Titles) on the active sheet.
  /// @param repeat_rows Row range to repeat at the top of printed pages (for example, "1:2"), or empty to clear.
  /// @param repeat_cols Column range to repeat at the left of printed pages (for example, "A:A"), or empty to clear.
  /// @return True when print titles were updated.
  bool SetPrintTitles(std::string repeat_rows, std::string repeat_cols = {}) const;

  /// @brief Adds a custom formula conditional formatting rule covering the active selection.
  /// @param formula_expr Formula condition (for example, "=A1>100" or ">50").
  /// @param fill_rgb Fill color as six RGB hex digits.
  /// @param text_rgb Foreground color as six RGB hex digits.
  /// @param bold Bold font emphasis for matching cells.
  /// @return True when the rule was added.
  bool AddFormulaConditionalRule(std::string formula_expr, std::string fill_rgb = "DCFCE7",
                                 std::string text_rgb = "166534", bool bold = false) const;

  /// @brief Adds or replaces a full-featured DataValidationRule on the active worksheet.
  /// @param rule Validation rule covering WholeNumber, Decimal, Date, TextLength, List, or CustomFormula.
  /// @return True when the rule was attached.
  bool SetDataValidationRule(DataValidationRule rule) const;

  /// @brief Returns all 1-based cell positions referenced by the formula in (row, col).
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @return Unique precedent cells in appearance order (empty if the cell has no formula).
  std::vector<CellPosition> TraceFormulaPrecedents(std::uint32_t row, std::uint32_t col) const;

  /// @brief Returns all 1-based formula cell positions on the active sheet that reference (row, col).
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @return Dependent formula cells in row-major order.
  std::vector<CellPosition> TraceFormulaDependents(std::uint32_t row, std::uint32_t col) const;

  /// @brief Sets the active cell for visual formula precedent/dependent tracer arrows in SpreadsheetGridView.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  void SetFormulaTraceCell(std::uint32_t row, std::uint32_t col) const;

  /// @brief Clears visual formula tracer arrows in SpreadsheetGridView.
  void ClearFormulaTrace() const;

  /// @brief Returns the currently traced cell for formula auditing arrows, if active.
  /// @return Traced 1-based cell position, or std::nullopt when tracing is off.
  std::optional<CellPosition> FormulaTraceCell() const;

  /// @brief Returns whether SpreadsheetGridView renders dashed print page-break overlays.
  /// @return True when Page Break Preview mode is enabled.
  bool PageBreakPreviewMode() const;

  /// @brief Enables or disables dashed print page-break overlays in SpreadsheetGridView.
  /// @param enabled True to display page-break preview lines and page badges.
  void SetPageBreakPreviewMode(bool enabled) const;

  /// @brief Creates and materializes a PivotTable from source data on the active sheet or a new worksheet.
  /// @param spec PivotTable specification (source_range, row/col/value fields, target cell, slicer filters).
  /// @param on_new_sheet Create a dedicated worksheet for the PivotTable when true.
  /// @return Zero-based index of the created PivotTable on its destination worksheet, or std::nullopt on invalid spec.
  std::optional<std::size_t> CreatePivotTable(PivotTable spec, bool on_new_sheet = false) const;

  /// @brief Updates an existing PivotTable's specification and immediately recomputes its output cells.
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @param spec Updated PivotTable specification.
  /// @return True when updated and refreshed.
  bool UpdatePivotTable(std::size_t pivot_index, PivotTable spec) const;

  /// @brief Applies or clears a slicer filter for one source field on a PivotTable and refreshes it immediately.
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @param field_name Source column header name to filter.
  /// @param allowed_values Allowed display values (empty clears the slicer filter for this field).
  /// @return True when the filter was applied and the PivotTable refreshed.
  bool SetPivotSlicerFilter(std::size_t pivot_index, std::string field_name,
                            std::vector<std::string> allowed_values) const;

  /// @brief Recomputes all PivotTables across the workbook from current source cell values.
  /// @return Number of PivotTables refreshed.
  std::size_t RefreshAllPivotTables() const;

  /// @brief Removes a PivotTable and clears its materialized output cells on the active worksheet.
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @return True when removed.
  bool DeletePivotTable(std::size_t pivot_index) const;

  /// @brief Auto-detects the active table or selection and creates a ready-to-edit PivotTable.
  /// @param on_new_sheet Create a dedicated worksheet for the PivotTable when true (Excel default).
  /// @return Zero-based index of the created PivotTable on its destination worksheet, or std::nullopt on failure.
  std::optional<std::size_t> CreatePivotTableFromSelection(bool on_new_sheet = true) const;

  /// @brief Returns source header column names available to a PivotTable on the active worksheet.
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @return Header names in source column order, or empty when invalid.
  std::vector<std::string> PivotTableAvailableFields(std::size_t pivot_index) const;

  /// @brief Returns sorted distinct text values for one source field of a PivotTable (for slicer filters).
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @param field_name Source header column name.
  /// @return Sorted unique display values in the source data range.
  std::vector<std::string> PivotTableFieldValues(std::size_t pivot_index, std::string_view field_name) const;

  /// @brief Toggles a source field in or out of a PivotTable's Rows, Columns, or Values area and refreshes it.
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @param field_name Source header column name.
  /// @param area Target PivotTable zone (Rows, Columns, or Values).
  /// @return True if the PivotTable was updated and recomputed.
  bool TogglePivotField(std::size_t pivot_index, std::string field_name, PivotFieldArea area) const;

  /// @brief Sets the aggregation function (SUM, COUNT, AVERAGE, MIN, MAX) on a PivotTable value field.
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @param value_field_index Zero-based index in PivotTable::value_fields.
  /// @param aggregation New aggregation function.
  /// @return True if updated and refreshed.
  bool SetPivotValueAggregation(std::size_t pivot_index, std::size_t value_field_index,
                                PivotAggregation aggregation) const;

  /// @brief Cycles a PivotTable value field's aggregation function (Sum -> Count -> Average -> Min -> Max).
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @param value_field_index Zero-based index in PivotTable::value_fields.
  /// @return True if updated and refreshed.
  bool CyclePivotValueAggregation(std::size_t pivot_index, std::size_t value_field_index) const;

  /// @brief Toggles Grand Totals rows and columns on a PivotTable and refreshes its materialized cells.
  /// @param pivot_index Zero-based index in the active worksheet's pivot_tables vector.
  /// @param show_grand_totals True to display Grand Totals.
  /// @return True if updated and refreshed.
  bool SetPivotShowGrandTotals(std::size_t pivot_index, bool show_grand_totals) const;

  /// @brief Formats the active cell selection as a structured Excel table (ListObject / xl/tables/table*.xml).
  /// @param name Optional unique table name (defaults to "Table1", "Table2", ...).
  /// @param style_name Optional Excel built-in table style name (defaults to "TableStyleMedium2").
  /// @return Zero-based index in Worksheet::tables, or std::nullopt when invalid.
  std::optional<std::size_t> CreateTableFromSelection(std::string name = {},
                                                      std::string style_name = "TableStyleMedium2") const;

  /// @brief Enables or disables the automatic totals row (using =SUBTOTAL(109, ...)) on a structured table.
  /// @param table_index Zero-based index in the active worksheet's tables vector.
  /// @param enabled True to append and populate a totals row, false to remove it.
  /// @return True when the table existed and was updated.
  bool ToggleTableTotalsRow(std::size_t table_index, bool enabled) const;

  /// @brief Converts a structured table back into a normal cell range without deleting its cell data.
  /// @param table_index Zero-based index in the active worksheet's tables vector.
  /// @return True when the table existed and was removed.
  bool RemoveTable(std::size_t table_index) const;

  /// @brief Appends a conditional formatting rule (including TopN, BottomN, AboveAverage, TextContains, and Formula) to the active worksheet.
  /// @param rule Rule definition with 1-based range coordinates.
  /// @return True when added.
  bool AddConditionalRule(ConditionalRule rule) const;

private:
  friend class OfficeController;

  explicit SpreadsheetController(std::shared_ptr<internal::ControllerImpl> impl) : impl_(std::move(impl)) {}

  std::shared_ptr<internal::ControllerImpl> impl_;
};

} // namespace huxerui::office
