#pragma once

/// @file
/// @brief Workbook, worksheet, formula, cell and range value types.
///
/// Include <huxerui/office/spreadsheet/model.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Sheet indices start at zero. Row and column coordinates start at one, matching A1 notation.

#include <unordered_map>

#include <huxerui/office/model.h>

namespace huxerui::office {

/// @brief One-based position in a worksheet.
struct CellPosition {
  /// One-based row number.
  std::uint32_t row = 1;
  /// One-based column number.
  std::uint32_t col = 1;

  bool operator==(const CellPosition&) const = default;
};

/// @brief Inclusive worksheet endpoints in selection order.
struct CellRange {
  /// First endpoint, also the selection anchor.
  CellPosition start;
  /// Second endpoint, also the selection focus.
  CellPosition end;

  bool operator==(const CellRange&) const = default;
};

/// @brief Typed value category of an OfficeCell.
enum class CellValueType {
  /// Unpopulated cell.
  Empty,
  /// Shared, inline, or string-formula text value.
  String,
  /// IEEE-754 numeric value.
  Number,
  /// Logical TRUE/FALSE value.
  Boolean,
  /// Numeric Excel serial date or ISO date value.
  Date,
  /// Cell with a formula expression and optional cached value.
  Formula,
  /// Excel error literal such as #DIV/0!, #REF!, #VALUE!, or #NAME?.
  Error,
};

/// @brief Visibility state of a worksheet tab in a workbook.
enum class SheetVisibility {
  /// Displayed in the tab bar.
  Visible,
  /// Hidden via UI but unhideable by the user.
  Hidden,
  /// Hidden via workbook state="veryHidden".
  VeryHidden,
};

/// @brief A single populated cell inside a SheetRow.
struct OfficeCell {
  /// 1-based row coordinate.
  std::uint32_t row = 0;
  /// 1-based column coordinate.
  std::uint32_t col = 0;
  /// A1-style coordinate string (for example, "C12").
  std::string ref;
  /// Classified value category.
  CellValueType type = CellValueType::Empty;
  /// Raw unformatted string value stored in the worksheet XML.
  std::string raw_value;
  /// Display-formatted UTF-8 value after applying number/date formatting.
  std::string formatted_value;
  /// Parsed double value for numeric, date-serial, and numeric-formula cells.
  std::optional<double> numeric_value;
  /// Parsed boolean value when type == CellValueType::Boolean.
  std::optional<bool> bool_value;
  /// Formula expression without a leading '=', or empty for literal cells.
  std::string formula;
  /// Resolved Excel/WPS number format code (for example, "yyyy-mm-dd" or "0.00%").
  std::string number_format;
  /// Index into styles.xml cellXfs.
  std::uint32_t style_index = 0;
  /// Resolved external URL or internal "#location" hyperlink target.
  std::string hyperlink;
  /// Plain comment text attached to this cell, when present.
  std::string comment;
  /// True when a formula cell carried or evaluated a cached result value.
  bool has_cached_value = false;
  /// True when this cell's value was dynamically spilled from an array formula anchor cell.
  bool is_spilled = false;
  /// Bold display override for spreadsheet cell text.
  bool bold = false;
  /// Italic display override for spreadsheet cell text.
  bool italic = false;
  /// Underline display override for spreadsheet cell text.
  bool underline = false;
  /// Explicit font family override for spreadsheet cell text.
  std::string font_family;
  /// Explicit font size in points for spreadsheet cell text.
  std::optional<double> font_size_pt;
  /// Six-digit uppercase RGB hex background fill color without '#', when shaded.
  std::string fill_rgb;
  /// Six-digit uppercase RGB hex text color without '#', when explicitly colored.
  std::string text_rgb;
  /// Explicit horizontal alignment override for the cell.
  ParagraphAlign align = ParagraphAlign::Default;
  /// Explicit vertical alignment override for the cell.
  TableVerticalAlign vertical_align = TableVerticalAlign::Center;
  /// Wrap long cell text across multiple lines when true.
  bool wrap_text = false;
  /// Automatically shrink font size to fit cell width when wrap_text is false.
  bool shrink_to_fit = false;
  /// Text rotation angle in degrees (-90..90 counterclockwise, or 255 for vertical stacked text).
  int text_rotation_deg = 0;
  /// Horizontal text indentation level (0..15).
  std::uint8_t indent_level = 0;
  /// Optional inline multi-style rich-text runs for mixed formatting within a single cell.
  std::vector<OfficeRun> rich_runs;
  /// Explicit top border drawn over the gridline.
  bool border_top = false;
  /// Explicit bottom border drawn over the gridline.
  bool border_bottom = false;
  /// Explicit left border drawn over the gridline.
  bool border_left = false;
  /// Explicit right border drawn over the gridline.
  bool border_right = false;
  /// Detailed line style for the top edge (defaults to Thin when border_top is true and this is None).
  CellBorderStyle border_top_style = CellBorderStyle::None;
  /// Detailed line style for the bottom edge (defaults to Thin when border_bottom is true and this is None).
  CellBorderStyle border_bottom_style = CellBorderStyle::None;
  /// Detailed line style for the left edge (defaults to Thin when border_left is true and this is None).
  CellBorderStyle border_left_style = CellBorderStyle::None;
  /// Detailed line style for the right edge (defaults to Thin when border_right is true and this is None).
  CellBorderStyle border_right_style = CellBorderStyle::None;
  /// Diagonal border from top-left to bottom-right.
  CellBorderStyle border_diag_down_style = CellBorderStyle::None;
  /// Diagonal border from bottom-left to top-right.
  CellBorderStyle border_diag_up_style = CellBorderStyle::None;
  /// Six-digit uppercase RGB hex border color without '#', or empty for default slate.
  std::string border_rgb;
  /// Whether this cell is locked against edits when worksheet protection is enabled (Excel default: true).
  bool locked = true;
  /// Whether this cell's formula is hidden in the formula bar when worksheet protection is enabled.
  bool formula_hidden = false;

  /// @brief Returns the effective top border style taking legacy bool border_top into account.
  CellBorderStyle EffectiveBorderTop() const noexcept {
    return (border_top_style != CellBorderStyle::None) ? border_top_style
                                                       : (border_top ? CellBorderStyle::Thin : CellBorderStyle::None);
  }
  /// @brief Returns the effective bottom border style taking legacy bool border_bottom into account.
  CellBorderStyle EffectiveBorderBottom() const noexcept {
    return (border_bottom_style != CellBorderStyle::None) ? border_bottom_style
                                                          : (border_bottom ? CellBorderStyle::Thin : CellBorderStyle::None);
  }
  /// @brief Returns the effective left border style taking legacy bool border_left into account.
  CellBorderStyle EffectiveBorderLeft() const noexcept {
    return (border_left_style != CellBorderStyle::None) ? border_left_style
                                                        : (border_left ? CellBorderStyle::Thin : CellBorderStyle::None);
  }
  /// @brief Returns the effective right border style taking legacy bool border_right into account.
  CellBorderStyle EffectiveBorderRight() const noexcept {
    return (border_right_style != CellBorderStyle::None) ? border_right_style
                                                         : (border_right ? CellBorderStyle::Thin : CellBorderStyle::None);
  }

  /// @brief Returns formatted_value when nonempty, otherwise raw_value.
  /// @return Borrowed view of the display string.
  std::string_view DisplayText() const noexcept {
    return !formatted_value.empty() ? std::string_view(formatted_value) : std::string_view(raw_value);
  }

  /// @brief Returns "=" + formula for formula cells, or DisplayText() for literal cells.
  /// @return Text suitable for a spreadsheet formula bar editor.
  std::string FormulaBarText() const;

  bool operator==(const OfficeCell&) const = default;
};

/// @brief A sparse worksheet row holding populated cells in ascending column order.
struct SheetRow {
  /// 1-based row coordinate.
  std::uint32_t row_index = 0;
  /// Explicit row height in points, when declared.
  std::optional<double> height_pt;
  /// True when the row is marked hidden="1".
  bool hidden = false;
  /// Outline grouping depth (0 = ungrouped, 1..7 = nested outline levels).
  std::uint8_t outline_level = 0;
  /// True when this row's outline group is collapsed.
  bool collapsed = false;
  /// Populated cells in this row.
  std::vector<OfficeCell> cells;

  bool operator==(const SheetRow&) const = default;
};

/// @brief A rectangular merged cell region with 1-based inclusive coordinates.
struct MergedRange {
  /// A1 range notation (for example, "A1:C3").
  std::string ref;
  /// 1-based top row.
  std::uint32_t start_row = 0;
  /// 1-based left column.
  std::uint32_t start_col = 0;
  /// 1-based bottom row.
  std::uint32_t end_row = 0;
  /// 1-based right column.
  std::uint32_t end_col = 0;

  bool operator==(const MergedRange&) const = default;
};

/// @brief Lightweight metadata describing one worksheet without parsing its cell payload.
struct SheetSummary {
  /// 0-based index in the workbook's sheet order.
  std::size_t index = 0;
  /// Worksheet tab name.
  std::string name;
  /// Numeric sheetId string from workbook.xml.
  std::string sheet_id;
  /// Canonical OPC part path (for example, "xl/worksheets/sheet1.xml").
  std::string part_path;
  /// Tab visibility state.
  SheetVisibility visibility = SheetVisibility::Visible;

  bool operator==(const SheetSummary&) const = default;
};

/// @brief Active cell or rectangular range selection using 1-based coordinates.
struct CellSelection {
  /// 1-based anchor row.
  std::uint32_t anchor_row = 1;
  /// 1-based anchor column.
  std::uint32_t anchor_col = 1;
  /// 1-based active end row.
  std::uint32_t end_row = 1;
  /// 1-based active end column.
  std::uint32_t end_col = 1;

  /// @brief Formats the selection as "A1" for a single cell or "A1:C5" for a multi-cell range.
  /// @return A1-style address string.
  std::string Address() const;

  bool operator==(const CellSelection&) const = default;
};

struct Workbook;

/// @brief Visual rule kind for worksheet conditional formatting.
enum class ConditionalRuleKind {
  /// Horizontal proportional bar scaled across the rule's numeric range.
  DataBar,
  /// Highlight cells whose numeric value exceeds the threshold.
  GreaterThan,
  /// Highlight cells whose numeric value is below the threshold.
  LessThan,
  /// Three-point or two-point gradient color scale across the rule's numeric range.
  ColorScale,
  /// Highlight cells whose display value appears more than once in the rule's range.
  DuplicateValues,
  /// Three-tier traffic-light / directional icon set across the rule's numeric range.
  IconSet,
  /// Custom formula conditional formatting rule (for example, "=A1>100" or "=MOD(ROW(),2)=0").
  Formula,
  /// Highlight the top N numeric values in the rule range (N stored in threshold, default 10).
  TopN,
  /// Highlight the bottom N numeric values in the rule range (N stored in threshold, default 10).
  BottomN,
  /// Highlight numeric values strictly above the range arithmetic mean.
  AboveAverage,
  /// Highlight cells whose display text contains text_match (case-insensitive).
  TextContains,
};

/// @brief Validation constraint category for a worksheet cell range (<dataValidation type="...">).
enum class ValidationKind : std::uint8_t {
  /// Dropdown list of allowed text values.
  List = 0,
  /// Integer numeric constraint.
  WholeNumber,
  /// Floating-point numeric constraint.
  Decimal,
  /// Calendar date (ISO YYYY-MM-DD or Excel serial) constraint.
  Date,
  /// UTF-8 character length constraint.
  TextLength,
  /// Custom boolean formula constraint.
  CustomFormula,
};

/// @brief Comparison operator for numeric, date, and text-length data validation rules.
enum class ValidationOperator : std::uint8_t {
  /// Value lies inclusively between formula1 and formula2.
  Between = 0,
  /// Value lies outside [formula1, formula2].
  NotBetween,
  /// Value equals formula1.
  Equal,
  /// Value does not equal formula1.
  NotEqual,
  /// Value is strictly greater than formula1.
  GreaterThan,
  /// Value is strictly less than formula1.
  LessThan,
  /// Value is greater than or equal to formula1.
  GreaterOrEqual,
  /// Value is less than or equal to formula1.
  LessOrEqual,
};

/// @brief Data validation rule attached to a rectangular cell range (List, Numeric, Date, TextLength, CustomFormula).
struct DataValidationRule {
  /// First applicable row, one-based.
  std::uint32_t start_row = 1;
  /// First applicable column, one-based.
  std::uint32_t start_col = 1;
  /// Last applicable row, inclusive.
  std::uint32_t end_row = 1;
  /// Last applicable column, inclusive.
  std::uint32_t end_col = 1;
  /// Values available in the cell dropdown when kind == ValidationKind::List.
  std::vector<std::string> allowed_values;
  /// Validation category (List, WholeNumber, Decimal, Date, TextLength, CustomFormula).
  ValidationKind kind = ValidationKind::List;
  /// Comparison operator for numeric, date, and text-length rules.
  ValidationOperator op = ValidationOperator::Between;
  /// Lower bound, single comparison operand, or custom formula expression.
  std::string formula1;
  /// Upper bound for Between / NotBetween rules.
  std::string formula2;
  /// Optional input prompt title shown when selecting a validated cell.
  std::string input_title;
  /// Optional input prompt message.
  std::string input_prompt;
  /// Optional error alert title shown when invalid input is entered.
  std::string error_title;
  /// Optional error alert message.
  std::string error_message;

  bool operator==(const DataValidationRule&) const = default;
};

/// @brief One conditional formatting rule applied to a rectangular cell region.
struct ConditionalRule {
  /// Visual rule type.
  ConditionalRuleKind kind = ConditionalRuleKind::DataBar;
  /// 1-based inclusive start row.
  std::uint32_t start_row = 1;
  /// 1-based inclusive start column.
  std::uint32_t start_col = 1;
  /// 1-based inclusive end row.
  std::uint32_t end_row = 1;
  /// 1-based inclusive end column.
  std::uint32_t end_col = 1;
  /// Numeric threshold for GreaterThan / LessThan rules.
  double threshold = 0.0;
  /// Six-digit uppercase RGB hex bar/fill tint color without '#'.
  std::string fill_rgb;
  /// Optional six-digit uppercase RGB hex text color without '#'.
  std::string text_rgb;

  /// Apply a bold font to cells matching this condition.
  bool bold = false;
  /// Formula expression evaluated when kind == ConditionalRuleKind::Formula.
  std::string formula_expr;
  /// Substring matched (case-insensitively) when kind == ConditionalRuleKind::TextContains.
  std::string text_match;

  bool operator==(const ConditionalRule&) const = default;
};

/// @brief A structured Excel table and its column definitions.
struct SheetTable {
  /// Workbook-unique table name used in structured references.
  std::string name;
  /// Display name, which can differ from the internal name.
  std::string display_name;
  /// Inclusive cell range including header and totals rows.
  CellRange range;
  /// Column names in worksheet order.
  std::vector<std::string> columns;
  /// Built-in or custom table style name.
  std::string style_name;
  /// Show a column header row.
  bool header = true;
  /// Show a totals row.
  bool totals = false;
  /// Alternate the background of data rows.
  bool banded_rows = true;
  /// Alternate the background of data columns.
  bool banded_columns = false;
  /// Package part containing additional column, filter and totals metadata.
  std::string source_part;

  /// Theme accent resolved from a built-in table style.
  std::string accent_rgb;

  bool operator==(const SheetTable&) const = default;
};

/// @brief Floating picture or text shape in worksheet coordinates.
struct SheetDrawing {
  /// Document media identifier for pictures, empty for a text shape.
  std::string image_id;
  /// Shape text or picture description.
  std::string text;
  /// Left edge relative to cell A1 in points.
  double x_pt = 0;
  /// Top edge relative to cell A1 in points.
  double y_pt = 0;
  /// Drawing width in points.
  double width_pt = 0;
  /// Drawing height in points.
  double height_pt = 0;
  /// Optional solid fill in six-digit RGB.
  std::string fill_rgb;

  bool operator==(const SheetDrawing&) const = default;
};

/// @brief Visual kind of an in-cell Excel sparkline chart.
enum class SparklineKind : std::uint8_t {
  /// Continuous mini line chart inside a single cell.
  Line = 0,
  /// Vertical mini column bars inside a single cell.
  Column,
  /// Binary positive/negative win-loss bars inside a single cell.
  WinLoss,
};

/// @brief An in-cell worksheet sparkline binding a data range to a target cell.
struct SparklineGroup {
  /// Sparkline visualization kind.
  SparklineKind kind = SparklineKind::Line;
  /// Source A1 range reference (for example, "B2:E2").
  std::string data_range;
  /// Destination cell reference where the sparkline is drawn (for example, "F2").
  std::string target_cell;
  /// Primary series six-digit RGB hex color without '#'.
  std::string color_rgb = "2563EB";
  /// Negative/loss series six-digit RGB hex color without '#'.
  std::string negative_color_rgb = "DC2626";
  /// Show point markers on line sparklines when true.
  bool show_markers = false;

  bool operator==(const SparklineGroup&) const = default;
};

/// @brief Worksheet-level edit protection policy (<sheetProtection>).
struct SheetProtection {
  /// True when worksheet protection is enforced on locked cells.
  bool enabled = false;
  /// SHA-256 hex digest (or legacy OOXML hash) of the protection password, empty when passwordless.
  std::string password_hash;
  /// Allow sorting rows while protected.
  bool allow_sort = false;
  /// Allow AutoFilter interaction while protected.
  bool allow_filter = false;
  /// Allow selecting locked cells while protected.
  bool allow_select_locked = true;
  /// Allow selecting unlocked cells while protected.
  bool allow_select_unlocked = true;
  /// Allow formatting cells while protected.
  bool allow_format_cells = false;

  bool operator==(const SheetProtection&) const = default;
};

/// @brief Aggregation function used by a PivotTable value field.
enum class PivotAggregation : std::uint8_t {
  /// Arithmetic sum of numeric values.
  Sum = 0,
  /// Count of non-empty records.
  Count,
  /// Arithmetic mean of numeric values.
  Average,
  /// Minimum numeric value.
  Min,
  /// Maximum numeric value.
  Max,
};

/// @brief Target drop zone inside an interactive PivotTable field panel.
enum class PivotFieldArea : std::uint8_t {
  /// Row grouping axis.
  Rows = 0,
  /// Column pivot axis.
  Columns,
  /// Aggregated numeric/count metric values.
  Values,
};

/// @brief One aggregated metric column inside a PivotTable.
struct PivotValueField {
  /// Source header column name.
  std::string field_name;
  /// Aggregation function applied to matching rows.
  PivotAggregation aggregation = PivotAggregation::Sum;
  /// Optional custom column display header (auto-generated when empty).
  std::string display_name;

  bool operator==(const PivotValueField&) const = default;
};

/// @brief Interactive PivotTable definition and slicer filter state anchored on a worksheet.
struct PivotTable {
  /// Unique PivotTable name within the worksheet.
  std::string name;
  /// 0-based index of the source worksheet containing source_range.
  std::size_t source_sheet_index = 0;
  /// Inclusive A1 source table range including header row (for example, "A1:E20").
  std::string source_range;
  /// 1-based top-left destination row on this worksheet where the PivotTable is materialized.
  std::uint32_t target_row = 1;
  /// 1-based top-left destination column on this worksheet where the PivotTable is materialized.
  std::uint32_t target_col = 1;
  /// Source header names used to group rows.
  std::vector<std::string> row_fields;
  /// Optional source header names used to pivot columns.
  std::vector<std::string> col_fields;
  /// Value fields aggregated into the body of the PivotTable.
  std::vector<PivotValueField> value_fields;
  /// Active slicer filter selections (source field name -> allowed text values; empty means all).
  std::unordered_map<std::string, std::vector<std::string>> filter_selections;
  /// Show bottom Grand Total row and rightmost Grand Total column when true.
  bool show_grand_totals = true;
  /// Cached materialized row count from the most recent refresh (used when clearing/updating).
  std::uint32_t last_row_count = 0;
  /// Cached materialized column count from the most recent refresh.
  std::uint32_t last_col_count = 0;

  bool operator==(const PivotTable&) const = default;
};

/// @brief One parsed and editable worksheet inside a Workbook.
struct Worksheet {
  /// Worksheet tab display name.
  std::string name;
  /// Numeric sheetId string from workbook.xml.
  std::string sheet_id;
  /// Tab visibility state.
  SheetVisibility visibility = SheetVisibility::Visible;
  /// Sparse populated rows sorted by row_index.
  std::vector<SheetRow> rows;
  /// Merged cell regions.
  std::vector<MergedRange> merged_ranges;
  /// Worksheet review comments.
  std::vector<OfficeComment> comments;
  /// Number of frozen header rows (ySplit).
  std::uint32_t frozen_rows = 0;
  /// Number of frozen leading columns (xSplit).
  std::uint32_t frozen_cols = 0;
  /// AutoFilter range reference, when present.
  std::string auto_filter_ref;
  /// Highest populated 1-based row index.
  std::uint32_t max_row = 0;
  /// Highest populated 1-based column index.
  std::uint32_t max_col = 0;
  /// Count of formula cells observed or evaluated in this sheet.
  std::size_t formula_count = 0;
  /// Count of error cells observed or evaluated in this sheet.
  std::size_t formula_error_count = 0;
  /// Embedded data charts anchored on this worksheet.
  std::vector<OfficeChart> charts;
  /// Explicit per-column widths in logical pixels (1-based column -> width).
  std::unordered_map<std::uint32_t, double> col_widths_pt;
  /// Optional six-digit uppercase RGB hex color for the sheet tab accent.
  std::string tab_color_rgb;
  /// Dropdown list validation rules anchored to rectangular cell regions.
  std::vector<DataValidationRule> validations;
  /// Optional print area A1 range (for example, "A1:F20").
  std::string print_area_ref;
  /// Conditional formatting rules evaluated when painting the grid.
  std::vector<ConditionalRule> conditional_rules;
  /// Active AutoFilter allowed display values per 1-based column.
  std::unordered_map<std::uint32_t, std::vector<std::string>> active_column_filters;
  /// Hidden 1-based column indices.
  std::vector<std::uint32_t> hidden_cols;
  /// Structured Excel tables on this sheet.
  std::vector<SheetTable> tables;
  /// Floating pictures and text shapes in drawing order.
  std::vector<SheetDrawing> drawings;
  /// A standalone chart tab with no editable cell grid.
  bool chart_sheet = false;
  /// Default row height in points. Unset uses the view's configured height.
  std::optional<double> default_row_height_pt;
  /// Default column width in logical pixels at 96 DPI.
  std::optional<double> default_col_width_px;
  /// Normal style font family used to interpret Excel character widths.
  std::string normal_font_family = "Calibri";
  /// Normal style font size in points.
  double normal_font_size_pt = 11.0;
  /// Whether the sheet displays cell grid lines.
  bool show_grid_lines = true;
  /// Whether numeric zero values are visible.
  bool show_zeros = true;
  /// Initial zoom percentage from the workbook view.
  std::uint32_t zoom_percent = 100;
  /// Saved workbook view mode, e.g. pageLayout.
  std::string view_mode;
  /// Per-column outline grouping depth (1-based column -> level 1..7).
  std::unordered_map<std::uint32_t, std::uint8_t> col_outline_levels;
  /// Per-column outline collapsed state (1-based column -> collapsed).
  std::unordered_map<std::uint32_t, bool> col_collapsed;
  /// Worksheet protection flags and optional password hash.
  SheetProtection protection;
  /// In-cell sparklines anchored on this worksheet.
  std::vector<SparklineGroup> sparklines;
  /// Repeating print title row range (for example, "1:2" from _xlnm.Print_Titles).
  std::string print_title_rows;
  /// Repeating print title column range (for example, "A:B" from _xlnm.Print_Titles).
  std::string print_title_cols;
  /// PivotTables anchored on this worksheet.
  std::vector<PivotTable> pivot_tables;

  /// @brief Looks up a cell by 1-based coordinates.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @return Pointer to the cell, or nullptr when unpopulated.
  const OfficeCell* CellAt(std::uint32_t row, std::uint32_t col) const noexcept;

  /// @brief Looks up a mutable cell by 1-based coordinates.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @return Mutable pointer to the cell, or nullptr when unpopulated.
  OfficeCell* MutableCellAt(std::uint32_t row, std::uint32_t col) noexcept;

  /// @brief Looks up a cell by A1 reference (case-insensitive, optional '$' anchors).
  /// @param a1_ref Cell reference such as "B3" or "$B$3".
  /// @return Pointer to the cell, or nullptr if invalid or unpopulated.
  const OfficeCell* CellByRef(std::string_view a1_ref) const noexcept;

  /// @brief Updates or clears a cell from user input and recalculates dependent formulas.
  ///
  /// Inputs beginning with '=' are evaluated with the built-in formula engine supporting
  /// +, -, *, /, parentheses, cell references, ranges, and SUM/AVERAGE/MIN/MAX/COUNT/ABS/ROUND.
  /// An empty input clears the cell.
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @param input UTF-8 literal or formula text.
  /// @return False when either coordinate is zero.
  bool SetCellInput(std::uint32_t row, std::uint32_t col, std::string_view input);

  /// @brief Re-evaluates all formula cells in this worksheet and updates formula_count and formula_error_count.
  /// @param workbook Optional enclosing workbook enabling cross-sheet references (e.g. Sheet2!A1).
  void RecalculateFormulas(const Workbook* workbook = nullptr);

  /// @brief Incrementally recalculates only formula cells in the dirty dependent subgraph of (edited_row, edited_col).
  /// @param edited_row 1-based edited row coordinate.
  /// @param edited_col 1-based edited column coordinate.
  /// @param workbook Optional enclosing workbook enabling cross-sheet references.
  /// @return Number of dirty formula cells evaluated.
  std::size_t RecalculateCellDependents(std::uint32_t edited_row, std::uint32_t edited_col,
                                        const Workbook* workbook = nullptr);

  /// @brief Returns all unique local cell coordinates referenced by the formula at (row, col).
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @return Unique precedent cell positions in formula appearance order, or empty for non-formula cells.
  std::vector<CellPosition> FormulaPrecedents(std::uint32_t row, std::uint32_t col) const;

  /// @brief Returns all unique formula cells in this worksheet that reference (row, col).
  /// @param row 1-based row coordinate.
  /// @param col 1-based column coordinate.
  /// @return Unique dependent formula cell positions in worksheet scan order.
  std::vector<CellPosition> FormulaDependents(std::uint32_t row, std::uint32_t col) const;

  /// @brief Inserts a blank row at row_index and shifts existing rows at or below it down by one.
  /// @param row_index 1-based insertion row coordinate (0 is treated as 1).
  void InsertRow(std::uint32_t row_index);

  bool operator==(const Worksheet&) const = default;
};

/// @brief A workbook-level or worksheet-scoped named range or formula definition.
struct DefinedName {
  /// Defined name identifier.
  std::string name;
  /// Target range or formula expression.
  std::string formula;
  /// 0-based worksheet index when scoped to a single sheet; empty for workbook scope.
  std::optional<std::uint32_t> local_sheet_id;

  bool operator==(const DefinedName&) const = default;
};

/// @brief Parsed and editable payload of a SpreadsheetML (.xlsx) workbook.
struct Workbook {
  /// Worksheets in workbook tab order.
  std::vector<Worksheet> sheets;
  /// Workbook and sheet defined names.
  std::vector<DefinedName> defined_names;
  /// True when workbookPr sets date1904="1" (macOS 1904 serial date epoch).
  bool date_system_1904 = false;
  /// Entry count observed in xl/sharedStrings.xml.
  std::size_t shared_string_count = 0;
  /// Unique font names observed in xl/styles.xml.
  std::vector<std::string> fonts_used;

  /// @brief Finds a worksheet by exact tab name.
  /// @param name UTF-8 worksheet name.
  /// @return Pointer to the matching worksheet, or nullptr if absent.
  const Worksheet* FindSheet(std::string_view name) const noexcept;

  /// @brief Finds a mutable worksheet by exact tab name.
  /// @param name UTF-8 worksheet name.
  /// @return Mutable pointer to the matching worksheet, or nullptr if absent.
  Worksheet* FindSheetMutable(std::string_view name) noexcept;

  /// @brief Re-evaluates all formulas across all worksheets with cross-sheet reference support.
  void RecalculateFormulas();

  bool operator==(const Workbook&) const = default;
};

/// @brief Utility conversions between 1-based worksheet coordinates and A1-style cell references.
class CellAddress final {
public:
  /// @brief Converts a 1-based column index to Excel column letters (1 -> "A", 27 -> "AA").
  /// @param col_1based Positive column index; 0 returns an empty string.
  /// @return Uppercase ASCII column label.
  static std::string ColumnToLetters(std::uint32_t col_1based);

  /// @brief Formats 1-based (row, col) coordinates into an A1 reference (for example, "C12").
  /// @param row_1based Positive row index.
  /// @param col_1based Positive column index.
  /// @return A1 coordinate string.
  static std::string Format(std::uint32_t row_1based, std::uint32_t col_1based);

  /// @brief Parses an A1 reference (case-insensitive, optional '$' anchors) into 1-based (row, col).
  /// @param a1_ref Input coordinate such as "B3" or "$AA$100".
  /// @return Cell position on success, or std::nullopt if malformed.
  static std::optional<CellPosition> Parse(std::string_view a1_ref);

  /// @brief Parses one cell or an inclusive A1 range, preserving endpoint order.
  /// @param ref A single cell or a pair of cells separated by a colon.
  /// @return Both endpoints, or std::nullopt if either address is malformed.
  static std::optional<CellRange> ParseRange(std::string_view ref);
};

} // namespace huxerui::office
