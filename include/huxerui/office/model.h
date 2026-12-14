#pragma once

/// @file
/// @brief Shared text, table, chart, review and media value types.
///
/// Include <huxerui/office/model.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Rich text is stored as UTF-8 runs. Word and presentation table coordinates start at zero.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include <huxerui/office/types.h>

namespace huxerui::office {

/// @brief Inclusive, zero-based range in a Word or presentation table.
struct TableCellRange {
  /// First row index.
  std::size_t start_row = 0;
  /// First column index.
  std::size_t start_col = 0;
  /// Last row index, inclusive.
  std::size_t end_row = 0;
  /// Last column index, inclusive.
  std::size_t end_col = 0;
};

/// @brief Horizontal paragraph alignment within a Word paragraph, table cell, or slide shape.
enum class ParagraphAlign {
  /// Inherit alignment from the enclosing style or layout default.
  Default,
  /// Align text to the leading edge.
  Left,
  /// Center text horizontally.
  Center,
  /// Align text to the trailing edge.
  Right,
  /// Justify text across the line measure.
  Justify,
};

/// @brief Line style for individual spreadsheet or table cell borders.
enum class CellBorderStyle : std::uint8_t {
  /// No border drawn on this edge.
  None = 0,
  /// Standard thin solid rule.
  Thin = 1,
  /// Medium solid rule.
  Medium = 2,
  /// Thick heavy solid rule.
  Thick = 3,
  /// Dashed border rule.
  Dashed = 4,
  /// Double parallel rule (such as accounting totals).
  Double = 5,
};

/// @brief Dynamic page values resolved after pagination in a Word header or footer.
enum class PageField : std::uint8_t {
  /// The current page number (PAGE).
  Current,
  /// The total number of document pages (NUMPAGES).
  Total,
};

/// @brief An inline styled text span inside a Word paragraph or PowerPoint text body.
struct OfficeRun {
  /// UTF-8 run text, preserving internal spaces and line breaks.
  std::string text;
  /// Bold weight flag.
  bool bold = false;
  /// Italic slant flag.
  bool italic = false;
  /// Single or styled underline flag.
  bool underline = false;
  /// Strikethrough flag.
  bool strikethrough = false;
  /// Superscript vertical alignment flag.
  bool superscript = false;
  /// Subscript vertical alignment flag.
  bool subscript = false;
  /// True when the run uses a recognized monospace typeface.
  bool monospace = false;
  /// True when marked with w:vanish (hidden text).
  bool hidden = false;
  /// Primary Latin typeface name, when specified.
  std::string font_family;
  /// East Asian typeface name (w:eastAsia / a:ea), when specified.
  std::string east_asia_font;
  /// Font size in typographic points, when explicitly set on the run.
  std::optional<double> font_size_pt;
  /// Additional character spacing in typographic points (positive expands, negative condenses).
  double char_spacing_pt = 0.0;
  /// Horizontal character width scaling percentage (50..200, default 100).
  int char_scale_percent = 100;
  /// Six-digit uppercase RGB hex color without '#' (for example, "1F2328").
  std::string color_rgb;
  /// Highlight color name or hex string, when present.
  std::string highlight;
  /// Resolved external URL or internal "#anchor" bookmark destination.
  std::string hyperlink;
  /// True when the run originated inside a tracked insertion (w:ins).
  bool is_insertion = false;
  /// True when the run originated inside a tracked deletion (w:del).
  bool is_deletion = false;
  /// Author recorded on the enclosing revision element, when applicable.
  std::string revision_author;
  /// Timestamp recorded on the enclosing revision element, when applicable.
  std::string revision_date;
  /// Optional page value occupying this run in place of static text.
  std::optional<PageField> page_field;
  /// Footnote identifier when this run represents a native w:footnoteReference.
  std::string footnote_ref_id;
  /// Endnote identifier when this run represents a native w:endnoteReference.
  std::string endnote_ref_id;
  /// Mail-merge field name when this run represents a Word MERGEFIELD (for example, "CustomerName").
  std::string merge_field;
  /// Dynamic Word field code when this run represents an auto-updated field ("DATE", "TITLE", "AUTHOR", "NUMWORDS").
  std::string dynamic_field;

  bool operator==(const OfficeRun&) const = default;
};

/// @brief Numbering or bullet list properties attached to an OfficeParagraph.
struct ListInfo {
  /// True for numbered/ordered lists; false for bulleted lists.
  bool is_ordered = false;
  /// Zero-based indentation nesting level (ilvl).
  std::uint32_t level = 0;
  /// Word numbering instance identifier (numId).
  std::string num_id;
  /// OOXML numbering format name (for example, "decimal", "bullet", or "chineseCounting").
  std::string format;
  /// OOXML level text template (for example, "%1.", "%1.%2.", or "第%1章").
  std::string level_text;
  /// Initial counter value for this numbering level (w:start, default 1).
  std::uint32_t start = 1;
  /// Short display marker hint ("1." or "-").
  std::string marker;

  bool operator==(const ListInfo&) const = default;
};

/// @brief Alignment of text at a paragraph tab stop.
enum class TabAlign : std::uint8_t {
  /// Start text at the tab stop.
  Left = 0,
  /// Center text on the tab stop.
  Center,
  /// End text at the tab stop.
  Right,
  /// Align the decimal separator to the tab stop.
  Decimal,
};

/// @brief A custom paragraph tab stop measured from the left page margin.
struct TabStop {
  /// Position in typographic points from the left content edge.
  double position_pt = 36.0;
  /// Alignment of the text following the tab character.
  TabAlign align = TabAlign::Left;

  bool operator==(const TabStop&) const = default;
};

/// @brief Controls how a paragraph computes the distance between adjacent baselines.
enum class LineHeightRule : std::uint8_t {
  /// Scale the natural line height by OfficeParagraph::line_spacing.
  Multiple,
  /// Use a fixed height in points even when a glyph is taller.
  Exact,
  /// Expand the specified height to accommodate taller text.
  AtLeast,
};

/// @brief Point-based line height for fixed and minimum spacing in Word.
struct ParagraphLineHeight {
  /// Selects the line height calculation.
  LineHeightRule rule = LineHeightRule::Multiple;
  /// Positive height in typographic points for Exact or AtLeast.
  double points = 0.0;

  bool operator==(const ParagraphLineHeight&) const = default;
};

/// @brief A paragraph containing styled inline runs and optional heading, list, image, or math attachments.
struct OfficeParagraph {
  /// Ordered inline text runs.
  std::vector<OfficeRun> runs;
  /// Raw OOXML paragraph style identifier (for example, "Heading1").
  std::string style_id;
  /// Human-readable style display name resolved from styles.xml, when available.
  std::string style_name;
  /// Heading depth 1 through 6, or zero for body paragraphs.
  std::uint32_t heading_level = 0;
  /// Horizontal text alignment.
  ParagraphAlign align = ParagraphAlign::Default;
  /// Line spacing multiplier (for example, 1.0, 1.15, 1.5, or 2.0).
  double line_spacing = 1.15;
  /// Left paragraph indentation in typographic points.
  double indent_left_pt = 0.0;
  /// Right paragraph indentation in typographic points.
  double indent_right_pt = 0.0;
  /// First-line paragraph indentation in typographic points (positive = first-line, negative = hanging).
  double first_line_indent_pt = 0.0;
  /// Additional vertical space before the paragraph in typographic points.
  double space_before_pt = 0.0;
  /// Additional vertical space after the paragraph in typographic points.
  double space_after_pt = 0.0;
  /// Force a page break immediately before this paragraph when true.
  bool page_break_before = false;
  /// Keep this paragraph on the same page as the following paragraph when true.
  bool keep_with_next = false;
  /// Keep all lines of this paragraph together on one page when true.
  bool keep_lines_together = false;
  /// Prevent orphan/widow single lines across page boundaries when true.
  bool widow_control = true;
  /// Custom tab stops in ascending position order.
  std::vector<TabStop> tab_stops;
  /// Six-digit uppercase RGB hex paragraph shading color without '#', when shaded.
  std::string shading_rgb;
  /// Present when the paragraph belongs to an ordered or unordered list.
  std::optional<ListInfo> list;
  /// Bookmark names anchored at this paragraph.
  std::vector<std::string> bookmarks;
  /// Document-local MediaAsset::id references embedded inline in this paragraph.
  std::vector<std::string> image_ids;
  /// Linearized OMML math expressions extracted from <m:oMath> children.
  std::vector<std::string> math_expressions;
  /// Overrides line_spacing when the rule is Exact or AtLeast.
  ParagraphLineHeight line_height;

  /// @brief Concatenates the paragraph's text runs and math expressions into plain UTF-8 text.
  /// @param include_deletions Include runs marked as tracked deletions when true.
  /// @return Plain UTF-8 paragraph text.
  std::string PlainText(bool include_deletions = false) const;

  /// @brief Checks whether the paragraph has no text runs, images, or math expressions.
  /// @return True when the paragraph carries no visible content.
  bool IsEmpty() const noexcept;

  bool operator==(const OfficeParagraph&) const = default;
};

/// @brief Vertical text alignment inside a table cell.
enum class TableVerticalAlign : std::uint8_t {
  /// Align at the top of the cell.
  Top = 0,
  /// Center vertically.
  Center,
  /// Align at the bottom of the cell.
  Bottom,
};

/// @brief Visual border preset for a Word table.
enum class TableBorderPreset : std::uint8_t {
  /// Outer and inner borders.
  All = 0,
  /// Outer perimeter only.
  OuterBox,
  /// Top, heading separator and bottom borders.
  ThreeLine,
  /// Hide all borders.
  None,
  /// Use the individually configured border sides.
  Custom,
};

/// @brief Individually toggled table border edges used by TableBorderPreset::Custom.
struct TableBorderSides {
  /// Top edge.
  bool top = true;
  /// Draw the bottom edge.
  bool bottom = true;
  /// Left edge.
  bool left = true;
  /// Draw the right edge.
  bool right = true;
  /// Horizontal separators between rows.
  bool inside_h = true;
  /// Draw separators between columns.
  bool inside_v = true;

  bool operator==(const TableBorderSides&) const = default;
};

/// @brief Distances in typographic points between the cell border and the text area.
struct TableCellMargins {
  /// Inset from the left edge.
  double left = 5.4;
  /// Inset from the right edge.
  double right = 5.4;
  /// Space above the first paragraph.
  double top = 0.0;
  /// Space below the last paragraph.
  double bottom = 0.0;

  bool operator==(const TableCellMargins&) const = default;
};

struct OfficeTable;

/// @brief One cell inside an OfficeTableRow, including horizontal and vertical merge spans.
struct OfficeTableCell {
  /// Paragraphs contained inside the cell.
  std::vector<OfficeParagraph> paragraphs;
  /// Nested tables embedded directly inside this cell (<w:tc><w:tbl>...</w:tbl></w:tc>).
  std::vector<OfficeTable> nested_tables;
  /// Number of vertical rows spanned by this anchor cell (minimum 1).
  std::uint32_t row_span = 1;
  /// Number of horizontal grid columns spanned by this cell (minimum 1).
  std::uint32_t col_span = 1;
  /// True when the cell belongs to a table header row.
  bool is_header = false;
  /// True when this slot is covered by a vertical or horizontal merge starting in an earlier cell.
  bool is_merged_continuation = false;
  /// Six-digit RGB fill hex without '#', when shaded.
  std::string background_rgb;
  /// Leading paragraph alignment inferred for the cell.
  ParagraphAlign align = ParagraphAlign::Default;
  /// Vertical content alignment inside the cell.
  TableVerticalAlign vertical_align = TableVerticalAlign::Top;
  /// Cell-specific insets overriding the table defaults when present.
  std::optional<TableCellMargins> margins;
  /// Optional per-cell top border style (<w:tcBorders><w:top/>) overriding table defaults.
  CellBorderStyle border_top_style = CellBorderStyle::None;
  /// Optional per-cell bottom border style overriding table defaults.
  CellBorderStyle border_bottom_style = CellBorderStyle::None;
  /// Optional per-cell left border style overriding table defaults.
  CellBorderStyle border_left_style = CellBorderStyle::None;
  /// Optional per-cell right border style overriding table defaults.
  CellBorderStyle border_right_style = CellBorderStyle::None;
  /// Optional top-left to bottom-right diagonal border style (<w:tl2br>).
  CellBorderStyle border_diag_down_style = CellBorderStyle::None;
  /// Optional bottom-left to top-right diagonal border style (<w:tr2bl>).
  CellBorderStyle border_diag_up_style = CellBorderStyle::None;
  /// Optional 6-digit uppercase RGB hex color for per-cell borders without '#'.
  std::string border_rgb;

  /// @brief Joins all cell paragraphs (and any nested tables) with newline separators.
  /// @param include_deletions Include tracked deletions when true.
  /// @return Plain UTF-8 cell text.
  std::string PlainText(bool include_deletions = false) const;

  bool operator==(const OfficeTableCell&) const;
};

/// @brief A single horizontal row in an OfficeTable.
struct OfficeTableRow {
  /// Ordered cells in this row.
  std::vector<OfficeTableCell> cells;
  /// True when marked with <w:tblHeader/> or treated as a presentation table header row.
  bool is_header_row = false;
  /// Optional explicit minimum row height in typographic points (0 means auto-fit).
  double min_height_pt = 0.0;
  /// Prevent this row from breaking across pages when true.
  bool cant_split = false;
  /// Treat a positive min_height_pt as a fixed height and clip overflowing text.
  bool exact_height = false;

  bool operator==(const OfficeTableRow&) const = default;
};

/// @brief A structured table from a Word document or PowerPoint slide.
struct OfficeTable {
  /// Rows in top-to-bottom order.
  std::vector<OfficeTableRow> rows;
  /// Optional table caption (w:tblCaption).
  std::string caption;
  /// Optional OOXML table style identifier.
  std::string style_id;
  /// Alternating zebra-row shading toggle.
  bool banded_rows = true;
  /// Show interior and exterior grid borders when true.
  bool show_borders = true;
  /// Explicit per-column widths in typographic points (empty distributes columns evenly).
  std::vector<double> col_widths_pt;
  /// Border style preset (all gridlines, outer box, academic three-line, or none).
  TableBorderPreset border_preset = TableBorderPreset::All;
  /// Optional 6-digit RGB border hex color without '#'.
  std::string border_color_rgb;
  /// Horizontal table alignment on the page.
  ParagraphAlign table_align = ParagraphAlign::Left;
  /// Per-edge border toggles applied when border_preset is TableBorderPreset::Custom.
  TableBorderSides custom_borders;
  /// Border line width in typographic points.
  double border_width_pt = 0.5;
  /// Left/right cell padding in typographic points.
  double cell_padding_pt = 5.4;
  /// Preferred table width as a percentage of the printable width (10..100).
  double width_percent = 100.0;
  /// Preferred fixed width in points, overriding width_percent when present.
  std::optional<double> width_pt;
  /// Default insets for cells without overrides. Falls back to horizontal cell_padding_pt.
  std::optional<TableCellMargins> cell_margins;

  /// @brief Resolves the effective per-edge borders implied by border_preset and show_borders.
  /// @return The configured sides after resolving the active border preset.
  TableBorderSides EffectiveBorders() const noexcept;

  /// @brief Returns the number of rows in the table.
  /// @return Number of stored table rows.
  std::size_t RowCount() const noexcept { return rows.size(); }

  /// @brief Computes the maximum logical column count across all rows, accounting for col_span.
  /// @return Maximum logical column count, or zero for an empty table.
  std::size_t ColCount() const noexcept;

  bool operator==(const OfficeTable&) const = default;
};

/// @brief Metadata and optional payload bytes for an embedded image or media part.
struct MediaAsset {
  /// Stable document-local identifier (for example, "media_1").
  std::string id;
  /// Canonical OPC part path (for example, "word/media/image1.png").
  std::string part_path;
  /// File basename extracted from part_path.
  std::string filename;
  /// MIME content type resolved from [Content_Types].xml or extension.
  std::string content_type;
  /// Accessibility description or shape name, when present.
  std::string alt_text;
  /// Uncompressed byte length declared by the archive.
  std::uint64_t byte_size = 0;
  /// Rendered width in typographic points, when available from drawing extents.
  std::optional<double> width_pt;
  /// Rendered height in typographic points, when available from drawing extents.
  std::optional<double> height_pt;
  /// Encoded file bytes supplied by the caller or loaded when ParseOptions::extract_media_bytes is true.
  Bytes bytes;

  bool operator==(const MediaAsset&) const = default;
};

/// @brief A review comment attached to a Word document, worksheet cell, or slide.
struct OfficeComment {
  /// Comment identifier from the source XML, when present.
  std::string id;
  /// Reviewer display name.
  std::string author;
  /// Reviewer initials, when present.
  std::string initials;
  /// Comment timestamp string, when present.
  std::string date;
  /// Plain UTF-8 comment body.
  std::string text;
  /// Target anchor (such as "docx:block=1", "Sheet1!B3" or "slide:2"), when applicable.
  std::string anchor;
  /// The thread resolution state, saved with Word, Excel and PowerPoint comments.
  bool resolved = false;
  /// Ordered reply text. Replies from another reviewer can include an "author: " prefix.
  std::vector<std::string> replies;

  bool operator==(const OfficeComment&) const = default;
};

/// @brief Chart visualization family for embedded OfficeChart objects.
enum class ChartKind {
  /// Vertical column / bar chart.
  Bar,
  /// Connected data-point line chart.
  Line,
  /// Proportional pie chart.
  Pie,
  /// Shaded area chart (supports stacked and percent-stacked modes).
  Area,
  /// XY scatter / bubble marker chart.
  Scatter,
  /// Mixed-series combo chart (for example, columns on the primary axis + line on the secondary axis).
  Combo,
  /// Ring / doughnut proportional chart.
  Doughnut,
  /// Multi-axis spider / radar chart.
  Radar,
};

/// @brief Additional numeric data series plotted alongside OfficeChart::values.
struct ChartSeries {
  /// Series display name shown in the chart legend.
  std::string name;
  /// Numeric data values aligned with OfficeChart::categories.
  std::vector<double> values;
  /// Optional six-digit uppercase RGB hex color without '#'.
  std::string color_rgb;
  /// Optional per-series visualization override for combo charts (std::nullopt inherits chart kind, or Line in Combo).
  std::optional<ChartKind> kind_override;
  /// When true, plots this series against the right-side secondary value axis.
  bool secondary_axis = false;

  bool operator==(const ChartSeries&) const = default;
};

/// @brief Embedded data chart rendered across Word, Spreadsheet, and Presentation views.
struct OfficeChart {
  /// Chart visualization kind.
  ChartKind kind = ChartKind::Bar;
  /// Chart heading label.
  std::string title;
  /// Category axis labels.
  std::vector<std::string> categories;
  /// Primary numeric series values matching categories.
  std::vector<double> values;
  /// Optional primary series display name for multi-series legends.
  std::string series_name;
  /// Optional additional numeric series for clustered bar, multi-line, or combo charts.
  std::vector<ChartSeries> extra_series;
  /// Optional six-digit uppercase RGB accent color hex without '#'.
  std::string accent_rgb;
  /// Preferred rendered height in typographic points.
  double height_pt = 210.0;
  /// Optional A1 cell range bound to this chart for live worksheet refresh (for example, "A2:B5").
  std::string source_range;
  /// Floating horizontal anchor offset in points on a worksheet canvas.
  double anchor_x_pt = 420.0;
  /// Floating vertical anchor offset in points on a worksheet canvas.
  double anchor_y_pt = 56.0;
  /// Floating chart card width in points on a worksheet canvas.
  double width_pt = 340.0;
  /// Whether numeric data value labels are drawn directly on bars, points, or pie slices.
  bool show_data_labels = false;
  /// Whether a linear OLS regression trendline is drawn across the primary series.
  bool show_trendline = false;
  /// Whether the series or category legend is visible.
  bool show_legend = true;
  /// Worksheet value formulas for the primary and additional series in display order.
  std::vector<std::string> series_ranges;
  /// Built-in OOXML chart style number, if supplied by the producer.
  std::optional<std::uint32_t> style_index;
  /// Horizontal value axis for a bar chart.
  bool horizontal_bars = false;
  /// Stack bar series on a shared category axis.
  bool stacked = false;
  /// Normalize the stack to percentages when stacking is enabled.
  bool percent_stacked = false;
  /// Optional primary value axis title (left vertical axis).
  std::string primary_axis_title;
  /// Optional secondary value axis title (right vertical axis when any series uses secondary_axis).
  std::string secondary_axis_title;

  /// @brief Returns the effective plot kind for the primary series (Combo defaults primary to Bar).
  ChartKind EffectivePrimaryKind() const noexcept {
    return (kind == ChartKind::Combo) ? ChartKind::Bar : kind;
  }

  /// @brief Returns the effective plot kind for extra_series[extra_index].
  ChartKind EffectiveExtraSeriesKind(std::size_t extra_index) const noexcept {
    if (extra_index < extra_series.size() && extra_series[extra_index].kind_override.has_value()) {
      const ChartKind ov = *extra_series[extra_index].kind_override;
      return (ov == ChartKind::Combo) ? ChartKind::Line : ov;
    }
    return (kind == ChartKind::Combo) ? ChartKind::Line : kind;
  }

  /// @brief Returns true when this chart uses mixed series kinds or a secondary value axis.
  bool IsComboOrDualAxis() const noexcept {
    if (kind == ChartKind::Combo) return true;
    const ChartKind base = EffectivePrimaryKind();
    for (std::size_t i = 0; i < extra_series.size(); ++i) {
      if (extra_series[i].secondary_axis || EffectiveExtraSeriesKind(i) != base) return true;
    }
    return false;
  }

  /// @brief Returns true when at least one series binds to the secondary value axis.
  bool HasSecondaryAxis() const noexcept {
    for (const auto& s : extra_series) {
      if (s.secondary_axis) return true;
    }
    return false;
  }

  bool operator==(const OfficeChart&) const = default;
};

/// @brief Embedded or linked video media descriptor for Word and Presentation surfaces.
struct OfficeVideo {
  /// Document-local MediaAsset::id for an embedded video. Takes precedence over source_path.
  std::string media_id;
  /// Display title or filename shown in the video card header.
  std::string title;
  /// Local file path or external media URL.
  std::string source_path;
  /// Video MIME type used for packaging and playback when the asset has no specific video type.
  std::string mime_type = "video/mp4";
  /// Formatted duration label (for example, "01:45").
  std::string duration_text = "01:30";
  /// Preferred display width in typographic points.
  double width_pt = 460.0;
  /// Preferred display height in typographic points.
  double height_pt = 258.0;

  bool operator==(const OfficeVideo&) const = default;
};

} // namespace huxerui::office
