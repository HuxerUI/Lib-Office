#pragma once

/// @file
/// @brief Structured OOXML DOM types and the editable OfficeDocument class (DOCX, XLSX, and PPTX).
///
/// Include <huxerui/office/model.h> (or <huxerui/office.h>) and link HuxerUI::Office.
/// All model structs are owned UTF-8 value types with operator== so they can be stored directly in HuxerUI State.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include <huxerui/data.h>
#include <huxerui/file.h>
#include <huxerui/task.h>

#include <huxerui/office/types.h>

namespace huxerui::office {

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
  /// Short display marker hint ("1." or "-").
  std::string marker;

  bool operator==(const ListInfo&) const = default;
};

/// @brief Alignment of text at a paragraph tab stop.
enum class TabAlign : std::uint8_t {
  Left = 0,
  Center,
  Right,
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
  Top = 0,
  Center,
  Bottom,
};

/// @brief Visual border preset for a Word table.
enum class TableBorderPreset : std::uint8_t {
  All = 0,
  OuterBox,
  ThreeLine,
  None,
  Custom,
};

/// @brief Individually toggled table border edges used by TableBorderPreset::Custom.
struct TableBorderSides {
  bool top = true;
  bool bottom = true;
  bool left = true;
  bool right = true;
  bool inside_h = true;
  bool inside_v = true;

  bool operator==(const TableBorderSides&) const = default;
};

/// @brief One cell inside an OfficeTableRow, including horizontal and vertical merge spans.
struct OfficeTableCell {
  /// Paragraphs contained inside the cell.
  std::vector<OfficeParagraph> paragraphs;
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

  /// @brief Joins all cell paragraphs with newline separators.
  /// @param include_deletions Include tracked deletions when true.
  /// @return Plain UTF-8 cell text.
  std::string PlainText(bool include_deletions = false) const;

  bool operator==(const OfficeTableCell&) const = default;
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

  /// @brief Resolves the effective per-edge borders implied by border_preset and show_borders.
  TableBorderSides EffectiveBorders() const noexcept;

  /// @brief Returns the number of rows in the table.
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
  /// Raw asset bytes; populated only when ParseOptions::extract_media_bytes is true.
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
  /// Target anchor (such as "Sheet1!B3" or "slide:2"), when applicable.
  std::string anchor;
  /// True when the comment is marked resolved.
  bool resolved = false;
  /// Ordered reply messages posted under this comment thread.
  std::vector<std::string> replies;

  bool operator==(const OfficeComment&) const = default;
};

/// @brief A Word footnote or endnote entry.
struct Footnote {
  /// Note identifier referenced from the document body.
  std::string id;
  /// True for endnotes; false for footnotes.
  bool is_endnote = false;
  /// Paragraphs comprising the note body.
  std::vector<OfficeParagraph> paragraphs;
  /// 0-based anchor Word block index referencing this footnote.
  std::size_t anchor_block = 0;

  /// @brief Concatenates the note's paragraphs with newline separators.
  /// @return Plain UTF-8 note text.
  std::string PlainText() const;

  bool operator==(const Footnote&) const = default;
};

/// @brief Header or footer content attached to a Word section.
struct HeaderFooter {
  /// True for a page footer; false for a page header.
  bool is_footer = false;
  /// Header/footer variant ("default", "first", or "even").
  std::string kind;
  /// Paragraphs inside the header or footer.
  std::vector<OfficeParagraph> paragraphs;
  /// Tables inside the header or footer.
  std::vector<OfficeTable> tables;

  /// @brief Concatenates header/footer paragraphs into plain UTF-8 text.
  /// @return Plain UTF-8 text.
  std::string PlainText() const;

  bool operator==(const HeaderFooter&) const = default;
};

/// @brief A tracked insertion or deletion captured from Word revision markup.
struct TrackedChange {
  /// Whether the revision added or removed text.
  enum class Kind {
    Insertion, ///< Added text (w:ins).
    Deletion,  ///< Removed text (w:del).
  };

  /// Revision kind.
  Kind kind = Kind::Insertion;
  /// Revision identifier (w:id).
  std::string id;
  /// Author recorded on the revision element.
  std::string author;
  /// Revision timestamp string.
  std::string date;
  /// Affected plain text.
  std::string text;
  /// Human-readable block locator (for example, "docx:block=4").
  std::string locator;

  bool operator==(const TrackedChange&) const = default;
};

/// @brief Page dimensions and margins for a Word document section, expressed in typographic points.
struct PageSetup {
  /// Page width in points (default A4: 595.3 pt).
  double width_pt = 595.3;
  /// Page height in points (default A4: 841.9 pt).
  double height_pt = 841.9;
  /// True for landscape orientation.
  bool landscape = false;
  /// Top margin in points.
  double margin_top_pt = 72.0;
  /// Bottom margin in points.
  double margin_bottom_pt = 72.0;
  /// Left margin in points.
  double margin_left_pt = 90.0;
  /// Right margin in points.
  double margin_right_pt = 90.0;
  /// Column count for this section (1..3).
  std::uint32_t columns = 1;

  bool operator==(const PageSetup&) const = default;
};

/// @brief Chart visualization family for embedded OfficeChart objects.
enum class ChartKind {
  Bar,  ///< Vertical column / bar chart.
  Line, ///< Connected data-point line chart.
  Pie,  ///< Proportional pie chart.
};

/// @brief Additional numeric data series plotted alongside OfficeChart::values.
struct ChartSeries {
  /// Series display name shown in the chart legend.
  std::string name;
  /// Numeric data values aligned with OfficeChart::categories.
  std::vector<double> values;
  /// Optional six-digit uppercase RGB hex color without '#'.
  std::string color_rgb;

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
  /// Optional additional numeric series for clustered bar or multi-line charts.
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
  /// Whether the series or category legend is visible.
  bool show_legend = true;

  bool operator==(const OfficeChart&) const = default;
};

/// @brief Embedded or linked video media descriptor for Word and Presentation surfaces.
struct OfficeVideo {
  /// Optional document-local MediaAsset::id when backed by packaged media.
  std::string media_id;
  /// Display title or filename shown in the video card header.
  std::string title;
  /// Local file path or external media URL.
  std::string source_path;
  /// MIME content type (for example, "video/mp4").
  std::string mime_type = "video/mp4";
  /// Formatted duration label (for example, "01:45").
  std::string duration_text = "01:30";
  /// Preferred display width in typographic points.
  double width_pt = 460.0;
  /// Preferred display height in typographic points.
  double height_pt = 258.0;

  bool operator==(const OfficeVideo&) const = default;
};

/// @brief Kind of top-level flow block inside a WordDocument.
enum class BlockKind {
  /// An OfficeParagraph block.
  Paragraph,
  /// An OfficeTable block.
  Table,
  /// A floating or anchored textbox extracted from DrawingML or VML.
  TextBox,
  /// An explicit hard page break.
  PageBreak,
  /// A section break.
  SectionBreak,
  /// An embedded picture referencing OfficeDocument::Media() by image_id.
  Image,
  /// An embedded or linked video media card.
  Video,
  /// An embedded visual data chart.
  Chart,
  /// A horizontal rule divider line.
  HorizontalRule,
  /// A structured, updatable Table of Contents block with dynamic page numbers.
  Toc,
};

/// @brief One resolved heading entry inside a structured Word Table of Contents block.
struct OfficeTocEntry {
  /// 0-based target heading block index in WordDocument::blocks.
  std::size_t target_block_index = 0;
  /// Heading depth 1 through 6.
  std::uint32_t level = 1;
  /// Plain UTF-8 heading title.
  std::string title;
  /// 1-based physical page number resolved during pagination or parsed from OOXML.
  std::size_t page_number = 1;

  bool operator==(const OfficeTocEntry&) const = default;
};

/// @brief Structured Table of Contents block metadata and entries.
struct OfficeToc {
  /// Heading displayed at the top of the TOC block.
  std::string title = "Table of Contents";
  /// Maximum heading depth included when generating or updating entries (1..6).
  std::uint32_t max_level = 3;
  /// Display dotted leaders and right-aligned page numbers when true.
  bool show_page_numbers = true;
  /// Generated or parsed TOC entries in reading order.
  std::vector<OfficeTocEntry> entries;

  bool operator==(const OfficeToc&) const = default;
};

/// @brief Text wrapping layout mode for an embedded Word image block.
enum class ImageWrapMode : std::uint8_t {
  Inline = 0,     ///< Centered in-flow paragraph object.
  SquareLeft,     ///< Anchored to the left edge of the printable page.
  SquareRight,    ///< Anchored to the right edge of the printable page.
  BehindText,     ///< Softened backdrop layer behind text.
  InFrontOfText,  ///< Elevated floating layer above text.
};

/// @brief One top-level content block in reading order within a WordDocument.
struct DocumentBlock {
  /// Active block variant discriminator.
  BlockKind kind = BlockKind::Paragraph;
  /// Populated when kind == BlockKind::Paragraph.
  OfficeParagraph paragraph;
  /// Populated when kind == BlockKind::Table.
  OfficeTable table;
  /// Populated when kind == BlockKind::TextBox.
  std::vector<OfficeParagraph> textbox_paragraphs;
  /// Document-local MediaAsset::id when kind == BlockKind::Image.
  std::string image_id;
  /// Caption or alt text rendered beneath an embedded Image block.
  std::string image_caption;
  /// Image width percentage relative to printable page width (25..100).
  double image_width_percent = 80.0;
  /// Text wrapping / alignment mode for an Image block.
  ImageWrapMode image_wrap = ImageWrapMode::Inline;
  /// Populated when kind == BlockKind::Video.
  OfficeVideo video;
  /// Populated when kind == BlockKind::Chart.
  OfficeChart chart;
  /// Populated when kind == BlockKind::Toc.
  OfficeToc toc;
  /// Target 0-based index into WordDocument::sections when kind == BlockKind::SectionBreak.
  std::size_t section_index = 0;
  /// True when a SectionBreak starts a new section continuously on the same page instead of a new page.
  bool section_continuous = false;

  bool operator==(const DocumentBlock&) const = default;
};

/// @brief One heading entry in a Word document outline tree.
struct OutlineItem {
  /// 0-based index into WordDocument::blocks.
  std::size_t block_index = 0;
  /// Heading depth 1 through 6.
  std::uint32_t level = 1;
  /// Plain UTF-8 heading text.
  std::string title;

  bool operator==(const OutlineItem&) const = default;
};

/// @brief Page number formatting preset used in Word page footers.
enum class PageNumberFormat : std::uint8_t {
  SlashTotal = 0,  ///< "1 / 3"
  SimpleNumber,    ///< "1"
  PageOfTotal,     ///< "Page 1 of 3"
  ChinesePageOf,   ///< "第 1 页 共 3 页"
  RomanLower,      ///< "i", "ii", "iii"
};

/// @brief Parsed and editable payload of a WordprocessingML (.docx) document.
struct WordDocument {
  /// Top-level document body blocks in reading order.
  std::vector<DocumentBlock> blocks;
  /// Page geometry for each document section.
  std::vector<PageSetup> sections;
  /// Section headers and footers.
  std::vector<HeaderFooter> headers_footers;
  /// Footnotes referenced from the body.
  std::vector<Footnote> footnotes;
  /// Endnotes referenced from the body.
  std::vector<Footnote> endnotes;
  /// Review comments.
  std::vector<OfficeComment> comments;
  /// Tracked insertions and deletions.
  std::vector<TrackedChange> tracked_changes;
  /// Unique font family names observed while parsing runs.
  std::vector<std::string> fonts_used;
  /// Unique paragraph style identifiers observed while parsing blocks.
  std::vector<std::string> styles_used;
  /// Optional diagonal watermark text displayed on A4 pages (empty when disabled).
  std::string watermark_text;
  /// Optional six-digit uppercase RGB page background tint hex without '#'.
  std::string page_color_rgb;
  /// Simple running header text rendered at the top of A4 pages.
  std::string header_text;
  /// Simple running footer text rendered at the bottom of A4 pages.
  std::string footer_text;
  /// Use separate header/footer text on page 1 when true (<w:titlePg/>).
  bool different_first_page = false;
  /// Use separate header/footer text on even-numbered pages when true.
  bool different_odd_even = false;
  /// Optional header text shown on page 1 when different_first_page is true.
  std::string first_page_header_text;
  /// Optional footer text shown on page 1 when different_first_page is true.
  std::string first_page_footer_text;
  /// Optional header text shown on even pages when different_odd_even is true.
  std::string even_page_header_text;
  /// Optional footer text shown on even pages when different_odd_even is true.
  std::string even_page_footer_text;
  /// Horizontal alignment for running header text.
  ParagraphAlign header_align = ParagraphAlign::Right;
  /// Horizontal alignment for running footer text.
  ParagraphAlign footer_align = ParagraphAlign::Left;
  /// Show page number indicator in the page footer when true.
  bool show_page_numbers = true;
  /// Formatting preset applied to rendered page numbers.
  PageNumberFormat page_number_format = PageNumberFormat::SlashTotal;
  /// Horizontal alignment for rendered page numbers.
  ParagraphAlign page_number_align = ParagraphAlign::Right;
  /// Multi-column page layout hint (1..3).
  std::uint32_t columns = 1;

  /// @brief Extracts all heading blocks (heading_level 1..6) in document order.
  /// @return Ordered outline items for navigation panels.
  std::vector<OutlineItem> BuildOutline() const;

  bool operator==(const WordDocument&) const = default;
};

/// @brief Typed value category of an OfficeCell.
enum class CellValueType {
  Empty,   ///< Unpopulated cell.
  String,  ///< Shared, inline, or string-formula text value.
  Number,  ///< IEEE-754 numeric value.
  Boolean, ///< Logical TRUE/FALSE value.
  Date,    ///< Numeric Excel serial date or ISO date value.
  Formula, ///< Cell with a formula expression and optional cached value.
  Error,   ///< Excel error literal such as #DIV/0!, #REF!, #VALUE!, or #NAME?.
};

/// @brief Visibility state of a worksheet tab in a workbook.
enum class SheetVisibility {
  Visible,    ///< Displayed in the tab bar.
  Hidden,     ///< Hidden via UI but unhideable by the user.
  VeryHidden, ///< Hidden via workbook state="veryHidden".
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
  /// Explicit top border drawn over the gridline.
  bool border_top = false;
  /// Explicit bottom border drawn over the gridline.
  bool border_bottom = false;
  /// Explicit left border drawn over the gridline.
  bool border_left = false;
  /// Explicit right border drawn over the gridline.
  bool border_right = false;
  /// Six-digit uppercase RGB hex border color without '#', or empty for default slate.
  std::string border_rgb;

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
};

/// @brief List-based data validation rule attached to a rectangular cell range.
struct DataValidationRule {
  std::uint32_t start_row = 1;
  std::uint32_t start_col = 1;
  std::uint32_t end_row = 1;
  std::uint32_t end_col = 1;
  std::vector<std::string> allowed_values;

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

  bool operator==(const ConditionalRule&) const = default;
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
  void SetCellInput(std::uint32_t row, std::uint32_t col, std::string_view input);

  /// @brief Re-evaluates all formula cells in this worksheet and updates formula_count and formula_error_count.
  /// @param workbook Optional enclosing workbook enabling cross-sheet references (e.g. Sheet2!A1).
  void RecalculateFormulas(const Workbook* workbook = nullptr);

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

/// @brief Semantic role of a positioned element on a presentation slide.
enum class SlideElementKind {
  Title,    ///< Title or centered-title placeholder.
  Subtitle, ///< Subtitle placeholder.
  Body,     ///< Main body content placeholder.
  TextBox,  ///< Free-form text shape.
  Table,    ///< DrawingML table inside a graphicFrame.
  Picture,  ///< Embedded image shape.
  Group,    ///< Composite group of nested child elements (p:grpSp).
  Chart,    ///< Embedded chart graphic.
  Diagram,  ///< SmartArt / diagram graphic placeholder.
  Shape,    ///< Unclassified graphic or geometric shape.
  Video,    ///< Embedded or linked video player card.
};

/// @brief Geometric vector preset for slide shape elements.
enum class SlideShapeKind {
  /// Default non-geometric text container.
  None,
  /// Sharp-cornered rectangle.
  Rectangle,
  /// Rounded rectangle card.
  RoundedRect,
  /// Circle or ellipse.
  Ellipse,
  /// Block right-pointing arrow.
  ArrowRight,
  /// Pill-shaped highlight badge.
  Badge,
  /// Straight vector line segment.
  Line,
  /// Double-headed horizontal arrow.
  DoubleArrow,
  /// Elbow or straight connector line with end arrowhead.
  Connector,
};

/// @brief Click-step entrance animation effect played on a SlideElement during slideshow mode.
enum class EntranceAnimation {
  None,   ///< Always visible immediately when the slide enters.
  Appear, ///< Appears instantaneously on click step.
  Fade,   ///< Fades smoothly in on click step.
  FlyIn,  ///< Slides upward into place while fading in on click step.
};

/// @brief One positioned element on a PowerPoint slide.
struct SlideElement {
  /// Semantic element category.
  SlideElementKind kind = SlideElementKind::Shape;
  /// Vector shape geometry preset when kind == SlideElementKind::Shape.
  SlideShapeKind shape_kind = SlideShapeKind::None;
  /// Click-step entrance animation played in slideshow mode.
  EntranceAnimation entrance_animation = EntranceAnimation::None;
  /// Shape identifier (cNvPr/@id).
  std::string id;
  /// Shape display name (cNvPr/@name).
  std::string name;
  /// Optional logical group identifier linking sibling elements moved together.
  std::string group_id;
  /// Horizontal offset from the slide's top-left corner in typographic points.
  double x_pt = 0.0;
  /// Vertical offset from the slide's top-left corner in typographic points.
  double y_pt = 0.0;
  /// Element width in typographic points.
  double width_pt = 0.0;
  /// Element height in typographic points.
  double height_pt = 0.0;
  /// Clockwise rotation angle in degrees.
  double rotation_deg = 0.0;
  /// Element fill opacity multiplier in [0.1, 1.0].
  double opacity = 1.0;
  /// True when a soft drop shadow is rendered beneath the element.
  bool has_shadow = false;
  /// True when the element outline uses a dashed stroke pattern.
  bool dashed_stroke = false;
  /// True when a text box is rendered without a visible border or card background.
  bool borderless = false;
  /// Optional six-digit uppercase RGB hex shape fill color without '#'.
  std::string fill_rgb;
  /// Optional six-digit uppercase RGB hex second stop for a linear gradient fill.
  std::string gradient_end_rgb;
  /// Optional six-digit uppercase RGB hex shape outline color without '#'.
  std::string stroke_rgb;
  /// Optional six-digit uppercase RGB hex text foreground color without '#'.
  std::string text_rgb;
  /// Optional explicit font size in typographic points.
  std::optional<double> font_size_pt;
  /// Optional horizontal text alignment override inside the element.
  ParagraphAlign align = ParagraphAlign::Default;
  /// Paragraphs contained in text shapes and placeholders.
  std::vector<OfficeParagraph> paragraphs;
  /// Populated when kind == SlideElementKind::Table.
  std::optional<OfficeTable> table;
  /// Document-local MediaAsset::id when kind == SlideElementKind::Picture.
  std::string image_id;
  /// Alternative description text for images.
  std::string alt_text;
  /// Populated when kind == SlideElementKind::Video.
  std::optional<OfficeVideo> video;
  /// Populated when kind == SlideElementKind::Chart.
  std::optional<OfficeChart> chart;
  /// Nested elements when kind == SlideElementKind::Group.
  std::vector<SlideElement> children;

  /// @brief Flattens paragraph, table, and child-group text into plain UTF-8 text.
  /// @return Plain UTF-8 element text.
  std::string PlainText() const;

  bool operator==(const SlideElement&) const = default;
};

/// @brief Lightweight descriptor returned by PresentationReader::SlideSummaries() without parsing slide XML.
struct SlideSummary {
  /// 0-based slide index in presentation order.
  std::size_t index = 0;
  /// Numeric slide identifier from presentation.xml.
  std::string slide_id;
  /// Canonical OPC part path (for example, "ppt/slides/slide1.xml").
  std::string part_path;
  /// Cached title preview when available, or empty before parsing.
  std::string title_preview;
  /// True when the slide is marked hidden.
  bool hidden = false;

  bool operator==(const SlideSummary&) const = default;
};

/// @brief One parsed and editable slide in a Presentation.
struct Slide {
  /// 1-based presentation order index.
  std::uint32_t index = 0;
  /// Numeric slide identifier from presentation.xml.
  std::string slide_id;
  /// Slide layout display name resolved from the slideLayout relationship, when available.
  std::string layout_name;
  /// Primary title text extracted from the Title placeholder.
  std::string title;
  /// True when show="0" on <p:sld>.
  bool hidden = false;
  /// Ordered visual elements on the slide.
  std::vector<SlideElement> elements;
  /// Speaker notes paragraphs parsed from the linked notesSlide part.
  std::vector<OfficeParagraph> notes;
  /// Slide review comments.
  std::vector<OfficeComment> comments;
  /// Slide transition effect name ("none", "fade", "push", "wipe", "zoom").
  std::string transition = "none";
  /// Optional six-digit uppercase RGB custom slide background override without '#'.
  std::string background_rgb;

  /// @brief Concatenates speaker notes paragraphs with newline separators.
  /// @return Plain UTF-8 speaker notes text.
  std::string NotesText() const;

  bool operator==(const Slide&) const = default;
};

/// @brief Slide Master branding, header/footer, and shared visual defaults applied across a Presentation.
struct SlideMaster {
  /// Optional header text displayed near the top of content slides.
  std::string header_text;
  /// Optional footer text displayed near the bottom of slides.
  std::string footer_text;
  /// Optional brand or logo text badge rendered in the slide header corner.
  std::string logo_text;
  /// Optional six-digit uppercase RGB accent override without '#'.
  std::string accent_rgb;
  /// Optional six-digit uppercase RGB default slide background without '#'.
  std::string background_rgb;
  /// Optional default font family applied across master text.
  std::string font_family;
  /// Whether slide numbers are displayed in the footer.
  bool show_slide_number = true;

  bool operator==(const SlideMaster&) const = default;
};

/// @brief Parsed and editable payload of a PresentationML (.pptx) deck.
struct Presentation {
  /// Slide canvas width in typographic points (default 16:9 widescreen: 960 pt).
  double slide_width_pt = 960.0;
  /// Slide canvas height in typographic points (default 16:9 widescreen: 540 pt).
  double slide_height_pt = 540.0;
  /// Slides in presentation order.
  std::vector<Slide> slides;
  /// Unique font family names observed while parsing slide runs.
  std::vector<std::string> fonts_used;
  /// Visual presentation theme identifier ("wps_coral", "office_blue", "emerald", "midnight", "minimal").
  std::string theme_id = "wps_coral";
  /// Presentation-wide Slide Master settings synced across all slides.
  SlideMaster master;

  bool operator==(const Presentation&) const = default;
};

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

  /// @brief Creates a new empty Word document seeded with a level-1 title heading.
  /// @param title Initial document title stored in metadata and the first heading block.
  /// @return New OfficeDocument with DocumentFormat::Docx.
  static OfficeDocument CreateWord(std::string title = "Untitled Document");

  /// @brief Creates a new workbook seeded with one empty worksheet named "Sheet1".
  /// @param title Initial workbook title stored in metadata.
  /// @return New OfficeDocument with DocumentFormat::Xlsx.
  static OfficeDocument CreateWorkbook(std::string title = "Untitled Workbook");

  /// @brief Creates a new 16:9 presentation seeded with one title slide.
  /// @param title Initial presentation title stored in metadata and slide 1.
  /// @return New OfficeDocument with DocumentFormat::Pptx.
  static OfficeDocument CreatePresentation(std::string title = "Untitled Presentation");

  /// @brief Returns the active document format.
  DocumentFormat Format() const noexcept { return format_; }

  /// @brief Sets the active document format tag.
  /// @param format New format tag.
  void SetFormat(DocumentFormat format) noexcept { format_ = format; }

  /// @brief Returns detected authoring suite details.
  const ProducerInfo& Producer() const noexcept { return producer_; }
  /// @brief Returns mutable authoring suite details.
  ProducerInfo& Producer() noexcept { return producer_; }

  /// @brief Returns Dublin Core, extended, and custom document metadata.
  const DocumentMetadata& Metadata() const noexcept { return metadata_; }
  /// @brief Returns mutable document metadata.
  DocumentMetadata& Metadata() noexcept { return metadata_; }

  /// @brief Returns the WordDocument payload, or nullptr if not populated.
  const WordDocument* Word() const noexcept { return word_ ? &*word_ : nullptr; }
  /// @brief Returns the mutable WordDocument payload, or nullptr if not populated.
  WordDocument* Word() noexcept { return word_ ? &*word_ : nullptr; }
  /// @brief Initializes the WordDocument payload if absent and sets Format() to Docx.
  /// @return Mutable reference to the WordDocument payload.
  WordDocument& EnsureWord();

  /// @brief Returns the Workbook payload, or nullptr if not populated.
  const Workbook* WorkbookData() const noexcept { return workbook_ ? &*workbook_ : nullptr; }
  /// @brief Returns the mutable Workbook payload, or nullptr if not populated.
  Workbook* WorkbookData() noexcept { return workbook_ ? &*workbook_ : nullptr; }
  /// @brief Initializes the Workbook payload if absent and sets Format() to Xlsx.
  /// @return Mutable reference to the Workbook payload.
  Workbook& EnsureWorkbook();

  /// @brief Returns the Presentation payload, or nullptr if not populated.
  const Presentation* PresentationData() const noexcept { return presentation_ ? &*presentation_ : nullptr; }
  /// @brief Returns the mutable Presentation payload, or nullptr if not populated.
  Presentation* PresentationData() noexcept { return presentation_ ? &*presentation_ : nullptr; }
  /// @brief Initializes the Presentation payload if absent and sets Format() to Pptx.
  /// @return Mutable reference to the Presentation payload.
  Presentation& EnsurePresentation();

  /// @brief Returns the embedded media manifest.
  const std::vector<MediaAsset>& Media() const noexcept { return media_; }
  /// @brief Returns the mutable embedded media manifest.
  std::vector<MediaAsset>& Media() noexcept { return media_; }

  /// @brief Looks up a media asset by its document-local identifier.
  /// @param id Asset identifier such as "media_1".
  /// @return Pointer to the matching MediaAsset, or nullptr if absent.
  const MediaAsset* FindMedia(std::string_view id) const noexcept;

  /// @brief Searches paragraphs, tables, worksheet cells/formulas, or slides for query.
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
  /// @param block_index 0-based index into Word()->blocks.
  /// @param text Replacement UTF-8 text.
  /// @return True when block_index named a Paragraph block and was updated.
  bool SetParagraphText(std::size_t block_index, std::string text);

  /// @brief Appends a new paragraph or heading block to the end of the Word document.
  /// @param text UTF-8 text of the new block.
  /// @param heading_level Heading depth 1..6, or 0 for body text.
  /// @return 0-based index of the newly appended block.
  std::size_t AppendParagraph(std::string text, std::uint32_t heading_level = 0);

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
  /// @return 0-based index of the newly added worksheet.
  std::size_t AddWorksheet(std::string name);

  /// @brief Renames an existing worksheet tab.
  /// @param sheet_index 0-based worksheet index.
  /// @param new_name Nonempty UTF-8 tab name.
  /// @return True when sheet_index and new_name were valid.
  bool RenameWorksheet(std::size_t sheet_index, std::string new_name);

  /// @brief Appends a new slide to the presentation.
  /// @param title Optional slide title (defaults to "Slide N").
  /// @param body Optional initial body paragraph text.
  /// @return 0-based index of the new slide.
  std::size_t AddSlide(std::string title = {}, std::string body = {});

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
  /// @param destination Target file path whose parent directory must exist.
  /// @param options Packaging options.
  /// @return Success or OfficeError.
  OfficeResult<void> Save(const File& destination, WriteOptions options = {}) const;

  /// @brief Serializes on a worker thread and writes this document asynchronously.
  /// @param destination Target file path retained by the task.
  /// @param options Packaging options.
  /// @return Task yielding success or OfficeError on the application thread.
  Task<OfficeResult<void>> SaveAsync(File destination, WriteOptions options = {}) const;

  bool operator==(const OfficeDocument&) const = default;

private:
  DocumentFormat format_ = DocumentFormat::Unknown;
  ProducerInfo producer_;
  DocumentMetadata metadata_;
  std::optional<WordDocument> word_;
  std::optional<Workbook> workbook_;
  std::optional<Presentation> presentation_;
  std::vector<MediaAsset> media_;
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
  /// @return Pair of {row, col} on success, or std::nullopt if malformed.
  static std::optional<std::pair<std::uint32_t, std::uint32_t>> Parse(std::string_view a1_ref);
};

} // namespace huxerui::office
