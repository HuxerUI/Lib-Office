#pragma once

/// @file
/// @brief Word blocks, sections, page settings and review data.
///
/// Include <huxerui/office/word/model.h> or <huxerui/office.h> and link HuxerUI::Office.
/// The order of WordDocument::blocks defines the reading order and the block indices used for editing.

#include <huxerui/office/model.h>

namespace huxerui::office {

/// @brief Section header or footer selected for editing.
enum class HeaderFooterVariant : std::uint8_t {
  /// Default running content.
  Default,
  /// Content for the first page.
  First,
  /// Content for even-numbered pages.
  Even,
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
  HeaderFooterVariant kind = HeaderFooterVariant::Default;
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
    /// Added text (w:ins).
    Insertion,
    /// Removed text (w:del).
    Deletion,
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
  /// Column count for this section (1..4).
  std::uint32_t columns = 1;
  /// Horizontal gutter spacing between adjacent columns in typographic points (w:cols/@w:space).
  double column_spacing_pt = 18.0;
  /// Draw a vertical divider rule between columns when true (w:cols/@w:sep).
  bool column_separator = false;
  /// Optional unequal column widths in points when equalWidth="0" (empty means equal-width columns).
  std::vector<double> column_widths_pt;
  /// Distance in points from the top of the paper to the top of the header.
  double header_distance_pt = 36.0;
  /// Distance in points from the bottom of the paper to the bottom of the footer.
  double footer_distance_pt = 36.0;

  bool operator==(const PageSetup&) const = default;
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
  /// An explicit column break advancing flow to the next column (w:br w:type="column").
  ColumnBreak,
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
  /// A DrawingML vector shape block (rectangle, rounded rectangle, ellipse, arrow, star, callout, line).
  Shape,
  /// An interactive OOXML Structured Document Tag (w:sdt) form control (checkbox, dropdown, date picker, text field).
  ContentControl,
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
  /// Centered in-flow paragraph object.
  Inline = 0,
  /// Anchored to the left edge of the printable page.
  SquareLeft,
  /// Anchored to the right edge of the printable page.
  SquareRight,
  /// Softened backdrop layer behind text.
  BehindText,
  /// Elevated floating layer above text.
  InFrontOfText,
  /// Tight text wrap around the shape/image contour.
  Tight,
  /// Text flows above and below without wrapping alongside.
  TopAndBottom,
};

/// @brief A DrawingML vector shape embedded in a Word document.
struct WordShape {
  /// DrawingML preset geometry name ("rect", "roundRect", "ellipse", "triangle", "diamond", "rightArrow", "star5", "callout", "line").
  std::string preset = "roundRect";
  /// Width in typographic points.
  double width_pt = 180.0;
  /// Height in typographic points.
  double height_pt = 72.0;
  /// Optional horizontal floating offset in points when wrap != Inline.
  double offset_x_pt = 0.0;
  /// Optional vertical floating offset in points when wrap != Inline.
  double offset_y_pt = 0.0;
  /// Six-digit uppercase RGB fill hex without '#'.
  std::string fill_rgb = "DBEAFE";
  /// Six-digit uppercase RGB stroke hex without '#'.
  std::string stroke_rgb = "2563EB";
  /// Optional centered label text inside the shape.
  std::string text;
  /// Six-digit uppercase RGB text hex without '#'.
  std::string text_rgb = "1E3A8A";
  /// Clockwise rotation in degrees.
  double rotation_deg = 0.0;
  /// Text wrapping / floating anchor mode for this shape block.
  ImageWrapMode wrap = ImageWrapMode::Inline;

  bool operator==(const WordShape&) const = default;
};

/// @brief Kind of interactive Word Content Control (w:sdt).
enum class ContentControlKind : std::uint8_t {
  /// Editable plain-text or rich-text form field.
  PlainText = 0,
  /// Interactive toggleable checkbox (w14:checkbox).
  CheckBox,
  /// Dropdown or combo-box selection list (w:dropDownList).
  DropDownList,
  /// Date picker form field (w:date).
  DatePicker,
};

/// @brief Interactive OOXML Structured Document Tag (w:sdt) form control.
struct WordContentControl {
  /// Form control widget kind.
  ContentControlKind kind = ContentControlKind::PlainText;
  /// Programmatic control identifier (w:tag).
  std::string tag;
  /// Human-readable control label/title (w:alias).
  std::string alias;
  /// Current text, selected dropdown item, or ISO date string.
  std::string value;
  /// Checked state when kind == ContentControlKind::CheckBox.
  bool checked = false;
  /// Allowed options when kind == ContentControlKind::DropDownList.
  std::vector<std::string> options;
  /// Display date format pattern when kind == ContentControlKind::DatePicker.
  std::string date_format = "yyyy-MM-dd";

  bool operator==(const WordContentControl&) const = default;
};

/// @brief Editable paragraph style definition persisted in word/styles.xml.
struct WordStyleDef {
  /// OOXML style identifier (for example, "Normal", "Heading1", "Heading2", "Quote").
  std::string style_id;
  /// Human-readable display name.
  std::string name;
  /// Font family override (empty inherits document default).
  std::string font_family;
  /// Font size override in points.
  std::optional<double> font_size_pt;
  /// Bold emphasis.
  bool bold = false;
  /// Italic emphasis.
  bool italic = false;
  /// Six-digit uppercase RGB text hex without '#'.
  std::string color_rgb;
  /// Paragraph alignment override.
  ParagraphAlign align = ParagraphAlign::Default;
  /// Spacing before paragraph in points.
  double space_before_pt = 0.0;
  /// Spacing after paragraph in points.
  double space_after_pt = 6.0;
  /// Line spacing multiplier.
  double line_spacing = 1.15;

  bool operator==(const WordStyleDef&) const = default;
};

/// @brief One top-level content block in reading order within a WordDocument.
struct DocumentBlock {
  /// Active block variant discriminator.
  BlockKind kind = BlockKind::Paragraph;
  /// Text for paragraph blocks or paragraph formatting for a standalone image.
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
  /// Populated when kind == BlockKind::Shape.
  WordShape shape;
  /// Populated when kind == BlockKind::ContentControl.
  WordContentControl content_control;
  /// Caption sequence label when this paragraph is an auto-numbered caption (for example, "Figure" or "Table").
  std::string caption_label;
  /// 1-based sequence number assigned to this caption block (0 when not a caption).
  std::uint32_t caption_number = 0;
  /// Target bookmark name when this paragraph contains an updatable cross-reference.
  std::string cross_ref_target;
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
  /// "1 / 3"
  SlashTotal = 0,
  /// "1"
  SimpleNumber,
  /// "Page 1 of 3"
  PageOfTotal,
  /// "第 1 页 共 3 页"
  ChinesePageOf,
  /// "i", "ii", "iii"
  RomanLower,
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
  /// Editable named paragraph style definitions synchronized with word/styles.xml.
  std::vector<WordStyleDef> styles;

  /// @brief Extracts all heading blocks (heading_level 1..6) in document order.
  /// @return Ordered outline items for navigation panels.
  std::vector<OutlineItem> BuildOutline() const;

  bool operator==(const WordDocument&) const = default;
};

} // namespace huxerui::office
