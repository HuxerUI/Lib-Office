#pragma once

/// @file
/// @brief Presentation slides, master settings, shape geometry and visual effects.
///
/// Include <huxerui/office/presentation/model.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Slide and element indices start at zero. Slide::index is the one-based slide number.

#include <huxerui/office/model.h>

namespace huxerui::office {

/// @brief Visual effect used when entering a slide.
enum class SlideTransitionEffect : std::uint8_t {
  /// Switch immediately.
  None,
  /// Fade between slides.
  Fade,
  /// Push the previous slide off the stage.
  Push,
  /// Reveal the new slide with a moving edge.
  Wipe,
  /// Scale the incoming slide into place.
  Zoom,
  /// Smoothly interpolate matching elements across consecutive slides.
  Morph,
};

/// @brief Built-in color schemes for the slide stage.
enum class SlideTheme : std::uint8_t {
  /// White canvas with coral accents.
  WpsCoral,
  /// White canvas with blue accents.
  OfficeBlue,
  /// Pale green canvas with green accents.
  Emerald,
  /// Dark navy canvas with light text.
  Midnight,
  /// Violet accents and dark purple headings.
  Royal,
  /// Neutral grayscale palette.
  Minimal,
};

/// @brief Built-in slide layout presets for the editor.
enum class SlideLayout : std::uint8_t {
  /// Title and subtitle.
  TitleSlide,
  /// Title above the main content.
  TitleAndContent,
  /// Two side-by-side content areas.
  TwoColumn,
  /// Heading for a new section.
  SectionHeader,
  /// Image with a caption.
  PictureAndCaption,
  /// Unstructured slide.
  Blank,
};

/// @brief Built-in layout name used by PowerPoint. Imported layouts may have custom names.
/// @param layout Built-in slide layout.
/// @return Static UTF-8 name associated with the built-in preset.
std::string_view SlideLayoutName(SlideLayout layout) noexcept;

/// @brief OOXML transition element name, without the namespace prefix.
/// @param transition Effect to convert to an OOXML name.
/// @return Local XML element name, or "none" when no effect is configured.
std::string_view SlideTransitionName(SlideTransitionEffect transition) noexcept;

/// @brief Semantic role of a positioned element on a presentation slide.
enum class SlideElementKind {
  /// Title or centered-title placeholder.
  Title,
  /// Subtitle placeholder.
  Subtitle,
  /// Main body content placeholder.
  Body,
  /// Free-form text shape.
  TextBox,
  /// DrawingML table inside a graphicFrame.
  Table,
  /// Embedded image shape.
  Picture,
  /// Composite group of nested child elements (p:grpSp).
  Group,
  /// Embedded chart graphic.
  Chart,
  /// SmartArt / diagram graphic placeholder.
  Diagram,
  /// Unclassified graphic or geometric shape.
  Shape,
  /// Embedded or linked video player card.
  Video,
  /// Embedded or linked audio playback clip.
  Audio,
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
  /// Isosceles triangle.
  Triangle,
  /// Diamond / rhombus flowchart decision shape.
  Diamond,
  /// Regular pentagon.
  Pentagon,
  /// Regular hexagon.
  Hexagon,
  /// Five-pointed star.
  Star5,
  /// Rectangular speech callout bubble.
  CalloutRect,
  /// Block left-pointing arrow.
  ArrowLeft,
  /// Block upward arrow.
  ArrowUp,
  /// Block downward arrow.
  ArrowDown,
  /// Soft cloud shape.
  Cloud,
};

/// @brief Click-step animation effect played on a SlideElement during slideshow mode.
enum class EntranceAnimation {
  /// Always visible immediately when the slide enters.
  None,
  /// Appears instantaneously on click step.
  Appear,
  /// Fades smoothly in on click step.
  Fade,
  /// Slides upward into place while fading in on click step.
  FlyIn,
  /// Emphasis pulse highlight on click step.
  Pulse,
  /// Exit fade-out on click step.
  FadeOut,
  /// Linear motion path translating by (motion_dx_pt, motion_dy_pt).
  MotionPath,
};

/// @brief Embedded or linked presentation audio clip (MP3 / WAV / M4A / OGG).
struct OfficeAudio {
  /// Display label shown on the slide audio badge.
  std::string title;
  /// Document-local MediaAsset::id when embedded inside the package.
  std::string media_id;
  /// External file path or URL when linked.
  std::string source_path;
  /// MIME type (for example, "audio/mpeg" or "audio/wav").
  std::string mime_type = "audio/mpeg";
  /// Human-readable duration label (for example, "01:45").
  std::string duration_text;
  /// Loop audio playback until stopped when true.
  bool loop = false;
  /// Continue playing across subsequent slides during slideshow mode when true.
  bool play_across_slides = false;
  /// Start playing automatically when entering the slide.
  bool auto_play = false;

  bool operator==(const OfficeAudio&) const = default;
};

/// @brief Timing trigger mode for a slide element animation step.
enum class AnimationTrigger : std::uint8_t {
  /// Starts when the presenter advances to the next click step.
  OnClick,
  /// Plays simultaneously with the preceding animation step.
  WithPrevious,
  /// Plays automatically immediately after the preceding animation step finishes.
  AfterPrevious,
};

/// @brief Fraction of the source picture removed at each edge. Negative values add space.
struct SlidePictureCrop {
  /// Left edge relative to the original width.
  double left = 0;
  /// Right edge relative to the original width.
  double right = 0;
  /// Top edge relative to the original height.
  double top = 0;
  /// Bottom edge relative to the original height.
  double bottom = 0;

  bool operator==(const SlidePictureCrop&) const = default;
};

/// @brief DrawingML text frame insets, flow and fitting.
struct SlideTextFrame {
  /// Distances from the element edges in points.
  TableCellMargins insets{7.2, 7.2, 3.6, 3.6};
  /// Vertical alignment of the text block.
  TableVerticalAlign anchor = TableVerticalAlign::Top;
  /// Shrink-to-fit multiplier applied to run sizes.
  double font_scale = 1;
  /// Clockwise text orientation in degrees, independent of shape rotation.
  int rotation_deg = 0;
  /// Allow automatic line wrapping.
  bool wrap = true;

  bool operator==(const SlideTextFrame&) const = default;
};

/// @brief Path drawing primitive inside a DrawingML custom geometry (<a:custGeom>).
enum class CustomPathOp : std::uint8_t {
  /// Move current point to (x, y).
  MoveTo = 0,
  /// Straight line segment to (x, y).
  LineTo,
  /// Cubic Bezier curve through control points (x1, y1), (x2, y2) to (x, y).
  CubicTo,
  /// Quadratic Bezier curve through control point (x1, y1) to (x, y).
  QuadTo,
  /// Elliptical arc with radii (x = wR, y = hR), start angle x1 deg, sweep angle y1 deg.
  ArcTo,
  /// Close the current subpath.
  Close,
};

/// @brief One command in a CustomGeometryPath.
struct CustomPathCommand {
  /// Primitive operation kind.
  CustomPathOp op = CustomPathOp::MoveTo;
  /// Target X coordinate (or horizontal radius wR for ArcTo).
  double x = 0.0;
  /// Target Y coordinate (or vertical radius hR for ArcTo).
  double y = 0.0;
  /// First control point X (or start angle in degrees for ArcTo).
  double x1 = 0.0;
  /// First control point Y (or sweep angle in degrees for ArcTo).
  double y1 = 0.0;
  /// Second control point X (CubicTo only).
  double x2 = 0.0;
  /// Second control point Y (CubicTo only).
  double y2 = 0.0;

  bool operator==(const CustomPathCommand&) const = default;
};

/// @brief Vector path parsed from DrawingML <a:custGeom><a:pathLst><a:path>.
struct CustomGeometryPath {
  /// Coordinate space width in path units (scaled to SlideElement::width_pt).
  double width = 100.0;
  /// Coordinate space height in path units (scaled to SlideElement::height_pt).
  double height = 100.0;
  /// Fill this subpath when true.
  bool fill = true;
  /// Stroke this subpath when true.
  bool stroke = true;
  /// Ordered path drawing commands.
  std::vector<CustomPathCommand> commands;

  bool operator==(const CustomGeometryPath&) const = default;
};

/// @brief Layout preset for an editable SmartArt diagram element.
enum class SmartArtLayout : std::uint8_t {
  /// Horizontal sequential process steps connected by directional arrows.
  Process = 0,
  /// Vertical stacked accent cards.
  List,
  /// Nodes arranged evenly around a circular cycle.
  Cycle,
  /// Top-down root-to-children hierarchy diagram.
  Hierarchy,
  /// Stacked pyramid tiers widening from apex to base.
  Pyramid,
};

/// @brief One editable text node inside a SmartArtDiagram.
struct SmartArtNode {
  /// Display text rendered inside the diagram node.
  std::string text;
  /// Optional six-digit uppercase RGB fill color without '#' (empty uses default palette).
  std::string fill_rgb;

  bool operator==(const SmartArtNode&) const = default;
};

/// @brief Structured editable SmartArt diagram definition synchronized with SlideElement::children.
struct SmartArtDiagram {
  /// Visual layout geometry family.
  SmartArtLayout layout = SmartArtLayout::Process;
  /// Ordered list of editable diagram nodes.
  std::vector<SmartArtNode> nodes;

  bool operator==(const SmartArtDiagram&) const = default;
};

/// @brief One positioned element on a PowerPoint slide.
struct SlideElement {
  /// Semantic element category.
  SlideElementKind kind = SlideElementKind::Shape;
  /// Vector shape geometry preset when kind == SlideElementKind::Shape.
  SlideShapeKind shape_kind = SlideShapeKind::None;
  /// Custom DrawingML vector paths (<a:custGeom>) scaled to (width_pt, height_pt).
  std::vector<CustomGeometryPath> custom_paths;
  /// Click-step entrance animation played in slideshow mode.
  EntranceAnimation entrance_animation = EntranceAnimation::None;
  /// Timing trigger mode when entrance_animation != EntranceAnimation::None.
  AnimationTrigger animation_trigger = AnimationTrigger::OnClick;
  /// Animation playback duration in milliseconds.
  std::uint32_t animation_duration_ms = 500;
  /// Delay before animation playback begins in milliseconds.
  std::uint32_t animation_delay_ms = 0;
  /// Explicit 1-based playback order on the slide timeline (0 = natural element order).
  std::uint32_t animation_order = 0;
  /// Horizontal displacement in points for EntranceAnimation::MotionPath.
  double motion_dx_pt = 0.0;
  /// Vertical displacement in points for EntranceAnimation::MotionPath.
  double motion_dy_pt = 0.0;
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
  /// Linear gradient angle in degrees clockwise from left-to-right (0 = horizontal, 90 = top-to-bottom).
  double gradient_angle_deg = 90.0;
  /// Optional six-digit uppercase RGB hex shape outline color without '#'.
  std::string stroke_rgb;
  /// Optional six-digit uppercase RGB hex text foreground color without '#'.
  std::string text_rgb;
  /// Optional 0-based sibling element index anchored to a connector's start endpoint (`stCxn`).
  std::optional<std::size_t> connect_start_element;
  /// Connection site index on connect_start_element (0 = top, 1 = right, 2 = bottom, 3 = left).
  std::uint8_t connect_start_site = 1;
  /// Optional 0-based sibling element index anchored to a connector's end endpoint (`endCxn`).
  std::optional<std::size_t> connect_end_element;
  /// Connection site index on connect_end_element (0 = top, 1 = right, 2 = bottom, 3 = left).
  std::uint8_t connect_end_site = 3;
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
  /// Optional external URL or internal slide hyperlink attached to this element.
  std::string hyperlink;
  /// Populated when kind == SlideElementKind::Video.
  std::optional<OfficeVideo> video;
  /// Populated when kind == SlideElementKind::Audio.
  std::optional<OfficeAudio> audio;
  /// Populated when kind == SlideElementKind::Chart.
  std::optional<OfficeChart> chart;
  /// Populated when kind == SlideElementKind::Diagram with structured editable SmartArt nodes.
  std::optional<SmartArtDiagram> smart_art;
  /// Nested elements when kind == SlideElementKind::Group or SlideElementKind::Diagram.
  std::vector<SlideElement> children;
  /// Origin of the child coordinate system in points, before group scaling.
  double child_x_pt = 0.0;
  /// Vertical origin of the child coordinate system in points.
  double child_y_pt = 0.0;
  /// Child viewport width in points. Zero uses the group width.
  double child_width_pt = 0.0;
  /// Child viewport height in points. Zero uses the group height.
  double child_height_pt = 0.0;
  /// Mirror horizontally in local coordinates before applying rotation.
  bool flip_horizontal = false;
  /// Mirror vertically in local coordinates before applying rotation.
  bool flip_vertical = false;
  /// PresentationML placeholder kind when linked to a slide layout.
  std::string placeholder_type;
  /// Placeholder index in the linked layout.
  std::optional<std::uint32_t> placeholder_index;
  /// Source cropping for a picture, before scaling and rotation.
  SlidePictureCrop crop;
  /// Text layout from the resolved shape body properties.
  std::optional<SlideTextFrame> text_frame;
  /// Original chart part, used to preserve untouched charts and embedded data.
  std::string source_chart_part;

  /// @brief Flattens paragraph, table, and child-group text into plain UTF-8 text.
  /// @return Plain UTF-8 element text.
  std::string PlainText() const;

  /// @brief Recomputes SlideElement::children geometry from SlideElement::smart_art for the current bounds.
  void RebuildSmartArtChildren();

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
  /// Cached hidden flag. False until the reader has successfully parsed this slide.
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
  SlideTransitionEffect transition = SlideTransitionEffect::None;
  /// Optional six-digit uppercase RGB custom slide background override without '#'.
  std::string background_rgb;

  /// Original layout part used for inherited formatting and round trips.
  std::string layout_part;
  /// Master and layout artwork, painted below editable slide elements.
  std::vector<SlideElement> inherited_elements;
  /// Effective background inherited from the slide layout or master.
  std::string inherited_background_rgb;

  /// @brief Concatenates speaker notes paragraphs with newline separators.
  /// @return Plain UTF-8 speaker notes text.
  std::string NotesText() const;

  /// @brief Synthesizes an interpolated frame between two slides for SlideTransitionEffect::Morph.
  /// Matches elements by PowerPoint's "!!" prefix, element name, id, or placeholder role and interpolates
  /// position, size, rotation, opacity, font size, gradient angle, and RGB colors.
  /// @param from Outgoing slide snapshot.
  /// @param to Incoming slide snapshot.
  /// @param progress Clamped normalized transition progress in [0.0, 1.0].
  /// @return Interpolated slide ready for live rendering.
  static Slide InterpolateMorph(const Slide& from, const Slide& to, double progress);

  bool operator==(const Slide&) const = default;
};

/// @brief Editable slide layout template belonging to a SlideMaster (serialized to ppt/slideLayouts/slideLayout*.xml).
struct SlideLayoutTemplate {
  /// Human-readable layout display name (for example, "Title Slide", "Two Column", or "Executive Summary").
  std::string name;
  /// Layout preset kind used for placeholder semantics.
  SlideLayout kind = SlideLayout::TitleAndContent;
  /// Optional six-digit uppercase RGB layout background override without '#'.
  std::string background_rgb;
  /// Layout-specific artwork and placeholder templates inherited by slides using this layout.
  std::vector<SlideElement> elements;

  bool operator==(const SlideLayoutTemplate&) const = default;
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
  /// Optional default title placeholder font size in points (inherited from <p:txStyles><p:titleStyle>).
  std::optional<double> title_font_size_pt;
  /// Optional default body placeholder font size in points (inherited from <p:txStyles><p:bodyStyle>).
  std::optional<double> body_font_size_pt;
  /// Optional six-digit uppercase RGB default title text color without '#'.
  std::string title_color_rgb;
  /// Optional six-digit uppercase RGB default body text color without '#'.
  std::string body_color_rgb;
  /// Whether slide numbers are displayed in the footer.
  bool show_slide_number = true;
  /// Shared visual artwork elements (logos, accent bars, watermarks) rendered on every slide.
  std::vector<SlideElement> elements;
  /// Master placeholder templates (title, body, ftr, sldNum, dt) parsed from slideMaster spTree.
  std::vector<SlideElement> placeholders;
  /// Editable multi-layout templates associated with this SlideMaster.
  std::vector<SlideLayoutTemplate> layouts;

  /// @brief Finds a master placeholder template by normalized role ("title", "body", "ftr", "sldNum", "dt").
  const SlideElement* FindPlaceholder(std::string_view type) const noexcept {
    auto norm = [](std::string_view t) -> std::string_view {
      if (t == "title" || t == "ctrTitle") return "title";
      if (t == "dt" || t == "ftr" || t == "sldNum" || t == "hdr") return t;
      return "body";
    };
    const std::string_view want = norm(type);
    for (const auto& ph : placeholders) {
      if (!ph.placeholder_type.empty() && norm(ph.placeholder_type) == want) return &ph;
    }
    return nullptr;
  }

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
  SlideTheme theme = SlideTheme::WpsCoral;
  /// Presentation-wide Slide Master settings synced across all slides.
  SlideMaster master;

  bool operator==(const Presentation&) const = default;
};

} // namespace huxerui::office
