#pragma once

#include <huxerui/office/model.h>
#include <huxerui/geometry.h>
#include <huxerui/paint.h>
#include <huxerui/text.h>

#include <cstddef>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <vector>

namespace huxerui::office::internal {

/// Horizontal geometry of a paragraph's first and subsequent lines relative to the slot origin.
struct ParagraphIndentGeometry {
  float first_offset = 0.0F;
  float rest_offset = 0.0F;
  float first_width = 0.0F;
  float rest_width = 0.0F;
  float origin_shift = 0.0F;

  bool operator==(const ParagraphIndentGeometry&) const = default;
};

/// Resolves first-line and hanging indentation into per-line offsets and widths, keeping widths >= min_width.
ParagraphIndentGeometry ComputeParagraphIndentGeometry(float content_width, float left_indent, float right_indent,
                                                       float first_line_indent, float min_width = 40.0F);

/// Returns the vertical advance for one line given its natural height and an OOXML line spacing multiplier.
float ResolveLineAdvance(float natural_height, double line_spacing, ParagraphLineHeight height = {}, float point_scale = 1);

/// Distributes extra width evenly across gap_count inter-word gaps for justified text.
std::vector<float> DistributeJustifyGaps(float extra_width, std::size_t gap_count);

/// Returns the x position (relative to the paragraph origin) where text following a tab at current_x starts.
float ResolveTabStopX(float current_x, std::span<const TabStop> stops, float zoom, float default_interval);

/// Returns the alignment of the tab stop that resolves at current_x.
TabAlign ResolveTabStopAlign(float current_x, std::span<const TabStop> stops, float zoom);

/// Formats tab stops as "72L, 216C, 432R, 300D" for compact dialog editing.
std::string FormatTabStopList(std::span<const TabStop> stops);

/// Parses "72L, 216C, 432R" style lists (alignment suffix optional, defaults to left) into sorted tab stops.
std::vector<TabStop> ParseTabStopList(std::string_view text);

// A zero count requests a fresh column. A line taller than the full page must still advance.
template <class Height>
std::size_t FitWordLines(std::size_t remaining, float available, float capacity, bool at_top,
                         bool keep_together, bool widow_control, Height height) {
  if (!remaining || height(remaining) <= available) return remaining;
  if (!at_top && keep_together && height(remaining) <= capacity) return 0;
  std::size_t count = 0;
  while (count < remaining && height(count + 1) <= available) ++count;
  if (widow_control && count < remaining) {
    if (remaining - count == 1 && count >= 3) --count;
    if (!at_top && (count < 2 || remaining - count < 2)) return 0;
  }
  return count || !at_top ? count : 1;
}

/// Horizontal band carved out of paragraph lines by a square-wrapped floating object.
struct ParagraphExclusion {
  /// Paragraph-local y below which lines are no longer narrowed (0 disables the exclusion).
  float until_y = 0.0F;
  /// Width removed from the left side of affected lines.
  float left_cut = 0.0F;
  /// Width removed from the right side of affected lines.
  float right_cut = 0.0F;

  bool Active() const noexcept { return until_y > 0.0F && (left_cut > 0.0F || right_cut > 0.0F); }

  bool operator==(const ParagraphExclusion&) const = default;
};

struct LineBox {
  float x = 0.0F;
  float width = 0.0F;

  bool operator==(const LineBox&) const = default;
};

/// Resolves the x offset and width of a line starting at paragraph-local y, honoring indents and exclusions.
LineBox ResolveLineBox(const ParagraphIndentGeometry& indent, const ParagraphExclusion& exclusion, bool first_line,
                       float line_top, float min_width = 40.0F);

struct ParagraphLayoutParams {
  ParagraphIndentGeometry indent;
  double line_spacing = 1.15;
  ParagraphLineHeight height;
  ParagraphAlign align = ParagraphAlign::Left;
  std::vector<TabStop> tab_stops;
  float zoom = 1.0F;
  ParagraphExclusion exclusion;
  bool split_lines = false;
};

/// Multi-segment paragraph layout supporting first-line/hanging indent, true line spacing, justification,
/// and tab stops while exposing the TextLayout query surface used by the editor.
class ParagraphLayout final {
public:
  explicit ParagraphLayout(TextLayout single);

  /// Stack a paragraph after a newline, retaining its own style and line boxes.
  void Append(ParagraphLayout next, float gap);

  /// Builds a layout using measurer; falls back to a single TextLayout when no advanced feature is active.
  static ParagraphLayout Build(TextMeasurer& measurer, const AttributedText& text, const TextStyle& style,
                               const ParagraphLayoutParams& params);

  TextLayoutMetrics Metrics() const;

  std::span<const TextLineMetrics> Lines() const;

  std::size_t LineIndex(TextPosition position) const;

  TextPosition HitTest(Point point) const;

  Rect CaretRect(TextPosition position) const;

  std::vector<Rect> RangeRects(TextRange range) const;

  TextOffset PreviousCaretOffset(TextOffset offset) const;

  TextOffset NextCaretOffset(TextOffset offset) const;

  void Paint(PaintContext& paint, Point origin) const;

  std::size_t SegmentCount() const noexcept { return segments_.size(); }

private:
  struct Segment {
    TextRange range;
    TextLayout layout;
    Point offset;
    std::size_t line = 0;
  };

  ParagraphLayout() = default;

  std::size_t SegmentFor(TextOffset offset, TextAffinity affinity) const;

  std::vector<Segment> segments_;
  std::vector<TextLineMetrics> lines_;
  TextLayoutMetrics metrics_{};
  TextOffset length_ = 0;
};

} // namespace huxerui::office::internal
