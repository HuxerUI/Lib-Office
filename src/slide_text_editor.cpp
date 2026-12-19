#include "internal/slide_text_editor.h"
#include "internal/paint.h"
#include "internal/text_util.h"

#include <algorithm>
#include <cmath>
#include <numbers>

namespace huxerui::office::internal {

namespace {

AttributedText StyledSlideText(std::span<const OfficeParagraph> paragraphs, const TextStyle& base, float scale,
                               std::size_t ordinal = 1) {
  std::vector<TextSpan> spans;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    const auto& p = paragraphs[i];
    if (i) spans.emplace_back("\n");
    if (p.list) {
      TextSpanStyle marker;
      if (!p.runs.empty() && p.runs.front().font_size_pt) {
        marker.font = base.font.WithSize(std::max(1.0F, static_cast<float>(*p.runs.front().font_size_pt) * scale));
      }
      spans.push_back(TextSpan(p.list->is_ordered ? std::to_string(ordinal++) + ". " : "• ").Style(marker));
    } else ordinal = 1;
    for (const auto& run : p.runs) {
      if (run.text.empty() || run.is_deletion || run.hidden) continue;
      TextSpanStyle st;
      st.foreground = ParseHexColor(run.color_rgb, base.foreground);
      const auto size = run.font_size_pt ? std::max(1.0F, static_cast<float>(*run.font_size_pt) * scale) : base.font.Size();
      const bool east_asian = !run.east_asia_font.empty() && std::any_of(run.text.begin(), run.text.end(),
          [](unsigned char ch) { return ch >= 0xE3 && ch <= 0xEF; });
      const auto& family = east_asian ? run.east_asia_font : run.font_family;
      const auto font = family.empty() ? Font::System(size) : Font::Named(family, size);
      st.font = font.WithWeight(run.bold ? FontWeight::Bold : run.font_size_pt ? FontWeight::Regular : base.font.Weight())
                    .WithSlant(run.italic ? FontSlant::Italic : FontSlant::Normal);
      auto decoration = run.underline ? TextDecoration::Underline : TextDecoration::None;
      if (run.strikethrough) decoration = decoration | TextDecoration::StrikeThrough;
      st.decoration = decoration;
      spans.push_back(TextSpan(run.text).Style(st));
    }
  }
  return spans.empty() ? AttributedText("") : AttributedText(std::move(spans));
}

Point LineOffset(std::span<const Point> offsets, std::size_t index) {
  return index < offsets.size() ? offsets[index] : Point{};
}

} // namespace

Transform2D SlideTransform(Rect box, double degrees, bool flip_x, bool flip_y) {
  const float radians = static_cast<float>(degrees * std::numbers::pi / 180.0);
  const float c = std::cos(radians), s = std::sin(radians);
  const float x = box.x + box.width * 0.5F, y = box.y + box.height * 0.5F;
  const float fx = flip_x ? -1.0F : 1.0F, fy = flip_y ? -1.0F : 1.0F;
  return {.m11 = c * fx, .m12 = s * fx, .m21 = -s * fy, .m22 = c * fy,
          .translate_x = x - c * fx * x + s * fy * y, .translate_y = y - s * fx * x - c * fy * y};
}

SlideTextLayout::SlideTextLayout(TextMeasurer& measurer, const SlideTextBox& box,
                                 std::span<const OfficeParagraph> paragraphs, Transform2D object_transform)
    : box_(box), object_(object_transform) {
  const OfficeParagraph empty;
  if (paragraphs.empty()) paragraphs = std::span(&empty, 1);
  float y = box.bounds.y;
  std::size_t ordinal = 1;
  TextOffset start = 0;
  for (const auto& p : paragraphs) {
    if (!paragraphs_.empty()) text_ += '\n';
    const auto plain = p.PlainText();
    text_ += plain;
    const auto end = start + static_cast<TextOffset>(Utf8ToUtf16Len(plain));
    const auto value = StyledSlideText(std::span(&p, 1), box.style, box.font_scale, ordinal);
    ordinal = p.list && p.list->is_ordered ? ordinal + 1 : 1;
    const auto marker = value.Length() - (end - start);
    const float indent = static_cast<float>(p.indent_left_pt + p.first_line_indent_pt) * box.scale;
    const float width = std::max(1.0F, box.bounds.width - indent - static_cast<float>(p.indent_right_pt) * box.scale);
    auto options = box.options;
    options.vertical_align = TextVerticalAlign::Top;
    if (p.align != ParagraphAlign::Default) options.align = ToTextAlign(p.align);
    // Resolve alignment once for both glyphs and hit testing, including backends with leading-only metrics.
    const float align = options.align == TextAlign::Center ? 0.5F : options.align == TextAlign::Trailing ? 1.0F : 0;
    options.align = TextAlign::Leading;
    auto layout = measurer.CreateTextLayout(value, box.style, width, options);
    y += static_cast<float>(p.space_before_pt) * box.scale;
    Paragraph para{std::move(layout), {box.bounds.x + indent, y}, start, end, marker, {}};
    if (align || p.line_height.rule == LineHeightRule::Exact || p.line_spacing != 1.0) {
      float height = 0;
      for (const auto& line : para.layout.Lines()) {
        const float x = align ? (width - line.bounds.width) * align - line.bounds.x : 0.0F;
        para.line_offsets.push_back({x, height - line.bounds.y});
        height += p.line_height.rule == LineHeightRule::Exact
                      ? std::max(1.0F, static_cast<float>(p.line_height.points) * box.scale)
                      : line.bounds.height * static_cast<float>(p.line_spacing);
      }
      y += height;
    } else {
      y += para.layout.Metrics().size.height;
    }
    y += static_cast<float>(p.space_after_pt) * box.scale;
    paragraphs_.push_back(std::move(para));
    start = end + 1;
  }
  const float extra = std::max(0.0F, box.bounds.height - (y - box.bounds.y));
  const float shift = box.options.vertical_align == TextVerticalAlign::Center ? extra * 0.5F :
                      box.options.vertical_align == TextVerticalAlign::Bottom ? extra : 0;
  for (auto& p : paragraphs_) p.origin.y += shift;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    TextOffset pos = paragraphs_[i].start;
    for (const auto& run : paragraphs[i].runs) {
      if (run.hidden || run.is_deletion) continue;
      const auto next = pos + static_cast<TextOffset>(Utf8ToUtf16Len(run.text));
      if (!run.hyperlink.empty()) {
        for (auto rect : RangeRects({pos, next})) links_.emplace_back(rect, run.hyperlink);
      }
      pos = next;
    }
  }
}

void SlideTextLayout::Paint(PaintContext& paint) const {
  paint.PushClip(box_.clip);
  paint.PushTransform(box_.orientation);
  for (const auto& p : paragraphs_) {
    if (p.line_offsets.empty()) {
      paint.DrawText(p.origin, p.layout);
      continue;
    }
    const auto lines = p.layout.Lines();
    for (std::size_t i = 0; i < lines.size(); ++i) {
      const auto& line = lines[i];
      const Point origin{p.origin.x + p.line_offsets[i].x, p.origin.y + p.line_offsets[i].y};
      paint.PushClip({p.origin.x, origin.y + line.bounds.y, std::max(box_.bounds.width, line.bounds.width),
                      line.bounds.height});
      paint.DrawText(origin, p.layout);
      paint.PopClip();
    }
  }
  paint.PopTransform();
  paint.PopClip();
}

bool SlideTextLayout::Contains(Point point) const {
  return box_.clip.Contains(object_.Inverse(point).value_or(point));
}

Point SlideTextLayout::ToLocal(Point point) const {
  return box_.orientation.Inverse(object_.Inverse(point).value_or(point)).value_or(point);
}

Rect SlideTextLayout::ToStage(Rect rect) const {
  const auto map = [&](float x, float y) { return object_.Apply(box_.orientation.Apply({x, y})); };
  const auto a = map(rect.x, rect.y), b = map(rect.x + rect.width, rect.y);
  const auto c = map(rect.x, rect.y + rect.height), d = map(rect.x + rect.width, rect.y + rect.height);
  const float x = std::min({a.x, b.x, c.x, d.x}), y = std::min({a.y, b.y, c.y, d.y});
  return {x, y, std::max({a.x, b.x, c.x, d.x}) - x, std::max({a.y, b.y, c.y, d.y}) - y};
}

const std::string* SlideTextLayout::LinkAt(Point point) const {
  if (links_.empty() || !Contains(point)) return nullptr;
  const Point local = ToLocal(point);
  for (const auto& [rect, target] : links_) {
    if (rect.Contains(local)) return &target;
  }
  return nullptr;
}

const SlideTextLayout::Paragraph& SlideTextLayout::At(TextOffset offset) const {
  for (const auto& p : paragraphs_) {
    if (offset <= p.end) return p;
  }
  return paragraphs_.back();
}

TextPosition SlideTextLayout::HitTest(Point point) const {
  const Point local = ToLocal(point);
  const Paragraph* nearest = &paragraphs_.front();
  float nearest_x = 0, nearest_y = 0, distance = std::numeric_limits<float>::max();
  for (const auto& p : paragraphs_) {
    const auto lines = p.layout.Lines();
    for (std::size_t i = 0; i < lines.size(); ++i) {
      const auto& bounds = lines[i].bounds;
      const Point offset = LineOffset(p.line_offsets, i);
      const float center = p.origin.y + bounds.y + offset.y + bounds.height * 0.5F;
      if (std::fabs(local.y - center) >= distance) continue;
      distance = std::fabs(local.y - center);
      nearest = &p;
      nearest_x = offset.x;
      nearest_y = bounds.y + bounds.height * 0.5F;
    }
  }
  const auto& p = *nearest;
  auto hit = p.layout.HitTest({local.x - p.origin.x - nearest_x, nearest_y});
  hit.offset = std::clamp(p.start + hit.offset - p.marker, p.start, p.end);
  return hit;
}

Rect SlideTextLayout::CaretRect(TextPosition position) const {
  const auto& p = At(position.offset);
  position.offset = std::clamp(position.offset, p.start, p.end) - p.start + p.marker;
  Rect rect = p.layout.CaretRect(position);
  const auto offset = LineOffset(p.line_offsets, p.layout.LineIndex(position));
  rect.x += p.origin.x + offset.x;
  rect.y += p.origin.y + offset.y;
  return rect;
}

std::vector<Rect> SlideTextLayout::RangeRects(TextRange range) const {
  std::vector<Rect> rects;
  for (const auto& p : paragraphs_) {
    if (range.end <= p.start || range.start >= p.end) continue;
    const auto start = std::max(range.start, p.start) - p.start + p.marker;
    const auto end = std::min(range.end, p.end) - p.start + p.marker;
    for (auto rect : p.layout.RangeRects({start, end})) {
      const auto lines = p.layout.Lines();
      for (std::size_t i = 0; i < p.line_offsets.size(); ++i) {
        const auto& line = lines[i].bounds;
        if (rect.y + rect.height * 0.5F < line.y + line.height) {
          rect.x += p.line_offsets[i].x;
          rect.y += p.line_offsets[i].y;
          break;
        }
      }
      rect.x += p.origin.x;
      rect.y += p.origin.y;
      rects.push_back(rect);
    }
  }
  return rects;
}

TextOffset SlideTextLayout::AdjacentOffset(TextOffset offset, bool forward) const {
  const auto& p = At(offset);
  if (forward && offset == p.end) return std::min(offset + 1, Length());
  if (!forward && offset == p.start) return std::max<TextOffset>(0, offset - 1);
  const auto local = offset - p.start + p.marker;
  const auto next = forward ? p.layout.NextCaretOffset(local) : p.layout.PreviousCaretOffset(local);
  return std::clamp(p.start + next - p.marker, p.start, p.end);
}

TextRange SlideTextLayout::LineRange(TextPosition position) const {
  const auto& p = At(position.offset);
  position.offset = std::clamp(position.offset, p.start, p.end) - p.start + p.marker;
  const auto line = p.layout.Lines()[p.layout.LineIndex(position)].range;
  return {std::max(p.start, line.start + p.start - p.marker), line.end + p.start - p.marker};
}

} // namespace huxerui::office::internal
