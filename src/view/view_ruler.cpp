#include "view/view_chrome.h"
#include "controller/controller_access.h"
#include "view/view_surfaces.h"
#include "render/para_layout.h"

#include <huxerui/huxerui.h>
#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <sstream>
#include <unordered_set>

namespace huxerui::office::internal {

namespace {

constexpr float kRulerThickness = 22.0F;

struct RulerMark {
  WordRulerHandle handle;
  double value;
  float position;
  double minimum;
  double maximum;
  double signed_step;

  double DragValue(double delta) const {
    const double steps = std::round(delta / std::fabs(signed_step));
    if (steps == 0) return value;
    return std::clamp(value + steps * signed_step, minimum, std::max(minimum, maximum));
  }
};

struct RulerMarks {
  RulerMark start;
  RulerMark end;
  RulerMark first{};
  RulerMark left{};
  RulerMark right{};
  const OfficeParagraph* paragraph = nullptr;
};

struct RulerDrag {
  RulerMark mark;
  std::int64_t pointer;
  float origin;
  double preview;
  std::uint64_t revision;
  std::size_t block;
  WordRulerPage page;
};

class WordRulerExtension;

struct WordRulerModifier {
  using Extension = WordRulerExtension;
  OfficeController controller;
  State<WordRulerPage> page;
  Axis axis;
  OfficePalette palette;
  bool editable;
  State<PointerCursorKind> cursor;
};

class WordRulerExtension final : public NodeExtension {
public:
  WordRulerExtension(ViewNode&, const WordRulerModifier& mod) : config_(mod) {}

  void Update(ViewNode&, const WordRulerModifier& mod) {
    if (!mod.editable || mod.controller != config_.controller || mod.axis != config_.axis) {
      drag_.reset();
    }
    config_ = mod;
    if (drag_ && !CurrentTarget()) drag_.reset();
    InvalidatePaint();
  }

  PaintInvalidation PrepareGeometry(ViewNode&, TextMeasurer& measurer) override {
    const auto& paper = config_.page->paper;
    if (paper.width <= 0.0F) return PaintInvalidation::None;
    const auto marks = Marks();
    const float start = marks.start.position;
    const float end = marks.end.position;
    const float step = (72.0F / 2.54F) * config_.page->point_scale;
    const int count = (step > 1.0F && end > start) ? static_cast<int>((end - start) / step) + 1 : 0;
    const Color ink_muted = config_.palette.ink_muted;
    const float label_w = Vertical() ? 16.0F : 20.0F;
    if (count > static_cast<int>(tick_layouts_.size()) || tick_ink_ != ink_muted ||
        std::fabs(tick_width_ - label_w) > 0.1F) {
      tick_layouts_.clear();
      tick_ink_ = ink_muted;
      tick_width_ = label_w;
      const TextStyle st{Font::System(9.0F), ink_muted};
      const TextLayoutOptions opts{.align = TextAlign::Center, .wrap = TextWrap::NoWrap};
      const int max_n = std::clamp(count, 0, 128);
      tick_layouts_.reserve(static_cast<std::size_t>(max_n));
      for (int i = 1; i <= max_n; ++i) {
        TextLayout tl = measurer.CreateTextLayout(AttributedText(std::to_string(i)), st, label_w, opts);
        const float h = tl.Metrics().size.height;
        tick_layouts_.push_back({std::move(tl), h});
      }
    }
    return PaintInvalidation::None;
  }

  bool HitTest(ViewNode& node, Point point) const override {
    if (!config_.editable || !node.IsEnabled() || !node.ContentBounds().Contains(point) ||
        config_.page->paper.width <= 0.0F) {
      return false;
    }
    if (!Vertical() && point.x < kRulerThickness) return false;
    return true;
  }

  bool HoverHitTest(ViewNode& node, Point point) const override {
    return HitTest(node, point) && HitMark(Marks(), point).has_value();
  }

  void OnHover(ViewNode&, const HoverEvent& ev) override {
    config_.cursor = ev.type == HoverEventType::Leave ? PointerCursorKind::Default :
                     Vertical() ? PointerCursorKind::ResizeVertical : PointerCursorKind::ResizeHorizontal;
  }

  PointerResult OnPointer(ViewNode&, const PointerEvent& ev) override {
    const auto& ctrl = config_.controller;
    const float position = Vertical() ? ev.position.y : ev.position.x;
    if (!drag_) {
      if (ev.type != PointerEventType::Down || !config_.editable) return PointerResult::Ignored;
      if (ev.changed_button != PointerButton::Primary && ev.changed_button != PointerButton::None) {
        return PointerResult::Ignored;
      }
      const auto mark = HitMark(Marks(), ev.position);
      if (!mark) return PointerResult::Ignored;
      drag_ = RulerDrag{*mark, ev.pointer_id, position, mark->value, ControllerAccess::DocRevision(ctrl),
                        ctrl.Word().SelectedBlockIndex(), config_.page};
      return PointerResult::Capture;
    }
    if (drag_->pointer != ev.pointer_id) return PointerResult::Ignored;
    if (ev.type == PointerEventType::Up && ev.changed_button != PointerButton::Primary &&
        ev.changed_button != PointerButton::None) return PointerResult::Handled;
    const bool lost_button = ev.type == PointerEventType::Move && ev.device_kind == PointerDeviceKind::Mouse &&
                             !ev.IsButtonPressed(PointerButton::Primary);
    if (ev.type == PointerEventType::Cancel || lost_button || !CurrentTarget()) {
      drag_.reset();
    } else if (ev.type == PointerEventType::Move || ev.type == PointerEventType::Up) {
      const auto mark = drag_->mark;
      const double delta = (position - drag_->origin) / config_.page->point_scale;
      const double next = mark.DragValue(delta);
      if (ev.type == PointerEventType::Up) {
        drag_.reset();
        if (next != mark.value) ControllerAccess::SetWordRulerValue(ctrl, mark.handle, config_.page->section, next);
      } else {
        drag_->preview = next;
      }
    }
    InvalidatePaint();
    return PointerResult::Handled;
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    const auto& paper = config_.page->paper;
    if (paper.width <= 0) return;
    const auto marks = Marks();
    const auto& pal = config_.palette;
    const float start = marks.start.position;
    const float end = marks.end.position;
    const float extent = Vertical() ? paper.height : paper.width;
    const float origin = Vertical() ? paper.y : paper.x + kRulerThickness;
    const float thickness = kRulerThickness;
    const float inner_t = thickness - 1.0F;
    const StrokeStyle tick{.width = 1.0F};
    const auto strip = [&](float pos, float length) {
      return Vertical() ? Rect{0, pos, inner_t, length} : Rect{pos, 0, length, inner_t};
    };
    const auto line = [&](float pos, float length, Color color) {
      if (Vertical()) paint.DrawLine({inner_t - length, pos}, {inner_t, pos}, color, tick);
      else paint.DrawLine({pos, inner_t - length}, {pos, inner_t}, color, tick);
    };
    const Rect cb = node.ContentBounds();
    const Rect clip = Vertical()
                          ? Rect{cb.x, cb.y, std::max(0.0F, inner_t), cb.height}
                          : Rect{cb.x + kRulerThickness, cb.y, std::max(0.0F, cb.width - kRulerThickness), inner_t};
    paint.PushClip(clip);
    paint.DrawRect(strip(origin, extent), pal.desk_bg);
    paint.DrawRect(strip(start, std::max(0.0F, end - start)), pal.surface);
    const float step = (72.0F / 2.54F) * config_.page->point_scale;
    for (int i = 1; start + i * step < end; ++i) {
      const float at = start + i * step;
      line(at, 6.0F, pal.ink_muted);
      line(at - step * 0.5F, 4.0F, pal.border_strong);
      if (step < 18.0F && i % 2 != 0) continue;
      const Rect label = Vertical() ? Rect{0, at - 6, 16, 12} : Rect{at - 10, 1, 20, 13};
      if (i >= 1 && static_cast<std::size_t>(i) <= tick_layouts_.size()) {
        const auto& tl = tick_layouts_[static_cast<std::size_t>(i - 1)];
        paint.DrawText({label.x, label.y + (label.height - tl.height) * 0.5F}, tl.layout);
      } else {
        paint.DrawText(label, std::to_string(i), TextStyle{Font::System(9.0F), pal.ink_muted},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
    }
    line(start, inner_t, Vertical() ? pal.accent_ink : pal.ink_muted);
    line(end, inner_t, Vertical() ? pal.accent_ink : pal.ink_muted);
    if (!Vertical()) {
      auto draw_down_marker = [&](float cx, float top_y, Color fill, Color stroke) {
        Path p;
        p.MoveTo({cx - 4.0F, top_y});
        p.LineTo({cx + 4.0F, top_y});
        p.LineTo({cx + 4.0F, top_y + 4.0F});
        p.LineTo({cx, top_y + 7.5F});
        p.LineTo({cx - 4.0F, top_y + 4.0F});
        p.Close();
        paint.FillPath(p, fill);
        paint.StrokePath(p, stroke, StrokeStyle{.width = 0.9F});
      };
      auto draw_up_marker = [&](float cx, float bot_y, Color fill, Color stroke) {
        Path p;
        p.MoveTo({cx, bot_y - 7.5F});
        p.LineTo({cx + 4.0F, bot_y - 4.0F});
        p.LineTo({cx + 4.0F, bot_y});
        p.LineTo({cx - 4.0F, bot_y});
        p.LineTo({cx - 4.0F, bot_y - 4.0F});
        p.Close();
        paint.FillPath(p, fill);
        paint.StrokePath(p, stroke, StrokeStyle{.width = 0.9F});
      };
      if (marks.paragraph) {
        PaintTabs(paint, marks.paragraph->tab_stops, start, end);
        // Word / WPS classic hourglass indent pointers (high-contrast fill + crisp ink outline across themes)
        const Color m_fill = pal.surface_alt;
        const Color m_stroke = pal.ink;
        draw_down_marker(marks.first.position, 2.0F, m_fill, m_stroke);
        draw_up_marker(marks.left.position, 17.5F, m_fill, m_stroke);
        paint.DrawRect({marks.left.position - 4.0F, 18.0F, 8.0F, 2.5F}, m_fill);
        paint.DrawBorder({marks.left.position - 4.0F, 18.0F, 8.0F, 2.5F}, m_stroke, StrokeStyle{.width = 0.85F});
        draw_up_marker(marks.right.position, 14.5F, m_fill, m_stroke);
      }
    }
    paint.PopClip();
  }

private:
  bool Vertical() const { return config_.axis == Axis::Vertical; }

  bool CurrentTarget() const {
    WordRulerPage page = config_.page;
    if (!Vertical()) page.paper.y = drag_->page.paper.y;
    return drag_->page == page && drag_->revision == ControllerAccess::DocRevision(config_.controller) &&
           drag_->block == config_.controller.Word().SelectedBlockIndex();
  }

  RulerMarks Marks() const {
    const WordRulerPage& page = config_.page;
    const auto& paper = page.paper;
    const auto& margins = page.margins;
    const float point_scale = page.point_scale;
    const auto mark = [&](WordRulerHandle handle, double value, float origin, double step,
                          double minimum, double maximum) {
      if (drag_ && drag_->mark.handle == handle) value = drag_->preview;
      const float scale = step < 0 ? -point_scale : point_scale;
      return RulerMark{handle, value, origin + static_cast<float>(value) * scale, minimum, maximum, step};
    };
    if (Vertical()) {
      const double room = (paper.height - 120.0F) / point_scale;
      return {mark(WordRulerHandle::TopMargin, margins.top, paper.y, 4, 24, std::min(144.0, room - margins.bottom)),
              mark(WordRulerHandle::BottomMargin, margins.bottom, paper.y + paper.height, -4, 24, std::min(144.0, room - margins.top))};
    }
    const float x = paper.x + kRulerThickness;
    const double room = (paper.width - 80.0F) / point_scale;
    RulerMarks result{
        mark(WordRulerHandle::LeftMargin, margins.left, x, 4, 24, std::min(180.0, room - margins.right)),
        mark(WordRulerHandle::RightMargin, margins.right, x + paper.width, -4, 24, std::min(180.0, room - margins.left)),
    };
    const auto* doc = config_.controller.Document();
    const auto* word = doc ? doc->AsWord() : nullptr;
    const auto block = config_.controller.Word().SelectedBlockIndex();
    if (word && block < word->blocks.size() && word->blocks[block].kind == BlockKind::Paragraph) {
      const auto& p = word->blocks[block].paragraph;
      result.paragraph = &p;
      const double available = room - margins.left - margins.right;
      const double first = std::max(0.0, p.first_line_indent_pt);
      result.left = mark(WordRulerHandle::LeftIndent, p.indent_left_pt, result.start.position, 6, 0,
                         std::min(240.0, available - first - p.indent_right_pt));
      result.first = mark(WordRulerHandle::FirstLine, p.first_line_indent_pt, result.left.position, 6,
                          -std::clamp(p.indent_left_pt, 0.0, 72.0),
                          std::min(120.0, available - p.indent_left_pt - p.indent_right_pt));
      result.right = mark(WordRulerHandle::RightIndent, p.indent_right_pt, result.end.position, -6, 0,
                          std::min(240.0, available - first - p.indent_left_pt));
      result.first.position = std::max(result.start.position, result.first.position);
    }
    return result;
  }

  std::optional<RulerMark> HitMark(const RulerMarks& marks, Point pt) const {
    if (!Vertical() && pt.x < kRulerThickness) return std::nullopt;
    const float axis = Vertical() ? pt.y : pt.x;
    const auto near = [axis](RulerMark mark) { return std::fabs(axis - mark.position) <= 5.0F; };
    if (marks.paragraph) {
      if (pt.y < 9.0F && near(marks.first)) return marks.first;
      if (pt.y >= 14.0F && near(marks.left)) return marks.left;
      if (pt.y >= 9.0F && pt.y < 14.0F && near(marks.right)) return marks.right;
    }
    if (near(marks.start)) return marks.start;
    if (near(marks.end)) return marks.end;
    return std::nullopt;
  }

  void PaintTabs(PaintContext& p, const std::vector<TabStop>& tabs, float start, float end) const {
    for (const auto& ts : tabs) {
      const float tx = start + static_cast<float>(ts.position_pt) * config_.page->point_scale;
      if (tx < start || tx > end) continue;
      const Color tc = config_.palette.ink;
      const StrokeStyle ts_st{.width = 1.6F};
      const float by = kRulerThickness - 3.0F;
      switch (ts.align) {
        case TabAlign::Center:
          p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
          p.DrawLine({tx - 4.0F, by}, {tx + 4.0F, by}, tc, ts_st);
          break;
        case TabAlign::Right:
          p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
          p.DrawLine({tx - 5.0F, by}, {tx, by}, tc, ts_st);
          break;
        case TabAlign::Decimal:
          p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
          p.DrawLine({tx - 4.0F, by}, {tx + 4.0F, by}, tc, ts_st);
          p.DrawRect({tx + 2.0F, by - 4.0F, 1.6F, 1.6F}, tc);
          break;
        default:
          p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
          p.DrawLine({tx, by}, {tx + 5.0F, by}, tc, ts_st);
          break;
      }
    }
  }

  struct CachedTickLabel {
    TextLayout layout;
    float height = 0.0F;
  };

  WordRulerModifier config_;
  std::optional<RulerDrag> drag_;
  std::vector<CachedTickLabel> tick_layouts_;
  Color tick_ink_{};
  float tick_width_ = 0.0F;
};

} // namespace

[[huxerui::composable]]
View WordRuler(OfficeController controller, State<WordRulerPage> page, Axis axis,
               const OfficePalette& pal, bool editable) {
  const bool vertical = axis == Axis::Vertical;
  auto cursor = UseState(PointerCursorKind::Default);
  // Subscribe this scope for repaint, while input can read geometry published later in the same frame.
  (void)page->paper;
  View ruler = Column {}.With(
      vertical ? Frame{.width = kRulerThickness} : Frame{.height = kRulerThickness},
      Background(pal.chrome_bg), Border(pal.hairline, 1.0F), PointerCursor(cursor),
      WordRulerModifier{controller, page, axis, pal, editable, cursor});
  if (vertical || !editable) return ruler;
  // Secondary presses arrive as raw window events, outside the primary drag recognizer.
  return std::move(ruler).On<ViewEvents::Pointer>([controller, page](const PointerEvent& ev) {
    if (ev.type != PointerEventType::Down || ev.changed_button != PointerButton::Secondary ||
        ev.IsButtonPressed(PointerButton::Primary)) return;
    if (ev.position.x < kRulerThickness) return;
    const double x = (ev.position.x - page->window_x) / page->point_scale;
    if (x < page->margins.left || x > page->paper.width / page->point_scale - page->margins.right) return;
    const double pt = x - page->margins.left;
    if (controller.Word().RemoveTabStop(pt, 6.0)) return;
    const auto align = ev.modifiers.shift ? TabAlign::Right : ev.modifiers.control ? TabAlign::Center : TabAlign::Left;
    controller.Word().AddTabStop(std::round(pt / 6.0) * 6.0, align);
  });
}

} // namespace huxerui::office::internal
