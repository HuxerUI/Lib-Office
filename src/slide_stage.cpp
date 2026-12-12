#include "internal/slide_stage.h"

#include <algorithm>
#include <array>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/event.h>
#include <huxerui/huxerui.h>
#include <huxerui/paint.h>
#include <huxerui/text.h>

#include "internal/controller_access.h"

namespace huxerui::office::internal {
namespace {

Color ParseHex(std::string_view hex, Color fallback) {
  if (hex.size() == 7 && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() != 6) return fallback;
  auto nib = [](char c) -> int {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return 10 + (c - 'a');
    if (c >= 'A' && c <= 'F') return 10 + (c - 'A');
    return -1;
  };
  const int r0 = nib(hex[0]), r1 = nib(hex[1]);
  const int g0 = nib(hex[2]), g1 = nib(hex[3]);
  const int b0 = nib(hex[4]), b1 = nib(hex[5]);
  if (r0 < 0 || r1 < 0 || g0 < 0 || g1 < 0 || b0 < 0 || b1 < 0) return fallback;
  return Color::Rgb(static_cast<std::uint8_t>((r0 << 4) | r1),
                    static_cast<std::uint8_t>((g0 << 4) | g1),
                    static_cast<std::uint8_t>((b0 << 4) | b1));
}

struct StageTheme {
  Color slide_bg;
  Color stripe;
  Color title_ink;
  Color body_ink;
  Color divider;
  Color footer_ink;
};

StageTheme ResolveStageTheme(std::string_view id) {
  if (id == "office_blue") {
    return {Color::White(), Color::Rgb(43, 87, 154), Color::Rgb(24, 52, 98), Color::Rgb(50, 59, 72),
            Color::Rgb(215, 226, 242), Color::Rgb(118, 128, 144)};
  }
  if (id == "emerald") {
    return {Color::Rgb(251, 253, 252), Color::Rgb(33, 115, 70), Color::Rgb(20, 74, 44), Color::Rgb(52, 62, 56),
            Color::Rgb(206, 232, 217), Color::Rgb(108, 125, 115)};
  }
  if (id == "midnight") {
    return {Color::Rgb(18, 25, 41), Color::Rgb(96, 165, 250), Color::Rgb(248, 250, 252), Color::Rgb(203, 213, 225),
            Color::Rgb(51, 65, 85), Color::Rgb(148, 163, 184)};
  }
  if (id == "royal") {
    return {Color::Rgb(252, 250, 255), Color::Rgb(124, 58, 237), Color::Rgb(59, 26, 120), Color::Rgb(62, 55, 78),
            Color::Rgb(226, 215, 252), Color::Rgb(126, 118, 148)};
  }
  if (id == "minimal") {
    return {Color::White(), Color::Rgb(31, 41, 55), Color::Rgb(17, 24, 39), Color::Rgb(55, 65, 81),
            Color::Rgb(229, 231, 235), Color::Rgb(156, 163, 175)};
  }
  return {Color::White(), Color::Rgb(210, 71, 38), Color::Rgb(31, 35, 40), Color::Rgb(62, 70, 82),
          Color::Rgb(244, 216, 208), Color::Rgb(136, 144, 156)};
}

struct RectPt {
  double x = 0.0;
  double y = 0.0;
  double w = 240.0;
  double h = 90.0;
};

RectPt ResolveElementRectPt(const Slide& slide, std::size_t idx, double slide_w, double slide_h) {
  const SlideElement& el = slide.elements[idx];
  if (el.width_pt > 1.0 && el.height_pt > 1.0) {
    return {el.x_pt, el.y_pt, el.width_pt, el.height_pt};
  }
  const bool is_title_layout = (slide.layout_name == "Title Slide" || slide.layout_name == "Section Header");
  const double pad = 56.0;
  const double inner_w = std::max(240.0, slide_w - pad * 2.0);
  if (el.kind == SlideElementKind::Title) {
    return {pad, is_title_layout ? (slide_h * 0.30) : 34.0, inner_w, 66.0};
  }
  if (el.kind == SlideElementKind::Subtitle) {
    return {pad, is_title_layout ? (slide_h * 0.46) : 106.0, inner_w, 48.0};
  }
  if (el.kind == SlideElementKind::Body) {
    return {pad, is_title_layout ? (slide_h * 0.56) : 122.0, inner_w, 160.0};
  }
  // Auto-stagger secondary elements cleanly so legacy slides never overlap
  std::size_t extra_i = 0;
  for (std::size_t k = 0; k < idx; ++k) {
    const auto kk = slide.elements[k].kind;
    if (kk != SlideElementKind::Title && kk != SlideElementKind::Subtitle && kk != SlideElementKind::Body) {
      ++extra_i;
    }
  }
  const double col_w = std::min(400.0, (inner_w - 24.0) * 0.5);
  const double ex = pad + static_cast<double>(extra_i % 2) * (col_w + 24.0);
  const double ey = 285.0 + static_cast<double>(extra_i / 2) * 110.0;
  if (el.kind == SlideElementKind::Table) return {pad, 250.0, inner_w, 180.0};
  if (el.kind == SlideElementKind::Chart) return {ex, std::min(ey, slide_h - 210.0), col_w, 190.0};
  if (el.kind == SlideElementKind::Picture || el.kind == SlideElementKind::Video) {
    return {ex, std::min(ey, slide_h - 200.0), col_w, 180.0};
  }
  return {ex, std::min(ey, slide_h - 110.0), std::min(340.0, inner_w), 76.0};
}

void PaintChartInRect(PaintContext& paint, const OfficeChart& ch, Rect r, float scale, Color accent, Color ink) {
  paint.DrawRect(r, Color::Rgb(249, 250, 252), CornerRadii{6.0F * scale});
  paint.DrawBorder(r, Color::Rgb(218, 224, 232), StrokeStyle{.width = std::max(0.75F, 1.0F * scale)},
                   CornerRadii{6.0F * scale});
  const float pad = 12.0F * scale;
  const float title_h = 22.0F * scale;
  if (!ch.title.empty() && r.height > title_h * 1.5F) {
    paint.DrawText({r.x + pad, r.y + pad * 0.6F, std::max(0.0F, r.width - pad * 2.0F), title_h}, ch.title,
                   TextStyle{Font::System(std::max(6.0F, 12.5F * scale)).WithWeight(FontWeight::SemiBold), ink},
                   TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
  }
  const Rect plot{r.x + pad, r.y + pad + title_h, std::max(4.0F, r.width - pad * 2.0F),
                  std::max(4.0F, r.height - pad * 2.4F - title_h - 14.0F * scale)};
  if (ch.values.empty() || plot.width < 12.0F || plot.height < 12.0F) return;

  const std::array<Color, 6> series = {
      accent, Color::Rgb(43, 87, 154), Color::Rgb(33, 115, 70),
      Color::Rgb(217, 119, 6), Color::Rgb(124, 58, 237), Color::Rgb(14, 165, 233),
  };

  if (ch.kind == ChartKind::Pie) {
    double sum = 0.0;
    for (double v : ch.values) sum += std::max(0.0, v);
    if (sum <= 1e-9) return;
    const float rad = std::min(plot.width, plot.height) * 0.42F;
    const Point ctr{plot.x + plot.width * 0.42F, plot.y + plot.height * 0.5F};
    float ang = -1.570796F;
    for (std::size_t i = 0; i < ch.values.size(); ++i) {
      const float sweep = static_cast<float>((std::max(0.0, ch.values[i]) / sum) * 6.2831853F);
      paint.DrawArc(ctr, rad * 0.68F, ang, sweep, series[i % series.size()],
                    StrokeStyle{.width = std::max(3.0F, rad * 0.56F)});
      ang += sweep;
    }
    return;
  }

  double max_v = 1.0;
  for (double v : ch.values) max_v = std::max(max_v, v);
  const float baseline = plot.y + plot.height;
  paint.DrawLine({plot.x, baseline}, {plot.x + plot.width, baseline}, Color::Rgb(203, 210, 220),
                 StrokeStyle{.width = std::max(0.5F, 1.0F * scale)});

  const std::size_t n = ch.values.size();
  const float step = plot.width / static_cast<float>(n);
  if (ch.kind == ChartKind::Line) {
    Point prev{};
    for (std::size_t i = 0; i < n; ++i) {
      const float frac = static_cast<float>(std::clamp(ch.values[i] / max_v, 0.0, 1.0));
      const Point pt{plot.x + (static_cast<float>(i) + 0.5F) * step, baseline - frac * plot.height * 0.9F};
      if (i > 0) paint.DrawLine(prev, pt, accent, StrokeStyle{.width = std::max(1.2F, 2.2F * scale)});
      paint.DrawCircle(pt, std::max(2.0F, 3.6F * scale), accent);
      prev = pt;
    }
  } else {
    const float bar_w = std::max(4.0F, step * 0.58F);
    for (std::size_t i = 0; i < n; ++i) {
      const float frac = static_cast<float>(std::clamp(ch.values[i] / max_v, 0.0, 1.0));
      const float bh = std::max(2.0F, frac * plot.height * 0.9F);
      const float bx = plot.x + (static_cast<float>(i) + 0.5F) * step - bar_w * 0.5F;
      paint.DrawRect({bx, baseline - bh, bar_w, bh}, series[i % series.size()],
                     CornerRadii{3.0F * scale, 3.0F * scale, 0.0F, 0.0F});
    }
  }
  if (scale >= 0.45F) {
    for (std::size_t i = 0; i < std::min(n, ch.categories.size()); ++i) {
      const float lx = plot.x + static_cast<float>(i) * step;
      paint.DrawText({lx, baseline + 2.0F * scale, step, 14.0F * scale}, ch.categories[i],
                     TextStyle{Font::System(std::max(6.0F, 9.5F * scale)), Color::Rgb(100, 110, 124)},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Top});
    }
  }
}

void PaintTableInRect(PaintContext& paint, const OfficeTable& tbl, Rect r, float scale, Color accent, Color ink) {
  if (tbl.rows.empty()) return;
  const std::size_t nr = tbl.rows.size();
  const std::size_t nc = std::max<std::size_t>(1, tbl.ColCount());
  const float rh = r.height / static_cast<float>(nr);
  const float cw = r.width / static_cast<float>(nc);
  const StrokeStyle border{.width = std::max(0.5F, 1.0F * scale)};

  for (std::size_t ri = 0; ri < nr; ++ri) {
    const bool hdr = (ri == 0 && tbl.rows[ri].is_header_row);
    const Color row_bg = hdr ? accent : ((ri % 2 == 1) ? Color::White() : Color::Rgb(246, 248, 250));
    const float ry = r.y + static_cast<float>(ri) * rh;
    for (std::size_t ci = 0; ci < nc; ++ci) {
      const float cx = r.x + static_cast<float>(ci) * cw;
      const Rect cr{cx, ry, cw, rh};
      paint.DrawRect(cr, row_bg);
      paint.DrawBorder(cr, Color::Rgb(203, 210, 220), border);
      if (ci < tbl.rows[ri].cells.size()) {
        const std::string txt = tbl.rows[ri].cells[ci].PlainText();
        if (!txt.empty() && scale >= 0.25F) {
          paint.PushClip({cr.x + 2.0F * scale, cr.y + 1.0F * scale,
                          std::max(0.0F, cr.width - 4.0F * scale), std::max(0.0F, cr.height - 2.0F * scale)});
          paint.DrawText({cr.x + 5.0F * scale, cr.y + 2.0F * scale,
                          std::max(0.0F, cr.width - 10.0F * scale), std::max(0.0F, cr.height - 4.0F * scale)},
                         txt,
                         TextStyle{Font::System(std::max(5.5F, 11.0F * scale))
                                       .WithWeight(hdr ? FontWeight::Bold : FontWeight::Regular),
                                   hdr ? Color::White() : ink},
                         TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
          paint.PopClip();
        }
      }
    }
  }
}

void PaintSlideElement(PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                       const SlideElement& el, Rect r, float scale, const StageTheme& theme) {
  const bool is_title_layout = (slide.layout_name == "Title Slide" || slide.layout_name == "Section Header");

  if (el.kind == SlideElementKind::Table && el.table) {
    PaintTableInRect(paint, *el.table, r, scale, theme.stripe, theme.title_ink);
    return;
  }
  if (el.kind == SlideElementKind::Chart && el.chart) {
    PaintChartInRect(paint, *el.chart, r, scale, theme.stripe, theme.title_ink);
    return;
  }
  if (el.kind == SlideElementKind::Picture) {
    bool drew_img = false;
    if (!el.image_id.empty()) {
      if (const MediaAsset* asset = doc.FindMedia(el.image_id); asset && !asset->bytes.empty()) {
        try {
          ImageAsset encoded = ImageAsset::CopyEncoded(asset->bytes);
          paint.DrawImage(std::move(encoded), r);
          drew_img = true;
        } catch (...) {
          drew_img = false;
        }
      }
    }
    if (!drew_img) {
      paint.DrawRect(r, Color::Rgb(241, 245, 249), CornerRadii{6.0F * scale});
      paint.DrawBorder(r, Color::Rgb(198, 206, 218), StrokeStyle{.width = std::max(0.75F, 1.0F * scale)},
                       CornerRadii{6.0F * scale});
      paint.DrawText(r, el.alt_text.empty() ? "Image" : el.alt_text,
                     TextStyle{Font::System(std::max(6.0F, 12.0F * scale)), theme.footer_ink},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    }
    return;
  }
  if (el.kind == SlideElementKind::Video && el.video) {
    paint.DrawRect(r, Color::Rgb(19, 25, 38), CornerRadii{8.0F * scale});
    const Point ctr{r.x + r.width * 0.5F, r.y + r.height * 0.45F};
    paint.DrawCircle(ctr, std::max(6.0F, 22.0F * scale), Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.92F});
    paint.DrawText({ctr.x - 10.0F * scale, ctr.y - 10.0F * scale, 22.0F * scale, 20.0F * scale}, "\xE2\x96\xB6",
                   TextStyle{Font::System(std::max(6.0F, 13.0F * scale)), Color::White()},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    paint.DrawText({r.x + 10.0F * scale, r.y + r.height - 26.0F * scale, std::max(0.0F, r.width - 20.0F * scale), 20.0F * scale},
                   el.video->title + "  (" + el.video->duration_text + ")",
                   TextStyle{Font::System(std::max(5.5F, 10.5F * scale)), Color::Rgb(226, 232, 240)},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    return;
  }

  // Title, Subtitle, Body, TextBox, Shape
  const std::string text = el.PlainText();
  if (el.kind == SlideElementKind::TextBox || el.kind == SlideElementKind::Shape) {
    const Color fill_c = Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.12F};
    paint.DrawRect(r, fill_c, CornerRadii{6.0F * scale});
    paint.DrawBorder(r, theme.stripe, StrokeStyle{.width = std::max(0.75F, 1.25F * scale)},
                     CornerRadii{6.0F * scale});
  }

  float fsize = 15.0F;
  FontWeight fw = FontWeight::Regular;
  Color ink = theme.body_ink;
  TextAlign ta = TextAlign::Leading;
  TextVerticalAlign tva = TextVerticalAlign::Top;

  if (el.kind == SlideElementKind::Title) {
    fsize = is_title_layout ? 32.0F : 26.0F;
    fw = FontWeight::Bold;
    ink = theme.title_ink;
    ta = is_title_layout ? TextAlign::Center : TextAlign::Leading;
    tva = TextVerticalAlign::Center;
  } else if (el.kind == SlideElementKind::Subtitle) {
    fsize = 18.0F;
    ink = theme.footer_ink;
    ta = is_title_layout ? TextAlign::Center : TextAlign::Leading;
    tva = TextVerticalAlign::Center;
  } else if (el.kind == SlideElementKind::TextBox || el.kind == SlideElementKind::Shape) {
    fsize = 13.5F;
    ink = theme.title_ink;
    tva = TextVerticalAlign::Center;
  } else if (is_title_layout) {
    ta = TextAlign::Center;
  }

  if (!text.empty()) {
    const float px = 8.0F * scale;
    const float py = 6.0F * scale;
    paint.PushClip(r);
    paint.DrawText({r.x + px, r.y + py, std::max(0.0F, r.width - px * 2.0F), std::max(0.0F, r.height - py * 2.0F)},
                   text,
                   TextStyle{Font::System(std::max(5.0F, fsize * scale)).WithWeight(fw), ink},
                   TextLayoutOptions{.align = ta, .vertical_align = tva, .wrap = TextWrap::Word});
    paint.PopClip();
  }
}

enum class StageDragMode { None, Move, ResizeNW, ResizeN, ResizeNE, ResizeE, ResizeSE, ResizeS, ResizeSW, ResizeW };

struct SnapGuide {
  bool vertical = true;
  double coord_pt = 0.0;
};

struct StageSharedState {
  OfficeController controller;
  bool editable = true;
  SlideStageCallbacks callbacks;
  ViewHandle stage_handle;
};

struct SlideStageModifier;

class SlideStageExtension final : public NodeExtension {
public:
  SlideStageExtension(ViewNode&, const SlideStageModifier& mod);
  void Update(ViewNode&, const SlideStageModifier& mod);

  bool HitTest(ViewNode& node, Point point) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(point);
  }

  PaintInvalidation PrepareGeometry(ViewNode&, TextMeasurer&) override {
    const std::uint64_t d_rev = ControllerAccess::DocRevision(shared_->controller);
    const std::uint64_t u_rev = ControllerAccess::UiRevision(shared_->controller);
    const bool changed = (d_rev != obs_doc_rev_ || u_rev != obs_ui_rev_ || dirty_paint_);
    obs_doc_rev_ = d_rev;
    obs_ui_rev_ = u_rev;
    dirty_paint_ = false;
    return changed ? PaintInvalidation::Foreground : PaintInvalidation::None;
  }

  PointerResult OnPointer(ViewNode& node, const PointerEvent& event) override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) return PointerResult::Ignored;
    const auto& pres = *doc->PresentationData();
    const std::size_t s_idx = std::min(shared_->controller.ActiveSlideIndex(), pres.slides.size() - 1);
    const Slide& slide = pres.slides[s_idx];

    const Rect bounds = node.ContentBounds();
    const double slide_w = std::max(100.0, pres.slide_width_pt);
    const double slide_h = std::max(100.0, pres.slide_height_pt);
    const float scale = static_cast<float>(bounds.width / slide_w);

    auto to_px = [&](const RectPt& rp) -> Rect {
      return {static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
              static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
    };

    auto hit_test_element = [&](Point pt) -> std::optional<std::size_t> {
      for (std::size_t i = slide.elements.size(); i-- > 0;) {
        const Rect r = to_px(ResolveElementRectPt(slide, i, slide_w, slide_h));
        if (r.Contains(pt)) return i;
      }
      return std::nullopt;
    };

    if (event.type == PointerEventType::Down) {
      if (event.changed_button == PointerButton::Secondary) {
        if (auto hit = hit_test_element(event.position)) {
          shared_->controller.SelectSlideElement(hit);
        }
        InvalidatePaint();
        return PointerResult::Ignored;
      }
      if (event.changed_button == PointerButton::Primary || event.changed_button == PointerButton::None) {
        (void)shared_->stage_handle.RequestFocus(false);
        if (!shared_->editable) return PointerResult::Handled;

        // 1. Check 8 resize handles on currently selected element first
        if (auto sel = shared_->controller.SelectedSlideElementIndex(); sel && *sel < slide.elements.size()) {
          const RectPt rp = ResolveElementRectPt(slide, *sel, slide_w, slide_h);
          const Rect r = to_px(rp);
          const auto handles = HandlePoints(r);
          for (std::size_t hi = 0; hi < handles.size(); ++hi) {
            if (std::fabs(event.position.x - handles[hi].x) <= 7.0F &&
                std::fabs(event.position.y - handles[hi].y) <= 7.0F) {
              drag_mode_ = static_cast<StageDragMode>(static_cast<int>(StageDragMode::ResizeNW) + static_cast<int>(hi));
              drag_pointer_id_ = event.pointer_id;
              drag_el_ = *sel;
              drag_start_pt_ = event.position;
              orig_rect_pt_ = rp;
              live_rect_pt_ = rp;
              active_guides_.clear();
              dirty_paint_ = true;
              InvalidatePaint();
              return PointerResult::Capture;
            }
          }
        }

        // 2. Hit-test elements from top z-order down
        if (auto hit = hit_test_element(event.position)) {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_click_time_).count();
          const bool is_double = (ms < 420.0 && last_click_el_ == hit);
          last_click_time_ = now;
          last_click_el_ = hit;

          shared_->controller.SelectSlideElement(hit);
          const RectPt rp = ResolveElementRectPt(slide, *hit, slide_w, slide_h);
          if (is_double && shared_->callbacks.on_double_click_element) {
            shared_->callbacks.on_double_click_element(*hit, to_px(rp));
            return PointerResult::Handled;
          }

          drag_mode_ = StageDragMode::Move;
          drag_pointer_id_ = event.pointer_id;
          drag_el_ = *hit;
          drag_start_pt_ = event.position;
          orig_rect_pt_ = rp;
          live_rect_pt_ = rp;
          active_guides_.clear();
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Capture;
        }

        // 3. Clicked empty canvas -> deselect
        shared_->controller.SelectSlideElement(std::nullopt);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }

    if (drag_pointer_id_ && *drag_pointer_id_ == event.pointer_id) {
      if (event.type == PointerEventType::Move) {
        const double dx_pt = static_cast<double>(event.position.x - drag_start_pt_.x) / std::max(0.05, static_cast<double>(scale));
        const double dy_pt = static_cast<double>(event.position.y - drag_start_pt_.y) / std::max(0.05, static_cast<double>(scale));
        active_guides_.clear();
        if (drag_mode_ == StageDragMode::Move) {
          RectPt next = orig_rect_pt_;
          next.x += dx_pt;
          next.y += dy_pt;
          ApplySmartSnap(slide, drag_el_, slide_w, slide_h, next, active_guides_);
          live_rect_pt_ = next;
        } else {
          live_rect_pt_ = ApplyResizeDrag(drag_mode_, orig_rect_pt_, dx_pt, dy_pt, slide_w, slide_h);
        }
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) {
        const bool commit = (event.type == PointerEventType::Up && drag_mode_ != StageDragMode::None);
        const std::size_t el_idx = drag_el_;
        const RectPt final_r = live_rect_pt_;
        const bool moved = (std::fabs(final_r.x - orig_rect_pt_.x) > 0.5 ||
                            std::fabs(final_r.y - orig_rect_pt_.y) > 0.5 ||
                            std::fabs(final_r.w - orig_rect_pt_.w) > 0.5 ||
                            std::fabs(final_r.h - orig_rect_pt_.h) > 0.5);
        drag_mode_ = StageDragMode::None;
        drag_pointer_id_.reset();
        active_guides_.clear();
        if (commit && moved) {
          shared_->controller.MoveResizeSlideElement(el_idx, final_r.x, final_r.y, final_r.w, final_r.h);
        }
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }
    return PointerResult::Ignored;
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) return;
    const auto& pres = *doc->PresentationData();
    const std::size_t s_idx = std::min(shared_->controller.ActiveSlideIndex(), pres.slides.size() - 1);
    const Slide& slide = pres.slides[s_idx];

    const Rect bounds = node.ContentBounds();
    const double slide_w = std::max(100.0, pres.slide_width_pt);
    const double slide_h = std::max(100.0, pres.slide_height_pt);
    const float scale = static_cast<float>(bounds.width / slide_w);

    const std::optional<std::size_t> skip_live = (drag_mode_ != StageDragMode::None)
                                                     ? std::optional<std::size_t>(drag_el_) : std::nullopt;
    PaintSlideContent(paint, *doc, slide, pres, bounds, skip_live);

    paint.PushClip(bounds);
    paint.PushTransform({.translate_x = bounds.x, .translate_y = bounds.y});

    // Paint the actively dragged/resized element at its live coordinates
    if (drag_mode_ != StageDragMode::None && drag_el_ < slide.elements.size()) {
      const StageTheme theme = ResolveStageTheme(pres.theme_id);
      const Rect lr{static_cast<float>(live_rect_pt_.x) * scale, static_cast<float>(live_rect_pt_.y) * scale,
                    static_cast<float>(live_rect_pt_.w) * scale, static_cast<float>(live_rect_pt_.h) * scale};
      PaintSlideElement(paint, *doc, slide, slide.elements[drag_el_], lr, scale, theme);
    }

    // Smart alignment guide lines (magenta) during move
    if (drag_mode_ == StageDragMode::Move && !active_guides_.empty()) {
      const Color guide_col = Color::Rgb(225, 29, 72);
      const StrokeStyle gs{.width = 1.25F};
      for (const auto& g : active_guides_) {
        if (g.vertical) {
          const float gx = static_cast<float>(g.coord_pt) * scale;
          paint.DrawLine({gx, 0.0F}, {gx, bounds.height}, guide_col, gs);
        } else {
          const float gy = static_cast<float>(g.coord_pt) * scale;
          paint.DrawLine({0.0F, gy}, {bounds.width, gy}, guide_col, gs);
        }
      }
    }

    // Selection frame + 8 resize handles on active element
    if (shared_->editable) {
      if (auto sel = shared_->controller.SelectedSlideElementIndex(); sel && *sel < slide.elements.size()) {
        const RectPt rp = (drag_mode_ != StageDragMode::None && drag_el_ == *sel)
                              ? live_rect_pt_
                              : ResolveElementRectPt(slide, *sel, slide_w, slide_h);
        const Rect sr{static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
                      static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
        const Color sel_blue = Color::Rgb(26, 115, 232);
        paint.DrawBorder(sr, sel_blue, StrokeStyle{.width = 1.6F});
        for (const Point hp : HandlePoints(sr)) {
          const Rect hr{hp.x - 4.0F, hp.y - 4.0F, 8.0F, 8.0F};
          paint.DrawRect(hr, Color::White(), CornerRadii{1.5F});
          paint.DrawBorder(hr, sel_blue, StrokeStyle{.width = 1.4F}, CornerRadii{1.5F});
        }
      }
    }

    paint.PopTransform();
    paint.PopClip();
  }

private:
  static std::array<Point, 8> HandlePoints(const Rect& r) {
    const float mx = r.x + r.width * 0.5F;
    const float my = r.y + r.height * 0.5F;
    const float rx = r.x + r.width;
    const float by = r.y + r.height;
    return {Point{r.x, r.y}, Point{mx, r.y}, Point{rx, r.y}, Point{rx, my},
            Point{rx, by}, Point{mx, by}, Point{r.x, by}, Point{r.x, my}};
  }

  static void ApplySmartSnap(const Slide& slide, std::size_t moving_idx, double slide_w, double slide_h,
                             RectPt& r, std::vector<SnapGuide>& guides) {
    constexpr double kTol = 6.0;
    std::vector<double> vx = {slide_w * 0.5, 56.0, slide_w - 56.0};
    std::vector<double> hy = {slide_h * 0.5, 36.0, slide_h - 36.0};
    for (std::size_t i = 0; i < slide.elements.size(); ++i) {
      if (i == moving_idx) continue;
      const RectPt o = ResolveElementRectPt(slide, i, slide_w, slide_h);
      vx.push_back(o.x);
      vx.push_back(o.x + o.w * 0.5);
      vx.push_back(o.x + o.w);
      hy.push_back(o.y);
      hy.push_back(o.y + o.h * 0.5);
      hy.push_back(o.y + o.h);
    }
    // Check X anchors: left, center, right
    double best_dx = kTol + 1.0;
    double snap_x_line = 0.0;
    double adjust_x = 0.0;
    for (double target : vx) {
      for (double cand : {r.x, r.x + r.w * 0.5, r.x + r.w}) {
        const double d = target - cand;
        if (std::fabs(d) < best_dx) {
          best_dx = std::fabs(d);
          adjust_x = d;
          snap_x_line = target;
        }
      }
    }
    if (best_dx <= kTol) {
      r.x += adjust_x;
      guides.push_back(SnapGuide{.vertical = true, .coord_pt = snap_x_line});
    }
    // Check Y anchors: top, middle, bottom
    double best_dy = kTol + 1.0;
    double snap_y_line = 0.0;
    double adjust_y = 0.0;
    for (double target : hy) {
      for (double cand : {r.y, r.y + r.h * 0.5, r.y + r.h}) {
        const double d = target - cand;
        if (std::fabs(d) < best_dy) {
          best_dy = std::fabs(d);
          adjust_y = d;
          snap_y_line = target;
        }
      }
    }
    if (best_dy <= kTol) {
      r.y += adjust_y;
      guides.push_back(SnapGuide{.vertical = false, .coord_pt = snap_y_line});
    }
  }

  static RectPt ApplyResizeDrag(StageDragMode mode, const RectPt& orig, double dx, double dy,
                                double slide_w, double slide_h) {
    RectPt r = orig;
    constexpr double kMinW = 48.0;
    constexpr double kMinH = 28.0;
    const bool west = (mode == StageDragMode::ResizeNW || mode == StageDragMode::ResizeW || mode == StageDragMode::ResizeSW);
    const bool east = (mode == StageDragMode::ResizeNE || mode == StageDragMode::ResizeE || mode == StageDragMode::ResizeSE);
    const bool north = (mode == StageDragMode::ResizeNW || mode == StageDragMode::ResizeN || mode == StageDragMode::ResizeNE);
    const bool south = (mode == StageDragMode::ResizeSW || mode == StageDragMode::ResizeS || mode == StageDragMode::ResizeSE);

    if (west) {
      const double right = orig.x + orig.w;
      r.x = std::clamp(orig.x + dx, 0.0, right - kMinW);
      r.w = right - r.x;
    } else if (east) {
      r.w = std::clamp(orig.w + dx, kMinW, slide_w - orig.x);
    }
    if (north) {
      const double bottom = orig.y + orig.h;
      r.y = std::clamp(orig.y + dy, 0.0, bottom - kMinH);
      r.h = bottom - r.y;
    } else if (south) {
      r.h = std::clamp(orig.h + dy, kMinH, slide_h - orig.y);
    }
    return r;
  }

  std::shared_ptr<StageSharedState> shared_;
  std::uint64_t obs_doc_rev_ = 0;
  std::uint64_t obs_ui_rev_ = 0;
  bool dirty_paint_ = false;
  StageDragMode drag_mode_ = StageDragMode::None;
  std::optional<std::int64_t> drag_pointer_id_;
  std::size_t drag_el_ = 0;
  Point drag_start_pt_{};
  RectPt orig_rect_pt_{};
  RectPt live_rect_pt_{};
  std::vector<SnapGuide> active_guides_;
  std::chrono::steady_clock::time_point last_click_time_{};
  std::optional<std::size_t> last_click_el_;
};

struct SlideStageModifier {
  using Extension = SlideStageExtension;
  std::shared_ptr<StageSharedState> shared;
  std::uint64_t doc_rev = 0;
  std::uint64_t ui_rev = 0;
  bool operator==(const SlideStageModifier&) const = default;
};

SlideStageExtension::SlideStageExtension(ViewNode&, const SlideStageModifier& mod)
    : shared_(mod.shared) {}

void SlideStageExtension::Update(ViewNode&, const SlideStageModifier& mod) {
  shared_ = mod.shared;
  InvalidatePaint();
}

} // namespace

void PaintSlideContent(PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                       const Presentation& pres, Rect stage_rect,
                       std::optional<std::size_t> skip_element) {
  const StageTheme theme = ResolveStageTheme(pres.theme_id);
  const Color bg = slide.background_rgb.empty() ? theme.slide_bg : ParseHex(slide.background_rgb, theme.slide_bg);
  const double slide_w = std::max(100.0, pres.slide_width_pt);
  const double slide_h = std::max(100.0, pres.slide_height_pt);
  const float scale = static_cast<float>(stage_rect.width / slide_w);

  paint.PushClip(stage_rect);
  paint.PushTransform({.translate_x = stage_rect.x, .translate_y = stage_rect.y});

  // Slide paper + top theme accent stripe
  paint.DrawRect({0.0F, 0.0F, stage_rect.width, stage_rect.height}, bg);
  paint.DrawRect({0.0F, 0.0F, stage_rect.width, std::max(2.0F, 6.0F * scale)}, theme.stripe);

  // If legacy slide has slide.title but no Title element, draw its title & divider cleanly
  bool has_title_el = false;
  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::Title) { has_title_el = true; break; }
  }
  if (!has_title_el && !slide.title.empty()) {
    const bool is_title_layout = (slide.layout_name == "Title Slide" || slide.layout_name == "Section Header");
    const float tx = 56.0F * scale;
    const float ty = (is_title_layout ? static_cast<float>(slide_h * 0.30) : 34.0F) * scale;
    const float tw = std::max(0.0F, stage_rect.width - tx * 2.0F);
    const float th = 64.0F * scale;
    paint.DrawText({tx, ty, tw, th}, slide.title,
                   TextStyle{Font::System(std::max(5.5F, (is_title_layout ? 32.0F : 26.0F) * scale)).WithWeight(FontWeight::Bold),
                             theme.title_ink},
                   TextLayoutOptions{.align = is_title_layout ? TextAlign::Center : TextAlign::Leading,
                                     .vertical_align = TextVerticalAlign::Center, .wrap = TextWrap::Word});
    if (!is_title_layout) {
      paint.DrawRect({tx, ty + th + 6.0F * scale, tw, std::max(1.0F, 2.0F * scale)}, theme.divider);
    }
  }

  for (std::size_t i = 0; i < slide.elements.size(); ++i) {
    if (skip_element && *skip_element == i) continue;
    const RectPt rp = ResolveElementRectPt(slide, i, slide_w, slide_h);
    const Rect r{static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
                 static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
    PaintSlideElement(paint, doc, slide, slide.elements[i], r, scale, theme);
  }

  // Subtle slide footer
  if (scale >= 0.42F) {
    const std::string foot = std::to_string(slide.index) + " / " + std::to_string(pres.slides.size());
    paint.DrawText({stage_rect.width - 96.0F * scale, stage_rect.height - 24.0F * scale, 72.0F * scale, 16.0F * scale},
                   foot,
                   TextStyle{Font::System(std::max(6.0F, 10.0F * scale)), theme.footer_ink},
                   TextLayoutOptions{.align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center});
  }

  paint.PopTransform();
  paint.PopClip();
}

[[huxerui::composable]]
huxerui::View SlideStageSurface(OfficeController controller, bool editable, SlideStageCallbacks callbacks) {
  auto doc = ControllerAccess::SharedDoc(controller);
  if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) {
    return Column {}.With(Frame{.width = 640.0F, .height = 360.0F});
  }
  const auto& pres = *doc->PresentationData();
  const float zoom = controller.Zoom();
  const float aspect_h = static_cast<float>(pres.slide_height_pt / std::max(1.0, pres.slide_width_pt));
  const float stage_w = std::clamp(static_cast<float>(pres.slide_width_pt) * 0.86F * zoom, 500.0F, 1280.0F);
  const float stage_h = stage_w * aspect_h;

  const std::uint64_t d_rev = ControllerAccess::DocRevision(controller);
  const std::uint64_t u_rev = ControllerAccess::UiRevision(controller);
  auto stage_handle = UseViewHandle();

  auto shared = std::make_shared<StageSharedState>(StageSharedState{
      .controller = controller,
      .editable = editable,
      .callbacks = std::move(callbacks),
      .stage_handle = stage_handle,
  });

  return Column {}.With(
      Frame{.width = stage_w, .height = stage_h},
      Border(Color::Rgb(203, 210, 220), 1.0F),
      Shadow{Color::Rgb(15, 23, 42, 0.14F), {0.0F, 6.0F}, 20.0F, 0.0F},
      Focusable{},
      stage_handle,
      SlideStageModifier{shared, d_rev, u_rev})
      .On<ViewEvents::ContextMenuRequested>([shared](Point window_pos) {
        if (shared->callbacks.on_context_menu) {
          shared->callbacks.on_context_menu(shared->controller.SelectedSlideElementIndex(), window_pos);
        }
      })
      .On<ViewEvents::KeyDown>([shared, controller](const KeyEvent& ev) {
        if (!shared->editable) return false;
        auto sel = controller.SelectedSlideElementIndex();
        if (!sel) return false;
        auto d = ControllerAccess::SharedDoc(controller);
        if (!d || !d->PresentationData() || d->PresentationData()->slides.empty()) return false;
        const auto& p = *d->PresentationData();
        const auto& sl = p.slides[std::min(controller.ActiveSlideIndex(), p.slides.size() - 1)];
        if (*sel >= sl.elements.size()) return false;

        if (ev.key == Key::Escape) {
          controller.SelectSlideElement(std::nullopt);
          return true;
        }
        if (ev.key == Key::Delete || ev.key == Key::Backspace) {
          controller.RemoveSlideElement(*sel);
          return true;
        }
        const double step = ev.modifiers.shift ? 1.0 : 4.0;
        const RectPt rp = ResolveElementRectPt(sl, *sel, p.slide_width_pt, p.slide_height_pt);
        switch (ev.key) {
          case Key::ArrowLeft: controller.MoveResizeSlideElement(*sel, rp.x - step, rp.y, rp.w, rp.h); return true;
          case Key::ArrowRight: controller.MoveResizeSlideElement(*sel, rp.x + step, rp.y, rp.w, rp.h); return true;
          case Key::ArrowUp: controller.MoveResizeSlideElement(*sel, rp.x, rp.y - step, rp.w, rp.h); return true;
          case Key::ArrowDown: controller.MoveResizeSlideElement(*sel, rp.x, rp.y + step, rp.w, rp.h); return true;
          default: break;
        }
        return false;
      });
}

} // namespace huxerui::office::internal
