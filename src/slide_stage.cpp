#include "internal/view_surfaces.h"
#include "internal/view_chrome.h"
#include "internal/view_mobile.h"
#include "internal/paint.h"
#include "internal/opc.h"
#include "internal/text_util.h"

#include <huxerui/file_drop.h>
#include <huxerui_office_resources.h>

#include <algorithm>
#include <array>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <limits>
#include <memory>
#include <optional>
#include <span>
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
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/vector.h>

#include "internal/controller_access.h"

namespace huxerui::office::internal {

namespace strings = huxerui_office::strings;

StringResource SlideTransitionLabel(SlideTransitionEffect effect) {
  switch (effect) {
    case SlideTransitionEffect::Fade: return strings::menu_trans_fade;
    case SlideTransitionEffect::Push: return strings::menu_trans_push;
    case SlideTransitionEffect::Wipe: return strings::menu_trans_wipe;
    case SlideTransitionEffect::Zoom: return strings::menu_trans_zoom;
    case SlideTransitionEffect::Morph: return strings::menu_trans_morph;
    default: return strings::menu_trans_none;
  }
}

SlidePaintLabels UseSlidePaintLabels() {
  return {UseString(strings::btn_picture), UseString(strings::chart_series_fmt, "{0}")};
}

namespace {

struct StageTheme {
  Color slide_bg;
  Color stripe;
  Color title_ink;
  Color body_ink;
  Color divider;
  Color footer_ink;
  std::optional<float> master_title_size_pt;
  std::optional<float> master_body_size_pt;
  std::string master_font_family;
};

StageTheme ResolveStageTheme(SlideTheme id) {
  if (id == SlideTheme::OfficeBlue) {
    return {Color::White(), Color::Rgb(43, 87, 154), Color::Rgb(24, 52, 98), Color::Rgb(50, 59, 72),
            Color::Rgb(215, 226, 242), Color::Rgb(118, 128, 144)};
  }
  if (id == SlideTheme::Emerald) {
    return {Color::Rgb(251, 253, 252), Color::Rgb(33, 115, 70), Color::Rgb(20, 74, 44), Color::Rgb(52, 62, 56),
            Color::Rgb(206, 232, 217), Color::Rgb(108, 125, 115)};
  }
  if (id == SlideTheme::Midnight) {
    return {Color::Rgb(18, 25, 41), Color::Rgb(96, 165, 250), Color::Rgb(248, 250, 252), Color::Rgb(203, 213, 225),
            Color::Rgb(51, 65, 85), Color::Rgb(148, 163, 184)};
  }
  if (id == SlideTheme::Royal) {
    return {Color::Rgb(252, 250, 255), Color::Rgb(124, 58, 237), Color::Rgb(59, 26, 120), Color::Rgb(62, 55, 78),
            Color::Rgb(226, 215, 252), Color::Rgb(126, 118, 148)};
  }
  if (id == SlideTheme::Minimal) {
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

RectPt ResolveElementRectPt(const Slide& slide, std::size_t idx, double slide_w, double slide_h,
                            const SlideMaster* master = nullptr) {
  const SlideElement& el = slide.elements[idx];
  if (el.width_pt > 1.0 && el.height_pt > 1.0) {
    return {el.x_pt, el.y_pt, el.width_pt, el.height_pt};
  }
  if (master) {
    const std::string_view ph_role = !el.placeholder_type.empty()
                                         ? std::string_view(el.placeholder_type)
                                         : (el.kind == SlideElementKind::Title ? std::string_view("title")
                                            : (el.kind == SlideElementKind::Body ? std::string_view("body") : std::string_view{}));
    if (!ph_role.empty()) {
      if (const SlideElement* mph = master->FindPlaceholder(ph_role); mph && mph->width_pt > 1.0 && mph->height_pt > 1.0) {
        return {mph->x_pt, mph->y_pt, mph->width_pt, mph->height_pt};
      }
    }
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

void PaintChartInRect(const SlidePaintLabels& labels, PaintContext& paint, const OfficeChart& ch, Rect r, float scale, Color accent) {
  constexpr Color ink = Color::Rgb(30, 41, 59);
  if (!ch.style_index) {
    paint.DrawRect(r, Color::Rgb(249, 250, 252), CornerRadii{6.0F * scale});
    paint.DrawBorder(r, Color::Rgb(218, 224, 232), StrokeStyle{.width = std::max(0.75F, 1.0F * scale)},
                     CornerRadii{6.0F * scale});
  }
  const float pad = 12.0F * scale;
  const float title_h = ch.title.empty() ? 0.0F : 22.0F * scale;
  if (!ch.title.empty() && r.height > title_h * 1.5F) {
    paint.DrawText({r.x + pad, r.y + pad * 0.6F, std::max(0.0F, r.width - pad * 2.0F), title_h}, ch.title,
                   TextStyle{Font::System(std::max(6.0F, 12.5F * scale)).WithWeight(FontWeight::SemiBold), ink},
                   TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
  }
  const Rect plot{r.x + pad * 0.6F, r.y + pad + title_h, r.width - pad * 1.2F, r.height - pad * 1.6F - title_h};
  PaintOfficeChartPlot(paint, labels.series, ch, plot, scale, accent, ink, Color::Rgb(100, 110, 124), Color::Rgb(226, 232, 240));
}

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
      if (run.text.empty() || run.is_deletion) continue;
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

struct SlideTableGrid {
  std::vector<float> xs;
  std::vector<float> ys;

  Rect Cell(std::size_t row, std::size_t col, const OfficeTableCell* cell) const {
    const auto rows = cell ? std::max(1U, cell->row_span) : 1U;
    const auto cols = cell ? std::max(1U, cell->col_span) : 1U;
    return {xs[col], ys[row], xs[std::min(xs.size() - 1, col + cols)] - xs[col],
            ys[std::min(ys.size() - 1, row + rows)] - ys[row]};
  }
};

SlideTableGrid TableGrid(const OfficeTable& tbl, Rect r) {
  const std::size_t nr = tbl.rows.size();
  const std::size_t nc = std::max<std::size_t>(1, tbl.ColCount());
  const auto edges = [](std::size_t count, float origin, float extent, auto size) {
    std::vector<float> offsets(count + 1);
    for (std::size_t i = 0; i < count; ++i) {
      const auto length = size(i);
      offsets[i + 1] = offsets[i] + (length > 0 ? static_cast<float>(length) : extent / count);
    }
    const float factor = extent / std::max(0.01F, offsets.back());
    for (auto& pos : offsets) pos = origin + factor * pos;
    return offsets;
  };
  auto xs = edges(nc, r.x, r.width, [&](auto i) { return i < tbl.col_widths_pt.size() ? tbl.col_widths_pt[i] : 0.0; });
  auto ys = edges(nr, r.y, r.height, [&](auto i) {
    const auto& row = tbl.rows[i];
    if (row.min_height_pt > 0) return row.min_height_pt;
    double height = 0;
    for (const auto& cell : row.cells) {
      if (cell.is_merged_continuation) continue;
      double total = cell.margins ? cell.margins->top + cell.margins->bottom : 4;
      for (const auto& p : cell.paragraphs) {
        double size = 0;
        for (const auto& run : p.runs) size = std::max(size, run.font_size_pt.value_or(11));
        total += size * (cell.paragraphs.size() > 1 ? 1.65 : 1.25) + p.space_before_pt + p.space_after_pt;
      }
      height = std::max(height, total);
    }
    return height;
  });
  return {std::move(xs), std::move(ys)};
}

void PaintTableInRect(PaintContext& paint, const OfficeTable& tbl, Rect r, float scale, Color accent, Color ink) {
  if (tbl.rows.empty()) return;
  const auto grid = TableGrid(tbl, r);
  const auto nr = grid.ys.size() - 1;
  const auto nc = grid.xs.size() - 1;
  const StrokeStyle border{.width = std::max(0.5F, 1.0F * scale)};

  for (std::size_t ri = 0; ri < nr; ++ri) {
    const bool hdr = (ri == 0 && tbl.rows[ri].is_header_row);
    const Color row_bg = hdr ? accent : ((!tbl.banded_rows || ri % 2 == 1) ? Color::White() : Color::Rgb(246, 248, 250));
    for (std::size_t ci = 0; ci < nc; ++ci) {
      const OfficeTableCell* cell = (ci < tbl.rows[ri].cells.size()) ? &tbl.rows[ri].cells[ci] : nullptr;
      if (cell && cell->is_merged_continuation) continue;
      const Rect cr = grid.Cell(ri, ci, cell);
      const Color cell_bg = (cell && !cell->background_rgb.empty()) ? ParseHexColor(cell->background_rgb, row_bg) : row_bg;
      paint.DrawRect(cr, cell_bg);
      if (tbl.show_borders) paint.DrawBorder(cr, Color::Rgb(203, 210, 220), border);
      if (cell) {
        const std::string txt = cell->PlainText();
        if (!txt.empty() && scale >= 0.25F) {
          const bool use_light_ink = hdr && cell->background_rgb.empty();
          auto pad = cell->margins.value_or(TableCellMargins{5, 5, 2, 2});
          const Rect content{cr.x + static_cast<float>(pad.left) * scale, cr.y + static_cast<float>(pad.top) * scale,
                             std::max(0.0F, cr.width - static_cast<float>(pad.left + pad.right) * scale),
                             std::max(0.0F, cr.height - static_cast<float>(pad.top + pad.bottom) * scale)};
          auto align = cell->paragraphs.empty() ? cell->align : cell->paragraphs.front().align;
          const auto va = cell->vertical_align;
          const TextStyle base{Font::System(std::max(4.0F, 11.0F * scale)).WithWeight(hdr ? FontWeight::Bold : FontWeight::Regular),
                               use_light_ink ? Color::White() : ink};
          paint.PushClip(cr);
          paint.DrawText(content, StyledSlideText(cell->paragraphs, base, scale), base,
                         TextLayoutOptions{.align = align == ParagraphAlign::Center ? TextAlign::Center :
                                                     align == ParagraphAlign::Right ? TextAlign::Trailing : TextAlign::Leading,
                                           .vertical_align = va == TableVerticalAlign::Top ? TextVerticalAlign::Top :
                                                             va == TableVerticalAlign::Bottom ? TextVerticalAlign::Bottom :
                                                                                              TextVerticalAlign::Center});
          paint.PopClip();
        }
      }
    }
  }
}

struct SlideLinkRange {
  TextRange range;
  std::string target;
};

struct SlideText {
  AttributedText text;
  Rect bounds;
  TextStyle style;
  TextLayoutOptions options;
  std::vector<SlideLinkRange> links;
};

SlideText BuildSlideText(const Slide& slide, const SlideElement& el, Rect r, float scale,
                         const StageTheme& theme, bool collect_links = false) {
  const bool is_title_layout = slide.layout_name == "Title Slide" || slide.layout_name == "Section Header";
  float fsize = 15.0F;
  FontWeight fw = FontWeight::Regular;
  FontSlant fs = FontSlant::Normal;
  TextDecoration dec = TextDecoration::None;
  Color ink = theme.body_ink;
  TextAlign ta = TextAlign::Leading;
  TextVerticalAlign tva = TextVerticalAlign::Top;

  if (el.kind == SlideElementKind::Title) {
    fsize = theme.master_title_size_pt.value_or(is_title_layout ? 32.0F : 26.0F);
    fw = FontWeight::Bold;
    ink = theme.title_ink;
    ta = is_title_layout ? TextAlign::Center : TextAlign::Leading;
    tva = TextVerticalAlign::Center;
  } else if (el.kind == SlideElementKind::Subtitle) {
    fsize = 18.0F;
    ink = theme.footer_ink;
    ta = is_title_layout ? TextAlign::Center : TextAlign::Leading;
    tva = TextVerticalAlign::Center;
  } else if (el.kind == SlideElementKind::Body) {
    if (theme.master_body_size_pt.has_value()) fsize = *theme.master_body_size_pt;
    if (is_title_layout) ta = TextAlign::Center;
  } else if (el.kind == SlideElementKind::TextBox || el.kind == SlideElementKind::Shape) {
    fsize = (el.shape_kind == SlideShapeKind::Badge) ? 12.0F : 13.5F;
    fw = (el.kind == SlideElementKind::Shape) ? FontWeight::SemiBold : FontWeight::Regular;
    ink = theme.title_ink;
    ta = (el.kind == SlideElementKind::Shape) ? TextAlign::Center : TextAlign::Leading;
    tva = TextVerticalAlign::Center;
  } else if (is_title_layout) {
    ta = TextAlign::Center;
  }

  if (el.font_size_pt.has_value()) fsize = static_cast<float>(*el.font_size_pt);
  if (!el.text_rgb.empty()) ink = ParseHexColor(el.text_rgb, ink);
  if (el.align == ParagraphAlign::Left) ta = TextAlign::Leading;
  else if (el.align == ParagraphAlign::Center) ta = TextAlign::Center;
  else if (el.align == ParagraphAlign::Right) ta = TextAlign::Trailing;

  if (!el.paragraphs.empty() && !el.paragraphs.front().runs.empty()) {
    const auto& r0 = el.paragraphs.front().runs.front();
    if (r0.bold) fw = FontWeight::Bold;
    if (r0.italic) fs = FontSlant::Italic;
    if (r0.underline) dec = TextDecoration::Underline;
  }

  std::string text;
  std::vector<SlideLinkRange> links;
  std::size_t ord_num = 1;
  for (std::size_t pi = 0; collect_links && pi < el.paragraphs.size(); ++pi) {
    if (pi > 0) text.push_back('\n');
    const auto& p = el.paragraphs[pi];
    if (p.list.has_value()) {
      if (p.list->is_ordered) {
        text += std::to_string(ord_num++) + ". ";
      } else {
        text += "\xE2\x80\xA2 ";
      }
    } else {
      ord_num = 1;
    }
    std::size_t offset = text.size();
    text += p.PlainText();
    for (const auto& run : p.runs) {
      if (run.is_deletion || run.hidden) continue;
      if (!run.hyperlink.empty() && !run.text.empty()) {
        const auto start = AttributedText(text.substr(0, offset)).Length();
        links.push_back({{start, start + AttributedText(run.text).Length()}, run.hyperlink});
      }
      offset += run.text.size();
    }
  }

  auto frame = el.text_frame.value_or(SlideTextFrame{});
  if (!el.text_frame) frame.insets = {8, 8, 6, 6};
  if (el.text_frame) {
    tva = frame.anchor == TableVerticalAlign::Bottom ? TextVerticalAlign::Bottom :
          frame.anchor == TableVerticalAlign::Center ? TextVerticalAlign::Center : TextVerticalAlign::Top;
    if (!slide.layout_part.empty()) fw = FontWeight::Regular;
  }
  const auto& margin = frame.insets;
  const auto font_scale = static_cast<float>(frame.font_scale) * scale;
  TextStyle style{Font::System(std::max(1.0F, fsize * font_scale)).WithWeight(fw).WithSlant(fs), ink, dec};
  return {StyledSlideText(el.paragraphs, style, font_scale),
          {r.x + static_cast<float>(margin.left) * scale, r.y + static_cast<float>(margin.top) * scale,
           std::max(0.0F, r.width - static_cast<float>(margin.left + margin.right) * scale),
           std::max(0.0F, r.height - static_cast<float>(margin.top + margin.bottom) * scale)},
          style, TextLayoutOptions{.align = ta, .vertical_align = tva, .wrap = frame.wrap ? TextWrap::Word : TextWrap::NoWrap},
          std::move(links)};
}

struct SlideAnimationSlot {
  std::size_t step = 0;
  float start_ms = 0.0F;
  float duration_ms = 500.0F;
};

struct SlideAnimationPlan {
  std::vector<SlideAnimationSlot> slot_by_element;
  std::vector<float> step_total_ms; // 1-based indexed by click step
  std::size_t total_click_steps = 0;
};

SlideAnimationPlan BuildSlideAnimationPlan(const Slide& sl) {
  SlideAnimationPlan plan;
  plan.slot_by_element.assign(sl.elements.size(), SlideAnimationSlot{});
  plan.step_total_ms.push_back(0.0F); // step 0
  std::vector<std::size_t> animated;
  for (std::size_t i = 0; i < sl.elements.size(); ++i) {
    if (sl.elements[i].entrance_animation != EntranceAnimation::None) animated.push_back(i);
  }
  std::stable_sort(animated.begin(), animated.end(), [&](std::size_t a, std::size_t b) {
    const std::uint32_t oa = sl.elements[a].animation_order ? sl.elements[a].animation_order : 1000000u + static_cast<std::uint32_t>(a);
    const std::uint32_t ob = sl.elements[b].animation_order ? sl.elements[b].animation_order : 1000000u + static_cast<std::uint32_t>(b);
    return oa < ob;
  });
  std::size_t cur_step = 0;
  float prev_start_ms = 0.0F;
  float prev_end_ms = 0.0F;
  for (std::size_t idx : animated) {
    const auto& el = sl.elements[idx];
    const float dur = static_cast<float>(std::clamp<std::uint32_t>(el.animation_duration_ms, 100, 10000));
    const float delay = static_cast<float>(std::clamp<std::uint32_t>(el.animation_delay_ms, 0, 10000));
    float start_ms = 0.0F;
    if (cur_step == 0 || el.animation_trigger == AnimationTrigger::OnClick) {
      ++cur_step;
      plan.step_total_ms.push_back(0.0F);
      start_ms = delay;
      prev_start_ms = start_ms;
      prev_end_ms = start_ms + dur;
    } else if (el.animation_trigger == AnimationTrigger::WithPrevious) {
      start_ms = prev_start_ms + delay;
      prev_end_ms = std::max(prev_end_ms, start_ms + dur);
    } else { // AfterPrevious
      start_ms = prev_end_ms + delay;
      prev_start_ms = start_ms;
      prev_end_ms = start_ms + dur;
    }
    plan.slot_by_element[idx] = SlideAnimationSlot{.step = cur_step, .start_ms = start_ms, .duration_ms = dur};
    plan.step_total_ms[cur_step] = std::max(plan.step_total_ms[cur_step], start_ms + dur);
  }
  plan.total_click_steps = cur_step;
  return plan;
}

class SlideLinks {
public:
  void Update(const OfficeController& controller, TextMeasurer& measurer, Rect stage,
              std::optional<std::size_t> revealed = {}) {
    auto doc = ControllerAccess::SharedDoc(controller);
    const auto index = controller.Presentation().ActiveSlideIndex();
    const auto* pres = doc ? doc->AsPresentation() : nullptr;
    if (doc == document_.lock() && index == slide_ && stage == stage_ && revealed == revealed_) return;
    document_ = doc;
    stage_ = stage;
    slide_ = index;
    revealed_ = revealed;
    links_.clear();
    if (!pres || index >= pres->slides.size()) return;
    const auto& slide = pres->slides[index];
    const double width = std::max(100.0, pres->slide_width_pt);
    const double height = std::max(100.0, pres->slide_height_pt);
    const float scale = static_cast<float>(stage.width / width);
    const SlideAnimationPlan anim_plan = revealed ? BuildSlideAnimationPlan(slide) : SlideAnimationPlan{};
    for (std::size_t i = 0; i < slide.elements.size(); ++i) {
      const auto& element = slide.elements[i];
      if (revealed && i < anim_plan.slot_by_element.size() && anim_plan.slot_by_element[i].step > *revealed) continue;
      const bool linked = std::any_of(element.paragraphs.begin(), element.paragraphs.end(), [](const auto& p) {
        return std::any_of(p.runs.begin(), p.runs.end(), [](const auto& run) { return !run.hyperlink.empty(); });
      });
      if (!linked) continue;
      const auto rp = ResolveElementRectPt(slide, i, width, height);
      const Rect box{stage.x + static_cast<float>(rp.x) * scale, stage.y + static_cast<float>(rp.y) * scale,
                     static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
      auto text = BuildSlideText(slide, element, box, scale, ResolveStageTheme(pres->theme), true);
      if (text.bounds.width <= 0 || text.links.empty()) continue;
      auto layout = measurer.CreateTextLayout(text.text, text.style, text.bounds.width, text.options);
      if (text.options.vertical_align == TextVerticalAlign::Center) {
        text.bounds.y += std::max(0.0F, (text.bounds.height - layout.Metrics().size.height) * 0.5F);
      }
      if (text.options.vertical_align == TextVerticalAlign::Bottom) {
        text.bounds.y += std::max(0.0F, text.bounds.height - layout.Metrics().size.height);
      }
      const float angle = static_cast<float>(element.rotation_deg * 3.14159265358979323846 / 180.0);
      for (const auto& link : text.links) {
        for (auto rect : layout.RangeRects(link.range)) {
          if (text.options.align == TextAlign::Center || text.options.align == TextAlign::Trailing) {
            const float factor = text.options.align == TextAlign::Center ? 0.5F : 1.0F;
            for (const auto& line : layout.Lines()) {
              const float y = rect.y + 0.5F * rect.height;
              if (y < line.bounds.y || y >= line.bounds.y + line.bounds.height) continue;
              rect.x += (text.bounds.width - line.bounds.width) * factor - line.bounds.x;
              break;
            }
          }
          rect.x += text.bounds.x;
          rect.y += text.bounds.y;
          links_.push_back({box, rect, angle, link.target});
        }
      }
    }
  }

  const std::string* HitTest(Point point) const {
    for (auto it = links_.rbegin(); it != links_.rend(); ++it) {
      const auto& box = it->box;
      const float cx = box.x + box.width * 0.5F;
      const float cy = box.y + box.height * 0.5F;
      const float c = std::cos(it->angle), s = std::sin(it->angle);
      Point local{cx + c * (point.x - cx) + s * (point.y - cy), cy - s * (point.x - cx) + c * (point.y - cy)};
      if (box.Contains(local) && it->rect.Contains(local)) {
        return &it->target;
      }
    }
    return nullptr;
  }

  bool Activate(const OfficeController& controller, Point point) const {
    if (const std::string* target = HitTest(point)) {
      ControllerAccess::ActivateLink(controller, *target);
      return true;
    }
    return false;
  }

private:
  struct Link {
    Rect box;
    Rect rect;
    float angle;
    std::string target;
  };

  std::weak_ptr<const OfficeDocument> document_;
  Rect stage_{};
  std::size_t slide_ = 0;
  std::optional<std::size_t> revealed_;
  std::vector<Link> links_;
};

void PaintSlideElementWithRotation(const SlidePaintLabels& labels, PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                                   const SlideElement& el, Rect r, float scale, const StageTheme& theme,
                                   double rot_deg);

void PaintSlideElement(const SlidePaintLabels& labels, PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                       const SlideElement& el, Rect r, float scale, const StageTheme& theme) {
  if (el.kind == SlideElementKind::Group ||
      (el.kind == SlideElementKind::Diagram && !el.children.empty())) {
    const double width = el.child_width_pt > 0 ? el.child_width_pt : el.width_pt;
    const double height = el.child_height_pt > 0 ? el.child_height_pt : el.height_pt;
    if (width <= 0 || height <= 0) return;
    const float sx = static_cast<float>(r.width / width);
    const float sy = static_cast<float>(r.height / height);
    for (const auto& child : el.children) {
      const Rect box{r.x + static_cast<float>(child.x_pt - el.child_x_pt) * sx,
                     r.y + static_cast<float>(child.y_pt - el.child_y_pt) * sy,
                     static_cast<float>(child.width_pt) * sx, static_cast<float>(child.height_pt) * sy};
      PaintSlideElementWithRotation(labels, paint, doc, slide, child, box, std::min(sx, sy), theme,
                                    child.rotation_deg);
    }
    return;
  }
  if (el.kind == SlideElementKind::Table && el.table) {
    PaintTableInRect(paint, *el.table, r, scale, theme.stripe, theme.title_ink);
    return;
  }
  if (el.kind == SlideElementKind::Chart && el.chart) {
    PaintChartInRect(labels, paint, *el.chart, r, scale, theme.stripe);
    return;
  }
  if (el.kind == SlideElementKind::Picture) {
    bool drew_img = false;
    if (!el.image_id.empty()) {
      thread_local const OfficeDocument* s_img_doc = nullptr;
      thread_local std::unordered_map<std::string, ImageAsset> s_img_cache;
      if (s_img_doc != &doc || s_img_cache.size() > 64) {
        s_img_cache.clear();
        s_img_doc = &doc;
      }
      auto it = s_img_cache.find(el.image_id);
      if (it == s_img_cache.end()) {
        if (auto bytes = PackageImpl::ReadMedia(doc, el.image_id); bytes.Succeeded() && !bytes.Value().empty()) {
          try {
            it = s_img_cache.emplace(el.image_id, ImageAsset::CopyEncoded(bytes.Value())).first;
          } catch (...) {}
        }
      }
      if (it != s_img_cache.end()) {
        try {
          const auto& crop = el.crop;
          const float w = r.width / static_cast<float>(std::max(0.0001, 1 - crop.left - crop.right));
          const float h = r.height / static_cast<float>(std::max(0.0001, 1 - crop.top - crop.bottom));
          if (el.has_shadow) paint.DrawShadow(r, Color::Rgb(0, 0, 0, 0.35F), {}, 5.0F * scale, 0.0F);
          paint.PushClip(r);
          paint.DrawImage(it->second,
                          {r.x - w * static_cast<float>(crop.left), r.y - h * static_cast<float>(crop.top), w, h});
          paint.PopClip();
          if (!el.stroke_rgb.empty()) {
            paint.DrawBorder(r, ParseHexColor(el.stroke_rgb, Color::White()), StrokeStyle{.width = 3 * scale});
          }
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
      paint.DrawText(r, el.alt_text.empty() ? labels.image : el.alt_text,
                     TextStyle{Font::System(std::max(6.0F, 12.0F * scale)), theme.footer_ink},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    }
    return;
  }
  if (el.kind == SlideElementKind::Audio && el.audio) {
    paint.DrawRect(r, Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.10F}, CornerRadii{6.0F * scale});
    paint.DrawBorder(r, Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.65F},
                     StrokeStyle{.width = std::max(0.8F, 1.2F * scale)}, CornerRadii{6.0F * scale});
    const float icon_r = std::max(6.0F, std::min(15.0F * scale, r.height * 0.34F));
    const Point ctr{r.x + icon_r + 10.0F * scale, r.y + r.height * 0.5F};
    paint.DrawCircle(ctr, icon_r, theme.stripe);
    // Clean vector speaker glyph
    Path spk;
    spk.MoveTo({ctr.x - icon_r * 0.44F, ctr.y - icon_r * 0.22F});
    spk.LineTo({ctr.x - icon_r * 0.12F, ctr.y - icon_r * 0.22F});
    spk.LineTo({ctr.x + icon_r * 0.24F, ctr.y - icon_r * 0.48F});
    spk.LineTo({ctr.x + icon_r * 0.24F, ctr.y + icon_r * 0.48F});
    spk.LineTo({ctr.x - icon_r * 0.12F, ctr.y + icon_r * 0.22F});
    spk.LineTo({ctr.x - icon_r * 0.44F, ctr.y + icon_r * 0.22F});
    spk.Close();
    paint.FillPath(spk, Color::White());
    std::string label = el.audio->title.empty() ? "Audio" : el.audio->title;
    if (!el.audio->duration_text.empty()) label += "  \xC2\xB7  " + el.audio->duration_text;
    paint.DrawText({ctr.x + icon_r + 8.0F * scale, r.y + 4.0F * scale,
                    std::max(0.0F, r.width - (icon_r * 2.0F + 24.0F * scale)), std::max(0.0F, r.height - 8.0F * scale)},
                   label, TextStyle{Font::System(std::max(5.5F, 10.5F * scale)).WithWeight(FontWeight::SemiBold),
                                    theme.title_ink},
                   TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
    return;
  }
  if (el.kind == SlideElementKind::Video && el.video) {
    paint.DrawRect(r, Color::Rgb(19, 25, 38), CornerRadii{4.0F * scale});
    const Point ctr{r.x + r.width * 0.5F, r.y + r.height * 0.45F};
    const float pr = std::max(6.0F, 22.0F * scale);
    paint.DrawCircle(ctr, pr, Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.92F});
    Path play_tri;
    play_tri.MoveTo({ctr.x - pr * 0.26F, ctr.y - pr * 0.38F});
    play_tri.LineTo({ctr.x + pr * 0.44F, ctr.y});
    play_tri.LineTo({ctr.x - pr * 0.26F, ctr.y + pr * 0.38F});
    play_tri.Close();
    paint.FillPath(play_tri, Color::White());
    const std::string vlabel = el.video->duration_text.empty()
                                   ? el.video->title
                                   : (el.video->title + "  (" + el.video->duration_text + ")");
    paint.DrawText({r.x + 10.0F * scale, r.y + r.height - 26.0F * scale, std::max(0.0F, r.width - 20.0F * scale), 20.0F * scale},
                   vlabel,
                   TextStyle{Font::System(std::max(5.5F, 10.5F * scale)), Color::Rgb(226, 232, 240)},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    return;
  }

  // Title, Subtitle, Body, TextBox, Shape
  const float eff_alpha = static_cast<float>(std::clamp(el.opacity, 0.1, 1.0));
  auto with_alpha = [&](Color c) -> Color {
    return Color{c.red, c.green, c.blue, std::clamp(c.alpha * eff_alpha, 0.0F, 1.0F)};
  };
  const Color fill_c = !slide.layout_part.empty() && el.fill_rgb.empty() ? Color::Transparent() : with_alpha(!el.fill_rgb.empty()
                                      ? ParseHexColor(el.fill_rgb, Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.14F})
                                      : Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.12F});
  const bool has_grad = !el.fill_rgb.empty() && !el.gradient_end_rgb.empty();
  const Color grad_end_c = has_grad ? with_alpha(ParseHexColor(el.gradient_end_rgb, fill_c)) : fill_c;
  const float grad_rad = static_cast<float>(el.gradient_angle_deg * (3.14159265358979323846 / 180.0));
  const float grad_dx = 0.5F * std::cos(grad_rad);
  const float grad_dy = 0.5F * std::sin(grad_rad);
  const Brush shape_brush = has_grad
                                ? Brush(LinearGradient{
                                      .start = Point{0.5F - grad_dx, 0.5F - grad_dy},
                                      .end = Point{0.5F + grad_dx, 0.5F + grad_dy},
                                      .stops = {{0.0F, fill_c}, {1.0F, grad_end_c}},
                                  })
                                : Brush(fill_c);
  const Color stroke_c = !slide.layout_part.empty() && el.stroke_rgb.empty() ? Color::Transparent() : with_alpha(!el.stroke_rgb.empty() ? ParseHexColor(el.stroke_rgb, theme.stripe) : theme.stripe);
  StrokeStyle shape_stroke{.width = std::max(0.75F, 1.5F * scale)};
  if (el.dashed_stroke) shape_stroke.dash_pattern = {6.0F * scale, 4.0F * scale};
  const Color shadow_col = Color::Rgb(15, 23, 42, 0.18F);

  if (!el.custom_paths.empty()) {
    for (const auto& gp : el.custom_paths) {
      const float sx = r.width / static_cast<float>(std::max(1.0, gp.width));
      const float sy = r.height / static_cast<float>(std::max(1.0, gp.height));
      auto map_pt = [&](double px, double py) -> Point {
        return {r.x + static_cast<float>(px) * sx, r.y + static_cast<float>(py) * sy};
      };
      Path path;
      Point cur{r.x, r.y};
      for (const auto& cmd : gp.commands) {
        switch (cmd.op) {
          case CustomPathOp::MoveTo:
            cur = map_pt(cmd.x, cmd.y);
            path.MoveTo(cur);
            break;
          case CustomPathOp::LineTo:
            cur = map_pt(cmd.x, cmd.y);
            path.LineTo(cur);
            break;
          case CustomPathOp::CubicTo: {
            const Point p1 = map_pt(cmd.x1, cmd.y1);
            const Point p2 = map_pt(cmd.x2, cmd.y2);
            const Point p3 = map_pt(cmd.x, cmd.y);
            path.CubicTo(p1, p2, p3);
            cur = p3;
            break;
          }
          case CustomPathOp::QuadTo: {
            const Point qp = map_pt(cmd.x1, cmd.y1);
            const Point p3 = map_pt(cmd.x, cmd.y);
            const Point c1{cur.x + (2.0F / 3.0F) * (qp.x - cur.x), cur.y + (2.0F / 3.0F) * (qp.y - cur.y)};
            const Point c2{p3.x + (2.0F / 3.0F) * (qp.x - p3.x), p3.y + (2.0F / 3.0F) * (qp.y - p3.y)};
            path.CubicTo(c1, c2, p3);
            cur = p3;
            break;
          }
          case CustomPathOp::ArcTo: {
            if (!std::isfinite(cmd.x) || !std::isfinite(cmd.y) || !std::isfinite(cmd.x1) || !std::isfinite(cmd.y1)) break;
            const float rx = std::max(0.5F, static_cast<float>(cmd.x) * sx);
            const float ry = std::max(0.5F, static_cast<float>(cmd.y) * sy);
            const double clamped_sweep = std::clamp(cmd.y1, -720.0, 720.0);
            const float st_rad = static_cast<float>(cmd.x1 * 3.14159265358979323846 / 180.0);
            const float sw_rad = static_cast<float>(clamped_sweep * 3.14159265358979323846 / 180.0);
            const float acx = cur.x - rx * std::cos(st_rad);
            const float acy = cur.y - ry * std::sin(st_rad);
            const int segs = std::clamp(static_cast<int>(std::ceil(std::fabs(clamped_sweep) / 15.0)), 6, 96);
            for (int si = 1; si <= segs; ++si) {
              const float a = st_rad + sw_rad * (static_cast<float>(si) / static_cast<float>(segs));
              cur = {acx + rx * std::cos(a), acy + ry * std::sin(a)};
              path.LineTo(cur);
            }
            break;
          }
          case CustomPathOp::Close:
            path.Close();
            break;
        }
      }
      if (el.has_shadow && gp.fill) paint.DrawPathShadow(path, shadow_col, {}, 5.0F * scale);
      if (gp.fill) paint.FillPath(path, shape_brush);
      if (gp.stroke) paint.StrokePath(path, stroke_c, shape_stroke);
    }
  } else if (el.kind == SlideElementKind::Shape && el.shape_kind != SlideShapeKind::None) {
    if (el.shape_kind == SlideShapeKind::Rectangle) {
      const CornerRadii cr{slide.layout_part.empty() ? 2.0F * scale : 0.0F};
      if (el.has_shadow) paint.DrawShadow(r, shadow_col, {}, 6.0F * scale, 0.0F, cr);
      paint.FillPath(Path::RoundedRect(r, cr), shape_brush);
      paint.DrawBorder(r, stroke_c, shape_stroke, cr);
    } else if (el.shape_kind == SlideShapeKind::RoundedRect) {
      const CornerRadii cr{14.0F * scale};
      if (el.has_shadow) paint.DrawShadow(r, shadow_col, {}, 6.0F * scale, 0.0F, cr);
      paint.FillPath(Path::RoundedRect(r, cr), shape_brush);
      paint.DrawBorder(r, stroke_c, shape_stroke, cr);
    } else if (el.shape_kind == SlideShapeKind::Badge) {
      const CornerRadii cr{std::min(r.height, r.width) * 0.5F};
      if (el.has_shadow) paint.DrawShadow(r, shadow_col, {}, 6.0F * scale, 0.0F, cr);
      paint.FillPath(Path::RoundedRect(r, cr), shape_brush);
      paint.DrawBorder(r, stroke_c, shape_stroke, cr);
    } else if (el.shape_kind == SlideShapeKind::Ellipse) {
      Path ell;
      const float cx = r.x + r.width * 0.5F;
      const float cy = r.y + r.height * 0.5F;
      const float rx = std::max(1.0F, r.width * 0.5F - 1.0F);
      const float ry = std::max(1.0F, r.height * 0.5F - 1.0F);
      constexpr int kSegs = 36;
      for (int si = 0; si < kSegs; ++si) {
        const float a = static_cast<float>(si) * (6.2831853F / static_cast<float>(kSegs));
        const Point pt{cx + rx * std::cos(a), cy + ry * std::sin(a)};
        if (si == 0) ell.MoveTo(pt);
        else ell.LineTo(pt);
      }
      ell.Close();
      if (el.has_shadow) paint.DrawPathShadow(ell, shadow_col, {}, 6.0F * scale);
      paint.FillPath(ell, shape_brush);
      paint.StrokePath(ell, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::ArrowRight) {
      const float shaft_t = r.y + r.height * 0.24F;
      const float shaft_b = r.y + r.height * 0.76F;
      const float head_x = r.x + r.width * 0.64F;
      Path arr;
      arr.MoveTo({r.x, shaft_t})
          .LineTo({head_x, shaft_t})
          .LineTo({head_x, r.y})
          .LineTo({r.x + r.width, r.y + r.height * 0.5F})
          .LineTo({head_x, r.y + r.height})
          .LineTo({head_x, shaft_b})
          .LineTo({r.x, shaft_b})
          .Close();
      if (el.has_shadow) paint.DrawPathShadow(arr, shadow_col, {}, 5.0F * scale);
      paint.FillPath(arr, shape_brush);
      paint.StrokePath(arr, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::DoubleArrow) {
      const float shaft_t = r.y + r.height * 0.26F;
      const float shaft_b = r.y + r.height * 0.74F;
      const float head_w = std::min(r.width * 0.28F, r.height * 0.65F);
      const float lx = r.x + head_w;
      const float rx = r.x + r.width - head_w;
      const float my = r.y + r.height * 0.5F;
      Path arr;
      arr.MoveTo({r.x, my})
          .LineTo({lx, r.y})
          .LineTo({lx, shaft_t})
          .LineTo({rx, shaft_t})
          .LineTo({rx, r.y})
          .LineTo({r.x + r.width, my})
          .LineTo({rx, r.y + r.height})
          .LineTo({rx, shaft_b})
          .LineTo({lx, shaft_b})
          .LineTo({lx, r.y + r.height})
          .Close();
      if (el.has_shadow) paint.DrawPathShadow(arr, shadow_col, {}, 5.0F * scale);
      paint.FillPath(arr, shape_brush);
      paint.StrokePath(arr, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::Line) {
      const float cy = r.y + r.height * 0.5F;
      StrokeStyle ls = shape_stroke;
      ls.width = std::max(1.4F, 2.4F * scale);
      Path lp;
      lp.MoveTo({r.x + 2.0F, cy}).LineTo({r.x + r.width - 2.0F, cy});
      paint.StrokePath(lp, stroke_c, ls);
    } else if (el.shape_kind == SlideShapeKind::Connector) {
      const float mx = r.x + r.width * 0.5F;
      const float v_inset = std::min(8.0F * scale, r.height * 0.25F);
      const float y0 = r.y + v_inset;
      const float y1 = r.y + r.height - v_inset;
      StrokeStyle ls = shape_stroke;
      ls.width = std::max(1.4F, 2.2F * scale);
      Path cp;
      cp.MoveTo({r.x + 2.0F * scale, y0})
          .LineTo({mx, y0})
          .LineTo({mx, y1})
          .LineTo({r.x + r.width - 8.0F * scale, y1});
      paint.StrokePath(cp, stroke_c, ls);
      const float ah = std::max(5.0F, 8.0F * scale);
      Path head;
      head.MoveTo({r.x + r.width - 1.0F * scale, y1})
          .LineTo({r.x + r.width - 1.0F * scale - ah, y1 - ah * 0.55F})
          .LineTo({r.x + r.width - 1.0F * scale - ah, y1 + ah * 0.55F})
          .Close();
      paint.FillPath(head, stroke_c);
    } else if (el.shape_kind == SlideShapeKind::Triangle) {
      Path p;
      p.MoveTo({r.x + r.width * 0.5F, r.y}).LineTo({r.x + r.width, r.y + r.height}).LineTo({r.x, r.y + r.height}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::Diamond) {
      const float cx = r.x + r.width * 0.5F, cy = r.y + r.height * 0.5F;
      Path p;
      p.MoveTo({cx, r.y}).LineTo({r.x + r.width, cy}).LineTo({cx, r.y + r.height}).LineTo({r.x, cy}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::Pentagon) {
      Path p;
      p.MoveTo({r.x + r.width * 0.5F, r.y})
          .LineTo({r.x + r.width, r.y + r.height * 0.38F})
          .LineTo({r.x + r.width * 0.82F, r.y + r.height})
          .LineTo({r.x + r.width * 0.18F, r.y + r.height})
          .LineTo({r.x, r.y + r.height * 0.38F}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::Hexagon) {
      const float cy = r.y + r.height * 0.5F;
      Path p;
      p.MoveTo({r.x + r.width * 0.25F, r.y})
          .LineTo({r.x + r.width * 0.75F, r.y})
          .LineTo({r.x + r.width, cy})
          .LineTo({r.x + r.width * 0.75F, r.y + r.height})
          .LineTo({r.x + r.width * 0.25F, r.y + r.height})
          .LineTo({r.x, cy}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::Star5) {
      const float cx = r.x + r.width * 0.5F, cy = r.y + r.height * 0.5F;
      const float rx = r.width * 0.5F, ry = r.height * 0.5F;
      Path p;
      for (int i = 0; i < 10; ++i) {
        const float a = -1.5707963F + static_cast<float>(i) * 0.6283185F;
        const float sc = (i % 2 == 0) ? 1.0F : 0.42F;
        const Point pt{cx + std::cos(a) * rx * sc, cy + std::sin(a) * ry * sc};
        if (i == 0) p.MoveTo(pt); else p.LineTo(pt);
      }
      p.Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::CalloutRect) {
      Path p;
      p.MoveTo({r.x, r.y}).LineTo({r.x + r.width, r.y}).LineTo({r.x + r.width, r.y + r.height * 0.80F})
          .LineTo({r.x + r.width * 0.42F, r.y + r.height * 0.80F})
          .LineTo({r.x + r.width * 0.22F, r.y + r.height})
          .LineTo({r.x + r.width * 0.24F, r.y + r.height * 0.80F})
          .LineTo({r.x, r.y + r.height * 0.80F}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::ArrowLeft) {
      const float st = r.y + r.height * 0.24F, sb = r.y + r.height * 0.76F, hx = r.x + r.width * 0.36F;
      Path p;
      p.MoveTo({r.x + r.width, st}).LineTo({hx, st}).LineTo({hx, r.y})
          .LineTo({r.x, r.y + r.height * 0.5F}).LineTo({hx, r.y + r.height})
          .LineTo({hx, sb}).LineTo({r.x + r.width, sb}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::ArrowUp) {
      const float sl = r.x + r.width * 0.24F, sr = r.x + r.width * 0.76F, hy = r.y + r.height * 0.36F;
      Path p;
      p.MoveTo({r.x + r.width * 0.5F, r.y}).LineTo({r.x + r.width, hy}).LineTo({sr, hy})
          .LineTo({sr, r.y + r.height}).LineTo({sl, r.y + r.height}).LineTo({sl, hy}).LineTo({r.x, hy}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::ArrowDown) {
      const float sl = r.x + r.width * 0.24F, sr = r.x + r.width * 0.76F, hy = r.y + r.height * 0.64F;
      Path p;
      p.MoveTo({sl, r.y}).LineTo({sr, r.y}).LineTo({sr, hy}).LineTo({r.x + r.width, hy})
          .LineTo({r.x + r.width * 0.5F, r.y + r.height}).LineTo({r.x, hy}).LineTo({sl, hy}).Close();
      if (el.has_shadow) paint.DrawPathShadow(p, shadow_col, {}, 5.0F * scale);
      paint.FillPath(p, shape_brush);
      paint.StrokePath(p, stroke_c, shape_stroke);
    } else if (el.shape_kind == SlideShapeKind::Cloud) {
      const CornerRadii cr{std::min(r.width, r.height) * 0.36F};
      if (el.has_shadow) paint.DrawShadow(r, shadow_col, {}, 6.0F * scale, 0.0F, cr);
      paint.FillPath(Path::RoundedRect(r, cr), shape_brush);
      paint.DrawBorder(r, stroke_c, shape_stroke, cr);
    }
  } else if (el.kind == SlideElementKind::Shape && !el.borderless) {
    const CornerRadii cr{6.0F * scale};
    if (el.has_shadow) paint.DrawShadow(r, shadow_col, {}, 6.0F * scale, 0.0F, cr);
    paint.FillPath(Path::RoundedRect(r, cr), shape_brush);
    paint.DrawBorder(r, stroke_c, shape_stroke, cr);
  } else if (!el.fill_rgb.empty() || !el.stroke_rgb.empty()) {
    const CornerRadii cr{4.0F * scale};
    if (el.has_shadow && !el.fill_rgb.empty()) paint.DrawShadow(r, shadow_col, {}, 6.0F * scale, 0.0F, cr);
    if (!el.fill_rgb.empty()) paint.FillPath(Path::RoundedRect(r, cr), shape_brush);
    if (!el.stroke_rgb.empty() && !el.borderless) paint.DrawBorder(r, stroke_c, shape_stroke, cr);
  }

  if (el.paragraphs.empty()) return;
  paint.PushClip(r);
  const int angle = el.text_frame ? el.text_frame->rotation_deg : 0;
  if (angle) {
    const float cx = r.x + r.width * 0.5F;
    const float cy = r.y + r.height * 0.5F;
    const float sign = angle > 0 ? 1.0F : -1.0F;
    paint.PushTransform({.m11 = 0, .m12 = sign, .m21 = -sign, .m22 = 0,
                         .translate_x = cx + sign * cy, .translate_y = cy - sign * cx});
    std::swap(r.width, r.height);
    r.x = cx - r.width * 0.5F;
    r.y = cy - r.height * 0.5F;
  }
  auto text = BuildSlideText(slide, el, r, scale, theme);
  if (text.text.Length() && text.bounds.width > 0 && text.bounds.height > 0) {
    auto measurer = TextMeasurer::Create();
    if (measurer && !slide.layout_part.empty() && el.paragraphs.size() > 1 && !std::any_of(el.paragraphs.begin(), el.paragraphs.end(), [](const auto& p) {
          return std::any_of(p.runs.begin(), p.runs.end(), [](const auto& run) { return !run.hyperlink.empty(); });
        })) {
      struct ParagraphBox {
        Rect rect;
        AttributedText value;
        TextLayoutOptions options;
      };
      std::vector<ParagraphBox> boxes;
      float y = 0;
      std::size_t ordinal = 1;
      for (const auto& paragraph : el.paragraphs) {
        auto options = text.options;
        options.vertical_align = TextVerticalAlign::Top;
        if (paragraph.align != ParagraphAlign::Default) options.align = ToTextAlign(paragraph.align);
        auto value = StyledSlideText(std::span(&paragraph, 1), text.style,
                                     scale * static_cast<float>(el.text_frame ? el.text_frame->font_scale : 1), ordinal);
        ordinal = paragraph.list && paragraph.list->is_ordered ? ordinal + 1 : 1;
        const float indent = static_cast<float>(paragraph.indent_left_pt + paragraph.first_line_indent_pt) * scale;
        const float width = std::max(1.0F, text.bounds.width - indent - static_cast<float>(paragraph.indent_right_pt) * scale);
        auto layout = measurer->CreateTextLayout(value, text.style, width, options);
        const auto natural = layout.Metrics().size.height;
        const float height = paragraph.line_height.rule == LineHeightRule::Exact
                                 ? static_cast<float>(paragraph.line_height.points * layout.Lines().size()) * scale
                                 : natural * static_cast<float>(paragraph.line_spacing);
        y += static_cast<float>(paragraph.space_before_pt) * scale;
        boxes.push_back({{text.bounds.x + indent, y, width, natural}, std::move(value), options});
        y += height + static_cast<float>(paragraph.space_after_pt) * scale;
      }
      const float extra = std::max(0.0F, text.bounds.height - y);
      float top = text.bounds.y;
      if (text.options.vertical_align == TextVerticalAlign::Center) top += extra * 0.5F;
      if (text.options.vertical_align == TextVerticalAlign::Bottom) top += extra;
      for (auto& box : boxes) {
        box.rect.y += top;
        paint.DrawText(box.rect, std::move(box.value), text.style, box.options);
      }
    } else {
      paint.DrawText(text.bounds, text.text, text.style, text.options);
    }
  }
  if (angle) paint.PopTransform();
  paint.PopClip();
}

bool IsTextEditableSlideElement(SlideElementKind k) {
  return k == SlideElementKind::Title || k == SlideElementKind::Subtitle ||
         k == SlideElementKind::Body || k == SlideElementKind::TextBox ||
         k == SlideElementKind::Shape;
}

enum class StageDragMode { None, Move, ResizeNW, ResizeN, ResizeNE, ResizeE, ResizeSE, ResizeS, ResizeSW, ResizeW, Rotate, Marquee };

struct SnapGuide {
  bool vertical = true;
  double coord_pt = 0.0;
};

struct StageSharedState {
  OfficeController controller;
  bool editable = true;
  SlideStageCallbacks callbacks;
  ViewHandle stage_handle;
  PopupHandle edit_popup;
  State<PointerCursorKind> cursor_kind;
  Point window_origin{};
  float stage_width = 0.0F;
  std::weak_ptr<const OfficeDocument> stage_document;
  std::size_t stage_slide = 0;
  std::optional<LayerId> active_edit_layer;
  bool inline_edit_active = false;
  std::function<void(std::size_t, std::size_t, std::string, Rect, float, TextAlign)> open_inline_editor;
  std::function<void(std::size_t, std::size_t, std::size_t, std::size_t, std::string, Rect)> open_table_cell_editor;
  std::function<void()> close_inline_editor;
};

void PaintSlideElementWithRotation(const SlidePaintLabels& labels, PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                                   const SlideElement& el, Rect r, float scale, const StageTheme& theme,
                                   double rot_deg) {
  if (std::fabs(rot_deg) > 0.05 || el.flip_horizontal || el.flip_vertical) {
    const float rad = static_cast<float>(rot_deg * 3.14159265358979323846 / 180.0);
    const float c = std::cos(rad);
    const float s = std::sin(rad);
    const float cx = r.x + r.width * 0.5F;
    const float cy = r.y + r.height * 0.5F;
    const float fx = el.flip_horizontal ? -1.0F : 1.0F;
    const float fy = el.flip_vertical ? -1.0F : 1.0F;
    paint.PushTransform(Transform2D{
        .m11 = c * fx, .m12 = s * fx, .m21 = -s * fy, .m22 = c * fy,
        .translate_x = cx - c * fx * cx + s * fy * cy,
        .translate_y = cy - s * fx * cx - c * fy * cy,
    });
    PaintSlideElement(labels, paint, doc, slide, el, r, scale, theme);
    paint.PopTransform();
    return;
  }
  PaintSlideElement(labels, paint, doc, slide, el, r, scale, theme);
}

struct SlideSizing {
  using Value = SlideSizing;
  float aspect = 16.0F / 9.0F;
  float zoom = 1.0F;
  bool operator==(const SlideSizing&) const = default;
};

class SlideStageLayout final : public Layout<SlideStageLayout> {
public:
  using Layout::Layout;

  static LayoutResult Measure(LayoutContext& context, ViewNode& node, Constraints constraints) {
    // FillViewport supplies the usable viewport as minimum extents on both scroll axes.
    const auto sizing = node.LayoutValueOr<SlideSizing>({});
    const float fit = std::min(constraints.min_width, constraints.min_height * sizing.aspect);
    const float width = std::max(1.0F, fit * sizing.zoom);
    const float height = width / sizing.aspect;
    auto& stage = node.ChildAt(0);
    context.Measure(stage, {width, width, height, height});
    const Size area = constraints.Constrain({width, height});
    return LayoutResult{}.SetSize(area).Place(stage, {(area.width - width) * 0.5F, (area.height - height) * 0.5F});
  }
};

struct SlideStageModifier;

class SlideStageExtension final : public NodeExtension {
public:
  SlideStageExtension(ViewNode&, const SlideStageModifier& mod);

  void Update(ViewNode&, const SlideStageModifier& mod);

  bool HitTest(ViewNode& node, Point point) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(point);
  }

  bool HoverHitTest(ViewNode& node, Point point) const override {
    return HitTest(node, point);
  }

  PaintInvalidation PrepareGeometry(ViewNode& node, TextMeasurer& measurer) override {
    links_.Update(shared_->controller, measurer, node.ContentBounds());
    shared_->window_origin = node.LocalToWindow(Point{0.0F, 0.0F});
    shared_->stage_width = node.ContentBounds().width;
    const std::uint64_t d_rev = ControllerAccess::DocRevision(shared_->controller);
    const std::uint64_t u_rev = ControllerAccess::UiRevision(shared_->controller);
    const bool changed = (d_rev != obs_doc_rev_ || u_rev != obs_ui_rev_ || dirty_paint_);
    obs_doc_rev_ = d_rev;
    obs_ui_rev_ = u_rev;
    dirty_paint_ = false;
    if (changed && !drag_pointer_id_ && last_hover_pos_) {
      if (!shared_->editable) {
        SetCursor(PointerCursorKind::Default);
      } else if (auto doc = ControllerAccess::SharedDoc(shared_->controller);
                 doc && doc->AsPresentation() && !doc->AsPresentation()->slides.empty()) {
        const auto& pres = *doc->AsPresentation();
        const std::size_t s_idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
        const Rect bounds = node.ContentBounds();
        const double slide_w = std::max(100.0, pres.slide_width_pt);
        const double slide_h = std::max(100.0, pres.slide_height_pt);
        const float scale = static_cast<float>(bounds.width / slide_w);
        SetCursor(ResolveHoverCursor(*last_hover_pos_, pres.slides[s_idx], slide_w, slide_h, scale, &pres.master));
      } else {
        SetCursor(PointerCursorKind::Default);
      }
    }
    return changed ? PaintInvalidation::Foreground : PaintInvalidation::None;
  }

  FrameResult OnFrame(ViewNode&, const FrameInfo& frame) override {
    if (shared_->controller.Presentation().IsAnimationPreviewPlaying()) {
      const double dt_ms = std::clamp(frame.delta_time * 1000.0, 4.0, 80.0);
      const bool still_playing = shared_->controller.Presentation().StepAnimationPreview(dt_ms);
      InvalidatePaint();
      return {.needs_frame = still_playing};
    }
    return {.needs_frame = false};
  }

  void OnFocusChanged(ViewNode&, bool focused, bool) override {
    if (!focused && drag_pointer_id_) {
      drag_mode_ = StageDragMode::None;
      drag_pointer_id_.reset();
      drag_group_.clear();
      active_guides_.clear();
      SetCursor(PointerCursorKind::Default);
      dirty_paint_ = true;
      InvalidatePaint();
    }
  }

  void OnHover(ViewNode& node, const HoverEvent& event) override {
    if (event.type == HoverEventType::Leave) {
      last_hover_pos_.reset();
      if (!drag_pointer_id_) SetCursor(PointerCursorKind::Default);
      return;
    }
    last_hover_pos_ = event.position;
    if (drag_pointer_id_) {
      SetCursor(CursorForDragMode(drag_mode_));
      return;
    }
    if (!shared_->editable) {
      SetCursor(PointerCursorKind::Default);
      return;
    }
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) {
      SetCursor(PointerCursorKind::Default);
      return;
    }
    const auto& pres = *doc->AsPresentation();
    const std::size_t s_idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
    const Slide& slide = pres.slides[s_idx];
    const Rect bounds = node.ContentBounds();
    const double slide_w = std::max(100.0, pres.slide_width_pt);
    const double slide_h = std::max(100.0, pres.slide_height_pt);
    const float scale = static_cast<float>(bounds.width / slide_w);
    SetCursor(ResolveHoverCursor(event.position, slide, slide_w, slide_h, scale, &pres.master));
  }

  PointerResult OnPointer(ViewNode& node, const PointerEvent& event) override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) return PointerResult::Ignored;
    const auto& pres = *doc->AsPresentation();
    const std::size_t s_idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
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
        const Rect r = to_px(ResolveElementRectPt(slide, i, slide_w, slide_h, &pres.master));
        if (r.Contains(pt)) return i;
      }
      return std::nullopt;
    };

    auto open_element_editor = [&](std::size_t el_idx, Point pos, const RectPt& rp) {
      const auto& el = slide.elements[el_idx];
      if (el.kind == SlideElementKind::Table && el.table.has_value() && !el.table->rows.empty() &&
          shared_->open_table_cell_editor) {
        const Rect tr = to_px(rp);
        const auto grid = TableGrid(*el.table, tr);
        for (std::size_t row = 0; row < el.table->rows.size(); ++row) {
          const auto& cells = el.table->rows[row].cells;
          for (std::size_t col = 0; col < cells.size() && col + 1 < grid.xs.size(); ++col) {
            if (cells[col].is_merged_continuation) continue;
            const auto rect = grid.Cell(row, col, &cells[col]);
            if (!rect.Contains(pos)) continue;
            shared_->open_table_cell_editor(s_idx, el_idx, row, col, cells[col].PlainText(), rect);
            return;
          }
        }
        return;
      }
      if (IsTextEditableSlideElement(el.kind) && shared_->open_inline_editor) {
        const float fs = el.font_size_pt.has_value()
                             ? static_cast<float>(*el.font_size_pt) * scale
                             : ((el.kind == SlideElementKind::Title) ? 24.0F * scale : 14.0F * scale);
        TextAlign ta = TextAlign::Leading;
        if (el.align == ParagraphAlign::Center || el.kind == SlideElementKind::Shape) ta = TextAlign::Center;
        else if (el.align == ParagraphAlign::Right) ta = TextAlign::Trailing;
        shared_->open_inline_editor(s_idx, el_idx, el.PlainText(), to_px(rp),
                                    std::clamp(fs, 11.0F, 32.0F), ta);
      }
      if (shared_->callbacks.on_double_click_element) {
        shared_->callbacks.on_double_click_element(el_idx, to_px(rp));
      }
    };

    auto apply_element_click = [&](std::optional<std::size_t> hit, Point pos, bool shift,
                                   std::vector<std::size_t>* out_group = nullptr,
                                   RectPt* out_rp = nullptr) -> bool {
      if (!hit) {
        if (shared_->inline_edit_active && shared_->close_inline_editor) {
          shared_->close_inline_editor();
        }
        shared_->controller.Presentation().SelectElement(std::nullopt);
        return false;
      }
      const auto now = std::chrono::steady_clock::now();
      const double ms = std::chrono::duration<double, std::milli>(now - last_click_time_).count();
      const bool is_double = (ms < 420.0 && last_click_el_ == hit && !shift);
      last_click_time_ = now;
      last_click_el_ = hit;

      std::vector<std::size_t> cur_sel = shared_->controller.Presentation().SelectedElements();
      if (shift) {
        auto it = std::find(cur_sel.begin(), cur_sel.end(), *hit);
        if (it != cur_sel.end()) cur_sel.erase(it);
        else cur_sel.push_back(*hit);
        shared_->controller.Presentation().SetSelectedElements(cur_sel);
        return true;
      }
      const bool already_in_multi = (cur_sel.size() > 1 &&
                                     std::find(cur_sel.begin(), cur_sel.end(), *hit) != cur_sel.end());
      if (!already_in_multi) {
        shared_->controller.Presentation().SelectElement(hit);
        cur_sel = {*hit};
      }
      const RectPt rp = ResolveElementRectPt(slide, *hit, slide_w, slide_h, &pres.master);
      if (out_group) *out_group = std::move(cur_sel);
      if (out_rp) *out_rp = rp;
      if (is_double) {
        open_element_editor(*hit, pos, rp);
        return true;
      }
      if (shared_->inline_edit_active && shared_->close_inline_editor) {
        shared_->close_inline_editor();
      }
      return false;
    };

    const bool is_touch = (event.device_kind == PointerDeviceKind::Touch);
    if (is_touch && event.type == PointerEventType::Down) {
      const bool second_finger =
          (touch_stage_pending_.has_value() && touch_stage_pending_->pointer_id != event.pointer_id) ||
          (drag_pointer_id_.has_value() && *drag_pointer_id_ != event.pointer_id);
      if (second_finger) {
        touch_stage_pending_.reset();
        drag_mode_ = StageDragMode::None;
        drag_pointer_id_.reset();
        return PointerResult::Ignored;
      }
    }

    if (touch_stage_pending_ &&
        (touch_stage_pending_->pointer_id == event.pointer_id || event.type == PointerEventType::Cancel)) {
      if (event.type == PointerEventType::Cancel) {
        touch_stage_pending_.reset();
        return PointerResult::Ignored;
      }
      const float slop_sq = touch_stage_pending_->is_touch ? 64.0F : 36.0F;
      if (event.type == PointerEventType::Move) {
        const float dx = event.position.x - touch_stage_pending_->down_pos.x;
        const float dy = event.position.y - touch_stage_pending_->down_pos.y;
        if (dx * dx + dy * dy < slop_sq) {
          return PointerResult::Observe;
        }
        if (!touch_stage_pending_->is_touch) {
          touch_stage_pending_.reset();
          return PointerResult::Ignored;
        }
        if (touch_stage_pending_->stop_preview) {
          touch_stage_pending_.reset();
          return PointerResult::Ignored;
        }
        if (touch_stage_pending_->hit_el.has_value() && shared_->editable &&
            *touch_stage_pending_->hit_el < slide.elements.size()) {
          const bool can_drag_el = (shared_->controller.Zoom() <= 1.05F) || touch_stage_pending_->already_selected;
          if (!can_drag_el) {
            // When zoomed in, dragging an unselected element pans the stage ScrollView instead of moving it.
            touch_stage_pending_.reset();
            return PointerResult::Ignored;
          }
          const TouchStagePending p = *touch_stage_pending_;
          touch_stage_pending_.reset();
          if (shared_->inline_edit_active && shared_->close_inline_editor) {
            shared_->close_inline_editor();
          }
          std::vector<std::size_t> cur_sel = shared_->controller.Presentation().SelectedElements();
          const bool already_in_multi = (cur_sel.size() > 1 &&
                                         std::find(cur_sel.begin(), cur_sel.end(), *p.hit_el) != cur_sel.end());
          if (!already_in_multi) {
            shared_->controller.Presentation().SelectElement(p.hit_el);
            cur_sel = {*p.hit_el};
          }
          drag_mode_ = StageDragMode::Move;
          drag_pointer_id_ = event.pointer_id;
          drag_el_ = *p.hit_el;
          drag_group_ = std::move(cur_sel);
          drag_start_pt_ = p.down_pos;
          orig_rect_pt_ = p.orig_rect_pt;
          live_rect_pt_ = p.orig_rect_pt;
          drag_delta_pt_ = {0.0, 0.0};
          active_guides_.clear();
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Capture;
        }
        if (touch_stage_pending_->swiping) {
          return PointerResult::Handled;
        }
        if (shared_->controller.Zoom() <= 1.05F && std::fabs(dx) > 12.0F && std::fabs(dx) > std::fabs(dy) * 1.3F) {
          touch_stage_pending_->swiping = true;
          return PointerResult::CancelTarget;
        }
        return PointerResult::Observe;
      }
      if (event.type == PointerEventType::Up) {
        const TouchStagePending p = *touch_stage_pending_;
        touch_stage_pending_.reset();
        const float dx = event.position.x - p.down_pos.x;
        const float dy = event.position.y - p.down_pos.y;
        if (p.swiping) {
          if (std::fabs(dx) > 48.0F && std::fabs(dx) > std::fabs(dy) * 1.4F) {
            if (dx < 0.0F) {
              shared_->controller.Presentation().NextSlide();
            } else {
              shared_->controller.Presentation().PrevSlide();
            }
          }
          return PointerResult::Handled;
        }
        if (dx * dx + dy * dy >= slop_sq) {
          return PointerResult::Ignored;
        }
        if (p.stop_preview || shared_->controller.Presentation().IsAnimationPreviewPlaying()) {
          shared_->controller.Presentation().StopAnimationPreview();
          InvalidatePaint();
          return PointerResult::Handled;
        }
        (void)shared_->stage_handle.RequestFocus(false);
        if (p.ctrl_or_meta && links_.Activate(shared_->controller, p.down_pos)) {
          return PointerResult::Handled;
        }
        if (!shared_->editable) return PointerResult::Handled;

        (void)apply_element_click(hit_test_element(p.down_pos), p.down_pos, p.shift);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }

    if (event.type == PointerEventType::Down) {
      drag_mode_ = StageDragMode::None;
      drag_pointer_id_.reset();
      touch_stage_pending_.reset();
      if (shared_->controller.Presentation().IsAnimationPreviewPlaying()) {
        if (event.changed_button == PointerButton::Primary || event.changed_button == PointerButton::None) {
          touch_stage_pending_ = TouchStagePending{
              .pointer_id = event.pointer_id,
              .down_pos = event.position,
              .is_touch = is_touch,
              .stop_preview = true,
          };
          return PointerResult::Observe;
        }
        return PointerResult::Ignored;
      }
      if (event.changed_button == PointerButton::Secondary) {
        if (auto hit = hit_test_element(event.position)) {
          shared_->controller.Presentation().SelectElement(hit);
        }
        InvalidatePaint();
        return PointerResult::Ignored;
      }
      if (event.changed_button == PointerButton::Primary || event.changed_button == PointerButton::None) {
        // 1. Check rotation handle & 8 resize handles on currently selected element first
        // (commits only on Up; Cancel discards with zero document mutation).
        if (shared_->editable) {
          if (auto sel = shared_->controller.Presentation().SelectedElementIndex(); sel && *sel < slide.elements.size()) {
            const RectPt rp = ResolveElementRectPt(slide, *sel, slide_w, slide_h, &pres.master);
            const Rect r = to_px(rp);
            const float rot_slop = is_touch ? 14.0F : 8.0F;
            const float handle_slop = is_touch ? 14.0F : 7.0F;
            const Point rot_hp{r.x + r.width * 0.5F, std::max(8.0F, r.y - 20.0F)};
            if (std::fabs(event.position.x - rot_hp.x) <= rot_slop && std::fabs(event.position.y - rot_hp.y) <= rot_slop) {
              drag_mode_ = StageDragMode::Rotate;
              drag_pointer_id_ = event.pointer_id;
              drag_el_ = *sel;
              drag_start_pt_ = event.position;
              orig_rect_pt_ = rp;
              live_rect_pt_ = rp;
              orig_rot_deg_ = slide.elements[*sel].rotation_deg;
              live_rot_deg_ = orig_rot_deg_;
              SetCursor(PointerCursorKind::Hand);
              dirty_paint_ = true;
              InvalidatePaint();
              return PointerResult::Capture;
            }
            const auto handles = HandlePoints(r);
            for (std::size_t hi = 0; hi < handles.size(); ++hi) {
              if (std::fabs(event.position.x - handles[hi].x) <= handle_slop &&
                  std::fabs(event.position.y - handles[hi].y) <= handle_slop) {
                drag_mode_ = static_cast<StageDragMode>(static_cast<int>(StageDragMode::ResizeNW) + static_cast<int>(hi));
                drag_pointer_id_ = event.pointer_id;
                drag_el_ = *sel;
                drag_start_pt_ = event.position;
                orig_rect_pt_ = rp;
                live_rect_pt_ = rp;
                active_guides_.clear();
                SetCursor(CursorForDragMode(drag_mode_));
                dirty_paint_ = true;
                InvalidatePaint();
                return PointerResult::Capture;
              }
            }
          }
        }

        // Touch: never steal focus, alter selection, or open/close inline editors on Down so SDK momentum
        // interruption (Down -> Cancel), scroll takeover, and pinch zoom remain completely side-effect-free.
        if (is_touch) {
          const auto hit = hit_test_element(event.position);
          const auto cur_sel = shared_->controller.Presentation().SelectedElements();
          const bool already_sel = hit.has_value() &&
                                   std::find(cur_sel.begin(), cur_sel.end(), *hit) != cur_sel.end();
          touch_stage_pending_ = TouchStagePending{
              .pointer_id = event.pointer_id,
              .down_pos = event.position,
              .hit_el = hit,
              .orig_rect_pt = hit ? ResolveElementRectPt(slide, *hit, slide_w, slide_h, &pres.master) : RectPt{},
              .shift = event.modifiers.shift,
              .ctrl_or_meta = event.modifiers.control || event.modifiers.meta,
              .is_touch = true,
              .already_selected = already_sel,
          };
          return PointerResult::Observe;
        }

        // Mouse: Ctrl/Cmd+Click hyperlink defers to Up so Down -> Cancel does not navigate.
        if ((event.modifiers.control || event.modifiers.meta) && links_.HitTest(event.position) != nullptr) {
          touch_stage_pending_ = TouchStagePending{
              .pointer_id = event.pointer_id,
              .down_pos = event.position,
              .shift = event.modifiers.shift,
              .ctrl_or_meta = true,
              .is_touch = false,
          };
          return PointerResult::Observe;
        }

        (void)shared_->stage_handle.RequestFocus(false);
        if (!shared_->editable) return PointerResult::Handled;

        // 2. Mouse: hit-test elements or empty canvas (shares selection/double-click with Touch Up)
        const auto hit = hit_test_element(event.position);
        std::vector<std::size_t> cur_sel;
        RectPt rp{};
        if (apply_element_click(hit, event.position, event.modifiers.shift, &cur_sel, &rp)) {
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Handled;
        }
        drag_pointer_id_ = event.pointer_id;
        drag_start_pt_ = event.position;
        if (hit) {
          drag_mode_ = StageDragMode::Move;
          drag_el_ = *hit;
          drag_group_ = std::move(cur_sel);
          orig_rect_pt_ = live_rect_pt_ = rp;
          drag_delta_pt_ = {0.0, 0.0};
          active_guides_.clear();
          SetCursor(PointerCursorKind::Move);
        } else {
          drag_mode_ = StageDragMode::Marquee;
          marquee_cur_pt_ = event.position;
          SetCursor(PointerCursorKind::Crosshair);
        }
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Capture;
      }
    }

    if (drag_pointer_id_ &&
        (*drag_pointer_id_ == event.pointer_id || event.type == PointerEventType::Cancel)) {
      if (event.type == PointerEventType::Move) {
        if (drag_mode_ == StageDragMode::Marquee) {
          marquee_cur_pt_ = event.position;
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Handled;
        }
        if (drag_mode_ == StageDragMode::Rotate) {
          const Rect r = to_px(orig_rect_pt_);
          const float cx = r.x + r.width * 0.5F;
          const float cy = r.y + r.height * 0.5F;
          double deg = std::atan2(static_cast<double>(event.position.y - cy),
                                  static_cast<double>(event.position.x - cx)) * (180.0 / 3.14159265358979323846) + 90.0;
          if (deg < 0.0) deg += 360.0;
          if (event.modifiers.shift) deg = std::round(deg / 15.0) * 15.0;
          live_rot_deg_ = deg;
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Handled;
        }
        const double dx_pt = static_cast<double>(event.position.x - drag_start_pt_.x) / std::max(0.05, static_cast<double>(scale));
        const double dy_pt = static_cast<double>(event.position.y - drag_start_pt_.y) / std::max(0.05, static_cast<double>(scale));
        active_guides_.clear();
        if (drag_mode_ == StageDragMode::Move) {
          RectPt next = orig_rect_pt_;
          next.x += dx_pt;
          next.y += dy_pt;
          if (drag_group_.size() <= 1) {
            ApplySmartSnap(slide, drag_el_, slide_w, slide_h, next, active_guides_, &pres.master);
          }
          drag_delta_pt_ = {next.x - orig_rect_pt_.x, next.y - orig_rect_pt_.y};
          live_rect_pt_ = next;
        } else {
          live_rect_pt_ = ApplyResizeDrag(drag_mode_, orig_rect_pt_, dx_pt, dy_pt, slide_w, slide_h);
        }
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) {
        const StageDragMode finished = drag_mode_;
        const bool commit = (event.type == PointerEventType::Up && finished != StageDragMode::None);
        const std::size_t el_idx = drag_el_;
        const RectPt final_r = live_rect_pt_;
        const std::vector<std::size_t> group = drag_group_;
        const std::pair<double, double> delta = drag_delta_pt_;
        const double final_rot = live_rot_deg_;
        const Rect mrect{
            std::min(drag_start_pt_.x, marquee_cur_pt_.x),
            std::min(drag_start_pt_.y, marquee_cur_pt_.y),
            std::fabs(marquee_cur_pt_.x - drag_start_pt_.x),
            std::fabs(marquee_cur_pt_.y - drag_start_pt_.y),
        };
        drag_mode_ = StageDragMode::None;
        drag_pointer_id_.reset();
        drag_group_.clear();
        active_guides_.clear();
        if (commit) {
          if (finished == StageDragMode::Marquee) {
            if (mrect.width > 4.0F || mrect.height > 4.0F) {
              std::vector<std::size_t> hits;
              for (std::size_t i = 0; i < slide.elements.size(); ++i) {
                if (to_px(ResolveElementRectPt(slide, i, slide_w, slide_h, &pres.master)).Intersects(mrect)) {
                  hits.push_back(i);
                }
              }
              shared_->controller.Presentation().SetSelectedElements(std::move(hits));
            }
          } else if (finished == StageDragMode::Rotate) {
            if (std::fabs(final_rot - orig_rot_deg_) > 0.2) {
              shared_->controller.Presentation().RotateElement(el_idx, final_rot);
            }
          } else if (finished == StageDragMode::Move && group.size() > 1) {
            if (std::fabs(delta.first) > 0.5 || std::fabs(delta.second) > 0.5) {
              shared_->controller.Presentation().MoveElementsBy(group, delta.first, delta.second);
            }
          } else {
            const bool moved = (std::fabs(final_r.x - orig_rect_pt_.x) > 0.5 ||
                                std::fabs(final_r.y - orig_rect_pt_.y) > 0.5 ||
                                std::fabs(final_r.w - orig_rect_pt_.w) > 0.5 ||
                                std::fabs(final_r.h - orig_rect_pt_.h) > 0.5);
            if (moved) {
              shared_->controller.Presentation().SetElementBounds(el_idx, {final_r.x, final_r.y, final_r.w, final_r.h});
            }
          }
        }
        if (event.type == PointerEventType::Cancel) {
          SetCursor(PointerCursorKind::Default);
        } else {
          SetCursor(ResolveHoverCursor(event.position, slide, slide_w, slide_h, scale, &pres.master));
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
    if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) return;
    const auto& pres = *doc->AsPresentation();
    const std::size_t s_idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
    const Slide& slide = pres.slides[s_idx];

    const Rect bounds = node.ContentBounds();
    const double slide_w = std::max(100.0, pres.slide_width_pt);
    const double slide_h = std::max(100.0, pres.slide_height_pt);
    const float scale = static_cast<float>(bounds.width / slide_w);

    const bool active_el_drag = (drag_mode_ != StageDragMode::None && drag_mode_ != StageDragMode::Marquee);
    const std::optional<std::size_t> skip_live = active_el_drag
                                                     ? std::optional<std::size_t>(drag_el_) : std::nullopt;
    const bool anim_preview = shared_->controller.Presentation().IsAnimationPreviewPlaying();
    if (anim_preview) {
      const SlideAnimationPlan plan = BuildSlideAnimationPlan(slide);
      const float elapsed = static_cast<float>(shared_->controller.Presentation().AnimationPreviewElapsedMs());
      constexpr float kStepGapMs = 250.0F;
      std::size_t cur_step = plan.total_click_steps;
      float local_ms = -1.0F;
      float cursor = 0.0F;
      for (std::size_t st = 1; st <= plan.total_click_steps; ++st) {
        const float st_dur = (st < plan.step_total_ms.size()) ? plan.step_total_ms[st] : 500.0F;
        if (elapsed <= cursor + st_dur) {
          cur_step = st;
          local_ms = std::max(0.0F, elapsed - cursor);
          break;
        }
        cursor += st_dur;
        if (st < plan.total_click_steps) {
          if (elapsed < cursor + kStepGapMs) {
            cur_step = st;
            local_ms = st_dur;
            break;
          }
          cursor += kStepGapMs;
        }
      }
      PaintSlideContentWithAnim(labels_, paint, *doc, slide, pres, bounds, std::nullopt, cur_step, local_ms);
      const float total_ms = std::max(1.0F, static_cast<float>(shared_->controller.Presentation().AnimationTimelineTotalMs()));
      const float ratio = std::clamp(elapsed / total_ms, 0.0F, 1.0F);
      paint.DrawRect({bounds.x, bounds.y + bounds.height - 4.0F, bounds.width, 4.0F}, Color::Rgb(15, 23, 42, 0.18F));
      paint.DrawRect({bounds.x, bounds.y + bounds.height - 4.0F, bounds.width * ratio, 4.0F}, Color::Rgb(210, 71, 38));
      return;
    }
    PaintSlideContent(labels_, paint, *doc, slide, pres, bounds, skip_live);

    paint.PushClip(bounds);
    paint.PushTransform({.translate_x = bounds.x, .translate_y = bounds.y});

    // Optional alignment gridlines & center crosshairs when ShowSlideGrid() is enabled
    if (shared_->controller.Presentation().ShowSlideGrid()) {
      const float step_px = std::max(16.0F, 48.0F * scale);
      const Color grid_col = Color::Rgb(100, 116, 139, 0.16F);
      const StrokeStyle gs{.width = 0.75F};
      for (float gx = step_px; gx < bounds.width; gx += step_px) {
        paint.DrawLine({gx, 0.0F}, {gx, bounds.height}, grid_col, gs);
      }
      for (float gy = step_px; gy < bounds.height; gy += step_px) {
        paint.DrawLine({0.0F, gy}, {bounds.width, gy}, grid_col, gs);
      }
      const Color center_col = Color::Rgb(26, 115, 232, 0.30F);
      StrokeStyle cs{.width = 1.0F};
      cs.dash_pattern = {5.0F, 4.0F};
      paint.DrawLine({bounds.width * 0.5F, 0.0F}, {bounds.width * 0.5F, bounds.height}, center_col, cs);
      paint.DrawLine({0.0F, bounds.height * 0.5F}, {bounds.width, bounds.height * 0.5F}, center_col, cs);
    }

    // Paint the actively dragged/resized/rotated element at its live coordinates
    if (active_el_drag && drag_el_ < slide.elements.size()) {
      const StageTheme theme = ResolveStageTheme(pres.theme);
      const Rect lr{static_cast<float>(live_rect_pt_.x) * scale, static_cast<float>(live_rect_pt_.y) * scale,
                    static_cast<float>(live_rect_pt_.w) * scale, static_cast<float>(live_rect_pt_.h) * scale};
      const double rot = (drag_mode_ == StageDragMode::Rotate) ? live_rot_deg_ : slide.elements[drag_el_].rotation_deg;
      PaintSlideElementWithRotation(labels_, paint, *doc, slide, slide.elements[drag_el_], lr, scale, theme, rot);
    }

    // Smart alignment guide lines (PowerPoint dashed coral-red) during move
    if (drag_mode_ == StageDragMode::Move && !active_guides_.empty()) {
      const Color guide_col = Color::Rgb(210, 71, 38, 0.88F);
      const StrokeStyle gs{.width = 1.0F};
      for (const auto& g : active_guides_) {
        if (g.vertical) {
          const float gx = static_cast<float>(g.coord_pt) * scale;
          for (float dy = 0.0F; dy < bounds.height; dy += 8.0F) {
            paint.DrawLine({gx, dy}, {gx, std::min(dy + 4.5F, bounds.height)}, guide_col, gs);
          }
        } else {
          const float gy = static_cast<float>(g.coord_pt) * scale;
          for (float dx = 0.0F; dx < bounds.width; dx += 8.0F) {
            paint.DrawLine({dx, gy}, {std::min(dx + 4.5F, bounds.width), gy}, guide_col, gs);
          }
        }
      }
    }

    // Marquee rubber-band selection box (PowerPoint accent)
    const Color ppt_sel = Color::Rgb(210, 71, 38);
    if (drag_mode_ == StageDragMode::Marquee) {
      const Rect mr{
          std::min(drag_start_pt_.x, marquee_cur_pt_.x),
          std::min(drag_start_pt_.y, marquee_cur_pt_.y),
          std::fabs(marquee_cur_pt_.x - drag_start_pt_.x),
          std::fabs(marquee_cur_pt_.y - drag_start_pt_.y),
      };
      paint.DrawRect(mr, Color{ppt_sel.red, ppt_sel.green, ppt_sel.blue, 0.10F});
      paint.DrawBorder(mr, ppt_sel, StrokeStyle{.width = 1.1F});
    }

    // Selection frames + 8 PowerPoint circular resize handles + top rotation knob
    if (shared_->editable) {
      const Color handle_stroke = Color::Rgb(118, 126, 138);
      const auto multi_sel = shared_->controller.Presentation().SelectedElements();
      const auto primary_sel = shared_->controller.Presentation().SelectedElementIndex();
      for (std::size_t idx : multi_sel) {
        if (idx >= slide.elements.size()) continue;
        RectPt rp = (active_el_drag && drag_el_ == idx)
                        ? live_rect_pt_
                        : ResolveElementRectPt(slide, idx, slide_w, slide_h, &pres.master);
        if (drag_mode_ == StageDragMode::Move && drag_group_.size() > 1 && idx != drag_el_) {
          rp.x += drag_delta_pt_.first;
          rp.y += drag_delta_pt_.second;
        }
        const Rect sr{static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
                      static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
        paint.DrawBorder(sr, (primary_sel && *primary_sel == idx) ? ppt_sel : handle_stroke,
                         StrokeStyle{.width = (primary_sel && *primary_sel == idx) ? 1.35F : 1.0F});
        if (primary_sel && *primary_sel == idx) {
          for (const Point hp : HandlePoints(sr)) {
            const Rect hr{hp.x - 4.0F, hp.y - 4.0F, 8.0F, 8.0F};
            paint.DrawShadow(hr, Color::Rgb(15, 23, 42, 0.18F), {}, 2.0F, 4.0F);
            paint.DrawRect(hr, Color::White(), CornerRadii{4.0F});
            paint.DrawBorder(hr, handle_stroke, StrokeStyle{.width = 1.25F}, CornerRadii{4.0F});
          }
          // Top rotation handle knob + connector stem
          const Point rot_hp{sr.x + sr.width * 0.5F, std::max(8.0F, sr.y - 20.0F)};
          paint.DrawLine({sr.x + sr.width * 0.5F, sr.y}, rot_hp, handle_stroke, StrokeStyle{.width = 1.0F});
          paint.DrawShadow({rot_hp.x - 5.0F, rot_hp.y - 5.0F, 10.0F, 10.0F}, Color::Rgb(15, 23, 42, 0.18F),
                           {}, 2.0F, 5.0F);
          paint.DrawRect({rot_hp.x - 5.0F, rot_hp.y - 5.0F, 10.0F, 10.0F}, Color::White(), CornerRadii{5.0F});
          paint.DrawBorder({rot_hp.x - 5.0F, rot_hp.y - 5.0F, 10.0F, 10.0F}, ppt_sel, StrokeStyle{.width = 1.35F},
                           CornerRadii{5.0F});

          // Highlight snapped connector anchor sites (stCxn / endCxn) on connected sibling shapes
          const auto& sel_el_ref = slide.elements[idx];
          if (sel_el_ref.connect_start_element || sel_el_ref.connect_end_element) {
            auto draw_anchor_dot = [&](std::size_t target_i, std::uint8_t site, Color fill_c) {
              if (target_i >= slide.elements.size()) return;
              const RectPt trp = ResolveElementRectPt(slide, target_i, slide_w, slide_h, &pres.master);
              const Rect tr{static_cast<float>(trp.x) * scale, static_cast<float>(trp.y) * scale,
                            static_cast<float>(trp.w) * scale, static_cast<float>(trp.h) * scale};
              Point ap{tr.x + tr.width * 0.5F, tr.y};
              if (site % 4 == 1) ap = {tr.x + tr.width, tr.y + tr.height * 0.5F};
              else if (site % 4 == 2) ap = {tr.x + tr.width * 0.5F, tr.y + tr.height};
              else if (site % 4 == 3) ap = {tr.x, tr.y + tr.height * 0.5F};
              paint.DrawCircle(ap, 5.5F, Color::White());
              paint.DrawCircle(ap, 4.0F, fill_c);
            };
            if (sel_el_ref.connect_start_element) {
              draw_anchor_dot(*sel_el_ref.connect_start_element, sel_el_ref.connect_start_site, Color::Rgb(16, 185, 129));
            }
            if (sel_el_ref.connect_end_element) {
              draw_anchor_dot(*sel_el_ref.connect_end_element, sel_el_ref.connect_end_site, Color::Rgb(210, 71, 38));
            }
          }
        }
      }
    }

    // Highlight slide elements matching active search query
    const std::string sq = shared_->controller.SearchQuery();
    if (!sq.empty()) {
      const auto sopts = shared_->controller.ActiveSearchOptions();
      for (std::size_t ei = 0; ei < slide.elements.size(); ++ei) {
        if (!MatchesQuery(slide.elements[ei].PlainText(), sq, sopts)) continue;
        const RectPt rp = ResolveElementRectPt(slide, ei, slide_w, slide_h, &pres.master);
        const Rect hr{static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
                      static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
        paint.DrawRect(hr, Color::Rgb(250, 204, 21, 0.24F));
        paint.DrawBorder(hr, Color::Rgb(234, 88, 12), StrokeStyle{.width = 2.0F});
      }
    }

    paint.PopTransform();
    paint.PopClip();
  }

  void BuildSemantics(SemanticBuilder& builder) const override {
    if (!shared_) return;
    const std::size_t idx = shared_->controller.Presentation().ActiveSlideIndex();
    builder.SetOwner(Semantics{
        .role = SemanticRole::Generic,
        .label = "Slide " + std::to_string(idx + 1),
    });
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
                             RectPt& r, std::vector<SnapGuide>& guides, const SlideMaster* master = nullptr) {
    constexpr double kTol = 6.0;
    std::vector<double> vx = {slide_w * 0.5, 56.0, slide_w - 56.0};
    std::vector<double> hy = {slide_h * 0.5, 36.0, slide_h - 36.0};
    for (std::size_t i = 0; i < slide.elements.size(); ++i) {
      if (i == moving_idx) continue;
      const RectPt o = ResolveElementRectPt(slide, i, slide_w, slide_h, master);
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
      r.x = std::clamp(orig.x + dx, 0.0, std::max(0.0, right - kMinW));
      r.w = std::max(kMinW, right - r.x);
    } else if (east) {
      r.w = std::clamp(orig.w + dx, kMinW, std::max(kMinW, slide_w - orig.x));
    }
    if (north) {
      const double bottom = orig.y + orig.h;
      r.y = std::clamp(orig.y + dy, 0.0, std::max(0.0, bottom - kMinH));
      r.h = std::max(kMinH, bottom - r.y);
    } else if (south) {
      r.h = std::clamp(orig.h + dy, kMinH, std::max(kMinH, slide_h - orig.y));
    }
    return r;
  }

  void SetCursor(PointerCursorKind next) {
    const PointerCursorKind cur = shared_->cursor_kind;
    if (cur != next) {
      shared_->cursor_kind = next;
    }
  }

  static PointerCursorKind CursorForDragMode(StageDragMode mode) {
    switch (mode) {
      case StageDragMode::Move: return PointerCursorKind::Move;
      case StageDragMode::ResizeNW:
      case StageDragMode::ResizeSE: return PointerCursorKind::ResizeNorthWestSouthEast;
      case StageDragMode::ResizeNE:
      case StageDragMode::ResizeSW: return PointerCursorKind::ResizeNorthEastSouthWest;
      case StageDragMode::ResizeN:
      case StageDragMode::ResizeS: return PointerCursorKind::ResizeVertical;
      case StageDragMode::ResizeE:
      case StageDragMode::ResizeW: return PointerCursorKind::ResizeHorizontal;
      case StageDragMode::Rotate: return PointerCursorKind::Hand;
      case StageDragMode::Marquee: return PointerCursorKind::Crosshair;
      default: return PointerCursorKind::Default;
    }
  }

  PointerCursorKind ResolveHoverCursor(Point pt, const Slide& slide, double slide_w, double slide_h,
                                       float scale, const SlideMaster* master = nullptr) const {
    auto to_px = [&](const RectPt& rp) -> Rect {
      return {static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
              static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
    };
    if (auto sel = shared_->controller.Presentation().SelectedElementIndex(); sel && *sel < slide.elements.size()) {
      const Rect r = to_px(ResolveElementRectPt(slide, *sel, slide_w, slide_h, master));
      const Point rot_hp{r.x + r.width * 0.5F, std::max(8.0F, r.y - 20.0F)};
      if (std::fabs(pt.x - rot_hp.x) <= 8.0F && std::fabs(pt.y - rot_hp.y) <= 8.0F) {
        return PointerCursorKind::Hand;
      }
      const auto handles = HandlePoints(r);
      for (std::size_t hi = 0; hi < handles.size(); ++hi) {
        if (std::fabs(pt.x - handles[hi].x) <= 7.0F && std::fabs(pt.y - handles[hi].y) <= 7.0F) {
          return CursorForDragMode(static_cast<StageDragMode>(
              static_cast<int>(StageDragMode::ResizeNW) + static_cast<int>(hi)));
        }
      }
    }
    for (std::size_t i = slide.elements.size(); i-- > 0;) {
      if (to_px(ResolveElementRectPt(slide, i, slide_w, slide_h, master)).Contains(pt)) {
        return PointerCursorKind::Move;
      }
    }
    return PointerCursorKind::Default;
  }

  std::shared_ptr<StageSharedState> shared_;
  SlidePaintLabels labels_;
  SlideLinks links_;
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
  std::vector<std::size_t> drag_group_;
  std::pair<double, double> drag_delta_pt_{0.0, 0.0};
  Point marquee_cur_pt_{};
  double orig_rot_deg_ = 0.0;
  double live_rot_deg_ = 0.0;
  std::chrono::steady_clock::time_point last_click_time_{};
  std::optional<std::size_t> last_click_el_;
  std::optional<Point> last_hover_pos_;
  struct TouchStagePending {
    std::int64_t pointer_id = 0;
    Point down_pos{};
    std::optional<std::size_t> hit_el;
    RectPt orig_rect_pt{};
    bool shift = false;
    bool ctrl_or_meta = false;
    bool is_touch = true;
    bool already_selected = false;
    bool stop_preview = false;
    bool swiping = false;
  };
  std::optional<TouchStagePending> touch_stage_pending_;
};

struct SlideStageModifier {
  using Extension = SlideStageExtension;
  std::shared_ptr<StageSharedState> shared;
  SlidePaintLabels labels;
  std::uint64_t doc_rev = 0;
  std::uint64_t ui_rev = 0;
  bool operator==(const SlideStageModifier&) const = default;
};

SlideStageExtension::SlideStageExtension(ViewNode&, const SlideStageModifier& mod)
    : shared_(mod.shared), labels_(mod.labels) {}

void SlideStageExtension::Update(ViewNode&, const SlideStageModifier& mod) {
  shared_ = mod.shared;
  labels_ = mod.labels;
  InvalidatePaint();
}

} // namespace

void PaintSlideContentWithAnim(const SlidePaintLabels& labels, PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                               const Presentation& pres, Rect stage_rect,
                               std::optional<std::size_t> skip_element,
                               std::optional<std::size_t> revealed_anim_steps,
                               float step_elapsed_ms) {
  StageTheme theme = ResolveStageTheme(pres.theme);
  if (!pres.master.accent_rgb.empty()) {
    theme.stripe = ParseHexColor(pres.master.accent_rgb, theme.stripe);
  }
  if (!pres.master.title_color_rgb.empty()) {
    theme.title_ink = ParseHexColor(pres.master.title_color_rgb, theme.title_ink);
  }
  if (!pres.master.body_color_rgb.empty()) {
    theme.body_ink = ParseHexColor(pres.master.body_color_rgb, theme.body_ink);
  }
  if (pres.master.title_font_size_pt.has_value()) {
    theme.master_title_size_pt = static_cast<float>(*pres.master.title_font_size_pt);
  }
  if (pres.master.body_font_size_pt.has_value()) {
    theme.master_body_size_pt = static_cast<float>(*pres.master.body_font_size_pt);
  }
  theme.master_font_family = pres.master.font_family;
  const Color master_bg = pres.master.background_rgb.empty()
                              ? theme.slide_bg
                              : ParseHexColor(pres.master.background_rgb, theme.slide_bg);
  const Color inherited = ParseHexColor(slide.inherited_background_rgb, master_bg);
  const Color bg = ParseHexColor(slide.background_rgb, inherited);
  const double slide_w = std::max(100.0, pres.slide_width_pt);
  const double slide_h = std::max(100.0, pres.slide_height_pt);
  const float scale = static_cast<float>(stage_rect.width / slide_w);

  paint.PushClip(stage_rect);
  paint.PushTransform({.translate_x = stage_rect.x, .translate_y = stage_rect.y});

  // Slide paper + top theme/master accent stripe (omitted on Blank slides)
  paint.DrawRect({0.0F, 0.0F, stage_rect.width, stage_rect.height}, bg);
  if (slide.layout_part.empty() && slide.layout_name != "Blank") {
    paint.DrawRect({0.0F, 0.0F, stage_rect.width, std::max(2.0F, 6.0F * scale)}, theme.stripe);
  }
  for (const auto& el : slide.inherited_elements) {
    const Rect box{static_cast<float>(el.x_pt) * scale, static_cast<float>(el.y_pt) * scale,
                   static_cast<float>(el.width_pt) * scale, static_cast<float>(el.height_pt) * scale};
    PaintSlideElementWithRotation(labels, paint, doc, slide, el, box, scale, theme, el.rotation_deg);
  }

  // Slide Master header & brand logo badge
  if (scale >= 0.35F) {
    if (!pres.master.logo_text.empty()) {
      const float lw = std::min(160.0F * scale, std::max(48.0F * scale, static_cast<float>(pres.master.logo_text.size()) * 7.2F * scale + 16.0F * scale));
      const Rect lbox{stage_rect.width - lw - 18.0F * scale, 12.0F * scale, lw, 20.0F * scale};
      paint.DrawRect(lbox, Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.14F}, CornerRadii{4.0F * scale});
      paint.DrawText(lbox, pres.master.logo_text,
                     TextStyle{Font::System(std::max(5.5F, 9.5F * scale)).WithWeight(FontWeight::SemiBold), theme.stripe},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    }
    if (!pres.master.header_text.empty()) {
      paint.DrawText({24.0F * scale, 12.0F * scale, stage_rect.width * 0.65F, 18.0F * scale},
                     pres.master.header_text,
                     TextStyle{Font::System(std::max(5.5F, 9.5F * scale)), theme.footer_ink},
                     TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
    }
  }
  for (const auto& mel : pres.master.elements) {
    const Rect mr{static_cast<float>(mel.x_pt) * scale, static_cast<float>(mel.y_pt) * scale,
                  static_cast<float>(mel.width_pt > 1.0 ? mel.width_pt : 120.0) * scale,
                  static_cast<float>(mel.height_pt > 1.0 ? mel.height_pt : 32.0) * scale};
    PaintSlideElementWithRotation(labels, paint, doc, slide, mel, mr, scale, theme, mel.rotation_deg);
  }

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

  const SlideAnimationPlan anim_plan = revealed_anim_steps.has_value() ? BuildSlideAnimationPlan(slide) : SlideAnimationPlan{};
  for (std::size_t i = 0; i < slide.elements.size(); ++i) {
    if (skip_element && *skip_element == i) continue;
    const auto& el = slide.elements[i];
    RectPt rp = ResolveElementRectPt(slide, i, slide_w, slide_h, &pres.master);
    SlideElement temp_el;
    const SlideElement* draw_el = &el;
    if (revealed_anim_steps.has_value() && i < anim_plan.slot_by_element.size() && anim_plan.slot_by_element[i].step > 0) {
      const SlideAnimationSlot& slot = anim_plan.slot_by_element[i];
      const std::size_t anim_ordinal = slot.step;
      const bool completed_view = (step_elapsed_ms < 0.0F);
      const float local_t = completed_view
                                ? 1.0F
                                : std::clamp((step_elapsed_ms - slot.start_ms) / std::max(1.0F, slot.duration_ms), 0.0F, 1.0F);
      const bool not_started_yet = (!completed_view && step_elapsed_ms < slot.start_ms);
      if (el.entrance_animation == EntranceAnimation::FadeOut) {
        if (anim_ordinal < *revealed_anim_steps) continue;
        if (anim_ordinal == *revealed_anim_steps && !not_started_yet) {
          if (local_t >= 0.999F) continue;
          temp_el = el;
          temp_el.opacity = std::clamp(el.opacity * static_cast<double>(1.0F - local_t), 0.1, 1.0);
          draw_el = &temp_el;
        }
      } else if (el.entrance_animation == EntranceAnimation::Pulse) {
        if (anim_ordinal == *revealed_anim_steps && !not_started_yet && local_t < 0.999F) {
          const double bump = 1.0 + 0.08 * std::sin(static_cast<double>(local_t) * 3.14159265);
          const double nw = rp.w * bump, nh = rp.h * bump;
          rp.x -= (nw - rp.w) * 0.5;
          rp.y -= (nh - rp.h) * 0.5;
          rp.w = nw;
          rp.h = nh;
        }
      } else if (el.entrance_animation == EntranceAnimation::MotionPath) {
        if (anim_ordinal < *revealed_anim_steps) {
          rp.x += el.motion_dx_pt;
          rp.y += el.motion_dy_pt;
        } else if (anim_ordinal == *revealed_anim_steps && !not_started_yet) {
          const float inv = 1.0F - local_t;
          const float ease = 1.0F - inv * inv * inv;
          rp.x += el.motion_dx_pt * static_cast<double>(ease);
          rp.y += el.motion_dy_pt * static_cast<double>(ease);
        }
      } else {
        if (anim_ordinal > *revealed_anim_steps) continue;
        if (anim_ordinal == *revealed_anim_steps) {
          if (not_started_yet) continue;
          if (local_t < 0.999F) {
            const float inv = 1.0F - local_t;
            const float ease = 1.0F - inv * inv * inv;
            if (el.entrance_animation == EntranceAnimation::FlyIn) {
              rp.y += static_cast<double>((1.0F - ease) * 48.0F);
            }
            if (el.entrance_animation == EntranceAnimation::Fade || el.entrance_animation == EntranceAnimation::FlyIn) {
              temp_el = el;
              temp_el.opacity = std::clamp(el.opacity * static_cast<double>(ease), 0.1, 1.0);
              draw_el = &temp_el;
            }
          }
        }
      }
    }
    const Rect r{static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
                 static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale};
    PaintSlideElementWithRotation(labels, paint, doc, slide, *draw_el, r, scale, theme, draw_el->rotation_deg);
  }

  // Slide Master footer + slide number
  if (scale >= 0.35F) {
    if (!pres.master.footer_text.empty()) {
      paint.DrawText({24.0F * scale, stage_rect.height - 24.0F * scale, stage_rect.width * 0.65F, 16.0F * scale},
                     pres.master.footer_text,
                     TextStyle{Font::System(std::max(5.5F, 9.5F * scale)), theme.footer_ink},
                     TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
    }
    if (slide.layout_part.empty() && pres.master.show_slide_number && scale >= 0.42F) {
      const std::string foot = std::to_string(slide.index) + " / " + std::to_string(pres.slides.size());
      paint.DrawText({stage_rect.width - 96.0F * scale, stage_rect.height - 24.0F * scale, 72.0F * scale, 16.0F * scale},
                     foot,
                     TextStyle{Font::System(std::max(6.0F, 10.0F * scale)), theme.footer_ink},
                     TextLayoutOptions{.align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center});
    }
  }

  paint.PopTransform();
  paint.PopClip();
}

void PaintSlideContent(const SlidePaintLabels& labels, PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                       const Presentation& pres, Rect stage_rect,
                       std::optional<std::size_t> skip_element) {
  PaintSlideContentWithAnim(labels, paint, doc, slide, pres, stage_rect, skip_element, std::nullopt, -1.0F);
}

struct SlideAutoFocusModifier;

class SlideAutoFocusExtension final : public NodeExtension {
public:
  SlideAutoFocusExtension(ViewNode&, const SlideAutoFocusModifier& mod);

  void Update(ViewNode&, const SlideAutoFocusModifier& mod);

  FrameResult OnFrame(ViewNode&, const FrameInfo&) override {
    if (!done_) {
      done_ = true;
      (void)handle_.RequestFocus(false);
    }
    return {.needs_frame = false};
  }

private:
  ViewHandle handle_;
  std::uint64_t token_ = 0;
  bool done_ = false;
};

struct SlideAutoFocusModifier {
  using Extension = SlideAutoFocusExtension;
  ViewHandle handle;
  std::uint64_t token = 0;
  bool operator==(const SlideAutoFocusModifier&) const = default;
};

SlideAutoFocusExtension::SlideAutoFocusExtension(ViewNode&, const SlideAutoFocusModifier& mod)
    : handle_(mod.handle), token_(mod.token) {}

void SlideAutoFocusExtension::Update(ViewNode&, const SlideAutoFocusModifier& mod) {
  handle_ = mod.handle;
  if (token_ != mod.token) {
    token_ = mod.token;
    done_ = false;
  }
}

[[huxerui::composable]]
View PopupSlideTextEditor(PopupContext ctx, std::shared_ptr<StageSharedState> shared,
                          std::size_t slide_index, std::size_t element_index,
                          std::string initial_text, Rect rect, float font_size, TextAlign align,
                          std::shared_ptr<bool> finalized) {
  auto val = UseState(TextEditingValue::FromText(initial_text));
  auto tf_handle = UseViewHandle();
  const std::uint64_t cur_key = (static_cast<std::uint64_t>(slide_index) << 32) |
                                (static_cast<std::uint64_t>(element_index) + 1);

  TextFieldStyle tf = TextFieldStyle::Default();
  tf.variant = TextFieldVariant::Outlined;
  tf.show_label = false;
  tf.text_style = TextStyle{Font::System(font_size), Color::Rgb(24, 32, 46)};
  tf.caret = Color::Rgb(210, 71, 38);
  tf.selection = Color::Rgb(210, 71, 38, 0.22F);
  tf.border_width = 2.0F;
  tf.focused_border_width = 2.0F;
  tf.padding = EdgeInsets::Symmetric(6.0F, 4.0F);
  tf.outlined.background = Color::Rgb(255, 255, 255, 0.96F);
  tf.outlined.border = Color::Rgb(210, 71, 38);
  tf.outlined.focused_border = Color::Rgb(210, 71, 38);
  tf.outlined.corner_radii = CornerRadii{2.0F};
  tf.outlined.minimum_height = std::max(28.0F, rect.height);
  ThemeDefinition def;
  def.Set(std::move(tf));

  return Theme(def,
               TextField(val)
                   .Align(align)
                   .LineLimits(TextFieldLineLimits::MultiLine(1, 8))
                   .OnChanged([shared, slide_index, element_index, val](const TextEditingValue& v) {
                     const bool text_changed = val->text != v.text;
                     val = v;
                     if (text_changed &&
                         shared->controller.Presentation().ActiveSlideIndex() == slide_index &&
                         shared->controller.Presentation().EditElementText(element_index, v.text)) {
                       shared->stage_document = ControllerAccess::SharedDoc(shared->controller);
                     }
                   })
                   .With(Frame{.width = std::max(96.0F, rect.width),
                               .height = std::max(32.0F, rect.height)},
                         tf_handle,
                         SlideAutoFocusModifier{tf_handle, cur_key})
                   .On<ViewEvents::KeyDown>([ctx, shared, finalized](const KeyEvent& ev) {
                     if (ev.key == Key::Escape) {
                       if (!*finalized) {
                         *finalized = true;
                         shared->inline_edit_active = false;
                         shared->active_edit_layer.reset();
                       }
                       (void)ctx.Dismiss();
                       (void)shared->stage_handle.RequestFocus(false);
                       return true;
                     }
                     return false;
                   }));
}

[[huxerui::composable]]
View PopupSlideTableCellEditor(PopupContext ctx, std::shared_ptr<StageSharedState> shared,
                               std::size_t slide_index, std::size_t element_index,
                               std::size_t row, std::size_t col, std::string initial_text, Rect rect,
                               std::shared_ptr<bool> finalized) {
  auto val = UseState(TextEditingValue::FromText(initial_text));
  auto tf_handle = UseViewHandle();
  const std::uint64_t cur_key = (static_cast<std::uint64_t>(slide_index) << 40) |
                                (static_cast<std::uint64_t>(element_index) << 20) |
                                (static_cast<std::uint64_t>(row) << 10) | col;

  TextFieldStyle tf = TextFieldStyle::Default();
  tf.variant = TextFieldVariant::Outlined;
  tf.show_label = false;
  tf.text_style = TextStyle{Font::System(12.0F), Color::Rgb(24, 32, 46)};
  tf.caret = Color::Rgb(210, 71, 38);
  tf.border_width = 2.0F;
  tf.focused_border_width = 2.0F;
  tf.padding = EdgeInsets::Symmetric(4.0F, 2.0F);
  tf.outlined.background = Color::White();
  tf.outlined.border = Color::Rgb(210, 71, 38);
  tf.outlined.focused_border = Color::Rgb(210, 71, 38);
  tf.outlined.corner_radii = CornerRadii{2.0F};
  tf.outlined.minimum_height = std::max(24.0F, rect.height);
  ThemeDefinition def;
  def.Set(std::move(tf));

  auto done = [ctx, shared, finalized] {
    if (!*finalized) {
      *finalized = true;
      shared->inline_edit_active = false;
      shared->active_edit_layer.reset();
    }
    (void)ctx.Dismiss();
    (void)shared->stage_handle.RequestFocus(false);
  };

  return Theme(def,
               TextField(val)
                   .OnChanged([shared, slide_index, element_index, row, col, val](const TextEditingValue& v) {
                     const bool text_changed = val->text != v.text;
                     val = v;
                     if (text_changed &&
                         shared->controller.Presentation().ActiveSlideIndex() == slide_index &&
                         shared->controller.Presentation().EditActiveTableCell(element_index, row, col, v.text)) {
                       shared->stage_document = ControllerAccess::SharedDoc(shared->controller);
                     }
                   })
                   .OnSubmitted(done)
                   .With(Frame{.width = std::max(72.0F, rect.width), .height = std::max(24.0F, rect.height)},
                         tf_handle, SlideAutoFocusModifier{tf_handle, cur_key})
                   .On<ViewEvents::KeyDown>([done](const KeyEvent& ev) {
                     if (ev.key == Key::Escape) { done(); return true; }
                     return false;
                   }));
}

[[huxerui::composable]]
View SlideStageSurface(OfficeController controller, bool editable, SlideStageCallbacks callbacks) {
  auto doc = ControllerAccess::SharedDoc(controller);
  if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) {
    return Column {}.With(Frame{.width = 640.0F, .height = 360.0F});
  }
  const auto& pres = *doc->AsPresentation();
  const float aspect = static_cast<float>(std::max(100.0, pres.slide_width_pt) / std::max(100.0, pres.slide_height_pt));

  const std::uint64_t d_rev = ControllerAccess::DocRevision(controller);
  const std::uint64_t u_rev = ControllerAccess::UiRevision(controller);
  auto stage_handle = UseViewHandle();
  auto edit_popup = UsePopup();
  auto cursor_kind = UseState<PointerCursorKind>(PointerCursorKind::Default);

  auto shared_state = UseState(std::make_shared<StageSharedState>(StageSharedState{
      .controller = controller,
      .editable = editable,
      .callbacks = callbacks,
      .stage_handle = stage_handle,
      .edit_popup = edit_popup,
      .cursor_kind = cursor_kind,
  }));
  std::shared_ptr<StageSharedState> shared = shared_state;
  shared->controller = controller;
  shared->editable = editable;
  shared->callbacks = std::move(callbacks);
  shared->stage_handle = stage_handle;
  shared->edit_popup = edit_popup;
  shared->cursor_kind = cursor_kind;

  std::weak_ptr<StageSharedState> weak_shared(shared);
  if (!shared->close_inline_editor) {
    shared->close_inline_editor = [weak_shared] {
      auto s = weak_shared.lock();
      if (!s) return;
      if (s->active_edit_layer) {
        const LayerId lid = *s->active_edit_layer;
        s->active_edit_layer.reset();
        s->inline_edit_active = false;
        (void)s->edit_popup.Dismiss(lid);
      } else {
        s->inline_edit_active = false;
      }
    };
  }
  if (!shared->open_inline_editor) {
    shared->open_inline_editor = [weak_shared](std::size_t si, std::size_t ei, std::string init_txt,
                                               Rect rect, float fs, TextAlign ta) {
      auto s = weak_shared.lock();
      if (!s || !s->editable) return;
      if (s->close_inline_editor) s->close_inline_editor();

      auto finalized = std::make_shared<bool>(false);
      auto layer_box = std::make_shared<std::optional<LayerId>>();

      PopupOptions pop_opts;
      pop_opts.placement = {AnchorSide::Below, AnchorAlignment::Start};
      pop_opts.gap = 0.0F;
      pop_opts.viewport_margin = 4.0F;
      pop_opts.dismiss_on_outside_press = true;
      pop_opts.dismiss_on_cancel = true;
      pop_opts.on_dismiss_request = [weak_shared, finalized, layer_box] {
        auto st = weak_shared.lock();
        if (!st) return;
        if (!*finalized) {
          *finalized = true;
          st->inline_edit_active = false;
          st->active_edit_layer.reset();
        }
        if (*layer_box) {
          (void)st->edit_popup.Dismiss(**layer_box);
        }
        (void)st->stage_handle.RequestFocus(false);
      };

      const Point win_pt{
          std::max(4.0F, s->window_origin.x + rect.x),
          std::max(4.0F, s->window_origin.y + rect.y),
      };
      s->stage_document = ControllerAccess::SharedDoc(s->controller);
      s->stage_slide = si;
      const LayerId lid = s->edit_popup.ShowAt(
          win_pt,
          [s, si, ei, init_txt = std::move(init_txt), rect, fs, ta, finalized](PopupContext ctx) -> View {
            return PopupSlideTextEditor(ctx, s, si, ei, init_txt, rect, fs, ta, finalized);
          },
          std::move(pop_opts));
      *layer_box = lid;
      s->active_edit_layer = lid;
      s->inline_edit_active = true;
    };
  }
  if (!shared->open_table_cell_editor) {
    shared->open_table_cell_editor = [weak_shared](std::size_t si, std::size_t ei, std::size_t r, std::size_t c,
                                                   std::string init_txt, Rect rect) {
      auto s = weak_shared.lock();
      if (!s || !s->editable) return;
      if (s->close_inline_editor) s->close_inline_editor();
      auto finalized = std::make_shared<bool>(false);
      auto layer_box = std::make_shared<std::optional<LayerId>>();
      PopupOptions pop_opts;
      pop_opts.placement = {AnchorSide::Below, AnchorAlignment::Start};
      pop_opts.gap = 0.0F;
      pop_opts.viewport_margin = 4.0F;
      pop_opts.dismiss_on_outside_press = true;
      pop_opts.dismiss_on_cancel = true;
      pop_opts.on_dismiss_request = [weak_shared, finalized, layer_box] {
        auto st = weak_shared.lock();
        if (!st) return;
        if (!*finalized) {
          *finalized = true;
          st->inline_edit_active = false;
          st->active_edit_layer.reset();
        }
        if (*layer_box) (void)st->edit_popup.Dismiss(**layer_box);
        (void)st->stage_handle.RequestFocus(false);
      };
      const Point win_pt{
          std::max(4.0F, s->window_origin.x + rect.x),
          std::max(4.0F, s->window_origin.y + rect.y),
      };
      s->stage_document = ControllerAccess::SharedDoc(s->controller);
      s->stage_slide = si;
      const LayerId lid = s->edit_popup.ShowAt(
          win_pt,
          [s, si, ei, r, c, init_txt = std::move(init_txt), rect, finalized](PopupContext ctx) -> View {
            return PopupSlideTableCellEditor(ctx, s, si, ei, r, c, init_txt, rect, finalized);
          },
          std::move(pop_opts));
      *layer_box = lid;
      s->active_edit_layer = lid;
      s->inline_edit_active = true;
    };
  }

  // Inline edits advance the document snapshot without leaving the current slide.
  const std::size_t active_slide = std::min(controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
  if (shared->inline_edit_active && (shared->stage_document.lock() != doc || shared->stage_slide != active_slide)) {
    if (shared->close_inline_editor) shared->close_inline_editor();
  }
  Lifecycle([weak_shared] {
    return [weak_shared] {
      if (auto s = weak_shared.lock(); s && s->inline_edit_active && s->close_inline_editor) {
        s->close_inline_editor();
      }
    };
  });
  shared->stage_document = doc;
  shared->stage_slide = active_slide;

  const PointerCursorKind cur_cursor = cursor_kind;
  auto drop_tasks = UseTaskScope();

  const OfficePalette stage_pal = PaletteFor(DocumentFormat::Pptx, controller.ThemeMode());
  const bool stage_dark = (controller.ThemeMode() == OfficeThemeMode::Dark);
  View stage = Column {}.Key("office.slide.stage").With(
      Border(stage_pal.border_strong, 1.0F),
      Shadow{.color = Color::Rgb(15, 23, 42, stage_dark ? 0.42F : 0.18F), .blur_radius = 20.0F},
      Focusable{},
      stage_handle,
      PointerCursor(cur_cursor),
      FileDropTarget::Accepts(FileDropOptions{.extensions = {"png", "jpg", "jpeg"}, .allows_multiple = false}),
      SlideStageModifier{shared, UseSlidePaintLabels(), d_rev, u_rev})
      .On<FileDropEvents::Dropped>([controller, drop_tasks, editable](const std::vector<FileReference>& files, const FileDropEvent&) {
        if (!editable || files.empty()) return;
        FileReference ref = files.front();
        drop_tasks.Launch([controller, ref = std::move(ref)]() -> Task<void> {
          auto bytes = co_await ref.ReadBytesAsync();
          if (!bytes.Succeeded() || bytes.Value().empty()) co_return;
          const std::string name = ref.Name();
          const std::string mime = name.ends_with(".jpg") || name.ends_with(".jpeg") ? "image/jpeg" : "image/png";
          controller.Presentation().AddImage(std::move(bytes.Value()), name, name, mime);
        });
      })
      .On<ViewEvents::ContextMenuRequested>([shared](Point window_pos) {
        if (shared->callbacks.on_context_menu) {
          shared->callbacks.on_context_menu(shared->controller.Presentation().SelectedElementIndex(), window_pos);
        }
      })
      .On<ViewEvents::KeyDown>([shared, controller](const KeyEvent& ev) {
        if (shared->inline_edit_active) return false;
        const bool ctrl = (ev.modifiers.control || ev.modifiers.meta) && !ev.modifiers.alt;
        if (ev.key == Key::F5) {
          if (ev.modifiers.shift) controller.Presentation().SetPresenting(true);
          else { controller.Presentation().SetActiveSlide(0); controller.Presentation().SetPresenting(true); }
          return true;
        }
        if (!shared->editable) return false;
        if (ctrl) {
          if (ev.key == Key::Z) { if (ev.modifiers.shift) controller.Redo(); else controller.Undo(); return true; }
          if (ev.key == Key::Y) { controller.Redo(); return true; }
          if (ev.key == Key::B) { return controller.Presentation().ToggleSelectedElementBold(); }
          if (ev.key == Key::I) { return controller.Presentation().ToggleSelectedElementItalic(); }
          if (ev.key == Key::U) { return controller.Presentation().ToggleSelectedElementUnderline(); }
          if (ev.key == Key::G) {
            return ev.modifiers.shift ? controller.Presentation().UngroupSelectedElements() : controller.Presentation().GroupSelectedElements();
          }
          if (ev.key == Key::D) {
            if (auto s = controller.Presentation().SelectedElementIndex()) return controller.Presentation().DuplicateElement(*s);
            return false;
          }
        }
        auto sel = controller.Presentation().SelectedElementIndex();
        if (!sel) return false;
        auto d = ControllerAccess::SharedDoc(controller);
        if (!d || !d->AsPresentation() || d->AsPresentation()->slides.empty()) return false;
        const auto& p = *d->AsPresentation();
        const std::size_t si = std::min(controller.Presentation().ActiveSlideIndex(), p.slides.size() - 1);
        const auto& sl = p.slides[si];
        if (*sel >= sl.elements.size()) return false;

        if (ev.key == Key::Escape) {
          controller.Presentation().SelectElement(std::nullopt);
          return true;
        }
        if (ev.key == Key::Enter && IsTextEditableSlideElement(sl.elements[*sel].kind)) {
          const auto& el = sl.elements[*sel];
          const float scale = static_cast<float>(shared->stage_width / std::max(100.0, p.slide_width_pt));
          const RectPt rp = ResolveElementRectPt(sl, *sel, p.slide_width_pt, p.slide_height_pt, &p.master);
          if (shared->open_inline_editor) {
            shared->open_inline_editor(
                si, *sel, el.PlainText(),
                Rect{static_cast<float>(rp.x) * scale, static_cast<float>(rp.y) * scale,
                     static_cast<float>(rp.w) * scale, static_cast<float>(rp.h) * scale},
                std::clamp((el.kind == SlideElementKind::Title ? 24.0F : 14.0F) * scale, 11.0F, 32.0F),
                (el.align == ParagraphAlign::Center || el.kind == SlideElementKind::Shape)
                    ? TextAlign::Center : TextAlign::Leading);
          }
          return true;
        }
        if (ev.key == Key::Delete || ev.key == Key::Backspace) {
          controller.Presentation().RemoveSelectedElements();
          return true;
        }
        const double step = ev.modifiers.shift ? 1.0 : 4.0;
        const auto multi_sel = controller.Presentation().SelectedElements();
        auto nudge = [&](double dx, double dy) {
          if (multi_sel.size() > 1) {
            controller.Presentation().MoveElementsBy(multi_sel, dx, dy);
          } else {
            const RectPt rp = ResolveElementRectPt(sl, *sel, p.slide_width_pt, p.slide_height_pt, &p.master);
            controller.Presentation().SetElementBounds(*sel, {rp.x + dx, rp.y + dy, rp.w, rp.h});
          }
        };
        switch (ev.key) {
          case Key::ArrowLeft: nudge(-step, 0.0); return true;
          case Key::ArrowRight: nudge(step, 0.0); return true;
          case Key::ArrowUp: nudge(0.0, -step); return true;
          case Key::ArrowDown: nudge(0.0, step); return true;
          default: break;
        }
        return false;
      });
  return SlideStageLayout{std::move(stage)}
      .LayoutValue<SlideSizing>(SlideSizing{aspect, controller.Zoom()})
      .With(Padding(28.0F));
}

namespace {

struct InkStroke {
  bool highlighter = false;
  std::vector<Point> norm_points;
};

struct SlideshowShared {
  OfficeController controller;
  ViewHandle player_handle;
  State<bool> laser_enabled;
  State<int> ink_tool; // 0=none, 1=pen, 2=highlighter
  State<int> screen_blank; // 0=normal, 1=black, 2=white
  State<int> revealed_steps;
  State<int> elapsed_seconds;
  State<int> ink_version;
  std::shared_ptr<std::unordered_map<std::size_t, std::vector<InkStroke>>> strokes_by_slide;
  std::function<void(std::shared_ptr<const OfficeDocument>, OfficeVideo, Point)> open_media_player;
  bool compact = false;
};

std::size_t CountSlideEntranceAnimations(const Slide& sl) {
  return BuildSlideAnimationPlan(sl).total_click_steps;
}

struct SlideshowCanvasModifier;

class SlideshowCanvasExtension final : public NodeExtension {
public:
  SlideshowCanvasExtension(ViewNode&, const SlideshowCanvasModifier& mod);

  void Update(ViewNode&, const SlideshowCanvasModifier& mod);

  bool HitTest(ViewNode& node, Point point) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(point);
  }

  bool HoverHitTest(ViewNode& node, Point point) const override {
    return HitTest(node, point);
  }

  void OnHover(ViewNode&, const HoverEvent& ev) override {
    if (ev.type == HoverEventType::Leave) {
      hover_pos_.reset();
    } else {
      hover_pos_ = ev.position;
    }
    const bool laser = shared_->laser_enabled;
    if (laser) InvalidatePaint();
  }

  static Rect ComputeStageRect(Rect bounds, const Presentation& pres) {
    const float avail_w = std::max(100.0F, bounds.width - 36.0F);
    const float avail_h = std::max(80.0F, bounds.height - 36.0F);
    const float slide_aspect = static_cast<float>(pres.slide_width_pt / std::max(1.0, pres.slide_height_pt));
    float sw = avail_w;
    float sh = sw / slide_aspect;
    if (sh > avail_h) {
      sh = avail_h;
      sw = sh * slide_aspect;
    }
    return {(bounds.width - sw) * 0.5F, (bounds.height - sh) * 0.5F, sw, sh};
  }

  void AdvanceStepOrSlide() {
    const int blank = shared_->screen_blank;
    if (blank != 0) {
      shared_->screen_blank = 0;
      InvalidatePaint();
      return;
    }
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (doc && doc->AsPresentation() && !doc->AsPresentation()->slides.empty()) {
      const auto& slides = doc->AsPresentation()->slides;
      const std::size_t idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), slides.size() - 1);
      const auto plan = BuildSlideAnimationPlan(slides[idx]);
      const int cur_step = shared_->revealed_steps;
      if (static_cast<std::size_t>(cur_step) < plan.total_click_steps) {
        const std::size_t next_step = static_cast<std::size_t>(cur_step + 1);
        shared_->revealed_steps = static_cast<int>(next_step);
        step_elapsed_ms_ = 0.0F;
        step_total_ms_ = (next_step < plan.step_total_ms.size()) ? plan.step_total_ms[next_step] : 500.0F;
        InvalidatePaint();
        return;
      }
    }
    shared_->controller.Presentation().NextSlide();
  }

  PointerResult OnPointer(ViewNode& node, const PointerEvent& ev) override {
    const int tool = shared_->ink_tool;
    if (tool != 0) {
      auto doc = ControllerAccess::SharedDoc(shared_->controller);
      if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) return PointerResult::Ignored;
      const Rect stage = ComputeStageRect(node.ContentBounds(), *doc->AsPresentation());
      const std::size_t idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), doc->AsPresentation()->slides.size() - 1);
      auto to_norm = [&](Point pt) -> Point {
        return {(pt.x - stage.x) / std::max(1.0F, stage.width), (pt.y - stage.y) / std::max(1.0F, stage.height)};
      };
      if (ev.type == PointerEventType::Down &&
          (ev.changed_button == PointerButton::Primary || ev.changed_button == PointerButton::None)) {
        (void)shared_->player_handle.RequestFocus(false);
        drawing_ink_ = true;
        (*shared_->strokes_by_slide)[idx].push_back(InkStroke{.highlighter = (tool == 2), .norm_points = {to_norm(ev.position)}});
        InvalidatePaint();
        return PointerResult::Capture;
      }
      if (ev.type == PointerEventType::Move && drawing_ink_) {
        auto& vec = (*shared_->strokes_by_slide)[idx];
        if (!vec.empty()) vec.back().norm_points.push_back(to_norm(ev.position));
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if ((ev.type == PointerEventType::Up || ev.type == PointerEventType::Cancel) && drawing_ink_) {
        drawing_ink_ = false;
        const int iv = shared_->ink_version;
        shared_->ink_version = iv + 1;
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }

    auto try_activate_media_or_link = [&](Point pos) -> bool {
      if (shared_->screen_blank == 0 && shared_->open_media_player) {
        auto doc = ControllerAccess::SharedDoc(shared_->controller);
        if (doc && doc->AsPresentation() && !doc->AsPresentation()->slides.empty()) {
          const auto& pres = *doc->AsPresentation();
          const std::size_t idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
          const Slide& slide = pres.slides[idx];
          const Rect stage = ComputeStageRect(node.ContentBounds(), pres);
          const double sw = std::max(100.0, pres.slide_width_pt);
          const double sh = std::max(100.0, pres.slide_height_pt);
          const float scale = static_cast<float>(stage.width / sw);
          for (std::size_t i = slide.elements.size(); i-- > 0;) {
            const auto& el = slide.elements[i];
            if (el.kind != SlideElementKind::Video && el.kind != SlideElementKind::Audio) continue;
            const RectPt rp = ResolveElementRectPt(slide, i, sw, sh, &pres.master);
            const Rect r{stage.x + static_cast<float>(rp.x) * scale,
                         stage.y + static_cast<float>(rp.y) * scale,
                         static_cast<float>(rp.w) * scale,
                         static_cast<float>(rp.h) * scale};
            if (!r.Contains(pos)) continue;
            OfficeVideo media_desc;
            if (el.kind == SlideElementKind::Video && el.video) {
              media_desc = *el.video;
            } else if (el.kind == SlideElementKind::Audio && el.audio) {
              media_desc.title = el.audio->title.empty() ? "Audio" : el.audio->title;
              media_desc.source_path = el.audio->source_path;
              media_desc.duration_text = el.audio->duration_text;
              media_desc.mime_type = el.audio->mime_type;
              media_desc.media_id = el.audio->media_id;
            } else {
              continue;
            }
            shared_->open_media_player(doc, std::move(media_desc), node.LocalToWindow(pos));
            return true;
          }
        }
      }
      return shared_->screen_blank == 0 && links_.Activate(shared_->controller, pos);
    };

    const bool is_touch = (ev.device_kind == PointerDeviceKind::Touch);
    if (!is_touch && ev.type == PointerEventType::Move && !touch_down_id_.has_value()) {
      hover_pos_ = ev.position;
      if (shared_->laser_enabled) InvalidatePaint();
      return PointerResult::Ignored;
    }
    if (ev.type == PointerEventType::Down &&
        (ev.changed_button == PointerButton::Primary || ev.changed_button == PointerButton::None ||
         (!is_touch && ev.changed_button == PointerButton::Secondary))) {
      touch_down_id_ = ev.pointer_id;
      touch_down_pos_ = ev.position;
      touch_down_button_ = ev.changed_button;
      return PointerResult::Observe;
    }
    if (touch_down_id_ && (*touch_down_id_ == ev.pointer_id || ev.type == PointerEventType::Cancel)) {
      if (ev.type == PointerEventType::Move) {
        if (!is_touch) {
          hover_pos_ = ev.position;
          if (shared_->laser_enabled) InvalidatePaint();
          return PointerResult::Observe;
        }
        const float dx = ev.position.x - touch_down_pos_.x;
        const float dy = ev.position.y - touch_down_pos_.y;
        return (dx * dx + dy * dy >= 64.0F) ? PointerResult::Capture : PointerResult::Observe;
      }
      if (ev.type == PointerEventType::Cancel) {
        touch_down_id_.reset();
        return PointerResult::Ignored;
      }
      if (ev.type == PointerEventType::Up) {
        const Point start = touch_down_pos_;
        const PointerButton btn = touch_down_button_;
        touch_down_id_.reset();
        const float dx = ev.position.x - start.x;
        const float dy = ev.position.y - start.y;
        if (!is_touch && dx * dx + dy * dy >= 64.0F) return PointerResult::Ignored;
        (void)shared_->player_handle.RequestFocus(false);
        if (is_touch) {
          if (std::fabs(dx) > 48.0F && std::fabs(dx) > std::fabs(dy) * 1.3F) {
            if (dx < 0.0F) AdvanceStepOrSlide();
            else {
              shared_->screen_blank = 0;
              shared_->controller.Presentation().PrevSlide();
            }
            return PointerResult::Handled;
          }
          if (dy > 72.0F && dy > std::fabs(dx) * 1.5F) {
            shared_->controller.Presentation().SetPresenting(false);
            return PointerResult::Handled;
          }
        } else if (btn == PointerButton::Secondary) {
          shared_->controller.Presentation().PrevSlide();
          return PointerResult::Handled;
        }
        const Point tap_pos = is_touch ? ev.position : start;
        if (!try_activate_media_or_link(tap_pos)) {
          if (is_touch && shared_->compact && tap_pos.x < node.ContentBounds().width * 0.30F) {
            shared_->screen_blank = 0;
            shared_->controller.Presentation().PrevSlide();
          } else {
            AdvanceStepOrSlide();
          }
        }
        return PointerResult::Handled;
      }
    }
    return PointerResult::Ignored;
  }

  PaintInvalidation PrepareGeometry(ViewNode& node, TextMeasurer& measurer) override {
    const std::size_t cur_s = shared_->controller.Presentation().ActiveSlideIndex();
    const std::uint64_t d_rev = ControllerAccess::DocRevision(shared_->controller);
    const int cur_step = shared_->revealed_steps;
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (doc && doc->AsPresentation()) {
      const auto stage = ComputeStageRect(node.ContentBounds(), *doc->AsPresentation());
      links_.Update(shared_->controller, measurer, stage, cur_s == last_slide_ ? cur_step : 0);
    }
    if (initialized_ && cur_s != last_slide_) {
      prev_slide_ = last_slide_;
      trans_dir_ = (cur_s > last_slide_) ? 1.0F : -1.0F;
      trans_progress_ = 0.0F;
      step_elapsed_ms_ = 0.0F;
      step_total_ms_ = 0.0F;
      last_slide_ = cur_s;
      last_revealed_step_ = 0;
      shared_->revealed_steps = 0;
      obs_doc_rev_ = d_rev;
      return PaintInvalidation::Foreground;
    }
    if (initialized_ && cur_step != last_revealed_step_) {
      last_revealed_step_ = cur_step;
      step_elapsed_ms_ = 0.0F;
      step_total_ms_ = 0.0F;
      if (doc && doc->AsPresentation() && cur_s < doc->AsPresentation()->slides.size() && cur_step > 0) {
        const auto plan = BuildSlideAnimationPlan(doc->AsPresentation()->slides[cur_s]);
        if (static_cast<std::size_t>(cur_step) < plan.step_total_ms.size()) {
          step_total_ms_ = plan.step_total_ms[static_cast<std::size_t>(cur_step)];
        }
      }
      return PaintInvalidation::Foreground;
    }
    if (!initialized_) {
      initialized_ = true;
      last_slide_ = cur_s;
      prev_slide_ = cur_s;
      last_revealed_step_ = cur_step;
      trans_progress_ = 1.0F;
      step_elapsed_ms_ = 0.0F;
      step_total_ms_ = 0.0F;
      start_time_ = std::chrono::steady_clock::now();
    }
    if (d_rev != obs_doc_rev_) {
      obs_doc_rev_ = d_rev;
      return PaintInvalidation::Foreground;
    }
    return PaintInvalidation::None;
  }

  FrameResult OnFrame(ViewNode&, const FrameInfo& frame) override {
    if (!focused_once_) {
      focused_once_ = true;
      (void)shared_->player_handle.RequestFocus(false);
    }
    const auto now = std::chrono::steady_clock::now();
    const int sec = static_cast<int>(std::chrono::duration_cast<std::chrono::seconds>(now - start_time_).count());
    const int cur_sec = shared_->elapsed_seconds;
    if (sec != cur_sec) {
      shared_->elapsed_seconds = sec;
    }
    bool animating = false;
    if (trans_progress_ < 1.0F) {
      trans_progress_ = std::min(1.0F, trans_progress_ + static_cast<float>(frame.delta_time) / 0.42F);
      InvalidatePaint();
      animating = true;
    }
    if (step_total_ms_ > 0.0F && step_elapsed_ms_ < step_total_ms_) {
      step_elapsed_ms_ = std::min(step_total_ms_, step_elapsed_ms_ + static_cast<float>(frame.delta_time) * 1000.0F);
      InvalidatePaint();
      animating = true;
    }
    if (animating) return {.needs_frame = true};
    return {.needs_frame = false, .wake_after = 1.0};
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) return;
    const auto& pres = *doc->AsPresentation();
    const std::size_t idx = std::min(shared_->controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
    const std::size_t prev_idx = std::min(prev_slide_, pres.slides.size() - 1);
    const Slide& cur_slide = pres.slides[idx];

    const Rect bounds = node.ContentBounds();
    paint.PushClip(bounds);
    paint.PushTransform({.translate_x = bounds.x, .translate_y = bounds.y});
    paint.DrawRect({0.0F, 0.0F, bounds.width, bounds.height}, Color::Rgb(12, 15, 20));

    const int blank = shared_->screen_blank;
    if (blank == 1 || blank == 2) {
      paint.DrawRect({0.0F, 0.0F, bounds.width, bounds.height},
                     (blank == 1) ? Color::Rgb(0, 0, 0) : Color::White());
      paint.PopTransform();
      paint.PopClip();
      return;
    }

    const Rect stage = ComputeStageRect(bounds, pres);
    const float sw = stage.width;
    const float sh = stage.height;
    const std::size_t step_count = static_cast<std::size_t>(std::max<int>(0, shared_->revealed_steps));

    const float raw_t = std::clamp(trans_progress_, 0.0F, 1.0F);
    const float inv = 1.0F - raw_t;
    const float t = 1.0F - inv * inv * inv;
    const auto tr = cur_slide.transition;
    const bool animating = (raw_t < 0.999F && prev_idx != idx && tr != SlideTransitionEffect::None);

    paint.DrawShadow(stage, Color::Rgb(0, 0, 0, 0.45F), {}, 28.0F, 0.0F);
    paint.PushClip(stage);
    if (!animating) {
      const float elapsed_arg = (step_total_ms_ > 0.0F && step_elapsed_ms_ < step_total_ms_) ? step_elapsed_ms_ : -1.0F;
      PaintSlideContentWithAnim(labels_, paint, *doc, cur_slide, pres, stage, std::nullopt, step_count, elapsed_arg);
    } else if (tr == SlideTransitionEffect::Push) {
      const float dx_out = -trans_dir_ * sw * t;
      const float dx_in = trans_dir_ * sw * (1.0F - t);
      PaintSlideContent(labels_, paint, *doc, pres.slides[prev_idx], pres, {stage.x + dx_out, stage.y, sw, sh});
      PaintSlideContentWithAnim(labels_, paint, *doc, cur_slide, pres, {stage.x + dx_in, stage.y, sw, sh}, std::nullopt, step_count, -1.0F);
    } else if (tr == SlideTransitionEffect::Wipe) {
      PaintSlideContent(labels_, paint, *doc, pres.slides[prev_idx], pres, stage);
      paint.PushClip({stage.x, stage.y, sw * t, sh});
      PaintSlideContentWithAnim(labels_, paint, *doc, cur_slide, pres, stage, std::nullopt, step_count, -1.0F);
      paint.PopClip();
    } else if (tr == SlideTransitionEffect::Morph) {
      const Slide morphed = Slide::InterpolateMorph(pres.slides[prev_idx], cur_slide, static_cast<double>(t));
      PaintSlideContent(labels_, paint, *doc, morphed, pres, stage);
    } else if (tr == SlideTransitionEffect::Zoom) {
      PaintSlideContent(labels_, paint, *doc, pres.slides[prev_idx], pres, stage);
      const float s = 0.84F + 0.16F * t;
      const float zw = sw * s;
      const float zh = sh * s;
      const Rect zr{stage.x + (sw - zw) * 0.5F, stage.y + (sh - zh) * 0.5F, zw, zh};
      PaintSlideContentWithAnim(labels_, paint, *doc, cur_slide, pres, zr, std::nullopt, step_count, -1.0F);
    } else {
      if (t < 0.5F) {
        PaintSlideContent(labels_, paint, *doc, pres.slides[prev_idx], pres, stage);
        paint.DrawRect(stage, Color::Rgb(12, 15, 20, t * 2.0F));
      } else {
        PaintSlideContentWithAnim(labels_, paint, *doc, cur_slide, pres, stage, std::nullopt, step_count, -1.0F);
        paint.DrawRect(stage, Color::Rgb(12, 15, 20, (1.0F - t) * 2.0F));
      }
    }

    // Ink Pen & Highlighter annotations recorded on this slide
    if (auto it = shared_->strokes_by_slide->find(idx); it != shared_->strokes_by_slide->end()) {
      for (const auto& stroke : it->second) {
        if (stroke.norm_points.size() < 2) continue;
        Path p;
        for (std::size_t pi = 0; pi < stroke.norm_points.size(); ++pi) {
          const Point pt{stage.x + stroke.norm_points[pi].x * stage.width,
                         stage.y + stroke.norm_points[pi].y * stage.height};
          if (pi == 0) p.MoveTo(pt);
          else p.LineTo(pt);
        }
        const Color col = stroke.highlighter ? Color::Rgb(250, 204, 21, 0.42F) : Color::Rgb(220, 38, 38, 0.94F);
        const StrokeStyle ss{.width = stroke.highlighter ? 14.0F : 3.2F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
        paint.StrokePath(p, col, ss);
      }
    }
    paint.PopClip();

    const bool laser_on = shared_->laser_enabled;
    if (laser_on && hover_pos_.has_value()) {
      const Point lp = *hover_pos_;
      paint.DrawCircle(lp, 18.0F, Color::Rgb(255, 42, 42, 0.16F));
      paint.DrawCircle(lp, 10.0F, Color::Rgb(255, 42, 42, 0.42F));
      paint.DrawCircle(lp, 4.5F, Color::Rgb(255, 36, 36, 0.96F));
      paint.DrawCircle(lp, 1.8F, Color::Rgb(255, 224, 224, 0.98F));
    }

    paint.PopTransform();
    paint.PopClip();
  }

private:
  std::shared_ptr<SlideshowShared> shared_;
  SlidePaintLabels labels_;
  bool initialized_ = false;
  bool focused_once_ = false;
  bool drawing_ink_ = false;
  std::size_t last_slide_ = 0;
  std::size_t prev_slide_ = 0;
  int last_revealed_step_ = 0;
  SlideLinks links_;
  std::uint64_t obs_doc_rev_ = 0;
  float trans_progress_ = 1.0F;
  float step_elapsed_ms_ = 0.0F;
  float step_total_ms_ = 0.0F;
  float trans_dir_ = 1.0F;
  std::chrono::steady_clock::time_point start_time_{std::chrono::steady_clock::now()};
  std::optional<Point> hover_pos_;
  std::optional<std::int64_t> touch_down_id_;
  Point touch_down_pos_{};
  PointerButton touch_down_button_ = PointerButton::Primary;
};

struct SlideshowCanvasModifier {
  using Extension = SlideshowCanvasExtension;
  std::shared_ptr<SlideshowShared> shared;
  SlidePaintLabels labels;
  std::size_t slide_idx = 0;
  bool laser = false;
  int ink_tool = 0;
  int screen_blank = 0;
  int revealed_steps = 0;
  int ink_version = 0;
  bool operator==(const SlideshowCanvasModifier&) const = default;
};

SlideshowCanvasExtension::SlideshowCanvasExtension(ViewNode&, const SlideshowCanvasModifier& mod)
    : shared_(mod.shared), labels_(mod.labels) {}

void SlideshowCanvasExtension::Update(ViewNode&, const SlideshowCanvasModifier& mod) {
  shared_ = mod.shared;
  labels_ = mod.labels;
  InvalidatePaint();
}

std::string FormatElapsedMMSS(int secs) {
  const int m = std::max(0, secs) / 60;
  const int s = std::max(0, secs) % 60;
  char buf[16];
  std::snprintf(buf, sizeof(buf), "%02d:%02d", m, s);
  return buf;
}

} // namespace

[[huxerui::composable]]
View SlideshowPlayerSurface(OfficeController controller) {
  auto doc = ControllerAccess::SharedDoc(controller);
  if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) {
    return Column {}.With(Grow(), Background(Color::Rgb(12, 15, 20)));
  }
  const auto& pres = *doc->AsPresentation();
  const std::size_t idx = std::min(controller.Presentation().ActiveSlideIndex(), pres.slides.size() - 1);
  const std::size_t total = pres.slides.size();

  auto laser_enabled = UseState(false);
  auto ink_tool = UseState(0);
  auto screen_blank = UseState(0);
  auto revealed_steps = UseState(0);
  auto elapsed_sec = UseState(0);
  auto notes_font_pt = UseState<float>(13.5F);
  auto ink_version = UseState(0);
  auto strokes_holder = UseState(std::make_shared<std::unordered_map<std::size_t, std::vector<InkStroke>>>());
  auto player_handle = UseViewHandle();
  auto media_popup = UsePopup();
  auto media_layer_state = UseState(std::make_shared<std::optional<LayerId>>());
  auto bg_audio_title = UseState<std::string>("");
  auto bg_audio_across = UseState(false);
  auto bg_audio_origin_slide = UseState<std::size_t>(std::numeric_limits<std::size_t>::max());
  auto bg_audio_muted = UseState(false);
  std::shared_ptr<std::optional<LayerId>> media_layer = media_layer_state;
  const OfficePalette media_pal = PaletteFor(DocumentFormat::Pptx, OfficeThemeMode::Dark);

  // Manage cross-slide background audio tracks (auto_play / play_across_slides / loop)
  {
    const OfficeAudio* slide_auto_audio = nullptr;
    for (const auto& el : pres.slides[idx].elements) {
      if (el.kind == SlideElementKind::Audio && el.audio && el.audio->auto_play) {
        slide_auto_audio = &*el.audio;
        break;
      }
    }
    const std::string cur_bg_title = bg_audio_title;
    const bool cur_bg_across = bg_audio_across;
    const std::size_t cur_bg_origin = bg_audio_origin_slide;
    if (slide_auto_audio != nullptr) {
      const std::string t_name = slide_auto_audio->title.empty() ? "Audio" : slide_auto_audio->title;
      if (cur_bg_origin != idx || cur_bg_title != t_name) {
        bg_audio_title = t_name;
        bg_audio_across = slide_auto_audio->play_across_slides;
        bg_audio_origin_slide = idx;
      }
    } else if (!cur_bg_title.empty() && !cur_bg_across && cur_bg_origin != idx) {
      bg_audio_title = "";
      bg_audio_origin_slide = std::numeric_limits<std::size_t>::max();
    }
  }

  std::shared_ptr<std::unordered_map<std::size_t, std::vector<InkStroke>>> strokes_map = strokes_holder;

  const bool compact_slideshow = (ResolveOfficeViewport(controller) == ViewportClass::Compact);

  auto shared = std::make_shared<SlideshowShared>(SlideshowShared{
      .controller = controller,
      .player_handle = player_handle,
      .laser_enabled = laser_enabled,
      .ink_tool = ink_tool,
      .screen_blank = screen_blank,
      .revealed_steps = revealed_steps,
      .elapsed_seconds = elapsed_sec,
      .ink_version = ink_version,
      .strokes_by_slide = strokes_map,
      .open_media_player = [media_popup, media_pal, player_handle, media_layer](std::shared_ptr<const OfficeDocument> d, OfficeVideo vid, Point win_pos) {
        if (*media_layer) {
          (void)media_popup.Dismiss(**media_layer);
          media_layer->reset();
        }
        PopupOptions opts;
        opts.placement = {AnchorSide::Below, AnchorAlignment::Center};
        opts.gap = 8.0F;
        opts.viewport_margin = 16.0F;
        opts.dismiss_on_outside_press = true;
        opts.dismiss_on_cancel = true;
        opts.on_dismiss_request = [media_popup, player_handle, media_layer] {
          if (*media_layer) {
            (void)media_popup.Dismiss(**media_layer);
            media_layer->reset();
          }
          (void)player_handle.RequestFocus(false);
        };
        const LayerId lid = media_popup.ShowAt(
            win_pos,
            [d = std::move(d), vid = std::move(vid), media_pal](PopupContext ctx) -> View {
              return OfficePopoverShell(OfficeVideoPlayerPopoverBody(d, vid, media_pal, ctx), 444.0F, media_pal);
            },
            std::move(opts));
        *media_layer = lid;
      },
      .compact = compact_slideshow,
  });

  const bool laser_on = laser_enabled;
  const int cur_ink = ink_tool;
  const int cur_blank = screen_blank;
  const int cur_steps = revealed_steps;
  const int cur_ink_v = ink_version;
  const int secs = elapsed_sec;
  const bool presenter_mode = controller.Presentation().PresenterViewMode();
  const auto transition = pres.slides[idx].transition;
  const std::size_t total_anims = CountSlideEntranceAnimations(pres.slides[idx]);

  auto advance_fn = [controller, screen_blank, revealed_steps, total_anims] {
    const int b = screen_blank;
    if (b != 0) { screen_blank = 0; return; }
    const int st = revealed_steps;
    if (static_cast<std::size_t>(st) < total_anims) { revealed_steps = st + 1; return; }
    controller.Presentation().NextSlide();
  };

  View theater = Column {}.With(
      Grow(),
      CrossAlign(CrossAxisAlignment::Stretch),
      Focusable{},
      player_handle,
      PointerCursor((laser_on || cur_ink != 0) ? PointerCursorKind::Crosshair : PointerCursorKind::Hand),
      SlideshowCanvasModifier{shared, UseSlidePaintLabels(), idx, laser_on, cur_ink, cur_blank, cur_steps, cur_ink_v})
      .On<ViewEvents::KeyDown>([controller, laser_enabled, ink_tool, screen_blank, ink_version, strokes_map, idx, advance_fn, media_popup, media_layer](const KeyEvent& ev) {
        switch (ev.key) {
          case Key::Escape:
            if (*media_layer) {
              (void)media_popup.Dismiss(**media_layer);
              media_layer->reset();
              return true;
            }
            if (static_cast<int>(screen_blank) != 0) { screen_blank = 0; return true; }
            controller.Presentation().SetPresenting(false);
            return true;
          case Key::ArrowRight:
          case Key::Space:
          case Key::Enter:
          case Key::PageDown: advance_fn(); return true;
          case Key::ArrowLeft:
          case Key::Backspace:
          case Key::PageUp:
            screen_blank = 0;
            controller.Presentation().PrevSlide();
            return true;
          case Key::L: { const bool cur = laser_enabled; laser_enabled = !cur; ink_tool = 0; return true; }
          case Key::P: { const int cur = ink_tool; ink_tool = (cur == 1 ? 0 : 1); laser_enabled = false; return true; }
          case Key::H: { const int cur = ink_tool; ink_tool = (cur == 2 ? 0 : 2); laser_enabled = false; return true; }
          case Key::E: { strokes_map->erase(idx); const int iv = ink_version; ink_version = iv + 1; return true; }
          case Key::B: { const int cur = screen_blank; screen_blank = (cur == 1 ? 0 : 1); return true; }
          case Key::W: { const int cur = screen_blank; screen_blank = (cur == 2 ? 0 : 2); return true; }
          default: return false;
        }
      });

  auto hud_btn = [](std::string lbl, bool active, bool enabled, Color active_bg, std::function<void()> cb, float w) -> View {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{
          Font::System(11.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Medium),
          enabled ? Color::White() : Color::Rgb(110, 118, 132)}),
    }.With(
        Frame{.width = w, .height = 28.0F},
        MainAlign(MainAxisAlignment::Center),
        CrossAlign(CrossAxisAlignment::Center),
        Background(active ? active_bg : (enabled ? Color::Rgb(42, 48, 60) : Color::Rgb(28, 32, 40))),
        Border(active ? active_bg : Color::Rgb(64, 73, 88), 1.0F),
        CornerRadius(6.0F),
        PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default))
        .OnClick([enabled, cb = std::move(cb)] { if (enabled && cb) cb(); });
  };

  View main_area = std::move(theater);
  if (presenter_mode) {
    const std::string notes_txt = pres.slides[idx].NotesText();
    const bool has_next = (idx + 1 < total);
    View next_preview = has_next
        ? View(Canvas([doc, next_idx = idx + 1, labels = UseSlidePaintLabels()](PaintContext& p, Size sz) {
            if (!doc || !doc->AsPresentation() || next_idx >= doc->AsPresentation()->slides.size()) return;
            PaintSlideContent(labels, p, *doc, doc->AsPresentation()->slides[next_idx], *doc->AsPresentation(),
                              {0.0F, 0.0F, sz.width, sz.height});
          }).With(Frame{.height = 160.0F}, Border(Color::Rgb(64, 73, 88), 1.0F), CornerRadius(6.0F)))
        : View(Row {
            Text(UseString(strings::ppt_end)).Style(TextStyle{Font::System(12.0F), Color::Rgb(148, 163, 184)}),
          }.With(Frame{.height = 120.0F}, MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center),
                 Background(Color::Rgb(24, 29, 39)), CornerRadius(6.0F)));

    const float cur_notes_pt = notes_font_pt;
    View presenter_panel = Column {
      Row {
        Text(UseString(strings::ppt_next_slide))
            .Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Bold), Color::Rgb(148, 163, 184)})
            .With(Grow()),
        Row {
          Text(FormatElapsedMMSS(secs))
              .Style(TextStyle{Font::Monospace(11.0F).WithWeight(FontWeight::SemiBold), Color::Rgb(226, 232, 240)}),
        }.With(Padding(EdgeInsets::Symmetric(7.0F, 2.0F)), Background(Color::Rgb(30, 38, 52)),
               Border(Color::Rgb(56, 68, 88), 1.0F), CornerRadius(4.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([elapsed_sec] { elapsed_sec = 0; }),
      }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
      std::move(next_preview),
      Row {
        Text(UseString(strings::ppt_speaker_notes))
            .Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Bold), Color::Rgb(148, 163, 184)})
            .With(Grow()),
        hud_btn("A-", false, cur_notes_pt > 11.0F, Color::Rgb(42, 48, 60),
                [notes_font_pt, cur_notes_pt] { notes_font_pt = std::max(11.0F, cur_notes_pt - 1.5F); }, 32.0F),
        hud_btn("A+", false, cur_notes_pt < 24.0F, Color::Rgb(42, 48, 60),
                [notes_font_pt, cur_notes_pt] { notes_font_pt = std::min(24.0F, cur_notes_pt + 1.5F); }, 32.0F),
      }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
      ScrollView(
          Column {
            Text(notes_txt.empty() ? UseString(strings::ppt_no_notes) : notes_txt)
                .Style(TextStyle{Font::System(cur_notes_pt),
                                 notes_txt.empty() ? Color::Rgb(120, 132, 150) : Color::Rgb(236, 240, 248)}),
          }.With(Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch)))
          .ScrollAxis(Axis::Vertical)
          .With(Grow(), Background(Color::Rgb(22, 27, 36)), Border(Color::Rgb(54, 62, 78), 1.0F), CornerRadius(6.0F)),
    }.With(Frame{.width = 330.0F}, Spacing(10.0F), Padding(14.0F), Background(Color::Rgb(16, 20, 28)),
           Border(Color::Rgb(42, 49, 64), 1.0F), CrossAlign(CrossAxisAlignment::Stretch));

    main_area = Row {
      std::move(main_area),
      std::move(presenter_panel),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }

  View hud_bar = compact_slideshow
      ? View(Row {
          Spacer(),
          Row {
            hud_btn(UseString(strings::btn_prev), false, idx > 0, Color::Rgb(42, 48, 60),
                    [controller] { controller.Presentation().PrevSlide(); }, 62.0F),
            Text(std::to_string(idx + 1) + " / " + std::to_string(total))
                .Style(TextStyle{Font::Monospace(11.5F).WithWeight(FontWeight::SemiBold), Color::Rgb(236, 240, 248)})
                .With(Padding(EdgeInsets::Symmetric(6.0F, 0.0F))),
            hud_btn(UseString(strings::btn_next), false,
                    (idx + 1 < total) || (static_cast<std::size_t>(cur_steps) < total_anims),
                    Color::Rgb(42, 48, 60), advance_fn, 62.0F),
            hud_btn(UseString(strings::btn_exit_show), true, true, Color::Rgb(210, 71, 38),
                    [controller] { controller.Presentation().SetPresenting(false); }, 72.0F),
          }.Key("office.slideshow.hud.compact")
              .With(
                  Spacing(6.0F),
                  Padding(EdgeInsets::Symmetric(10.0F, 8.0F)),
                  Background(Color::Rgb(20, 24, 32, 0.92F)),
                  Border(Color::Rgb(58, 66, 82), 1.0F),
                  CornerRadius(10.0F),
                  CrossAlign(CrossAxisAlignment::Center)),
          Spacer(),
        }.With(
            Padding(EdgeInsets::Symmetric(10.0F, 8.0F)),
            SafeAreaPadding{.top = false, .right = false, .bottom = true, .left = false},
            Background(Color::Rgb(12, 15, 20))))
      : View(Row {
          Spacer(),
          Row {
            hud_btn(UseString(strings::btn_prev), false, idx > 0, Color::Rgb(42, 48, 60),
                    [controller] { controller.Presentation().PrevSlide(); }, 62.0F),
            Text(std::to_string(idx + 1) + " / " + std::to_string(total))
                .Style(TextStyle{Font::Monospace(11.5F).WithWeight(FontWeight::SemiBold), Color::Rgb(236, 240, 248)})
                .With(Padding(EdgeInsets::Symmetric(4.0F, 0.0F))),
            hud_btn(UseString(strings::btn_next), false, (idx + 1 < total) || (static_cast<std::size_t>(cur_steps) < total_anims),
                    Color::Rgb(42, 48, 60), advance_fn, 62.0F),
            Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(Color::Rgb(62, 70, 84))),
            Text(FormatElapsedMMSS(secs))
                .Style(TextStyle{Font::Monospace(11.5F), Color::Rgb(176, 188, 206)})
                .With(Padding(EdgeInsets::Symmetric(4.0F, 0.0F))),
            hud_btn(UseString(strings::btn_laser) + " (L)", laser_on, true, Color::Rgb(220, 38, 38),
                    [laser_enabled, ink_tool] { const bool c = laser_enabled; laser_enabled = !c; ink_tool = 0; }, 80.0F),
            hud_btn(UseString(strings::ppt_pen), cur_ink == 1, true, Color::Rgb(220, 38, 38),
                    [ink_tool, laser_enabled] { const int c = ink_tool; ink_tool = (c == 1 ? 0 : 1); laser_enabled = false; }, 64.0F),
            hud_btn(UseString(strings::ppt_highlight), cur_ink == 2, true, Color::Rgb(202, 138, 4),
                    [ink_tool, laser_enabled] { const int c = ink_tool; ink_tool = (c == 2 ? 0 : 2); laser_enabled = false; }, 88.0F),
            hud_btn(UseString(strings::ppt_clear), false, true, Color::Rgb(71, 85, 105),
                    [strokes_map, idx, ink_version] { strokes_map->erase(idx); const int iv = ink_version; ink_version = iv + 1; }, 68.0F),
            hud_btn(UseString(strings::ppt_blank), cur_blank != 0, true, Color::Rgb(71, 85, 105),
                    [screen_blank] { const int c = screen_blank; screen_blank = (c + 1) % 3; }, 44.0F),
            hud_btn(UseString(strings::ppt_presenter), presenter_mode, true, Color::Rgb(37, 99, 235),
                    [controller, presenter_mode] { controller.Presentation().SetPresenterViewMode(!presenter_mode); }, 78.0F),
            (transition != SlideTransitionEffect::None)
                ? View(Text(SlideTransitionLabel(transition))
                           .Style(TextStyle{Font::System(10.0F), Color::Rgb(165, 180, 200)})
                           .With(Padding(EdgeInsets::Symmetric(6.0F, 2.0F)),
                                 Background(Color::Rgb(34, 40, 52)), CornerRadius(4.0F)))
                : View(Column {}.With(Frame{.width = 1.0F})),
            (!static_cast<std::string>(bg_audio_title).empty())
                ? hud_btn(std::string(static_cast<bool>(bg_audio_muted) ? "\xF0\x9F\x94\x87 " : "\xE2\x99\xAB ") +
                              static_cast<std::string>(bg_audio_title),
                          !static_cast<bool>(bg_audio_muted), true, Color::Rgb(79, 70, 229),
                          [bg_audio_muted] { const bool m = bg_audio_muted; bg_audio_muted = !m; }, 132.0F)
                : View(Column {}.With(Frame{.width = 1.0F})),
            hud_btn(UseString(strings::btn_exit_show) + " (Esc)", true, true, Color::Rgb(210, 71, 38),
                    [controller] { controller.Presentation().SetPresenting(false); }, 96.0F),
          }.With(
              Spacing(6.0F),
              Padding(EdgeInsets::Symmetric(10.0F, 8.0F)),
              Background(Color::Rgb(20, 24, 32, 0.92F)),
              Border(Color::Rgb(58, 66, 82), 1.0F),
              CornerRadius(10.0F),
              Shadow{.color = Color::Rgb(0, 0, 0, 0.36F), .blur_radius = 14.0F},
              CrossAlign(CrossAxisAlignment::Center)),
          Spacer(),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 10.0F)), Background(Color::Rgb(12, 15, 20))));

  return Column {
    std::move(main_area),
    std::move(hud_bar),
  }.With(Grow(), Background(Color::Rgb(12, 15, 20)), CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace huxerui::office::internal
