#include "render/para_layout.h"
#include "view/view_chrome.h"
#include "controller/controller_access.h"
#include "render/paint.h"
#include "core/text_util.h"
#include "core/comments.h"
#include "core/document_text.h"

#include <huxerui/huxerui.h>
#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <sstream>
#include <unordered_set>

namespace huxerui::office::internal {

namespace strings = huxerui_office::strings;
#define Tr(k) UseString(k)

[[huxerui::composable]]
View TableGridPickerBody(PopupContext ctx, OfficePalette pal,
                         std::function<void(std::size_t, std::size_t)> on_select) {
  auto hover_r = UseState<std::size_t>(3);
  auto hover_c = UseState<std::size_t>(3);
  const std::size_t hr = hover_r;
  const std::size_t hc = hover_c;

  Views rows;
  rows.Add(
      Text(std::to_string(hr) + " x " + std::to_string(hc) + " " + Tr(strings::btn_table))
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink}));

  for (std::size_t r = 1; r <= 6; ++r) {
    Views cols;
    for (std::size_t c = 1; c <= 6; ++c) {
      const bool lit = (r <= hr && c <= hc);
      cols.Add(
          Column {}.With(
              Frame{.width = 21.0F, .height = 21.0F},
              Background(lit ? pal.accent_soft : pal.surface),
              Border(lit ? pal.accent : pal.border_strong, lit ? 1.5F : 0.85F),
              CornerRadius(2.0F),
              PointerCursor(PointerCursorKind::Hand))
              .On<ViewEvents::Hover>([hover_r, hover_c, r, c](const HoverEvent& ev) {
                if (ev.type == HoverEventType::Enter || ev.type == HoverEventType::Move) {
                  hover_r = r;
                  hover_c = c;
                }
              })
              .OnClick([ctx, on_select, r, c] {
                on_select(r, c);
                ctx.Dismiss();
              }));
    }
    rows.Add(Row { std::move(cols) }.With(Spacing(3.0F)));
  }

  return OfficePopoverShell(
      Column { std::move(rows) }.With(Spacing(4.0F), Padding(5.0F), CrossAlign(CrossAxisAlignment::Start)),
      166.0F, pal);
}

[[huxerui::composable]]
View HyperlinkPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                          std::string init_url, std::string init_label) {
  auto url_val = UseState(TextEditingValue::FromText(init_url));
  auto label_val = UseState(TextEditingValue::FromText(init_label));
  auto theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 26.0F);
  return Column {
    Text(Tr(strings::link_title))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(theme,
          TextField(url_val)
              .Placeholder(Tr(strings::link_url_placeholder))
              .OnChanged([url_val](const TextEditingValue& v) { url_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Theme(theme,
          TextField(label_val)
              .Placeholder(Tr(strings::link_label_placeholder))
              .OnChanged([label_val](const TextEditingValue& v) { label_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      MiniToggle(Tr(strings::link_remove), pal, false, !init_url.empty(), FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None,
                 [controller, ctx] {
                   controller.Word().SetSelectionHyperlink("");
                   ctx.Dismiss();
                 }, 82.0F),
      Spacer(),
      MiniToggle(Tr(strings::link_apply), pal, true, true, FontWeight::SemiBold,
                 FontSlant::Normal, TextDecoration::None,
                 [controller, url_val, label_val, ctx] {
                   if (!url_val->text.empty()) {
                     controller.Word().SetSelectionHyperlink(url_val->text, label_val->text);
                   }
                   ctx.Dismiss();
                 }, 74.0F),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(8.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

namespace {

double ParseDoubleSafe(std::string_view s, double fallback) {
  std::string t(s);
  try {
    std::size_t idx = 0;
    const double v = std::stod(t, &idx);
    if (idx > 0 && std::isfinite(v)) return v;
  } catch (...) {
  }
  return fallback;
}

std::string FormatPtInput(double v) {
  char buf[32];
  if (std::fabs(v - std::round(v)) < 0.05) {
    std::snprintf(buf, sizeof(buf), "%.0f", v);
  } else {
    std::snprintf(buf, sizeof(buf), "%.2f", v);
  }
  return buf;
}

} // namespace

[[huxerui::composable]]
View ParagraphSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  ParagraphAlign init_align = ParagraphAlign::Left;
  int init_outline = 0;
  double init_left = 0.0;
  double init_right = 0.0;
  int init_special = 0; // 0 = None, 1 = First Line, 2 = Hanging
  double init_special_val = 24.0;
  double init_before = 0.0;
  double init_after = 0.0;
  double init_ls = 1.15;
  std::string init_shading;
  bool init_pbb = false;
  bool init_kn = false;
  bool init_kl = false;
  bool init_wc = true;
  std::string init_tabs;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWord()) {
    const std::size_t sb = controller.Word().SelectedBlockIndex();
    if (sb < d->AsWord()->blocks.size() && d->AsWord()->blocks[sb].kind == BlockKind::Paragraph) {
      const auto& p = d->AsWord()->blocks[sb].paragraph;
      init_align = (p.align == ParagraphAlign::Default) ? ParagraphAlign::Left : p.align;
      init_outline = static_cast<int>(std::min<std::uint32_t>(p.heading_level, 3U));
      init_left = p.indent_left_pt;
      init_right = p.indent_right_pt;
      if (p.first_line_indent_pt > 0.1) {
        init_special = 1;
        init_special_val = p.first_line_indent_pt;
      } else if (p.first_line_indent_pt < -0.1) {
        init_special = 2;
        init_special_val = -p.first_line_indent_pt;
      }
      init_before = p.space_before_pt;
      init_after = p.space_after_pt;
      init_ls = p.line_spacing;
      init_shading = p.shading_rgb;
      init_pbb = p.page_break_before;
      init_kn = p.keep_with_next;
      init_kl = p.keep_lines_together;
      init_wc = p.widow_control;
      init_tabs = FormatTabStopList(p.tab_stops);
    }
  }

  auto dlg_tab = UseState<int>(0);
  auto align_st = UseState<int>(static_cast<int>(init_align));
  auto outline_st = UseState<int>(int{init_outline});
  auto left_val = UseState(TextEditingValue::FromText(FormatPtInput(init_left)));
  auto right_val = UseState(TextEditingValue::FromText(FormatPtInput(init_right)));
  auto special_st = UseState<int>(int{init_special});
  auto special_val = UseState(TextEditingValue::FromText(FormatPtInput(init_special_val)));
  auto before_val = UseState(TextEditingValue::FromText(FormatPtInput(init_before)));
  auto after_val = UseState(TextEditingValue::FromText(FormatPtInput(init_after)));
  auto ls_val = UseState(TextEditingValue::FromText(FormatPtInput(init_ls)));
  auto shading_st = UseState(std::string{init_shading});
  auto pbb_st = UseState<bool>(bool{init_pbb});
  auto kn_st = UseState<bool>(bool{init_kn});
  auto kl_st = UseState<bool>(bool{init_kl});
  auto wc_st = UseState<bool>(bool{init_wc});
  auto tabs_val = UseState(TextEditingValue::FromText(init_tabs));

  const int cur_tab = dlg_tab;
  const ParagraphAlign cur_align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
  const int cur_outline = outline_st;
  const int cur_special = special_st;
  const std::string cur_shading = shading_st;
  const bool cur_pbb = pbb_st;
  const bool cur_kn = kn_st;
  const bool cur_kl = kl_st;
  const bool cur_wc = wc_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  auto step_num_row = [&](std::string label, State<TextEditingValue> st, double step, double lo, double hi) {
    return Row {
      Text(std::move(label))
          .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
          .With(Grow()),
      MiniToggle("-", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [st, step, lo, hi] {
                   const double v = std::clamp(ParseDoubleSafe(st->text, 0.0) - step, lo, hi);
                   st = TextEditingValue::FromText(FormatPtInput(v));
                 }, 22.0F),
      Theme(input_theme,
            TextField(st)
                .OnChanged([st](const TextEditingValue& v) { st = v; })
                .With(Frame{.width = 64.0F})),
      MiniToggle("+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [st, step, lo, hi] {
                   const double v = std::clamp(ParseDoubleSafe(st->text, 0.0) + step, lo, hi);
                   st = TextEditingValue::FromText(FormatPtInput(v));
                 }, 22.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  auto check_row = [&](std::string label, bool active, std::function<void()> on_toggle) {
    return Row {
      Row {
        active ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
               : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
      }.With(
          Frame{.width = 16.0F, .height = 16.0F},
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(active ? pal.accent : pal.surface),
          Border(active ? pal.accent : pal.border_strong, 1.0F),
          CornerRadius(3.0F)),
      Text(std::move(label)).Style(TextStyle{Font::System(11.5F), pal.ink}),
    }.With(
        Spacing(7.0F),
        Padding(EdgeInsets::Symmetric(2.0F, 4.0F)),
        CrossAlign(CrossAxisAlignment::Center),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick(std::move(on_toggle));
  };

  const double pv_left = std::clamp(ParseDoubleSafe(left_val->text, 0.0), 0.0, 240.0);
  const double pv_right = std::clamp(ParseDoubleSafe(right_val->text, 0.0), 0.0, 240.0);
  const double pv_spv = std::clamp(ParseDoubleSafe(special_val->text, 24.0), 0.0, 120.0);
  const double pv_first = (cur_special == 1) ? pv_spv : ((cur_special == 2) ? -pv_spv : 0.0);
  const double pv_before = std::clamp(ParseDoubleSafe(before_val->text, 0.0), 0.0, 144.0);
  const double pv_after = std::clamp(ParseDoubleSafe(after_val->text, 0.0), 0.0, 144.0);
  const double pv_ls = std::clamp(ParseDoubleSafe(ls_val->text, 1.15), 0.8, 4.0);

  Views body;
  body.Add(Text(Tr(strings::dlg_para_title))
               .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}));
  body.Add(
      Row {
        MiniToggle(Tr(strings::dlg_para_tab_indent), pal, cur_tab == 0, true, FontWeight::SemiBold,
                   FontSlant::Normal, TextDecoration::None, [dlg_tab] { dlg_tab = 0; }, 126.0F),
        MiniToggle(Tr(strings::dlg_para_tab_breaks), pal, cur_tab == 1, true, FontWeight::SemiBold,
                   FontSlant::Normal, TextDecoration::None, [dlg_tab] { dlg_tab = 1; }, 126.0F),
      }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));
  body.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));

  if (cur_tab == 0) {
    body.Add(
        Row {
          Text(Tr(strings::dlg_para_align))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          MiniIconToggle(IconKind::AlignLeft, pal, cur_align == ParagraphAlign::Left, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Left); }, 28.0F),
          MiniIconToggle(IconKind::AlignCenter, pal, cur_align == ParagraphAlign::Center, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Center); }, 28.0F),
          MiniIconToggle(IconKind::AlignRight, pal, cur_align == ParagraphAlign::Right, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Right); }, 28.0F),
          MiniIconToggle(IconKind::AlignJustify, pal, cur_align == ParagraphAlign::Justify, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Justify); }, 28.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));

    body.Add(
        Row {
          Text(Tr(strings::dlg_para_outline))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          MiniToggle(Tr(strings::dlg_para_outline_body), pal, cur_outline == 0, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [outline_st] { outline_st = 0; }, 44.0F),
          MiniToggle("H1", pal, cur_outline == 1, true, FontWeight::SemiBold, FontSlant::Normal,
                     TextDecoration::None, [outline_st] { outline_st = 1; }, 30.0F),
          MiniToggle("H2", pal, cur_outline == 2, true, FontWeight::SemiBold, FontSlant::Normal,
                     TextDecoration::None, [outline_st] { outline_st = 2; }, 30.0F),
          MiniToggle("H3", pal, cur_outline == 3, true, FontWeight::SemiBold, FontSlant::Normal,
                     TextDecoration::None, [outline_st] { outline_st = 3; }, 30.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

    body.Add(step_num_row(Tr(strings::dlg_para_indent_left), left_val, 6.0, 0.0, 240.0));
    body.Add(step_num_row(Tr(strings::dlg_para_indent_right), right_val, 6.0, 0.0, 240.0));

    body.Add(
        Row {
          Text(Tr(strings::dlg_para_special))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          MiniToggle(Tr(strings::dlg_para_special_none), pal, cur_special == 0, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [special_st] { special_st = 0; }, 44.0F),
          MiniToggle(Tr(strings::dlg_para_special_first), pal, cur_special == 1, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [special_st] { special_st = 1; }, 64.0F),
          MiniToggle(Tr(strings::dlg_para_special_hanging), pal, cur_special == 2, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [special_st] { special_st = 2; }, 64.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
    if (cur_special != 0) {
      body.Add(step_num_row(Tr(strings::dlg_para_special_by), special_val, 6.0, 0.0, 120.0));
    }

    body.Add(step_num_row(Tr(strings::dlg_para_space_before), before_val, 3.0, 0.0, 144.0));
    body.Add(step_num_row(Tr(strings::dlg_para_space_after), after_val, 3.0, 0.0, 144.0));
    body.Add(step_num_row(Tr(strings::dlg_para_line_spacing), ls_val, 0.15, 0.8, 4.0));
    body.Add(
        Row {
          Spacer(),
          MiniToggle("1.0", pal, std::fabs(pv_ls - 1.0) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("1"); }, 36.0F),
          MiniToggle("1.15", pal, std::fabs(pv_ls - 1.15) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("1.15"); }, 40.0F),
          MiniToggle("1.5", pal, std::fabs(pv_ls - 1.5) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("1.5"); }, 36.0F),
          MiniToggle("2.0", pal, std::fabs(pv_ls - 2.0) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("2"); }, 36.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

    Views swatches;
    for (const char* hex : {"", "E8F0FE", "E6F4EA", "FEF7E0", "FCE8E6", "F3E8FD", "F1F3F4"}) {
      const bool clear = (hex[0] == '\0');
      const bool sel = (cur_shading == hex);
      swatches.Add(
          Column {}.With(
              Frame{.width = 16.0F, .height = 16.0F},
              Background(clear ? Color::White() : ParseHexColor(hex, pal.accent_soft)),
              Border(sel ? pal.accent : (clear ? pal.danger : pal.border_strong), sel ? 2.0F : 1.0F),
              CornerRadius(3.0F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([shading_st, h = std::string(hex)] { shading_st = h; }));
    }
    body.Add(
        Row {
          Text(Tr(strings::dlg_para_shading))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          Row { std::move(swatches) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));

    // Live visual paragraph preview box
    body.Add(Text(Tr(strings::dlg_para_preview)).Style(TextStyle{Font::System(10.5F), pal.ink_muted}));
    body.Add(
        Canvas([pal, cur_align, pv_left, pv_right, pv_first, pv_before, pv_after, pv_ls, cur_shading](PaintContext& p, Size s) {
          p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::White(), CornerRadii{4.0F});
          p.DrawBorder({0.0F, 0.0F, s.width, s.height}, pal.hairline, StrokeStyle{.width = 1.0F}, CornerRadii{4.0F});
          const float pad = 10.0F;
          const float usable = std::max(40.0F, s.width - pad * 2.0F);
          const Color ctx_line = Color::Rgb(210, 216, 224);
          // Context line above
          p.DrawRect({pad, 6.0F, usable * 0.85F, 3.0F}, ctx_line, CornerRadii{1.5F});
          const float li = std::min(usable * 0.45F, static_cast<float>(pv_left) * 0.35F);
          const float ri = std::min(usable * 0.45F, static_cast<float>(pv_right) * 0.35F);
          const float fl = std::clamp(static_cast<float>(pv_first) * 0.35F, -li, usable * 0.35F);
          const float top_y = 14.0F + std::min(12.0F, static_cast<float>(pv_before) * 0.25F);
          const float line_step = std::clamp(static_cast<float>(pv_ls) * 6.5F, 5.5F, 14.0F);
          const float blk_h = line_step * 2.0F + 6.0F;
          if (!cur_shading.empty()) {
            p.DrawRect({pad + li - 2.0F, top_y - 2.0F, std::max(16.0F, usable - li - ri + 4.0F), blk_h + 2.0F},
                       ParseHexColor(cur_shading, pal.accent_soft), CornerRadii{2.0F});
          }
          const float fracs[3] = {0.96F, 0.92F, 0.62F};
          for (int i = 0; i < 3; ++i) {
            const float x0 = pad + li + ((i == 0) ? fl : 0.0F);
            const float avail_w = std::max(16.0F, (pad + usable - ri) - x0);
            const float lw = (cur_align == ParagraphAlign::Justify && i < 2) ? avail_w : (avail_w * fracs[i]);
            float lx = x0;
            if (cur_align == ParagraphAlign::Center) lx = x0 + (avail_w - lw) * 0.5F;
            else if (cur_align == ParagraphAlign::Right) lx = x0 + (avail_w - lw);
            const float ly = top_y + static_cast<float>(i) * line_step;
            if (ly + 3.5F < s.height - 8.0F) {
              p.DrawRect({lx, ly, lw, 3.2F}, pal.accent, CornerRadii{1.5F});
            }
          }
          // Context line below
          const float bot_y = std::min(s.height - 7.0F, top_y + line_step * 2.0F + 7.0F + std::min(10.0F, static_cast<float>(pv_after) * 0.25F));
          p.DrawRect({pad, bot_y, usable * 0.78F, 3.0F}, ctx_line, CornerRadii{1.5F});
        }).With(Frame{.height = 64.0F}, CrossAlign(CrossAxisAlignment::Stretch)));
  } else {
    body.Add(check_row(Tr(strings::dlg_para_widow), cur_wc, [wc_st, cur_wc] { wc_st = !cur_wc; }));
    body.Add(check_row(Tr(strings::dlg_para_keep_next), cur_kn, [kn_st, cur_kn] { kn_st = !cur_kn; }));
    body.Add(check_row(Tr(strings::dlg_para_keep_lines), cur_kl, [kl_st, cur_kl] { kl_st = !cur_kl; }));
    body.Add(check_row(Tr(strings::dlg_para_page_break_before), cur_pbb, [pbb_st, cur_pbb] { pbb_st = !cur_pbb; }));
    body.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
    body.Add(Text(Tr(strings::dlg_para_tabs)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}));
    body.Add(Theme(input_theme,
                   TextField(tabs_val)
                       .Placeholder("72L, 216C, 432R")
                       .OnChanged([tabs_val](const TextEditingValue& v) { tabs_val = v; })
                       .With(CrossAlign(CrossAxisAlignment::Stretch))));
  }

  body.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
  body.Add(
      Row {
        MiniToggle(Tr(strings::dlg_para_reset), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                   TextDecoration::None,
                   [align_st, outline_st, left_val, right_val, special_st, special_val,
                    before_val, after_val, ls_val, shading_st, pbb_st, kn_st, kl_st, wc_st, tabs_val] {
                     align_st = static_cast<int>(ParagraphAlign::Left);
                     tabs_val = TextEditingValue::FromText("");
                     outline_st = 0;
                     left_val = TextEditingValue::FromText("0");
                     right_val = TextEditingValue::FromText("0");
                     special_st = 0;
                     special_val = TextEditingValue::FromText("24");
                     before_val = TextEditingValue::FromText("0");
                     after_val = TextEditingValue::FromText("0");
                     ls_val = TextEditingValue::FromText("1.15");
                     shading_st = std::string{};
                     pbb_st = false;
                     kn_st = false;
                     kl_st = false;
                     wc_st = true;
                   }, 54.0F),
        Spacer(),
        MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                   TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
        Row {
          Text(Tr(strings::link_apply))
              .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(
            Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
            Background(pal.accent),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, align_st, outline_st, left_val, right_val, special_st, special_val,
                      before_val, after_val, ls_val, shading_st, pbb_st, kn_st, kl_st, wc_st, tabs_val, ctx] {
              ParagraphSettings s;
              s.tab_stops = ParseTabStopList(tabs_val->text);
              s.align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
              s.outline_level = static_cast<std::uint32_t>(std::max(0, static_cast<int>(outline_st)));
              s.indent_left_pt = ParseDoubleSafe(left_val->text, 0.0);
              s.indent_right_pt = ParseDoubleSafe(right_val->text, 0.0);
              const int sp_mode = special_st;
              const double sp_v = std::max(0.0, ParseDoubleSafe(special_val->text, 24.0));
              s.first_line_indent_pt = (sp_mode == 1) ? sp_v : ((sp_mode == 2) ? -sp_v : 0.0);
              s.space_before_pt = ParseDoubleSafe(before_val->text, 0.0);
              s.space_after_pt = ParseDoubleSafe(after_val->text, 0.0);
              s.line_spacing = ParseDoubleSafe(ls_val->text, 1.15);
              s.shading_rgb = static_cast<std::string>(shading_st);
              s.page_break_before = static_cast<bool>(pbb_st);
              s.keep_with_next = static_cast<bool>(kn_st);
              s.keep_lines_together = static_cast<bool>(kl_st);
              s.widow_control = static_cast<bool>(wc_st);
              controller.Word().ApplyParagraphSettings(s);
              ctx.Dismiss();
            }),
      }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 2.0F}), CrossAlign(CrossAxisAlignment::Center)));

  return ScrollView(Column { std::move(body) }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .ScrollAxis(Axis::Vertical)
      .With(Frame{.max_height = 460.0F}, ScrollBar());
}

[[huxerui::composable]]
View ChartDataPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                          std::size_t block_index) {
  std::string init_title = Tr(strings::doc_quarterly);
  ChartKind init_kind = ChartKind::Bar;
  std::string init_cats = "Q1, Q2, Q3, Q4";
  std::string init_vals = "42, 68, 59, 94";
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Chart) {
    const auto& ch = d->AsWord()->blocks[block_index].chart;
    init_title = ch.title;
    init_kind = ch.kind;
    init_cats.clear();
    for (std::size_t i = 0; i < ch.categories.size(); ++i) {
      if (i > 0) init_cats += ", ";
      init_cats += ch.categories[i];
    }
    init_vals.clear();
    for (std::size_t i = 0; i < ch.values.size(); ++i) {
      if (i > 0) init_vals += ", ";
      init_vals += FormatPtInput(ch.values[i]);
    }
  }

  auto title_val = UseState(TextEditingValue::FromText(init_title));
  auto kind_st = UseState(init_kind);
  auto cats_val = UseState(TextEditingValue::FromText(init_cats));
  auto vals_val = UseState(TextEditingValue::FromText(init_vals));
  const ChartKind cur_kind = kind_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 26.0F);

  return Column {
    Text(Tr(strings::dlg_chart_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      MiniToggle(Tr(strings::btn_bar_chart), pal, cur_kind == ChartKind::Bar, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Bar; }, 82.0F),
      MiniToggle(Tr(strings::btn_line_chart), pal, cur_kind == ChartKind::Line, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Line; }, 82.0F),
      MiniToggle(Tr(strings::btn_pie_chart), pal, cur_kind == ChartKind::Pie, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Pie; }, 82.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      MiniToggle(Tr(strings::btn_area_chart), pal, cur_kind == ChartKind::Area, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Area; }, 82.0F),
      MiniToggle(Tr(strings::btn_scatter_chart), pal, cur_kind == ChartKind::Scatter, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Scatter; }, 82.0F),
      MiniToggle(Tr(strings::btn_combo_chart), pal, cur_kind == ChartKind::Combo, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Combo; }, 82.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_chart_name)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(title_val)
              .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_chart_cats)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(cats_val)
              .OnChanged([cats_val](const TextEditingValue& v) { cats_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_chart_vals)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(vals_val)
              .OnChanged([vals_val](const TextEditingValue& v) { vals_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, title_val, kind_st, cats_val, vals_val, ctx] {
            std::vector<std::string> cats;
            {
              std::stringstream ss(cats_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                const std::size_t b = tok.find_last_not_of(" \t");
                if (a != std::string::npos) cats.push_back(tok.substr(a, b - a + 1));
              }
            }
            std::vector<double> vals;
            {
              std::stringstream ss(vals_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                if (a != std::string::npos) vals.push_back(ParseDoubleSafe(tok.substr(a), 0.0));
              }
            }
            if (!cats.empty() && !vals.empty()) {
              const ChartKind k = kind_st;
              controller.Word().EditChartBlockData(block_index, title_val->text, k, std::move(cats), std::move(vals));
            }
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View SheetChartPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                           std::size_t chart_index) {
  std::string init_title = Tr(strings::btn_chart);
  ChartKind init_kind = ChartKind::Bar;
  std::string init_range = "A2:B6";
  std::string init_cats = Tr(strings::doc_apac) + ", " + Tr(strings::doc_emea) + ", " + Tr(strings::doc_americas);
  std::string init_vals = "156000, 112000, 248500";
  double init_w = 340.0;
  double init_h = 210.0;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
    const std::size_t si = controller.Spreadsheet().ActiveSheetIndex();
    if (si < d->AsWorkbook()->sheets.size()) {
      const auto& charts = d->AsWorkbook()->sheets[si].charts;
      if (chart_index < charts.size()) {
        const auto& ch = charts[chart_index];
        init_title = ch.title;
        init_kind = ch.kind;
        init_range = ch.source_range;
        init_w = ch.width_pt;
        init_h = ch.height_pt;
        init_cats.clear();
        for (std::size_t i = 0; i < ch.categories.size(); ++i) {
          if (i > 0) init_cats += ", ";
          init_cats += ch.categories[i];
        }
        init_vals.clear();
        for (std::size_t i = 0; i < ch.values.size(); ++i) {
          if (i > 0) init_vals += ", ";
          init_vals += FormatPtInput(ch.values[i]);
        }
      }
    }
  }

  auto title_val = UseState(TextEditingValue::FromText(init_title));
  auto kind_st = UseState<int>(static_cast<int>(init_kind));
  auto range_val = UseState(TextEditingValue::FromText(init_range));
  auto cats_val = UseState(TextEditingValue::FromText(init_cats));
  auto vals_val = UseState(TextEditingValue::FromText(init_vals));
  auto w_val = UseState(TextEditingValue::FromText(FormatPtInput(init_w)));
  auto h_val = UseState(TextEditingValue::FromText(FormatPtInput(init_h)));
  const ChartKind cur_kind = static_cast<ChartKind>(static_cast<int>(kind_st));
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  return Column {
    Text(Tr(strings::dlg_sheet_chart_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      MiniToggle(Tr(strings::btn_bar_chart), pal, cur_kind == ChartKind::Bar, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Bar); }, 88.0F),
      MiniToggle(Tr(strings::btn_line_chart), pal, cur_kind == ChartKind::Line, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Line); }, 88.0F),
      MiniToggle(Tr(strings::btn_pie_chart), pal, cur_kind == ChartKind::Pie, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Pie); }, 88.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      MiniToggle(Tr(strings::btn_area_chart), pal, cur_kind == ChartKind::Area, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Area); }, 88.0F),
      MiniToggle(Tr(strings::btn_scatter_chart), pal, cur_kind == ChartKind::Scatter, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Scatter); }, 88.0F),
      MiniToggle(Tr(strings::btn_combo_chart), pal, cur_kind == ChartKind::Combo, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Combo); }, 88.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_chart_name)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(title_val)
              .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_sheet_chart_range)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      Theme(input_theme,
            TextField(range_val)
                .OnChanged([range_val](const TextEditingValue& v) { range_val = v; })
                .With(Grow())),
      MiniToggle(Tr(strings::btn_load_range), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                 TextDecoration::None, [controller, chart_index, range_val, cats_val, vals_val] {
                   if (controller.Spreadsheet().RefreshSheetChartFromRange(chart_index, range_val->text)) {
                     if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
                       const std::size_t si = controller.Spreadsheet().ActiveSheetIndex();
                       if (si < d->AsWorkbook()->sheets.size() &&
                           chart_index < d->AsWorkbook()->sheets[si].charts.size()) {
                         const auto& ch = d->AsWorkbook()->sheets[si].charts[chart_index];
                         std::string c_s;
                         for (std::size_t i = 0; i < ch.categories.size(); ++i) {
                           if (i > 0) c_s += ", ";
                           c_s += ch.categories[i];
                         }
                         std::string v_s;
                         for (std::size_t i = 0; i < ch.values.size(); ++i) {
                           if (i > 0) v_s += ", ";
                           v_s += FormatPtInput(ch.values[i]);
                         }
                         cats_val = TextEditingValue::FromText(c_s);
                         vals_val = TextEditingValue::FromText(v_s);
                       }
                     }
                   }
                 }, 72.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_chart_cats)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(cats_val)
              .OnChanged([cats_val](const TextEditingValue& v) { cats_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_chart_vals)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(vals_val)
              .OnChanged([vals_val](const TextEditingValue& v) { vals_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      Text(Tr(strings::dlg_sheet_chart_size))
          .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
          .With(Grow()),
      Theme(input_theme,
            TextField(w_val)
                .OnChanged([w_val](const TextEditingValue& v) { w_val = v; })
                .With(Frame{.width = 62.0F})),
      Text("x").Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
      Theme(input_theme,
            TextField(h_val)
                .OnChanged([h_val](const TextEditingValue& v) { h_val = v; })
                .With(Frame{.width = 62.0F})),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, chart_index, title_val, kind_st, range_val, cats_val, vals_val, w_val, h_val, ctx] {
            std::vector<std::string> cats;
            {
              std::stringstream ss(cats_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                const std::size_t b = tok.find_last_not_of(" \t");
                if (a != std::string::npos) cats.push_back(tok.substr(a, b - a + 1));
              }
            }
            std::vector<double> vals;
            {
              std::stringstream ss(vals_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                if (a != std::string::npos) vals.push_back(ParseDoubleSafe(tok.substr(a), 0.0));
              }
            }
            const ChartKind k = static_cast<ChartKind>(static_cast<int>(kind_st));
            controller.Spreadsheet().EditSheetChart(chart_index, title_val->text, k, range_val->text, std::move(cats), std::move(vals));
            controller.Spreadsheet().ResizeSheetChart(chart_index, ParseDoubleSafe(w_val->text, 340.0), ParseDoubleSafe(h_val->text, 210.0));
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View ImagePropsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                           std::size_t block_index) {
  std::string init_cap;
  double init_w = 80.0;
  ImageWrapMode init_wrap = ImageWrapMode::Inline;
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Image) {
    const auto& blk = d->AsWord()->blocks[block_index];
    init_cap = blk.image_caption;
    init_w = blk.image_width_percent;
    init_wrap = blk.image_wrap;
  }

  auto cap_val = UseState(TextEditingValue::FromText(init_cap));
  auto width_val = UseState(TextEditingValue::FromText(FormatPtInput(init_w)));
  auto wrap_st = UseState(init_wrap);
  const ImageWrapMode cur_wrap = wrap_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 26.0F);

  auto wrap_btn = [&](std::string label, ImageWrapMode mode) {
    return Row {
      Text(std::move(label))
          .Style(TextStyle{Font::System(11.5F).WithWeight(cur_wrap == mode ? FontWeight::SemiBold : FontWeight::Regular),
                           cur_wrap == mode ? pal.accent_ink : pal.ink})
          .With(Grow()),
      cur_wrap == mode ? OfficeIcon(IconKind::Check, pal.accent, 13.0F)
                       : View(Column {}.With(Frame{.width = 13.0F})),
    }.With(
        Padding(EdgeInsets::Symmetric(8.0F, 5.0F)),
        Background(cur_wrap == mode ? pal.accent_soft : Color::Transparent()),
        CornerRadius(4.0F),
        CrossAlign(CrossAxisAlignment::Center),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([wrap_st, mode] { wrap_st = mode; });
  };

  return Column {
    Text(Tr(strings::dlg_image_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Text(Tr(strings::dlg_image_caption)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(cap_val)
              .OnChanged([cap_val](const TextEditingValue& v) { cap_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      Text(Tr(strings::dlg_image_width))
          .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
          .With(Grow()),
      Theme(input_theme,
            TextField(width_val)
                .OnChanged([width_val](const TextEditingValue& v) { width_val = v; })
                .With(Frame{.width = 70.0F})),
    }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Spacer(),
      MiniToggle("40%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("40"); }, 40.0F),
      MiniToggle("65%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("65"); }, 40.0F),
      MiniToggle("85%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("85"); }, 40.0F),
      MiniToggle("100%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("100"); }, 44.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    wrap_btn(Tr(strings::ctx_wrap_inline), ImageWrapMode::Inline),
    wrap_btn(Tr(strings::ctx_wrap_left), ImageWrapMode::SquareLeft),
    wrap_btn(Tr(strings::ctx_wrap_right), ImageWrapMode::SquareRight),
    wrap_btn(Tr(strings::ctx_wrap_behind), ImageWrapMode::BehindText),
    wrap_btn(Tr(strings::ctx_wrap_front), ImageWrapMode::InFrontOfText),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, cap_val, width_val, wrap_st, ctx] {
            const ImageWrapMode m = wrap_st;
            controller.Word().SetImageBlockCaption(block_index, cap_val->text);
            controller.Word().ResizeImageBlock(block_index, ParseDoubleSafe(width_val->text, 80.0));
            controller.Word().SetImageBlockWrapMode(block_index, m);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CellFormatPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  NumberFormatPreset init_num = NumberFormatPreset::General;
  ParagraphAlign init_ha = ParagraphAlign::Left;
  TableVerticalAlign init_va = TableVerticalAlign::Center;
  bool init_wrap = false;
  bool init_shrink = false;
  int init_rot = 0;
  std::uint8_t init_indent = 0;
  CellBorderPreset init_border = CellBorderPreset::All;
  CellBorderStyle init_bstyle = CellBorderStyle::Thin;
  bool init_diag_dn = false;
  bool init_diag_up = false;
  std::string init_fill;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
    const auto& sheets = d->AsWorkbook()->sheets;
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), sheets.empty() ? 0 : sheets.size() - 1);
    if (!sheets.empty()) {
      const auto sel = controller.Spreadsheet().ActiveCellSelection();
      if (const OfficeCell* c = sheets[si].CellAt(sel.anchor_row, sel.anchor_col)) {
        if (c->number_format.find('%') != std::string::npos) init_num = NumberFormatPreset::Percent;
        else if (c->number_format.find('$') != std::string::npos) init_num = NumberFormatPreset::Currency;
        else if (c->number_format.find("\xC2\xA5") != std::string::npos) init_num = NumberFormatPreset::Cny;
        else if (c->number_format.find("#,##0") != std::string::npos) init_num = NumberFormatPreset::Comma;
        else if (c->number_format == "0.00") init_num = NumberFormatPreset::Fixed2;
        init_ha = (c->align == ParagraphAlign::Default) ? ParagraphAlign::Left : c->align;
        init_va = c->vertical_align;
        init_wrap = c->wrap_text;
        init_shrink = c->shrink_to_fit;
        init_rot = c->text_rotation_deg;
        init_indent = c->indent_level;
        if (c->EffectiveBorderBottom() != CellBorderStyle::None) init_bstyle = c->EffectiveBorderBottom();
        else if (c->EffectiveBorderTop() != CellBorderStyle::None) init_bstyle = c->EffectiveBorderTop();
        init_diag_dn = (c->border_diag_down_style != CellBorderStyle::None);
        init_diag_up = (c->border_diag_up_style != CellBorderStyle::None);
        init_fill = c->fill_rgb;
      }
    }
  }

  auto num_st = UseState(init_num);
  auto ha_st = UseState(init_ha);
  auto va_st = UseState(init_va);
  auto wrap_st = UseState(init_wrap);
  auto shrink_st = UseState(init_shrink);
  auto rot_st = UseState(init_rot);
  auto indent_st = UseState<int>(static_cast<int>(init_indent));
  auto border_st = UseState(init_border);
  auto bstyle_st = UseState(init_bstyle);
  auto diag_dn_st = UseState(init_diag_dn);
  auto diag_up_st = UseState(init_diag_up);
  auto fill_st = UseState(init_fill);

  const NumberFormatPreset cur_num = num_st;
  const ParagraphAlign cur_ha = ha_st;
  const TableVerticalAlign cur_va = va_st;
  const bool cur_wrap = wrap_st;
  const bool cur_shrink = shrink_st;
  const int cur_rot = rot_st;
  const int cur_indent = indent_st;
  const CellBorderPreset cur_border = border_st;
  const CellBorderStyle cur_bstyle = bstyle_st;
  const bool cur_diag_dn = diag_dn_st;
  const bool cur_diag_up = diag_up_st;
  const std::string cur_fill = fill_st;

  Views fill_dots;
  for (const char* hex : {"", "E8F0FE", "E6F4EA", "FEF7E0", "FCE8E6", "F3E8FD", "F1F5F9"}) {
    const bool clear = (hex[0] == '\0');
    const bool active = (cur_fill == hex);
    fill_dots.Add(Column {}.With(
                      Frame{.width = 20.0F, .height = 20.0F},
                      Background(clear ? Color::White() : ParseHexColor(hex, pal.accent_soft)),
                      Border(active ? pal.accent : (clear ? pal.danger : pal.border_strong), active ? 2.0F : 1.0F),
                      CornerRadius(4.0F),
                      PointerCursor(PointerCursorKind::Hand))
                      .OnClick([fill_st, h = std::string(hex)] { fill_st = h; }));
  }

  return Column {
    Text(Tr(strings::dlg_cell_fmt_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Text(Tr(strings::dlg_cell_num_fmt)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::menu_num_general), pal, cur_num == NumberFormatPreset::General, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::General; }, 88.0F),
      MiniToggle(Tr(strings::menu_num_usd), pal, cur_num == NumberFormatPreset::Currency, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Currency; }, 96.0F),
      MiniToggle(Tr(strings::menu_num_cny), pal, cur_num == NumberFormatPreset::Cny, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Cny; }, 94.0F),
    }.With(Spacing(4.0F)),
    Row {
      MiniToggle(Tr(strings::menu_num_percent), pal, cur_num == NumberFormatPreset::Percent, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Percent; }, 94.0F),
      MiniToggle(Tr(strings::menu_num_comma), pal, cur_num == NumberFormatPreset::Comma, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Comma; }, 98.0F),
      MiniToggle(Tr(strings::menu_num_fixed2), pal, cur_num == NumberFormatPreset::Fixed2, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Fixed2; }, 86.0F),
    }.With(Spacing(4.0F)),
    Row {
      Text(Tr(strings::dlg_cell_halign)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniIconToggle(IconKind::AlignLeft, pal, cur_ha == ParagraphAlign::Left, true,
                     [ha_st] { ha_st = ParagraphAlign::Left; }, 28.0F),
      MiniIconToggle(IconKind::AlignCenter, pal, cur_ha == ParagraphAlign::Center, true,
                     [ha_st] { ha_st = ParagraphAlign::Center; }, 28.0F),
      MiniIconToggle(IconKind::AlignRight, pal, cur_ha == ParagraphAlign::Right, true,
                     [ha_st] { ha_st = ParagraphAlign::Right; }, 28.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_valign)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle(Tr(strings::tbl_valign_top), pal, cur_va == TableVerticalAlign::Top, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [va_st] { va_st = TableVerticalAlign::Top; }, 58.0F),
      MiniToggle(Tr(strings::tbl_valign_mid), pal, cur_va == TableVerticalAlign::Center, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [va_st] { va_st = TableVerticalAlign::Center; }, 58.0F),
      MiniToggle(Tr(strings::tbl_valign_bot), pal, cur_va == TableVerticalAlign::Bottom, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [va_st] { va_st = TableVerticalAlign::Bottom; }, 58.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_cell_borders)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::tbl_border_all), pal, cur_border == CellBorderPreset::All, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [border_st] { border_st = CellBorderPreset::All; }, 92.0F),
      MiniToggle(Tr(strings::tbl_border_outer), pal, cur_border == CellBorderPreset::Outer, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [border_st] { border_st = CellBorderPreset::Outer; }, 92.0F),
      MiniToggle(Tr(strings::tbl_border_none), pal, cur_border == CellBorderPreset::None, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [border_st] { border_st = CellBorderPreset::None; }, 92.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_cell_border_style)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::border_thin), pal, cur_bstyle == CellBorderStyle::Thin, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Thin; }, 52.0F),
      MiniToggle(Tr(strings::border_medium), pal, cur_bstyle == CellBorderStyle::Medium, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Medium; }, 58.0F),
      MiniToggle(Tr(strings::border_thick), pal, cur_bstyle == CellBorderStyle::Thick, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Thick; }, 52.0F),
      MiniToggle(Tr(strings::border_dashed), pal, cur_bstyle == CellBorderStyle::Dashed, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Dashed; }, 56.0F),
      MiniToggle(Tr(strings::border_double), pal, cur_bstyle == CellBorderStyle::Double, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Double; }, 56.0F),
    }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_diagonal)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}).With(Grow()),
      MiniToggle("\\", pal, cur_diag_dn, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [diag_dn_st, cur_diag_dn] { diag_dn_st = !cur_diag_dn; }, 34.0F),
      MiniToggle("/", pal, cur_diag_up, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [diag_up_st, cur_diag_up] { diag_up_st = !cur_diag_up; }, 34.0F),
      Text(Tr(strings::dlg_cell_indent)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
      MiniToggle("-", pal, false, cur_indent > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [indent_st, cur_indent] { if (cur_indent > 0) indent_st = cur_indent - 1; }, 22.0F),
      Text(std::to_string(cur_indent)).Align(TextAlign::Center)
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Frame{.width = 20.0F}),
      MiniToggle("+", pal, false, cur_indent < 15, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [indent_st, cur_indent] { if (cur_indent < 15) indent_st = cur_indent + 1; }, 22.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_rotation)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}).With(Grow()),
      MiniToggle("0\xC2\xB0", pal, cur_rot == 0, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 0; }, 34.0F),
      MiniToggle("45\xC2\xB0", pal, cur_rot == 45, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 45; }, 36.0F),
      MiniToggle("90\xC2\xB0", pal, cur_rot == 90, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 90; }, 36.0F),
      MiniToggle("-45\xC2\xB0", pal, cur_rot == -45, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = -45; }, 40.0F),
      MiniToggle("V", pal, cur_rot == 255, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 255; }, 28.0F),
    }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_fill)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Row { std::move(fill_dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Row {
        Row {
          cur_wrap ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
                   : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
        }.With(
            Frame{.width = 16.0F, .height = 16.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(cur_wrap ? pal.accent : pal.surface),
            Border(cur_wrap ? pal.accent : pal.border_strong, 1.0F),
            CornerRadius(3.0F)),
        Text(Tr(strings::dlg_cell_wrap)).Style(TextStyle{Font::System(11.5F), pal.ink}),
      }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(2.0F, 2.0F)),
             CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
          .OnClick([wrap_st, cur_wrap] { wrap_st = !cur_wrap; }),
      Spacer(),
      Row {
        Row {
          cur_shrink ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
                     : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
        }.With(
            Frame{.width = 16.0F, .height = 16.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(cur_shrink ? pal.accent : pal.surface),
            Border(cur_shrink ? pal.accent : pal.border_strong, 1.0F),
            CornerRadius(3.0F)),
        Text(Tr(strings::dlg_cell_shrink)).Style(TextStyle{Font::System(11.5F), pal.ink}),
      }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(2.0F, 2.0F)),
             CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
          .OnClick([shrink_st, cur_shrink] { shrink_st = !cur_shrink; }),
    }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, num_st, ha_st, va_st, wrap_st, shrink_st, rot_st, indent_st,
                    border_st, bstyle_st, diag_dn_st, diag_up_st, fill_st, init_wrap, init_shrink, ctx] {
            const NumberFormatPreset n = num_st;
            const ParagraphAlign ha = ha_st;
            const TableVerticalAlign va = va_st;
            const bool wr = wrap_st;
            const bool sh = shrink_st;
            const int rt = rot_st;
            const int ind = indent_st;
            const CellBorderPreset bd = border_st;
            const CellBorderStyle bs = bstyle_st;
            const bool ddn = diag_dn_st;
            const bool dup = diag_up_st;
            const std::string fl = fill_st;
            controller.Spreadsheet().FormatNumber(n);
            controller.Spreadsheet().SetActiveCellAlign(ha);
            controller.Spreadsheet().SetActiveCellVerticalAlign(va);
            controller.Spreadsheet().SetBorderStyle(bd, bs);
            controller.Spreadsheet().SetDiagonalBorders(
                ddn ? bs : CellBorderStyle::None,
                dup ? bs : CellBorderStyle::None);
            controller.Spreadsheet().SetActiveCellTextRotation(rt);
            controller.Spreadsheet().SetActiveCellIndent(static_cast<std::uint8_t>(std::clamp(ind, 0, 15)));
            controller.Spreadsheet().SetActiveCellFillColor(fl);
            if (wr != init_wrap) controller.Spreadsheet().ToggleActiveCellWrapText();
            if (sh != init_shrink) controller.Spreadsheet().ToggleActiveCellShrinkToFit();
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View MultiSortPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  std::uint32_t max_col = 4;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook() && !d->AsWorkbook()->sheets.empty()) {
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), d->AsWorkbook()->sheets.size() - 1);
    max_col = std::clamp<std::uint32_t>(d->AsWorkbook()->sheets[si].max_col, 2, 16);
  }
  const std::uint32_t init_c1 = std::clamp<std::uint32_t>(controller.Spreadsheet().ActiveCellSelection().anchor_col, 1, max_col);
  const std::uint32_t init_c2 = (init_c1 < max_col) ? (init_c1 + 1) : 1;

  auto c1_st = UseState(init_c1);
  auto a1_st = UseState(true);
  auto c2_st = UseState(init_c2);
  auto a2_st = UseState(true);
  const std::uint32_t c1 = c1_st;
  const bool a1 = a1_st;
  const std::uint32_t c2 = c2_st;
  const bool a2 = a2_st;

  auto col_picker = [&](std::string label, State<std::uint32_t> col_state, std::uint32_t cur_c,
                        State<bool> asc_state, bool cur_asc) {
    return Row {
      Text(std::move(label)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle("-", pal, false, cur_c > 1, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [col_state, cur_c] { if (cur_c > 1) col_state = cur_c - 1; }, 22.0F),
      Text(CellAddress::ColumnToLetters(cur_c))
          .Align(TextAlign::Center)
          .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Frame{.width = 28.0F}),
      MiniToggle("+", pal, false, cur_c < max_col, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [col_state, cur_c, max_col] { if (cur_c < max_col) col_state = cur_c + 1; }, 22.0F),
      MiniToggle(cur_asc ? Tr(strings::dlg_sort_asc) : Tr(strings::dlg_sort_desc), pal, true, true,
                 FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [asc_state, cur_asc] { asc_state = !cur_asc; }, 74.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_sort_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    col_picker(Tr(strings::dlg_sort_primary), c1_st, c1, a1_st, a1),
    col_picker(Tr(strings::dlg_sort_secondary), c2_st, c2, a2_st, a2),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, c1, a1, c2, a2, ctx] {
            controller.Spreadsheet().SortActiveSheetMultiColumn(c1, a1, c2, a2);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View RowColSizePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                           bool is_row, std::uint32_t index) {
  double init_sz = is_row ? 26.0 : 112.0;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook() && !d->AsWorkbook()->sheets.empty()) {
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), d->AsWorkbook()->sheets.size() - 1);
    const auto& ws = d->AsWorkbook()->sheets[si];
    if (is_row) {
      for (const auto& sr : ws.rows) {
        if (sr.row_index == index && sr.height_pt.has_value()) {
          init_sz = *sr.height_pt;
          break;
        }
      }
    } else {
      if (auto it = ws.col_widths_pt.find(index); it != ws.col_widths_pt.end()) init_sz = it->second;
    }
  }
  auto val = UseState(TextEditingValue::FromText(FormatPtInput(init_sz)));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 26.0F);
  return Column {
    Text(is_row ? Tr(strings::dlg_row_height_title) : Tr(strings::dlg_col_width_title))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted([controller, is_row, index, val, ctx] {
                const double px = ParseDoubleSafe(val->text, is_row ? 26.0 : 112.0);
                if (is_row) controller.Spreadsheet().ResizeSheetRow(index, px);
                else controller.Spreadsheet().ResizeSheetColumn(index, px);
                ctx.Dismiss();
              })),
    Row {
      !is_row ? MiniToggle(Tr(strings::ctx_autofit_col), pal, false, true, FontWeight::Regular,
                           FontSlant::Normal, TextDecoration::None,
                           [controller, index, ctx] {
                             controller.Spreadsheet().AutoFitSheetColumn(index);
                             ctx.Dismiss();
                           }, 134.0F)
              : View(Column {}.With(Frame{.width = 1.0F})),
      Spacer(),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, is_row, index, val, ctx] {
            const double px = ParseDoubleSafe(val->text, is_row ? 26.0 : 112.0);
            if (is_row) controller.Spreadsheet().ResizeSheetRow(index, px);
            else controller.Spreadsheet().ResizeSheetColumn(index, px);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CellCommentPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  std::string init_cmt;
  std::string author;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook() && !d->AsWorkbook()->sheets.empty()) {
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), d->AsWorkbook()->sheets.size() - 1);
    const auto sel = controller.Spreadsheet().ActiveCellSelection();
    const auto& sheet = d->AsWorkbook()->sheets[si];
    if (const OfficeCell* c = sheet.CellAt(sel.anchor_row, sel.anchor_col); c && !c->comment.empty()) {
      init_cmt = c->comment;
      const CellPosition pos{sel.anchor_row, sel.anchor_col};
      for (const auto& comment : sheet.comments) {
        if (SheetCommentPosition(comment.anchor) == pos) {
          author = comment.author;
          break;
        }
      }
    }
  }
  auto val = UseState(TextEditingValue::FromText(init_cmt));
  auto apply = [controller, val, ctx, author] {
    controller.Spreadsheet().SetActiveCellComment(author, val->text);
    ctx.Dismiss();
  };
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(strings::dlg_cell_comment_title))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_cell_comment_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted(apply)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick(apply),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View TocSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                            std::size_t block_index) {
  std::string init_title = Tr(strings::toc_title);
  std::uint32_t init_lvl = 3;
  bool init_pn = true;
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Toc) {
    const auto& toc = d->AsWord()->blocks[block_index].toc;
    init_title = toc.title;
    init_lvl = toc.max_level;
    init_pn = toc.show_page_numbers;
  }
  auto title_val = UseState(TextEditingValue::FromText(init_title));
  auto lvl_st = UseState(init_lvl);
  auto pn_st = UseState(init_pn);
  const std::uint32_t cur_lvl = lvl_st;
  const bool cur_pn = pn_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 26.0F);

  return Column {
    Text(Tr(strings::dlg_toc_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Text(Tr(strings::dlg_toc_heading)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(title_val)
              .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_toc_levels)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      MiniToggle("H1", pal, cur_lvl == 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 1U; }, 52.0F),
      MiniToggle("H1-2", pal, cur_lvl == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 2U; }, 60.0F),
      MiniToggle("H1-3", pal, cur_lvl == 3, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 3U; }, 60.0F),
      MiniToggle("H1-4", pal, cur_lvl >= 4, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 4U; }, 60.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Row {
        cur_pn ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
               : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
      }.With(
          Frame{.width = 16.0F, .height = 16.0F},
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(cur_pn ? pal.accent : pal.surface),
          Border(cur_pn ? pal.accent : pal.border_strong, 1.0F),
          CornerRadius(3.0F)),
      Text(Tr(strings::dlg_toc_pagenum)).Style(TextStyle{Font::System(11.5F), pal.ink}),
    }.With(Spacing(7.0F), Padding(EdgeInsets::Symmetric(2.0F, 3.0F)),
           CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
        .OnClick([pn_st, cur_pn] { pn_st = !cur_pn; }),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, title_val, lvl_st, pn_st, ctx] {
            const std::uint32_t lv = lvl_st;
            const bool pn = pn_st;
            controller.Word().ConfigureTableOfContents(block_index, title_val->text, lv, pn);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View FootnotePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx, bool is_endnote) {
  auto val = UseState(TextEditingValue::FromText(""));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(is_endnote ? strings::btn_endnote : strings::dlg_fn_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_fn_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted([controller, val, ctx, is_endnote] {
                if (!val->text.empty()) {
                  if (is_endnote) controller.Word().InsertEndnote(val->text);
                  else controller.Word().InsertFootnote(val->text);
                }
                ctx.Dismiss();
              })),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, val, ctx, is_endnote] {
            if (!val->text.empty()) {
              if (is_endnote) controller.Word().InsertEndnote(val->text);
              else controller.Word().InsertFootnote(val->text);
            }
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View ColumnFilterPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx, std::uint32_t col) {
  const auto vals = controller.Spreadsheet().DistinctColumnValues(col);
  auto query = UseState(TextEditingValue::FromText(""));
  auto init_selected = [&]() {
    std::vector<std::string> initial;
    if (const auto* doc = controller.Document(); doc && doc->AsWorkbook()) {
      const auto si = controller.Spreadsheet().ActiveSheetIndex();
      if (si < doc->AsWorkbook()->sheets.size()) {
        const auto& af = doc->AsWorkbook()->sheets[si].active_column_filters;
        if (auto it = af.find(col); it != af.end() && !it->second.empty()) {
          return it->second;
        }
      }
    }
    return vals;
  };
  auto selected = UseState<std::vector<std::string>>(init_selected());
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 26.0F);
  const std::string q_low = ToLowerAscii(query->text);

  Views check_rows;
  std::size_t shown = 0;
  for (std::size_t i = 0; i < vals.size() && shown < 150; ++i) {
    const std::string& v = vals[i];
    if (!q_low.empty() && ToLowerAscii(v).find(q_low) == std::string::npos) continue;
    ++shown;
    const bool checked = std::find(selected->begin(), selected->end(), v) != selected->end();
    check_rows.Add(Row {
      Text(checked ? "\xE2\x98\x91" : "\xE2\x98\x90")
          .Style(TextStyle{Font::System(12.0F), checked ? pal.accent_ink : pal.ink_muted}),
      Text(v.empty() ? "(Blanks)" : v).LineLimit(1).Overflow(TextOverflow::Ellipsis)
          .Style(TextStyle{Font::System(11.5F), pal.ink}).With(Grow()),
    }.With(
        Spacing(6.0F),
        Padding(EdgeInsets::Symmetric(6.0F, 3.0F)),
        Background(checked ? pal.accent_soft : Color::Transparent()),
        CornerRadius(3.0F),
        CrossAlign(CrossAxisAlignment::Center),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([selected, v] {
          std::vector<std::string> next = selected;
          auto it = std::find(next.begin(), next.end(), v);
          if (it != next.end()) next.erase(it);
          else next.push_back(v);
          selected = std::move(next);
        }));
  }

  return Column {
    Row {
      MiniToggle(Tr(strings::btn_sort_az), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                 TextDecoration::None, [controller, col, ctx] {
                   controller.Spreadsheet().SelectCell(1, col);
                   controller.Spreadsheet().SortActiveSheetByColumn(true);
                   ctx.Dismiss();
                 }, 102.0F),
      MiniToggle(Tr(strings::btn_sort_za), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                 TextDecoration::None, [controller, col, ctx] {
                   controller.Spreadsheet().SelectCell(1, col);
                   controller.Spreadsheet().SortActiveSheetByColumn(false);
                   ctx.Dismiss();
                 }, 102.0F),
    }.With(Spacing(6.0F)),
    Theme(input_theme,
          TextField(query)
              .Placeholder(Tr(strings::filter_search_ph))
              .OnChanged([query](const TextEditingValue& v) { query = v; })),
    Row {
      MiniToggle(Tr(strings::filter_select_all), pal, selected->size() == vals.size(), true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [selected, vals] { selected = vals; }, 96.0F),
      MiniToggle(Tr(strings::filter_clear_all), pal, selected->empty(), true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [selected] { selected = std::vector<std::string>{}; }, 74.0F),
    }.With(Spacing(6.0F)),
    ScrollView(Column { std::move(check_rows) }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Frame{.height = 148.0F}, Padding(2.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
              CornerRadius(4.0F), ClipChildren(), ScrollBar()),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, col, selected, vals, ctx] {
            std::vector<std::string> chosen = selected;
            if (chosen.size() >= vals.size()) {
              controller.Spreadsheet().ApplyColumnFilter(col, {});
            } else if (!chosen.empty()) {
              controller.Spreadsheet().ApplyColumnFilter(col, std::move(chosen));
            }
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View EquationPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                         std::optional<std::pair<std::size_t, std::size_t>> edit_target,
                         std::string initial_expr) {
  const std::string seed = initial_expr.empty()
                               ? std::string("x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}")
                               : std::move(initial_expr);
  auto val = UseState(TextEditingValue::FromText(seed));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  auto commit = [controller, val, ctx, edit_target] {
    if (!val->text.empty()) {
      if (edit_target.has_value()) {
        controller.Word().EditEquation(edit_target->first, edit_target->second, val->text);
      } else {
        controller.Word().InsertEquation(val->text);
      }
    }
    ctx.Dismiss();
  };
  auto preset_btn = [&](std::string label, std::string formula) {
    return MiniToggle(std::move(label), pal, val->text == formula, true, FontWeight::Medium, FontSlant::Italic,
                      TextDecoration::None, [val, f = std::move(formula)] {
                        val = TextEditingValue::FromText(f);
                      }, 86.0F);
  };
  Views footer_row;
  if (edit_target.has_value()) {
    footer_row.Add(MiniToggle(Tr(strings::btn_delete), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                              TextDecoration::None, [controller, edit_target, ctx] {
                                controller.Word().DeleteEquation(edit_target->first, edit_target->second);
                                ctx.Dismiss();
                              }, 58.0F));
  }
  footer_row.Add(Spacer());
  footer_row.Add(MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                            TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F));
  footer_row.Add(Row {
    Text(Tr(strings::link_apply))
        .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
  }.With(
      Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
      Background(pal.accent),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(commit));

  return Column {
    Text(Tr(strings::dlg_eq_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_eq_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted(commit)),
    Text(Tr(strings::dlg_eq_presets))
        .Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Medium), pal.ink_muted}),
    Row {
      preset_btn("Quadratic", "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}"),
      preset_btn("Matrix", "A = \\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"),
      preset_btn("E = mc²", "E = mc^2"),
    }.With(Spacing(4.0F)),
    Row {
      preset_btn("∑ Series", "\\sum_{i=1}^{n} x_i^2"),
      preset_btn("∫ Integral", "\\int_{0}^{1} x^2 \\, dx = \\frac{1}{3}"),
      preset_btn("Euler", "e^{i\\pi} + 1 = 0"),
    }.With(Spacing(4.0F)),
    Row { std::move(footer_row) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CustomMarginsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  double init_t = 72.0, init_b = 72.0, init_l = 90.0, init_r = 90.0;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWord() && !d->AsWord()->sections.empty()) {
    const auto& s = d->AsWord()->sections.front();
    init_t = s.margin_top_pt;
    init_b = s.margin_bottom_pt;
    init_l = s.margin_left_pt;
    init_r = s.margin_right_pt;
  }
  auto top_v = UseState(TextEditingValue::FromText(FormatPtInput(init_t)));
  auto bot_v = UseState(TextEditingValue::FromText(FormatPtInput(init_b)));
  auto left_v = UseState(TextEditingValue::FromText(FormatPtInput(init_l)));
  auto right_v = UseState(TextEditingValue::FromText(FormatPtInput(init_r)));
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  auto row_in = [&](std::string lbl, State<TextEditingValue> st) {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Theme(input_theme,
            TextField(st)
                .OnChanged([st](const TextEditingValue& v) { st = v; })
                .With(Frame{.width = 76.0F})),
    }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_margins_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    row_in(Tr(strings::dlg_margin_top), top_v),
    row_in(Tr(strings::dlg_margin_bottom), bot_v),
    row_in(Tr(strings::dlg_margin_left), left_v),
    row_in(Tr(strings::dlg_margin_right), right_v),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, top_v, bot_v, left_v, right_v, ctx] {
            const double t = ParseDoubleSafe(top_v->text, 72.0);
            const double b = ParseDoubleSafe(bot_v->text, 72.0);
            const double l = ParseDoubleSafe(left_v->text, 90.0);
            const double r = ParseDoubleSafe(right_v->text, 90.0);
            controller.Word().SetPageMargins(t, r, b, l);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CustomWatermarkPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  std::string init_wm;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWord()) {
    init_wm = d->AsWord()->watermark_text;
  }
  auto wm_v = UseState(TextEditingValue::FromText(init_wm));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(strings::dlg_watermark_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(wm_v)
              .Placeholder(Tr(strings::dlg_watermark_placeholder))
              .OnChanged([wm_v](const TextEditingValue& v) { wm_v = v; })
              .OnSubmitted([controller, wm_v, ctx] {
                controller.Word().SetWatermark(wm_v->text);
                ctx.Dismiss();
              })),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, wm_v, ctx] {
            controller.Word().SetWatermark(wm_v->text);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View TablePropertiesPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                std::size_t block_index) {
  TableProperties init;
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Table) {
    const auto& t = d->AsWord()->blocks[block_index].table;
    init.align = (t.table_align == ParagraphAlign::Default) ? ParagraphAlign::Left : t.table_align;
    init.width_percent = t.width_percent;
    init.cell_padding_pt = t.cell_padding_pt;
    init.border_preset = t.border_preset;
    init.custom_borders = t.EffectiveBorders();
    init.border_width_pt = t.border_width_pt;
    init.border_color_rgb = t.border_color_rgb;
    init.banded_rows = t.banded_rows;
    init.header_row = !t.rows.empty() && t.rows.front().is_header_row;
    init.rows_cant_split = !t.rows.empty() && t.rows.front().cant_split;
  }

  auto align_st = UseState<int>(static_cast<int>(init.align));
  auto width_val = UseState(TextEditingValue::FromText(FormatPtInput(init.width_percent)));
  auto pad_val = UseState(TextEditingValue::FromText(FormatPtInput(init.cell_padding_pt)));
  auto bw_val = UseState(TextEditingValue::FromText(FormatPtInput(init.border_width_pt)));
  auto e_top = UseState<bool>(bool{init.custom_borders.top});
  auto e_bot = UseState<bool>(bool{init.custom_borders.bottom});
  auto e_left = UseState<bool>(bool{init.custom_borders.left});
  auto e_right = UseState<bool>(bool{init.custom_borders.right});
  auto e_ih = UseState<bool>(bool{init.custom_borders.inside_h});
  auto e_iv = UseState<bool>(bool{init.custom_borders.inside_v});
  auto hdr_st = UseState<bool>(bool{init.header_row});
  auto band_st = UseState<bool>(bool{init.banded_rows});
  auto split_st = UseState<bool>(bool{init.rows_cant_split});
  auto col_st = UseState(std::string{init.border_color_rgb});

  const ParagraphAlign cur_align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
  const bool ct = e_top, cb = e_bot, cl = e_left, cr = e_right, cih = e_ih, civ = e_iv;
  const bool chdr = hdr_st, cband = band_st, csplit = split_st;
  const std::string ccol = col_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  auto num_row = [&](std::string lbl, State<TextEditingValue> st) {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Theme(input_theme, TextField(st).OnChanged([st](const TextEditingValue& v) { st = v; }).With(Frame{.width = 76.0F})),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center));
  };
  auto toggle_chip = [&](std::string lbl, bool on, State<bool> st, float w) {
    return MiniToggle(std::move(lbl), pal, on, true, FontWeight::Regular, FontSlant::Normal,
                      TextDecoration::None, [st, on] { st = !on; }, w);
  };

  Views swatches;
  for (const char* hex : {"CBD5E1", "2B579A", "217346", "374151", "D97706", "DC2626"}) {
    const bool sel = (ccol == hex);
    swatches.Add(Column {}.With(
                     Frame{.width = 16.0F, .height = 16.0F},
                     Background(ParseHexColor(hex, pal.border_strong)),
                     Border(sel ? pal.accent : pal.border_strong, sel ? 2.0F : 1.0F),
                     CornerRadius(3.0F),
                     PointerCursor(PointerCursorKind::Hand))
                     .OnClick([col_st, h = std::string(hex)] { col_st = h; }));
  }

  return Column {
    Text(Tr(strings::dlg_tbl_title)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      Text(Tr(strings::dlg_tbl_align)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniIconToggle(IconKind::AlignLeft, pal, cur_align == ParagraphAlign::Left, true,
                     [align_st] { align_st = static_cast<int>(ParagraphAlign::Left); }, 28.0F),
      MiniIconToggle(IconKind::AlignCenter, pal, cur_align == ParagraphAlign::Center, true,
                     [align_st] { align_st = static_cast<int>(ParagraphAlign::Center); }, 28.0F),
      MiniIconToggle(IconKind::AlignRight, pal, cur_align == ParagraphAlign::Right, true,
                     [align_st] { align_st = static_cast<int>(ParagraphAlign::Right); }, 28.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    num_row(Tr(strings::dlg_tbl_width), width_val),
    num_row(Tr(strings::dlg_tbl_padding), pad_val),
    num_row(Tr(strings::dlg_tbl_border_w), bw_val),
    Text(Tr(strings::dlg_tbl_borders)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      toggle_chip(Tr(strings::dlg_tbl_edge_top), ct, e_top, 64.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_bot), cb, e_bot, 64.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_left), cl, e_left, 64.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_right), cr, e_right, 64.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      toggle_chip(Tr(strings::dlg_tbl_edge_ih), cih, e_ih, 76.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_iv), civ, e_iv, 76.0F),
      Spacer(),
      Row { std::move(swatches) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      toggle_chip(Tr(strings::ctx_tbl_header_row), chdr, hdr_st, 92.0F),
      toggle_chip(Tr(strings::ctx_tbl_banded_rows), cband, band_st, 108.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    toggle_chip(Tr(strings::dlg_tbl_cant_split), csplit, split_st, 204.0F),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, align_st, width_val, pad_val, bw_val,
                    e_top, e_bot, e_left, e_right, e_ih, e_iv, hdr_st, band_st, split_st, col_st, ctx] {
            TableProperties p;
            p.align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
            p.width_percent = ParseDoubleSafe(width_val->text, 100.0);
            p.cell_padding_pt = ParseDoubleSafe(pad_val->text, 5.4);
            p.border_width_pt = ParseDoubleSafe(bw_val->text, 0.5);
            p.border_preset = TableBorderPreset::Custom;
            p.custom_borders = {e_top, e_bot, e_left, e_right, e_ih, e_iv};
            p.border_color_rgb = static_cast<std::string>(col_st);
            p.header_row = static_cast<bool>(hdr_st);
            p.banded_rows = static_cast<bool>(band_st);
            p.rows_cant_split = static_cast<bool>(split_st);
            controller.Word().ApplyTableProperties(block_index, p);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View FontSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  const OfficeRun r = controller.Word().ActiveRunStyle();
  auto fam_val = UseState(TextEditingValue::FromText(r.font_family));
  auto sz_val = UseState(TextEditingValue::FromText(FormatPtInput(r.font_size_pt.value_or(11.0))));
  auto sp_val = UseState(TextEditingValue::FromText(FormatPtInput(r.char_spacing_pt)));
  auto sc_val = UseState(TextEditingValue::FromText(std::to_string(r.char_scale_percent)));
  auto b_st = UseState<bool>(bool{r.bold});
  auto i_st = UseState<bool>(bool{r.italic});
  auto u_st = UseState<bool>(bool{r.underline});
  auto s_st = UseState<bool>(bool{r.strikethrough});
  auto sup_st = UseState<bool>(bool{r.superscript});
  auto sub_st = UseState<bool>(bool{r.subscript});
  auto col_st = UseState(std::string{r.color_rgb});
  auto hl_st = UseState(std::string{r.highlight});

  const bool cb = b_st, ci = i_st, cu = u_st, cs = s_st, csup = sup_st, csub = sub_st;
  const std::string ccol = col_st, chl = hl_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);
  auto num_row = [&](std::string lbl, State<TextEditingValue> st, float w) {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Theme(input_theme, TextField(st).OnChanged([st](const TextEditingValue& v) { st = v; }).With(Frame{.width = w})),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center));
  };
  auto swatches = [&](State<std::string> st, const std::string& cur, const std::array<const char*, 6>& cols) {
    Views sw;
    for (const char* hex : cols) {
      const bool clr = (hex[0] == '\0');
      const bool sel = (cur == hex);
      sw.Add(Column {}.With(
                 Frame{.width = 16.0F, .height = 16.0F},
                 Background(clr ? Color::White() : ParseHexColor(hex, pal.accent)),
                 Border(sel ? pal.accent : (clr ? pal.danger : pal.border_strong), sel ? 2.0F : 1.0F),
                 CornerRadius(3.0F),
                 PointerCursor(PointerCursorKind::Hand))
                 .OnClick([st, h = std::string(hex)] { st = h; }));
    }
    return Row { std::move(sw) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_font_title)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    num_row(Tr(strings::dlg_font_family), fam_val, 152.0F),
    num_row(Tr(strings::dlg_font_size), sz_val, 80.0F),
    Row {
      Text(Tr(strings::dlg_font_effects)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle("B", pal, cb, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None, [b_st, cb] { b_st = !cb; }, 26.0F),
      MiniToggle("I", pal, ci, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None, [i_st, ci] { i_st = !ci; }, 26.0F),
      MiniToggle("U", pal, cu, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline, [u_st, cu] { u_st = !cu; }, 26.0F),
      MiniToggle("S", pal, cs, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough, [s_st, cs] { s_st = !cs; }, 26.0F),
      MiniToggle("x\xC2\xB2", pal, csup, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [sup_st, sub_st, csup] { sup_st = !csup; if (!csup) sub_st = false; }, 28.0F),
      MiniToggle("x\xE2\x82\x82", pal, csub, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [sub_st, sup_st, csub] { sub_st = !csub; if (!csub) sup_st = false; }, 28.0F),
    }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
    num_row(Tr(strings::dlg_font_spacing), sp_val, 80.0F),
    num_row(Tr(strings::dlg_font_scale), sc_val, 80.0F),
    Row {
      Text(Tr(strings::dlg_font_color)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      swatches(col_st, ccol, {"", "1F2328", "2B579A", "C42B1C", "217346", "7C3AED"}),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_font_highlight)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      swatches(hl_st, chl, {"", "FFF59D", "C8E6C9", "BBDEFB", "FFCDD2", "E1BEE7"}),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, fam_val, sz_val, sp_val, sc_val, b_st, i_st, u_st, s_st, sup_st, sub_st, col_st, hl_st, ctx] {
            FontSettings fs;
            fs.font_family = fam_val->text;
            fs.font_size_pt = ParseDoubleSafe(sz_val->text, 11.0);
            fs.char_spacing_pt = ParseDoubleSafe(sp_val->text, 0.0);
            fs.char_scale_percent = static_cast<int>(
                std::llround(std::clamp(ParseDoubleSafe(sc_val->text, 100.0), 1.0, 600.0)));
            fs.bold = static_cast<bool>(b_st);
            fs.italic = static_cast<bool>(i_st);
            fs.underline = static_cast<bool>(u_st);
            fs.strikethrough = static_cast<bool>(s_st);
            fs.superscript = static_cast<bool>(sup_st);
            fs.subscript = static_cast<bool>(sub_st);
            fs.color_rgb = static_cast<std::string>(col_st);
            fs.highlight = static_cast<std::string>(hl_st);
            controller.Word().ApplyFontSettings(fs);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View SlideMasterPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  auto doc = ControllerAccess::SharedDoc(controller);
  SlideMaster cur;
  if (doc && doc->AsPresentation()) cur = doc->AsPresentation()->master;

  auto logo_val = UseState(TextEditingValue::FromText(cur.logo_text));
  auto hdr_val = UseState(TextEditingValue::FromText(cur.header_text));
  auto ftr_val = UseState(TextEditingValue::FromText(cur.footer_text));
  auto acc_val = UseState(TextEditingValue::FromText(cur.accent_rgb));
  auto bg_val = UseState(TextEditingValue::FromText(cur.background_rgb));
  auto num_st = UseState(bool{cur.show_slide_number});
  const bool show_num = num_st;

  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);
  auto field_row = [&](std::string lbl, State<TextEditingValue> val) -> View {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Frame{.width = 96.0F}),
      Theme(input_theme, TextField(val).OnChanged([val](const TextEditingValue& v) { val = v; }).With(Grow())),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_master_title))
        .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    field_row(Tr(strings::dlg_master_logo), logo_val),
    field_row(Tr(strings::dlg_master_header), hdr_val),
    field_row(Tr(strings::dlg_master_footer), ftr_val),
    field_row(Tr(strings::dlg_master_accent), acc_val),
    field_row(Tr(strings::dlg_master_bg), bg_val),
    Row {
      MiniToggle(Tr(strings::dlg_master_slide_num), pal, show_num, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [num_st, show_num] { num_st = !show_num; }, 148.0F),
    }.With(Spacing(6.0F)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(Padding(EdgeInsets::Symmetric(14.0F, 5.0F)), Background(pal.accent), CornerRadius(4.0F),
             PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, cur, logo_val, hdr_val, ftr_val, acc_val, bg_val, num_st, ctx] {
            SlideMaster m = cur;
            m.logo_text = logo_val->text;
            m.header_text = hdr_val->text;
            m.footer_text = ftr_val->text;
            m.accent_rgb = acc_val->text;
            m.background_rgb = bg_val->text;
            m.show_slide_number = static_cast<bool>(num_st);
            controller.Presentation().UpdateSlideMaster(std::move(m));
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

#undef Tr

} // namespace huxerui::office::internal
