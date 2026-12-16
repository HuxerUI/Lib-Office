#include <huxerui/office/view.h>

#include "internal/controller_access.h"
#include "internal/document_text.h"
#include "internal/paint.h"
#include "internal/view_chrome.h"
#include "internal/view_surfaces.h"

#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/clipboard.h>
#include <huxerui/color.h>
#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/huxerui.h>
#include <huxerui/paint.h>
#include <huxerui/presentation.h>
#include <huxerui/resource.h>
#include <huxerui/scroll.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/virtual_layout.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <functional>
#include <memory>
#include <optional>
#include <sstream>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

namespace huxerui::office {

using namespace huxerui;
using namespace huxerui::office::internal;
namespace strings = huxerui_office::strings;
#define Tr(k) UseString(k)

namespace {

struct WordOutlineEntry {
  std::size_t block_index = 0;
  std::uint32_t level = 1;
  std::string title;
  bool operator==(const WordOutlineEntry&) const = default;
};

struct WordOutlineSnapshot {
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  std::optional<std::size_t> active_outline_block;
  std::vector<WordOutlineEntry> items;
  std::string locale_probe;
  bool operator==(const WordOutlineSnapshot&) const = default;
};

WordOutlineSnapshot ComputeWordOutlineSnapshot(const OfficeController& controller,
                                               const std::string& locale_probe) {
  ControllerAccess::SuppressObserveScope no_obs(controller);
  WordOutlineSnapshot s;
  s.theme_mode = controller.ThemeMode();
  s.locale_probe = locale_probe;
  const auto outline = controller.Word().Outline();
  const std::size_t selected = controller.Word().SelectedBlockIndex();
  s.items.reserve(outline.size());
  for (const auto& item : outline) {
    if (item.block_index == selected) {
      s.active_outline_block = selected;
    }
    s.items.push_back(WordOutlineEntry{item.block_index, item.level, item.title});
  }
  return s;
}

[[huxerui::composable]]
View WordOutlineBody(OfficeController controller, State<WordOutlineSnapshot> snap_state) {
  const WordOutlineSnapshot snap = snap_state;
  const OfficePalette pal = PaletteFor(DocumentFormat::Docx, snap.theme_mode);

  Views items;
  items.Add(
      Row {
        Text(Tr(strings::nav_title))
            .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
        Spacer(),
        Text(std::to_string(snap.items.size()))
            .Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
      }.With(
          Padding(EdgeInsets::Symmetric(12.0F, 10.0F)),
          CrossAlign(CrossAxisAlignment::Center)));
  items.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));

  Views nav_rows;
  if (snap.items.empty()) {
    nav_rows.Add(
        Text(Tr(strings::nav_empty))
            .Style(TextStyle{Font::System(12.0F), pal.ink_muted})
            .With(Padding(12.0F)));
  } else {
    for (const auto& item : snap.items) {
      const bool active = (snap.active_outline_block.has_value() && *snap.active_outline_block == item.block_index);
      const float indent = static_cast<float>(item.level > 0 ? item.level - 1 : 0) * 14.0F;
      nav_rows.Add(
          Row {
            Column {}.With(
                Frame{.width = 3.0F, .height = 22.0F},
                Background(active ? pal.accent : Color::Transparent()),
                CornerRadius(1.5F)),
            Text(item.title)
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{
                    Font::System(item.level == 1 ? 12.5F : 12.0F)
                        .WithWeight(active || item.level == 1 ? FontWeight::SemiBold : FontWeight::Regular),
                    active ? pal.accent_ink : pal.ink})
                .With(Grow(), Padding(EdgeInsets{.top = 5.0F, .right = 8.0F, .bottom = 5.0F, .left = 8.0F + indent})),
          }.With(
              Background(active ? pal.accent_soft : Color::Transparent()),
              CornerRadius(3.0F),
              CrossAlign(CrossAxisAlignment::Center),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([controller, idx = item.block_index] {
                ControllerAccess::SelectOutline(controller, idx);
              }));
    }
  }

  items.Add(
      ScrollView(Column { std::move(nav_rows) }.With(
          Spacing(2.0F), Padding(6.0F), CrossAlign(CrossAxisAlignment::Stretch)))
          .With(Grow(), ScrollBar()));

  return Column { std::move(items) }.With(
      Frame{.width = 216.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace

[[huxerui::composable]]
View WordOutlineView(OfficeController controller) {
  ControllerAccess::BindEvents(controller, UseEvents());
  auto snap_state = UseState<WordOutlineSnapshot>({});
  const std::string locale_probe = Tr(strings::nav_title);
  snap_state = ComputeWordOutlineSnapshot(controller, locale_probe);

  Lifecycle([controller, snap_state, locale_probe] {
    auto sync = [controller, snap_state, locale_probe]() mutable {
      snap_state = ComputeWordOutlineSnapshot(controller, locale_probe);
    };
    sync();
    return ControllerAccess::SubscribeChanges(controller, std::move(sync));
  }, controller, locale_probe);

  return WordOutlineBody(controller, snap_state);
}

namespace {

[[huxerui::composable]]
View WordHeaderFooterEditBar(OfficeController controller, OfficePalette pal) {
  auto doc = internal::ControllerAccess::SharedDoc(controller);
  if (!doc || !doc->AsWord()) return View{};
  const WordDocument& word = *doc->AsWord();
  const std::uint64_t cur_meta_rev = internal::ControllerAccess::MetaRevision(controller);
  auto last_meta_rev = UseState<std::uint64_t>(std::uint64_t{cur_meta_rev});
  auto hf_variant = UseState(HeaderFooterVariant::Default);
  auto hf_hdr_val = UseState(TextEditingValue::FromText(word.header_text));
  auto hf_ftr_val = UseState(TextEditingValue::FromText(word.footer_text));
  auto hf_synced_key = UseState<std::string>("");
  if (last_meta_rev != cur_meta_rev) {
    last_meta_rev = cur_meta_rev;
    hf_variant = HeaderFooterVariant::Default;
  }
  const HeaderFooterVariant cur_var = hf_variant;
  const std::string cur_h = (cur_var == HeaderFooterVariant::First) ? word.first_page_header_text
                                                 : (cur_var == HeaderFooterVariant::Even ? word.even_page_header_text : word.header_text);
  const std::string cur_f = (cur_var == HeaderFooterVariant::First) ? word.first_page_footer_text
                                                 : (cur_var == HeaderFooterVariant::Even ? word.even_page_footer_text : word.footer_text);
  const std::string doc_tag = std::to_string(cur_meta_rev) + "|";
  const std::string sync_k = doc_tag + std::to_string(static_cast<int>(cur_var)) + "|" + cur_h + "|" + cur_f;
  const std::string prev_sk = hf_synced_key;
  if (prev_sk != sync_k) {
    hf_hdr_val = TextEditingValue::FromText(cur_h);
    hf_ftr_val = TextEditingValue::FromText(cur_f);
    hf_synced_key = sync_k;
  }
  auto hf_in_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);
  return Row {
    OfficeIcon(IconKind::HeaderFooter, pal.accent, 15.0F),
    MiniToggle(Tr(strings::hf_header_label), pal, cur_var == HeaderFooterVariant::Default, true, FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None, [hf_variant] { hf_variant = HeaderFooterVariant::Default; }, 54.0F),
    word.different_first_page
        ? MiniToggle(Tr(strings::hf_first_badge), pal, cur_var == HeaderFooterVariant::First, true, FontWeight::Medium,
                     FontSlant::Normal, TextDecoration::None, [hf_variant] { hf_variant = HeaderFooterVariant::First; }, 58.0F)
        : View(Column {}.With(Frame{.width = 1.0F})),
    word.different_odd_even
        ? MiniToggle(Tr(strings::hf_even_badge), pal, cur_var == HeaderFooterVariant::Even, true, FontWeight::Medium,
                     FontSlant::Normal, TextDecoration::None, [hf_variant] { hf_variant = HeaderFooterVariant::Even; }, 58.0F)
        : View(Column {}.With(Frame{.width = 1.0F})),
    Theme(hf_in_theme,
          TextField(hf_hdr_val)
              .Placeholder(Tr(strings::hf_header_placeholder))
              .OnChanged([controller, hf_hdr_val, hf_ftr_val, hf_synced_key, cur_var, doc_tag](const TextEditingValue& v) {
                hf_hdr_val = v;
                hf_synced_key = doc_tag + std::to_string(static_cast<int>(cur_var)) + "|" + v.text + "|" + hf_ftr_val->text;
                controller.Word().SetVariantHeaderFooter(cur_var, v.text, hf_ftr_val->text);
              })
              .With(Grow())),
    Theme(hf_in_theme,
          TextField(hf_ftr_val)
              .Placeholder(Tr(strings::hf_footer_placeholder))
              .OnChanged([controller, hf_hdr_val, hf_ftr_val, hf_synced_key, cur_var, doc_tag](const TextEditingValue& v) {
                hf_ftr_val = v;
                hf_synced_key = doc_tag + std::to_string(static_cast<int>(cur_var)) + "|" + hf_hdr_val->text + "|" + v.text;
                controller.Word().SetVariantHeaderFooter(cur_var, hf_hdr_val->text, v.text);
              })
              .With(Grow())),
    Row {
      Text(Tr(strings::btn_close_hf))
          .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
    }.With(
        Padding(EdgeInsets::Symmetric(10.0F, 4.0F)),
        Background(pal.accent),
        CornerRadius(4.0F),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller] { controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::None); }),
  }.With(
      Frame{.height = 34.0F},
      Spacing(6.0F),
      Padding(EdgeInsets::Symmetric(10.0F, 4.0F)),
      Background(pal.accent_soft),
      Border(pal.accent_border, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

} // namespace

[[huxerui::composable]]
View WordCanvasView(OfficeController controller, WordViewOptions options) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const OfficePalette pal = PaletteFor(DocumentFormat::Docx, controller.ThemeMode());
  if (controller.Format() != DocumentFormat::Docx) {
    return Column { Text(strings::empty_word).Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(32.0F), Grow(), Background(pal.desk_bg));
  }

  const bool page_mode = (controller.Word().LayoutMode() == WordLayoutMode::PageLayout);
  const bool show_ruler = options.show_ruler && controller.Word().ShowRuler();

  auto ctx_popup = UsePopup();
  auto mini_popup = UsePopup();
  auto mini_layer = UseState(std::make_shared<std::optional<LayerId>>());
  auto dismiss_mini = [mini_popup, mini_layer] {
    auto holder = static_cast<std::shared_ptr<std::optional<LayerId>>>(mini_layer);
    if (holder && holder->has_value()) {
      (void)mini_popup.Dismiss(**holder);
      holder->reset();
    }
  };
  auto app_handle = UseApplication();

  auto copy_to_clip = [controller, app_handle](bool cut) {
    const std::string t = cut ? controller.CutSelectionText() : controller.CopySelectionText();
    if (!t.empty()) {
      if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
        (void)cb->WriteText(t);
      }
    }
  };
  auto paste_from_clip = [controller, app_handle](bool plain_only = false) {
    if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
      if (auto sys = cb->ReadText(); sys && !sys->empty()) {
        controller.PasteRichAtSelection(*sys, plain_only);
      }
    }
  };

  auto open_selection_mini_bar = [mini_popup, mini_layer, dismiss_mini, pal, controller, copy_to_clip](Point pos) {
    dismiss_mini();
    auto holder = static_cast<std::shared_ptr<std::optional<LayerId>>>(mini_layer);
    const LayerId id = mini_popup.ShowAt(pos, [pal, controller, copy_to_clip](PopupContext ctx) -> View {
      const OfficeRun run_st = controller.Word().ActiveRunStyle();
      return OfficePopoverShell(
          Row {
            MiniToggle("B", pal, run_st.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [controller] { controller.Word().ToggleBold(); }),
            MiniToggle("I", pal, run_st.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                       [controller] { controller.Word().ToggleItalic(); }),
            MiniToggle("U", pal, run_st.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                       [controller] { controller.Word().ToggleUnderline(); }),
            MiniToggle("S", pal, run_st.strikethrough, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                       [controller] { controller.Word().ToggleStrike(); }),
            Column {}.With(Frame{.width = 1.0F, .height = 16.0F}, Background(pal.hairline)),
            MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                       [controller] { controller.Word().AdjustFontSize(2.0); }, 26.0F),
            MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller] { controller.Word().AdjustFontSize(-2.0); }, 26.0F),
            MiniIconToggle(IconKind::Highlighter, pal, !run_st.highlight.empty(), true,
                           [controller, hl = run_st.highlight] {
                             controller.Word().SetHighlight(hl.empty() ? "FFF59D" : "");
                           }, 24.0F),
            MiniToggle("A", pal, !run_st.color_rgb.empty(), true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [controller, col = run_st.color_rgb] {
                         controller.Word().SetColor(col.empty() ? "C00000" : "");
                       }, 24.0F),
            Column {}.With(Frame{.width = 1.0F, .height = 16.0F}, Background(pal.hairline)),
            MiniIconToggle(IconKind::AlignLeft, pal, false, true,
                           [controller] { controller.Word().SetAlign(ParagraphAlign::Left); }, 24.0F),
            MiniIconToggle(IconKind::AlignCenter, pal, false, true,
                           [controller] { controller.Word().SetAlign(ParagraphAlign::Center); }, 24.0F),
            MiniIconToggle(IconKind::AlignRight, pal, false, true,
                           [controller] { controller.Word().SetAlign(ParagraphAlign::Right); }, 24.0F),
            MiniIconToggle(IconKind::Copy, pal, false, true,
                           [copy_to_clip, ctx] {
                             copy_to_clip(false);
                             ctx.Dismiss();
                           }, 24.0F),
          }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Center)),
          362.0F, pal);
    }, PopupOptions{});
    if (holder) *holder = id;
  };

  auto open_word_para_ctx = [ctx_popup, pal, controller, copy_to_clip, paste_from_clip,
                             l_cut = Tr(strings::ctx_cut), l_copy = Tr(strings::ctx_copy), l_paste = Tr(strings::ctx_paste),
                             l_paste_plain = Tr(strings::ctx_paste_plain),
                             l_para_dlg = Tr(strings::ctx_paragraph_settings),
                             l_font_dlg = Tr(strings::ctx_font_settings),
                             l_fmt_copy = Tr(strings::ctx_format_painter), l_fmt_apply = Tr(strings::ctx_apply_format),
                             l_norm = Tr(strings::ctx_style_normal), l_h1 = Tr(strings::ctx_style_h1),
                             l_h2 = Tr(strings::ctx_style_h2), l_bul = Tr(strings::ctx_style_bullet),
                             l_ins_p = Tr(strings::ctx_insert_para_below), l_ins_t = Tr(strings::ctx_insert_table),
                             l_ins_pb = Tr(strings::ctx_insert_page_break), l_ins_fn = Tr(strings::ctx_insert_footnote),
                             l_link = Tr(strings::ctx_edit_link),
                             l_cmt = Tr(strings::ctx_add_comment), l_clr = Tr(strings::ctx_clear_format),
                             l_del = Tr(strings::ctx_delete_para),
                             l_img_props = Tr(strings::ctx_edit_image),
                             l_w_in = Tr(strings::ctx_wrap_inline), l_w_l = Tr(strings::ctx_wrap_left),
                             l_w_r = Tr(strings::ctx_wrap_right), l_w_bh = Tr(strings::ctx_wrap_behind),
                             l_w_fr = Tr(strings::ctx_wrap_front),
                             l_ch_edit = Tr(strings::ctx_edit_chart_data),
                             l_ch_bar = Tr(strings::ctx_chart_bar), l_ch_line = Tr(strings::ctx_chart_line),
                             l_ch_area = Tr(strings::btn_area_chart), l_ch_scatter = Tr(strings::btn_scatter_chart),
                             l_ch_pie = Tr(strings::ctx_chart_pie),
                             l_ch_doughnut = Tr(strings::btn_doughnut_chart), l_ch_radar = Tr(strings::btn_radar_chart),
                             l_eq_edit = Tr(strings::dlg_eq_title),
                             l_toc_upd = Tr(strings::ctx_update_toc),
                             l_toc_cfg = Tr(strings::ctx_edit_toc),
                             l_play_vid = Tr(strings::ctx_play_video)](std::size_t blk_idx, Point pos) {
    auto mini = [pal, controller](const PopupContext&) -> View {
      const OfficeRun run_st = controller.Word().ActiveRunStyle();
      return Row {
        MiniToggle("B", pal, run_st.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.Word().ToggleBold(); }),
        MiniToggle("I", pal, run_st.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [controller] { controller.Word().ToggleItalic(); }),
        MiniToggle("U", pal, run_st.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [controller] { controller.Word().ToggleUnderline(); }),
        MiniToggle("S", pal, run_st.strikethrough, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                   [controller] { controller.Word().ToggleStrike(); }),
        MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.Word().AdjustFontSize(2.0); }, 25.0F),
        MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.Word().AdjustFontSize(-2.0); }, 25.0F),
        MiniIconToggle(IconKind::Highlighter, pal, !run_st.highlight.empty(), true,
                       [controller, hl = run_st.highlight] {
                         controller.Word().SetHighlight(hl.empty() ? "FFF59D" : "");
                       }, 23.0F),
        MiniIconToggle(IconKind::AlignLeft, pal, false, true,
                       [controller] { controller.Word().SetAlign(ParagraphAlign::Left); }, 23.0F),
        MiniIconToggle(IconKind::AlignCenter, pal, false, true,
                       [controller] { controller.Word().SetAlign(ParagraphAlign::Center); }, 23.0F),
        MiniIconToggle(IconKind::AlignRight, pal, false, true,
                       [controller] { controller.Word().SetAlign(ParagraphAlign::Right); }, 23.0F),
      }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Center));
    };
    std::vector<OfficeMenuOption> opts = {
        {.label = l_cut, .shortcut = "Ctrl+X", .icon = IconKind::Cut, .on_select = [copy_to_clip] { copy_to_clip(true); }},
        {.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [copy_to_clip] { copy_to_clip(false); }},
        {.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [paste_from_clip] { paste_from_clip(false); }},
        {.label = l_paste_plain, .icon = IconKind::Paste, .on_select = [paste_from_clip] { paste_from_clip(true); }},
        {.is_divider = true},
    };
    const std::size_t active_blk = controller.Word().SelectedBlockIndex();
    if (const OfficeDocument* d = controller.Document(); d && d->AsWord() && active_blk < d->AsWord()->blocks.size()) {
      const auto& ab = d->AsWord()->blocks[active_blk];
      if (ab.kind == BlockKind::Image) {
        opts.push_back({.label = l_img_props, .icon = IconKind::Picture, .on_select = [ctx_popup, pal, controller, active_blk, pos] {
          ctx_popup.ShowAt(pos, [controller, pal, active_blk](PopupContext ctx) -> View {
            return OfficePopoverShell(ImagePropsPopoverBody(controller, pal, ctx, active_blk), 278.0F, pal);
          }, PopupOptions{});
        }});
        opts.push_back({.label = l_w_in, .icon = IconKind::Picture,
                        .checked = (ab.image_wrap == ImageWrapMode::Inline),
                        .on_select = [controller, active_blk] { controller.Word().SetImageBlockWrapMode(active_blk, ImageWrapMode::Inline); }});
        opts.push_back({.label = l_w_l, .icon = IconKind::AlignLeft,
                        .checked = (ab.image_wrap == ImageWrapMode::SquareLeft),
                        .on_select = [controller, active_blk] { controller.Word().SetImageBlockWrapMode(active_blk, ImageWrapMode::SquareLeft); }});
        opts.push_back({.label = l_w_r, .icon = IconKind::AlignRight,
                        .checked = (ab.image_wrap == ImageWrapMode::SquareRight),
                        .on_select = [controller, active_blk] { controller.Word().SetImageBlockWrapMode(active_blk, ImageWrapMode::SquareRight); }});
        opts.push_back({.label = l_w_bh, .icon = IconKind::Picture,
                        .checked = (ab.image_wrap == ImageWrapMode::BehindText),
                        .on_select = [controller, active_blk] { controller.Word().SetImageBlockWrapMode(active_blk, ImageWrapMode::BehindText); }});
        opts.push_back({.label = l_w_fr, .icon = IconKind::Picture,
                        .checked = (ab.image_wrap == ImageWrapMode::InFrontOfText),
                        .on_select = [controller, active_blk] { controller.Word().SetImageBlockWrapMode(active_blk, ImageWrapMode::InFrontOfText); }});
        opts.push_back({.is_divider = true});
      } else if (ab.kind == BlockKind::Chart) {
        opts.push_back({.label = l_ch_edit, .icon = IconKind::Chart, .on_select = [ctx_popup, pal, controller, active_blk, pos] {
          ctx_popup.ShowAt(pos, [controller, pal, active_blk](PopupContext ctx) -> View {
            return OfficePopoverShell(ChartDataPopoverBody(controller, pal, ctx, active_blk), 296.0F, pal);
          }, PopupOptions{});
        }});
        opts.push_back({.label = l_ch_bar, .icon = IconKind::Chart,
                        .checked = (ab.chart.kind == ChartKind::Bar),
                        .on_select = [controller, active_blk] { controller.Word().SetChartKind(active_blk, ChartKind::Bar); }});
        opts.push_back({.label = l_ch_line, .icon = IconKind::Chart,
                        .checked = (ab.chart.kind == ChartKind::Line),
                        .on_select = [controller, active_blk] { controller.Word().SetChartKind(active_blk, ChartKind::Line); }});
        opts.push_back({.label = l_ch_area, .icon = IconKind::Chart,
                        .checked = (ab.chart.kind == ChartKind::Area),
                        .on_select = [controller, active_blk] { controller.Word().SetChartKind(active_blk, ChartKind::Area); }});
        opts.push_back({.label = l_ch_scatter, .icon = IconKind::Chart,
                        .checked = (ab.chart.kind == ChartKind::Scatter),
                        .on_select = [controller, active_blk] { controller.Word().SetChartKind(active_blk, ChartKind::Scatter); }});
        opts.push_back({.label = l_ch_pie, .icon = IconKind::Palette,
                        .checked = (ab.chart.kind == ChartKind::Pie),
                        .on_select = [controller, active_blk] { controller.Word().SetChartKind(active_blk, ChartKind::Pie); }});
        opts.push_back({.label = l_ch_doughnut, .icon = IconKind::Palette,
                        .checked = (ab.chart.kind == ChartKind::Doughnut),
                        .on_select = [controller, active_blk] { controller.Word().SetChartKind(active_blk, ChartKind::Doughnut); }});
        opts.push_back({.label = l_ch_radar, .icon = IconKind::Sparkle,
                        .checked = (ab.chart.kind == ChartKind::Radar),
                        .on_select = [controller, active_blk] { controller.Word().SetChartKind(active_blk, ChartKind::Radar); }});
        opts.push_back({.is_divider = true});
      } else if (ab.kind == BlockKind::Paragraph && !ab.paragraph.math_expressions.empty()) {
        opts.push_back({.label = l_eq_edit, .icon = IconKind::FormulaFx,
                        .on_select = [ctx_popup, pal, controller, active_blk, expr = ab.paragraph.math_expressions.front(), pos] {
                          ctx_popup.ShowAt(pos, [controller, pal, active_blk, expr](PopupContext ctx) -> View {
                            return OfficePopoverShell(
                                EquationPopoverBody(controller, pal, ctx, std::make_pair(active_blk, std::size_t{0}), expr),
                                300.0F, pal);
                          }, PopupOptions{});
                        }});
        opts.push_back({.is_divider = true});
      } else if (ab.kind == BlockKind::Video) {
        opts.push_back({.label = l_play_vid, .icon = IconKind::Play,
                        .on_select = [ctx_popup, pal, doc = ControllerAccess::SharedDoc(controller), vid = ab.video, pos] {
                          ctx_popup.ShowAt(pos, [doc, vid, pal](PopupContext ctx) -> View {
                            return OfficePopoverShell(OfficeVideoPlayerPopoverBody(doc, vid, pal, ctx), 442.0F, pal);
                          }, PopupOptions{});
                        }});
        opts.push_back({.is_divider = true});
      } else if (ab.kind == BlockKind::Toc) {
        opts.push_back({.label = l_toc_upd, .icon = IconKind::NumberList, .on_select = [controller] {
          controller.Word().UpdateTableOfContents();
        }});
        opts.push_back({.label = l_toc_cfg, .icon = IconKind::TextBox, .on_select = [ctx_popup, pal, controller, active_blk, pos] {
          ctx_popup.ShowAt(pos, [controller, pal, active_blk](PopupContext ctx) -> View {
            return OfficePopoverShell(TocSettingsPopoverBody(controller, pal, ctx, active_blk), 282.0F, pal);
          }, PopupOptions{});
        }});
        opts.push_back({.is_divider = true});
      }
    }
    opts.push_back({.label = l_font_dlg, .icon = IconKind::TextCase, .on_select = [ctx_popup, pal, controller, pos] {
      ctx_popup.ShowAt(pos, [controller, pal](PopupContext ctx) -> View {
        return OfficePopoverShell(FontSettingsPopoverBody(controller, pal, ctx), 320.0F, pal);
      }, PopupOptions{});
    }});
    opts.push_back({.label = l_para_dlg, .icon = IconKind::LineSpacing, .on_select = [ctx_popup, pal, controller, pos] {
      ctx_popup.ShowAt(pos, [controller, pal](PopupContext ctx) -> View {
        return OfficePopoverShell(ParagraphSettingsPopoverBody(controller, pal, ctx), 352.0F, pal);
      }, PopupOptions{});
    }});
    opts.push_back({.label = controller.HasCopiedFormat() ? l_fmt_apply : l_fmt_copy, .icon = IconKind::Brush,
                    .checked = controller.HasCopiedFormat(),
                    .on_select = [controller] {
                      if (controller.HasCopiedFormat()) controller.ApplyCopiedFormatToSelection();
                      else controller.CopyFormatFromSelection();
                    }});
    opts.push_back({.label = l_clr, .icon = IconKind::Close, .on_select = [controller] { controller.Word().ClearFormatting(); }});
    opts.push_back({.is_divider = true});
    opts.push_back({.label = l_norm, .icon = IconKind::PageLayout, .on_select = [controller] { controller.Word().SetHeading(0); }});
    opts.push_back({.label = l_h1, .icon = IconKind::TextBox, .on_select = [controller] { controller.Word().SetHeading(1); }});
    opts.push_back({.label = l_h2, .icon = IconKind::TextBox, .on_select = [controller] { controller.Word().SetHeading(2); }});
    opts.push_back({.label = l_bul, .icon = IconKind::BulletList, .on_select = [controller] { controller.Word().ToggleList(false); }});
    opts.push_back({.is_divider = true});
    opts.push_back({.label = l_ins_p, .icon = IconKind::ParaPlus, .on_select = [controller, blk_idx] {
      controller.Word().InsertParagraphAfter(blk_idx);
    }});
    opts.push_back({.label = l_ins_t, .icon = IconKind::Table, .on_select = [controller] { controller.Word().InsertTable(3, 3); }});
    opts.push_back({.label = l_ins_pb, .icon = IconKind::PageBreak, .on_select = [controller] { controller.Word().InsertPageBreak(); }});
    opts.push_back({.label = l_ins_fn, .icon = IconKind::Comment, .on_select = [ctx_popup, pal, controller, pos] {
      ctx_popup.ShowAt(pos, [controller, pal](PopupContext ctx) -> View {
        return OfficePopoverShell(FootnotePopoverBody(controller, pal, ctx), 272.0F, pal);
      }, PopupOptions{});
    }});
    opts.push_back({.label = l_link, .icon = IconKind::Link, .on_select = [ctx_popup, pal, controller, pos] {
      const OfficeRun cur_r = controller.Word().ActiveRunStyle();
      const std::string sel_t = controller.Word().Selection().HasRange() ? controller.CopySelectionText() : std::string{};
      ctx_popup.ShowAt(pos, [controller, pal, u = cur_r.hyperlink, l = sel_t](PopupContext ctx) -> View {
        return OfficePopoverShell(HyperlinkPopoverBody(controller, pal, ctx, u, l), 276.0F, pal);
      }, PopupOptions{});
    }});
    opts.push_back({.label = l_cmt, .icon = IconKind::Comment, .on_select = [controller] {
      controller.Word().AddComment(ActionText(strings::reviewer), ActionText(strings::comment_note));
    }});
    opts.push_back({.is_divider = true});
    opts.push_back({.label = l_del, .icon = IconKind::Trash, .on_select = [controller] {
      controller.Word().DeleteSelectedBlock();
    }});
    ShowOfficeContextMenuAt(ctx_popup, pos, pal, std::move(mini), std::move(opts), 266.0F);
  };

  auto open_word_table_ctx = [ctx_popup, pal, controller, copy_to_clip, paste_from_clip,
                              l_cut = Tr(strings::ctx_cut), l_copy = Tr(strings::ctx_copy), l_paste = Tr(strings::ctx_paste),
                              l_ra = Tr(strings::ctx_insert_row_above), l_rb = Tr(strings::ctx_insert_row_below),
                              l_cl = Tr(strings::ctx_insert_col_left), l_cr = Tr(strings::ctx_insert_col_right),
                              l_dr = Tr(strings::ctx_delete_row), l_dc = Tr(strings::ctx_delete_col),
                              l_mg = Tr(strings::ctx_merge_cells), l_sp = Tr(strings::ctx_split_cell),
                              l_vt = Tr(strings::tbl_valign_top), l_vm = Tr(strings::tbl_valign_mid), l_vb = Tr(strings::tbl_valign_bot),
                              l_ba = Tr(strings::tbl_border_all), l_bo = Tr(strings::tbl_border_outer),
                              l_b3 = Tr(strings::tbl_border_threeline), l_bn = Tr(strings::tbl_border_none),
                              l_hr = Tr(strings::ctx_tbl_header_row), l_br = Tr(strings::ctx_tbl_banded_rows),
                              l_dist = Tr(strings::ctx_tbl_distribute_cols),
                              l_tprops = Tr(strings::ctx_table_props),
                              l_dt = Tr(strings::ctx_delete_table)](
                                 std::size_t blk_idx, std::size_t r, std::size_t c, Point pos) {
    const WordSelection cur_ws = controller.Word().Selection();
    if (!cur_ws.in_table_cell || !cur_ws.HasRange() || cur_ws.focus_block != blk_idx) {
      controller.Word().SelectTableCell(blk_idx, r, c);
    }
    bool hdr_on = false;
    bool band_on = false;
    TableBorderPreset cur_bp = TableBorderPreset::All;
    TableVerticalAlign cur_va = TableVerticalAlign::Center;
    if (const OfficeDocument* d = controller.Document(); d && d->AsWord() && blk_idx < d->AsWord()->blocks.size() &&
        d->AsWord()->blocks[blk_idx].kind == BlockKind::Table) {
      const auto& tb = d->AsWord()->blocks[blk_idx].table;
      hdr_on = !tb.rows.empty() && tb.rows.front().is_header_row;
      band_on = tb.banded_rows;
      cur_bp = tb.border_preset;
      if (r < tb.rows.size() && c < tb.rows[r].cells.size()) {
        cur_va = tb.rows[r].cells[c].vertical_align;
      }
    }
    auto mini = [pal, controller, blk_idx, r, c](const PopupContext& ctx) -> View {
      const OfficeRun run_st = controller.Word().ActiveRunStyle();
      Views swatches;
      for (const char* hex : {"E8F0FE", "E6F4EA", "FEF7E0", "FCE8E6", "F1F3F4", ""}) {
        const bool clear = (hex[0] == '\0');
        swatches.Add(Column {}.With(
                         Frame{.width = 14.0F, .height = 14.0F},
                         Background(clear ? Color::White() : ParseHexColor(hex, pal.accent_soft)),
                         Border(clear ? pal.danger : pal.border_strong, 1.0F),
                         CornerRadius(3.0F),
                         PointerCursor(PointerCursorKind::Hand))
                         .OnClick([controller, blk_idx, r, c, h = std::string(hex), ctx] {
                           controller.Word().SetTableCellFill(blk_idx, r, c, h);
                           ctx.Dismiss();
                         }));
      }
      return Column {
        Row {
          MiniToggle("B", pal, run_st.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [controller] { controller.Word().ToggleBold(); }),
          MiniToggle("I", pal, run_st.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                     [controller] { controller.Word().ToggleItalic(); }),
          MiniToggle("U", pal, run_st.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                     [controller] { controller.Word().ToggleUnderline(); }),
          MiniIconToggle(IconKind::Highlighter, pal, !run_st.highlight.empty(), true,
                         [controller, hl = run_st.highlight] {
                           controller.Word().SetHighlight(hl.empty() ? "FFF59D" : "");
                         }, 24.0F),
          Column {}.With(Frame{.width = 1.0F, .height = 16.0F}, Background(pal.hairline)),
          MiniIconToggle(IconKind::AlignLeft, pal, false, true,
                         [controller, blk_idx, r, c] { controller.Word().SetTableCellAlign(blk_idx, r, c, ParagraphAlign::Left); }, 24.0F),
          MiniIconToggle(IconKind::AlignCenter, pal, false, true,
                         [controller, blk_idx, r, c] { controller.Word().SetTableCellAlign(blk_idx, r, c, ParagraphAlign::Center); }, 24.0F),
          MiniIconToggle(IconKind::AlignRight, pal, false, true,
                         [controller, blk_idx, r, c] { controller.Word().SetTableCellAlign(blk_idx, r, c, ParagraphAlign::Right); }, 24.0F),
        }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
        Row {
          OfficeIcon(IconKind::FillBucket, pal.ink_secondary, 13.0F),
          Row { std::move(swatches) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 3.0F, .left = 2.0F}), CrossAlign(CrossAxisAlignment::Center)),
      }.With(Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Stretch));
    };
    ShowOfficeContextMenuAt(ctx_popup, pos, pal, std::move(mini), {
        {.label = l_cut, .shortcut = "Ctrl+X", .icon = IconKind::Cut, .on_select = [copy_to_clip] { copy_to_clip(true); }},
        {.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [copy_to_clip] { copy_to_clip(false); }},
        {.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [paste_from_clip] { paste_from_clip(false); }},
        {.is_divider = true},
        {.label = l_ra, .icon = IconKind::RowPlus, .on_select = [controller, blk_idx, r] { controller.Word().InsertTableRow(blk_idx, r, false); }},
        {.label = l_rb, .icon = IconKind::RowPlus, .on_select = [controller, blk_idx, r] { controller.Word().InsertTableRow(blk_idx, r, true); }},
        {.label = l_cl, .icon = IconKind::ColPlus, .on_select = [controller, blk_idx, c] { controller.Word().InsertTableColumn(blk_idx, c, false); }},
        {.label = l_cr, .icon = IconKind::ColPlus, .on_select = [controller, blk_idx, c] { controller.Word().InsertTableColumn(blk_idx, c, true); }},
        {.is_divider = true},
        {.label = l_mg, .icon = IconKind::Table, .on_select = [controller, blk_idx] { controller.Word().MergeSelectedTableCells(blk_idx); }},
        {.label = l_sp, .icon = IconKind::Grid, .on_select = [controller, blk_idx, r, c] { controller.Word().SplitTableCell(blk_idx, r, c); }},
        {.label = l_dist, .icon = IconKind::Grid, .on_select = [controller, blk_idx] { controller.Word().DistributeTableColumnsEvenly(blk_idx); }},
        {.is_divider = true},
        {.label = l_vt, .checked = (cur_va == TableVerticalAlign::Top),
         .on_select = [controller, blk_idx, r, c] { controller.Word().SetTableCellVerticalAlign(blk_idx, r, c, TableVerticalAlign::Top); }},
        {.label = l_vm, .checked = (cur_va == TableVerticalAlign::Center),
         .on_select = [controller, blk_idx, r, c] { controller.Word().SetTableCellVerticalAlign(blk_idx, r, c, TableVerticalAlign::Center); }},
        {.label = l_vb, .checked = (cur_va == TableVerticalAlign::Bottom),
         .on_select = [controller, blk_idx, r, c] { controller.Word().SetTableCellVerticalAlign(blk_idx, r, c, TableVerticalAlign::Bottom); }},
        {.is_divider = true},
        {.label = l_ba, .icon = IconKind::Borders, .checked = (cur_bp == TableBorderPreset::All),
         .on_select = [controller, blk_idx] { controller.Word().SetTableBorderPreset(blk_idx, TableBorderPreset::All); }},
        {.label = l_bo, .icon = IconKind::Borders, .checked = (cur_bp == TableBorderPreset::OuterBox),
         .on_select = [controller, blk_idx] { controller.Word().SetTableBorderPreset(blk_idx, TableBorderPreset::OuterBox); }},
        {.label = l_b3, .icon = IconKind::Borders, .checked = (cur_bp == TableBorderPreset::ThreeLine),
         .on_select = [controller, blk_idx] { controller.Word().SetTableBorderPreset(blk_idx, TableBorderPreset::ThreeLine); }},
        {.label = l_bn, .icon = IconKind::Borders, .checked = (cur_bp == TableBorderPreset::None),
         .on_select = [controller, blk_idx] { controller.Word().SetTableBorderPreset(blk_idx, TableBorderPreset::None); }},
        {.label = l_hr, .checked = hdr_on, .on_select = [controller, blk_idx] { controller.Word().ToggleTableHeaderRow(blk_idx); }},
        {.label = l_br, .checked = band_on, .on_select = [controller, blk_idx] { controller.Word().ToggleTableBandedRows(blk_idx); }},
        {.label = l_tprops, .icon = IconKind::Table, .on_select = [ctx_popup, pal, controller, blk_idx, pos] {
          ctx_popup.ShowAt(pos, [controller, pal, blk_idx](PopupContext ctx) -> View {
            return OfficePopoverShell(TablePropertiesPopoverBody(controller, pal, ctx, blk_idx), 320.0F, pal);
          }, PopupOptions{});
        }},
        {.is_divider = true},
        {.label = l_dr, .icon = IconKind::Trash, .on_select = [controller, blk_idx, r] { controller.Word().DeleteTableRow(blk_idx, r); }},
        {.label = l_dc, .icon = IconKind::Trash, .on_select = [controller, blk_idx, c] { controller.Word().DeleteTableColumn(blk_idx, c); }},
        {.label = l_dt, .icon = IconKind::Trash, .on_select = [controller, blk_idx] {
          controller.Word().SelectBlock(blk_idx);
          controller.Word().DeleteSelectedBlock();
        }},
    }, 244.0F);
  };

  auto ruler_page = UseState(WordRulerPage{});
  internal::WordEditorCallbacks editor_cbs{
      .on_paragraph_context_menu = [open_word_para_ctx, dismiss_mini](std::size_t idx, Point pos) {
        dismiss_mini();
        open_word_para_ctx(idx, pos);
      },
      .on_table_context_menu = [open_word_table_ctx, dismiss_mini](std::size_t idx, std::size_t r, std::size_t c, Point pos) {
        dismiss_mini();
        open_word_table_ctx(idx, r, c, pos);
      },
      .on_selection_toolbar = [open_selection_mini_bar](Point pos) {
        open_selection_mini_bar(pos);
      },
      .on_dismiss_selection_toolbar = [dismiss_mini] {
        dismiss_mini();
      },
      .on_link_activated = [controller](std::string_view url) {
        ControllerAccess::ActivateLink(controller, url);
      },
      .on_play_video = [controller, ctx_popup, pal, dismiss_mini](const OfficeVideo& vid, Point pos) {
        dismiss_mini();
        auto doc = ControllerAccess::SharedDoc(controller);
        ctx_popup.ShowAt(pos, [doc, vid, pal](PopupContext ctx) -> View {
          return OfficePopoverShell(OfficeVideoPlayerPopoverBody(doc, vid, pal, ctx), 442.0F, pal);
        }, PopupOptions{});
      },
      .on_edit_equation = [controller, ctx_popup, pal, dismiss_mini](
                              std::size_t blk_idx, std::size_t expr_idx, std::string expr, Point pos) {
        dismiss_mini();
        ctx_popup.ShowAt(pos, [controller, pal, blk_idx, expr_idx, expr = std::move(expr)](PopupContext ctx) -> View {
          return OfficePopoverShell(
              EquationPopoverBody(controller, pal, ctx, std::make_pair(blk_idx, expr_idx), expr),
              300.0F, pal);
        }, PopupOptions{});
      },
  };
  if (page_mode && show_ruler) {
    editor_cbs.on_ruler_page = [ruler_page](WordRulerPage page) { ruler_page = page; };
  }
  const bool split_view = controller.Word().SplitView();
  View document_surface = split_view
                              ? View(Column {
                                    internal::WordRichDocumentSurface(controller, options, editor_cbs),
                                    Row {}.With(Frame{.height = 2.0F}, Background(pal.hairline)),
                                    internal::WordRichDocumentSurface(controller, options, std::move(editor_cbs)),
                                }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)))
                              : internal::WordRichDocumentSurface(controller, options, std::move(editor_cbs));

  Views root;
  const HeaderFooterEditTarget hf_mode = controller.Word().HeaderFooterEditMode();
  const std::uint64_t cur_meta_rev = internal::ControllerAccess::MetaRevision(controller);
  auto last_meta_rev = UseState<std::uint64_t>(std::uint64_t{cur_meta_rev});
  if (last_meta_rev != cur_meta_rev) {
    last_meta_rev = cur_meta_rev;
    dismiss_mini();
  } else if (hf_mode != HeaderFooterEditTarget::None) {
    dismiss_mini();
  }

  if (page_mode && show_ruler) {
    root.Add(WordRuler(controller, ruler_page, Axis::Horizontal, pal, options.editable));
  }
  if (page_mode && options.editable && hf_mode != HeaderFooterEditTarget::None) {
    root.Add(WordHeaderFooterEditBar(controller, pal));
  }
  if (page_mode && show_ruler) {
    root.Add(
        Row {
          WordRuler(controller, ruler_page, Axis::Vertical, pal, options.editable),
          std::move(document_surface),
        }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
  } else {
    root.Add(std::move(document_surface));
  }
  return Column { std::move(root) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View SpreadsheetFormulaBar(OfficeController controller, bool editable) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx, controller.ThemeMode());
  const CellSelection sel = controller.Spreadsheet().ActiveCellSelection();
  const std::string addr = sel.Address();
  std::string formula_text = controller.Spreadsheet().ActiveFormulaBarText();
  bool is_ghost_spill_formula = false;
  if (const OfficeDocument* doc = controller.Document(); doc && doc->AsWorkbook()) {
    const std::size_t si = controller.Spreadsheet().ActiveSheetIndex();
    if (si < doc->AsWorkbook()->sheets.size()) {
      const auto& ws = doc->AsWorkbook()->sheets[si];
      if (const OfficeCell* ac = ws.CellAt(sel.anchor_row, sel.anchor_col); ac && ac->is_spilled && ac->formula.empty()) {
        // Locate dynamic-array spill anchor cell (Excel shows its formula in muted gray italic in the formula bar)
        std::uint32_t ar = sel.anchor_row;
        std::uint32_t ac_col = sel.anchor_col;
        while (ar > 1) {
          const OfficeCell* up = ws.CellAt(ar - 1, ac_col);
          if (!up) break;
          --ar;
          if (!up->formula.empty()) break;
          if (!up->is_spilled) { ++ar; break; }
        }
        if (const OfficeCell* cand = ws.CellAt(ar, ac_col); !cand || cand->formula.empty()) {
          while (ac_col > 1) {
            const OfficeCell* lf = ws.CellAt(ar, ac_col - 1);
            if (!lf) break;
            --ac_col;
            if (!lf->formula.empty()) break;
            if (!lf->is_spilled) { ++ac_col; break; }
          }
        }
        if (const OfficeCell* anchor_cell = ws.CellAt(ar, ac_col); anchor_cell && !anchor_cell->formula.empty()) {
          formula_text = "=" + anchor_cell->formula;
          is_ghost_spill_formula = true;
        }
      }
    }
  }
  const std::string active_draft = controller.Spreadsheet().ActiveFormulaDraft();
  const std::uint64_t doc_rev = internal::ControllerAccess::DocRevision(controller);

  auto input_val = UseState(TextEditingValue::FromText(formula_text));
  auto name_box_val = UseState(TextEditingValue::FromText(addr));
  auto synced_addr = UseState(std::string(addr));
  auto synced_doc_rev = UseState(std::uint64_t{doc_rev});
  auto synced_draft = UseState(std::string{});

  const std::string& prev_addr = synced_addr;
  const std::string& prev_draft = synced_draft;
  if (!active_draft.empty() && active_draft != prev_draft) {
    input_val = TextEditingValue::FromText(active_draft);
    synced_draft = active_draft;
  } else if (prev_addr != addr || synced_doc_rev != doc_rev) {
    input_val = TextEditingValue::FromText(formula_text);
    name_box_val = TextEditingValue::FromText(addr);
    synced_addr = addr;
    synced_doc_rev = doc_rev;
    synced_draft = std::string{};
  }

  auto fx_theme = CompactInputTheme(pal.accent, true, 12.5F, FontWeight::Regular,
                                    is_ghost_spill_formula ? pal.ink_muted : pal.ink, 24.0F);
  auto nb_theme = CompactInputTheme(pal.accent, true, 12.0F, FontWeight::Medium, pal.ink, 24.0F);

  // Live Formula Function Autocomplete & Signature Strip when typing a function prefix after '='
  struct FnHint {
    const char* name;
    const char* sig;
  };
  static constexpr FnHint kFnHints[] = {
      {"SUM", "SUM(num1, [num2], ...)"},
      {"AVERAGE", "AVERAGE(num1, [num2], ...)"},
      {"IF", "IF(cond, true_val, [false_val])"},
      {"IFS", "IFS(cond1, val1, ...)"},
      {"IFERROR", "IFERROR(value, fallback)"},
      {"SUMIF", "SUMIF(range, criteria, [sum_range])"},
      {"SUMIFS", "SUMIFS(sum_range, crit_rng1, crit1, ...)"},
      {"COUNTIF", "COUNTIF(range, criteria)"},
      {"COUNTIFS", "COUNTIFS(crit_rng1, crit1, ...)"},
      {"VLOOKUP", "VLOOKUP(lookup, table, col, [approx])"},
      {"XLOOKUP", "XLOOKUP(lookup, lookup_arr, return_arr, [if_not_found])"},
      {"INDEX", "INDEX(range, row_num, [col_num])"},
      {"MATCH", "MATCH(lookup, range, [match_type])"},
      {"DATE", "DATE(year, month, day)"},
      {"DATEDIF", "DATEDIF(start, end, unit)"},
      {"EDATE", "EDATE(start_date, months)"},
      {"EOMONTH", "EOMONTH(start_date, months)"},
      {"NETWORKDAYS", "NETWORKDAYS(start_date, end_date)"},
      {"LET", "LET(name1, val1, [name2, val2], calc)"},
      {"TEXT", "TEXT(value, format_text)"},
      {"TEXTJOIN", "TEXTJOIN(delim, ignore_empty, text1, ...)"},
      {"TEXTSPLIT", "TEXTSPLIT(text, col_delim, [row_delim], [ignore_empty])"},
      {"TEXTBEFORE", "TEXTBEFORE(text, delim, [instance], [match_mode], [match_end])"},
      {"TEXTAFTER", "TEXTAFTER(text, delim, [instance], [match_mode], [match_end])"},
      {"SEQUENCE", "SEQUENCE(rows, [cols], [start], [step])"},
      {"TRANSPOSE", "TRANSPOSE(array)"},
      {"FILTER", "FILTER(array, include, [if_empty])"},
      {"UNIQUE", "UNIQUE(range)"},
      {"SORT", "SORT(range, [idx], [order])"},
      {"PMT", "PMT(rate, nper, pv, [fv])"},
      {"NPV", "NPV(rate, val1, ...)"},
      {"XNPV", "XNPV(rate, values, dates)"},
      {"IRR", "IRR(values)"},
      {"XIRR", "XIRR(values, dates)"},
      {"SUBTOTAL", "SUBTOTAL(func_num, ref1, ...)"},
      {"OFFSET", "OFFSET(ref, rows, cols, [h], [w])"},
      {"VSTACK", "VSTACK(array1, [array2], ...)"},
      {"HSTACK", "HSTACK(array1, [array2], ...)"},
      {"TAKE", "TAKE(array, rows, [cols])"},
      {"DROP", "DROP(array, rows, [cols])"},
      {"LAMBDA", "LAMBDA(param, ..., calc)"},
      {"MAP", "MAP(array, lambda)"},
      {"REDUCE", "REDUCE(init, array, lambda)"},
      {"REGEXMATCH", "REGEXMATCH(text, pattern, [case_insens])"},
      {"REGEXEXTRACT", "REGEXEXTRACT(text, pattern, [mode], [case_insens])"},
      {"REGEXREPLACE", "REGEXREPLACE(text, pattern, repl, [occ], [case_insens])"},
      {"CORREL", "CORREL(array1, array2)"},
      {"FORECAST.LINEAR", "FORECAST.LINEAR(x, known_y, known_x)"},
      {"ROUND", "ROUND(number, digits)"},
      {"LARGE", "LARGE(range, k)"},
      {"SMALL", "SMALL(range, k)"},
      {"RANK", "RANK(number, ref, [order])"},
      {"RANK.EQ", "RANK.EQ(number, ref, [order])"},
      {"RANK.AVG", "RANK.AVG(number, ref, [order])"},
      {"XMATCH", "XMATCH(lookup, lookup_arr, [match_mode], [search_mode])"},
      {"SORTBY", "SORTBY(array, by_arr1, [order1], ...)"},
      {"EXPAND", "EXPAND(array, rows, [cols], [pad_with])"},
      {"WRAPROWS", "WRAPROWS(vector, wrap_count, [pad_with])"},
      {"WRAPCOLS", "WRAPCOLS(vector, wrap_count, [pad_with])"},
      {"GROUPBY", "GROUPBY(row_fields, values, func, [headers], [total], [sort], [filter])"},
      {"PIVOTBY", "PIVOTBY(row_fields, col_fields, values, func, [headers], ...)"},
      {"AGGREGATE", "AGGREGATE(func_num, options, ref1, [ref2/k])"},
      {"ADDRESS", "ADDRESS(row_num, col_num, [abs_num], [a1], [sheet])"},
      {"FORMULATEXT", "FORMULATEXT(reference)"},
      {"SHEET", "SHEET([value])"},
      {"SHEETS", "SHEETS([reference])"},
      {"HYPERLINK", "HYPERLINK(link_location, [friendly_name])"},
      {"AREAS", "AREAS(reference)"},
      {"RAND", "RAND()"},
      {"RANDBETWEEN", "RANDBETWEEN(bottom, top)"},
      {"RANDARRAY", "RANDARRAY([rows], [cols], [min], [max], [whole])"},
      {"RATE", "RATE(nper, pmt, pv, [fv], [type], [guess])"},
      {"NPER", "NPER(rate, pmt, pv, [fv], [type])"},
      {"IPMT", "IPMT(rate, per, nper, pv, [fv], [type])"},
      {"PPMT", "PPMT(rate, per, nper, pv, [fv], [type])"},
      {"CUMIPMT", "CUMIPMT(rate, nper, pv, start, end, type)"},
      {"CUMPRINC", "CUMPRINC(rate, nper, pv, start, end, type)"},
      {"MIRR", "MIRR(values, finance_rate, reinvest_rate)"},
      {"EFFECT", "EFFECT(nominal_rate, npery)"},
      {"NOMINAL", "NOMINAL(effect_rate, npery)"},
      {"DDB", "DDB(cost, salvage, life, period, [factor])"},
      {"SYD", "SYD(cost, salvage, life, per)"},
      {"DB", "DB(cost, salvage, life, period, [month])"},
      {"VDB", "VDB(cost, salvage, life, start, end, [factor], [no_switch])"},
      {"FVSCHEDULE", "FVSCHEDULE(principal, schedule)"},
      {"WORKDAY", "WORKDAY(start_date, days, [holidays])"},
      {"WORKDAY.INTL", "WORKDAY.INTL(start_date, days, [weekend], [holidays])"},
      {"NETWORKDAYS.INTL", "NETWORKDAYS.INTL(start_date, end_date, [weekend], [holidays])"},
      {"WEEKNUM", "WEEKNUM(serial_num, [return_type])"},
      {"ISOWEEKNUM", "ISOWEEKNUM(date)"},
      {"YEARFRAC", "YEARFRAC(start_date, end_date, [basis])"},
      {"DAYS360", "DAYS360(start_date, end_date, [method])"},
      {"DATEVALUE", "DATEVALUE(date_text)"},
      {"TIMEVALUE", "TIMEVALUE(time_text)"},
      {"STDEV.S", "STDEV.S(num1, [num2], ...)"},
      {"STDEV.P", "STDEV.P(num1, [num2], ...)"},
      {"VAR.S", "VAR.S(num1, [num2], ...)"},
      {"VAR.P", "VAR.P(num1, [num2], ...)"},
      {"PERCENTILE.INC", "PERCENTILE.INC(array, k)"},
      {"PERCENTILE.EXC", "PERCENTILE.EXC(array, k)"},
      {"QUARTILE.INC", "QUARTILE.INC(array, quart)"},
      {"QUARTILE.EXC", "QUARTILE.EXC(array, quart)"},
      {"PERCENTRANK.INC", "PERCENTRANK.INC(array, x, [sig])"},
      {"MODE.SNGL", "MODE.SNGL(num1, [num2], ...)"},
      {"GEOMEAN", "GEOMEAN(num1, [num2], ...)"},
      {"HARMEAN", "HARMEAN(num1, [num2], ...)"},
      {"TRIMMEAN", "TRIMMEAN(array, percent)"},
      {"DEVSQ", "DEVSQ(num1, [num2], ...)"},
      {"AVEDEV", "AVEDEV(num1, [num2], ...)"},
      {"SKEW", "SKEW(num1, [num2], ...)"},
      {"KURT", "KURT(num1, [num2], ...)"},
      {"FREQUENCY", "FREQUENCY(data_array, bins_array)"},
      {"SLOPE", "SLOPE(known_y, known_x)"},
      {"INTERCEPT", "INTERCEPT(known_y, known_x)"},
      {"RSQ", "RSQ(known_y, known_x)"},
      {"STEYX", "STEYX(known_y, known_x)"},
      {"COVARIANCE.P", "COVARIANCE.P(array1, array2)"},
      {"COVARIANCE.S", "COVARIANCE.S(array1, array2)"},
      {"LINEST", "LINEST(known_y, [known_x], [const], [stats])"},
      {"TREND", "TREND(known_y, [known_x], [new_x], [const])"},
      {"GROWTH", "GROWTH(known_y, [known_x], [new_x], [const])"},
      {"NORM.DIST", "NORM.DIST(x, mean, std_dev, cumulative)"},
      {"NORM.INV", "NORM.INV(probability, mean, std_dev)"},
      {"NORM.S.DIST", "NORM.S.DIST(z, cumulative)"},
      {"NORM.S.INV", "NORM.S.INV(probability)"},
      {"CONFIDENCE.NORM", "CONFIDENCE.NORM(alpha, std_dev, size)"},
      {"T.DIST", "T.DIST(x, deg_freedom, cumulative)"},
      {"T.DIST.2T", "T.DIST.2T(x, deg_freedom)"},
      {"T.INV.2T", "T.INV.2T(probability, deg_freedom)"},
      {"CHISQ.DIST", "CHISQ.DIST(x, deg_freedom, cumulative)"},
      {"BINOM.DIST", "BINOM.DIST(number_s, trials, prob_s, cumulative)"},
      {"POISSON.DIST", "POISSON.DIST(x, mean, cumulative)"},
      {"MMULT", "MMULT(array1, array2)"},
      {"MDETERM", "MDETERM(array)"},
      {"MINVERSE", "MINVERSE(array)"},
      {"MROUND", "MROUND(number, multiple)"},
      {"CEILING.MATH", "CEILING.MATH(number, [significance], [mode])"},
      {"FLOOR.MATH", "FLOOR.MATH(number, [significance], [mode])"},
      {"TRUNC", "TRUNC(number, [num_digits])"},
      {"QUOTIENT", "QUOTIENT(numerator, denominator)"},
      {"GCD", "GCD(num1, [num2], ...)"},
      {"LCM", "LCM(num1, [num2], ...)"},
      {"FACT", "FACT(number)"},
      {"COMBIN", "COMBIN(number, number_chosen)"},
      {"PERMUT", "PERMUT(number, number_chosen)"},
      {"SUMSQ", "SUMSQ(num1, [num2], ...)"},
      {"DEGREES", "DEGREES(angle)"},
      {"RADIANS", "RADIANS(angle)"},
      {"ATAN2", "ATAN2(x_num, y_num)"},
      {"ROMAN", "ROMAN(number)"},
      {"ARABIC", "ARABIC(text)"},
      {"BASE", "BASE(number, radix, [min_length])"},
      {"DECIMAL", "DECIMAL(text, radix)"},
      {"NUMBERVALUE", "NUMBERVALUE(text, [dec_sep], [group_sep])"},
      {"VALUETOTEXT", "VALUETOTEXT(value, [format])"},
      {"ARRAYTOTEXT", "ARRAYTOTEXT(array, [format])"},
      {"UNICODE", "UNICODE(text)"},
      {"UNICHAR", "UNICHAR(number)"},
      {"FIXED", "FIXED(number, [decimals], [no_commas])"},
      {"DOLLAR", "DOLLAR(number, [decimals])"},
      {"ENCODEURL", "ENCODEURL(text)"},
      {"ISERR", "ISERR(value)"},
      {"ISNA", "ISNA(value)"},
      {"ISFORMULA", "ISFORMULA(reference)"},
      {"ISEVEN", "ISEVEN(number)"},
      {"ISODD", "ISODD(number)"},
      {"ERROR.TYPE", "ERROR.TYPE(error_val)"},
      {"TYPE", "TYPE(value)"},
      {"CELL", "CELL(info_type, [reference])"},
      {"DSUM", "DSUM(database, field, criteria)"},
      {"DAVERAGE", "DAVERAGE(database, field, criteria)"},
      {"DCOUNT", "DCOUNT(database, field, criteria)"},
      {"DCOUNTA", "DCOUNTA(database, field, criteria)"},
      {"DMAX", "DMAX(database, field, criteria)"},
      {"DMIN", "DMIN(database, field, criteria)"},
      {"DGET", "DGET(database, field, criteria)"},
      {"DEC2HEX", "DEC2HEX(number, [places])"},
      {"HEX2DEC", "HEX2DEC(number)"},
      {"DEC2BIN", "DEC2BIN(number, [places])"},
      {"BIN2DEC", "BIN2DEC(number)"},
      {"BITAND", "BITAND(num1, num2)"},
      {"BITOR", "BITOR(num1, num2)"},
      {"BITXOR", "BITXOR(num1, num2)"},
      {"BITLSHIFT", "BITLSHIFT(number, shift)"},
      {"BITRSHIFT", "BITRSHIFT(number, shift)"},
      {"CONVERT", "CONVERT(number, from_unit, to_unit)"},
  };
  Views hints_row;
  std::string cur_fx = input_val->text;
  if (editable && cur_fx.size() >= 2 && cur_fx.front() == '=') {
    std::size_t tok_start = cur_fx.size();
    while (tok_start > 1 &&
           (std::isalnum(static_cast<unsigned char>(cur_fx[tok_start - 1])) || cur_fx[tok_start - 1] == '.')) {
      --tok_start;
    }
    std::string prefix = cur_fx.substr(tok_start);
    for (char& ch : prefix) ch = static_cast<char>(std::toupper(static_cast<unsigned char>(ch)));
    if (!prefix.empty()) {
      int shown = 0;
      for (const auto& h : kFnHints) {
        if (std::string_view(h.name).starts_with(prefix)) {
          std::string completed = cur_fx.substr(0, tok_start) + std::string(h.name) + "(";
          hints_row.Add(
              Row {
                Text(h.sig).Style(TextStyle{Font::Monospace(10.5F), pal.accent_ink}),
              }.With(
                  Padding(EdgeInsets::Symmetric(7.0F, 3.0F)),
                  Background(pal.accent_soft),
                  Border(pal.accent_border, 1.0F),
                  CornerRadius(4.0F),
                  PointerCursor(PointerCursorKind::Hand))
                  .OnClick([controller, input_val, synced_draft, completed] {
                    input_val = TextEditingValue::FromText(completed);
                    synced_draft = completed;
                    controller.Spreadsheet().SetFormulaEditingDraft(true, completed);
                  }));
          if (++shown >= 5) break;
        }
      }
    }
  }

  View bar = Row {
    Theme(nb_theme,
          TextField(name_box_val)
              .Align(TextAlign::Center)
              .OnChanged([name_box_val](const TextEditingValue& v) { name_box_val = v; })
              .OnSubmitted([controller, name_box_val, addr] {
                if (!controller.Spreadsheet().SelectCellByAddress(name_box_val->text)) {
                  name_box_val = TextEditingValue::FromText(addr);
                }
              })
              .With(Frame{.width = 86.0F, .height = 26.0F})),
    Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)),
    Row {
      MiniIconToggle(IconKind::Close, pal, false, editable, [controller, input_val, synced_draft, formula_text] {
        controller.Spreadsheet().SetFormulaEditingDraft(false, {});
        synced_draft = std::string{};
        input_val = TextEditingValue::FromText(formula_text);
      }, 22.0F),
      MiniIconToggle(IconKind::Check, pal, false, editable, [controller, input_val, synced_draft] {
        controller.Spreadsheet().SetFormulaEditingDraft(false, {});
        synced_draft = std::string{};
        controller.Spreadsheet().CommitFormulaBar(input_val->text);
      }, 22.0F),
      Text("fx")
          .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold).WithSlant(FontSlant::Italic),
                           pal.ink_secondary})
          .With(Padding(EdgeInsets::Symmetric(6.0F, 0.0F))),
    }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 0.0F)), CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)),
    Theme(fx_theme,
          TextField(input_val)
              .OnChanged([controller, input_val, synced_draft](const TextEditingValue& v) {
                input_val = v;
                synced_draft = v.text;
                const bool is_formula = (!v.text.empty() && v.text.front() == '=');
                controller.Spreadsheet().SetFormulaEditingDraft(is_formula, is_formula ? v.text : std::string{});
              })
              .OnSubmitted([controller, input_val, synced_draft] {
                controller.Spreadsheet().SetFormulaEditingDraft(false, {});
                synced_draft = std::string{};
                controller.Spreadsheet().CommitFormulaBar(input_val->text);
                controller.Spreadsheet().MoveCellSelection(1, 0);
              })
              .With(Grow(), Padding(EdgeInsets::Symmetric(6.0F, 0.0F)), Enabled{editable})),
  }.With(
      Frame{.height = 28.0F},
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));

  if (hints_row.Size() == 0) return bar;
  return Column {
    std::move(bar),
    Row { std::move(hints_row) }.With(
        Spacing(6.0F),
        Padding(EdgeInsets::Symmetric(10.0F, 4.0F)),
        Background(pal.chrome_bg),
        Border(pal.hairline, 1.0F),
        CrossAlign(CrossAxisAlignment::Center)),
  }.With(CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View SpreadsheetGridView(OfficeController controller, SpreadsheetViewOptions options) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx, controller.ThemeMode());
  bool has_sheets = false;
  if (controller.Format() == DocumentFormat::Xlsx) {
    ControllerAccess::SuppressObserveScope no_obs(controller);
    if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
      has_sheets = !d->AsWorkbook()->sheets.empty();
    }
  }
  if (!has_sheets) {
    return Column { Text(strings::empty_sheet).Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(24.0F), Grow(), Background(pal.surface));
  }

  auto ctx_popup = UsePopup();
  auto app_handle = UseApplication();

  auto open_sheet_chart_editor = [ctx_popup, pal, controller](std::size_t ci, Point pos) {
    ctx_popup.ShowAt(pos, [controller, pal, ci](PopupContext ctx) -> View {
      return OfficePopoverShell(SheetChartPopoverBody(controller, pal, ctx, ci), 312.0F, pal);
    }, PopupOptions{});
  };

  auto open_excel_ctx = [ctx_popup, pal, controller, app_handle, open_sheet_chart_editor,
                         l_cut = Tr(strings::ctx_cut), l_copy = Tr(strings::ctx_copy),
                         l_paste = Tr(strings::ctx_paste), l_paste_val = Tr(strings::ctx_paste_values),
                         l_paste_fml = Tr(strings::paste_formulas),
                         l_paste_fmt = Tr(strings::ctx_paste_format),
                         l_paste_tr = Tr(strings::paste_transpose), l_clr = Tr(strings::ctx_clear_content),
                         l_fmt_cells = Tr(strings::ctx_format_cells), l_cmt = Tr(strings::ctx_cell_comment),
                         l_ir = Tr(strings::btn_ins_row), l_ic = Tr(strings::btn_ins_col),
                         l_dr = Tr(strings::btn_del_row), l_dc = Tr(strings::btn_del_col),
                         l_rh = Tr(strings::ctx_row_height), l_cw = Tr(strings::ctx_col_width),
                         l_af = Tr(strings::ctx_autofit_col),
                         l_sum = Tr(strings::ctx_auto_sum), l_asc = Tr(strings::ctx_sort_asc),
                         l_desc = Tr(strings::ctx_sort_desc), l_msort = Tr(strings::ctx_multi_sort),
                         l_frz = Tr(strings::ctx_freeze_top), l_frz_col = Tr(strings::ctx_freeze_col),
                         l_merge = Tr(strings::btn_merge_center),
                         l_hr = Tr(strings::ctx_hide_row), l_hc = Tr(strings::ctx_hide_col),
                         l_unall = Tr(strings::ctx_unhide_all), l_unr = Tr(strings::ctx_unhide_rows),
                         l_unc = Tr(strings::ctx_unhide_cols),
                         l_cedit = Tr(strings::ctx_edit_chart_data), l_cbar = Tr(strings::ctx_chart_bar),
                          l_cline = Tr(strings::ctx_chart_line), l_carea = Tr(strings::btn_area_chart),
                          l_cscatter = Tr(strings::btn_scatter_chart), l_cpie = Tr(strings::ctx_chart_pie),
                          l_cdoughnut = Tr(strings::btn_doughnut_chart), l_cradar = Tr(strings::btn_radar_chart),
                          l_cref = Tr(strings::ctx_refresh_chart), l_cdel = Tr(strings::ctx_delete_chart)](
                            internal::SpreadsheetContextTarget target, std::uint32_t row, std::uint32_t col, Point pos) {
    if (target == internal::SpreadsheetContextTarget::Chart) {
      const std::size_t ci = static_cast<std::size_t>(row);
      ChartKind cur_k = ChartKind::Bar;
      if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
        const std::size_t si = controller.Spreadsheet().ActiveSheetIndex();
        if (si < d->AsWorkbook()->sheets.size() && ci < d->AsWorkbook()->sheets[si].charts.size()) {
          cur_k = d->AsWorkbook()->sheets[si].charts[ci].kind;
        }
      }
      ShowOfficeContextMenuAt(ctx_popup, pos, pal, {}, {
          {.label = l_cedit, .icon = IconKind::Chart, .on_select = [open_sheet_chart_editor, ci, pos] {
            open_sheet_chart_editor(ci, pos);
          }},
          {.label = l_cref, .icon = IconKind::AutoSum, .on_select = [controller, ci] {
            controller.Spreadsheet().RefreshSheetChartFromRange(ci, {});
          }},
          {.is_divider = true},
          {.label = l_cbar, .icon = IconKind::Chart, .checked = (cur_k == ChartKind::Bar),
           .on_select = [controller, ci] { controller.Spreadsheet().SetSheetChartKind(ci, ChartKind::Bar); }},
          {.label = l_cline, .icon = IconKind::Chart, .checked = (cur_k == ChartKind::Line),
           .on_select = [controller, ci] { controller.Spreadsheet().SetSheetChartKind(ci, ChartKind::Line); }},
          {.label = l_carea, .icon = IconKind::Chart, .checked = (cur_k == ChartKind::Area),
           .on_select = [controller, ci] { controller.Spreadsheet().SetSheetChartKind(ci, ChartKind::Area); }},
          {.label = l_cscatter, .icon = IconKind::Chart, .checked = (cur_k == ChartKind::Scatter),
           .on_select = [controller, ci] { controller.Spreadsheet().SetSheetChartKind(ci, ChartKind::Scatter); }},
          {.label = l_cpie, .icon = IconKind::Chart, .checked = (cur_k == ChartKind::Pie),
           .on_select = [controller, ci] { controller.Spreadsheet().SetSheetChartKind(ci, ChartKind::Pie); }},
          {.label = l_cdoughnut, .icon = IconKind::Palette, .checked = (cur_k == ChartKind::Doughnut),
           .on_select = [controller, ci] { controller.Spreadsheet().SetSheetChartKind(ci, ChartKind::Doughnut); }},
          {.label = l_cradar, .icon = IconKind::Sparkle, .checked = (cur_k == ChartKind::Radar),
           .on_select = [controller, ci] { controller.Spreadsheet().SetSheetChartKind(ci, ChartKind::Radar); }},
          {.is_divider = true},
          {.label = l_cdel, .icon = IconKind::Trash, .on_select = [controller, ci] {
            controller.Spreadsheet().RemoveSheetChart(ci);
          }},
      }, 228.0F);
      return;
    }
    if (target == internal::SpreadsheetContextTarget::RowHeader) {
      ShowOfficeContextMenuAt(ctx_popup, pos, pal, {}, {
          {.label = l_ir, .icon = IconKind::RowPlus, .on_select = [controller] { controller.Spreadsheet().InsertRowAtSelection(); }},
          {.label = l_dr, .icon = IconKind::Trash, .on_select = [controller] { controller.Spreadsheet().DeleteRowAtSelection(); }},
          {.is_divider = true},
          {.label = l_rh, .icon = IconKind::LineSpacing, .on_select = [ctx_popup, pal, controller, row, pos] {
            ctx_popup.ShowAt(pos, [controller, pal, row](PopupContext ctx) -> View {
              return OfficePopoverShell(RowColSizePopoverBody(controller, pal, ctx, true, row), 232.0F, pal);
            }, PopupOptions{});
          }},
          {.label = l_hr, .icon = IconKind::Table, .on_select = [controller] { controller.Spreadsheet().HideActiveRow(); }},
          {.label = l_unr, .icon = IconKind::Freeze, .on_select = [controller] { controller.Spreadsheet().UnhideAllRows(); }},
          {.is_divider = true},
          {.label = l_frz, .icon = IconKind::Freeze, .checked = controller.Spreadsheet().IsTopRowFrozen(),
           .on_select = [controller] { controller.Spreadsheet().ToggleFreezeTopRow(); }},
      }, 224.0F);
      return;
    }
    if (target == internal::SpreadsheetContextTarget::ColHeader) {
      ShowOfficeContextMenuAt(ctx_popup, pos, pal, {}, {
          {.label = l_ic, .icon = IconKind::ColPlus, .on_select = [controller] { controller.Spreadsheet().InsertColumnAtSelection(); }},
          {.label = l_dc, .icon = IconKind::Trash, .on_select = [controller] { controller.Spreadsheet().DeleteColumnAtSelection(); }},
          {.is_divider = true},
          {.label = l_cw, .icon = IconKind::LineSpacing, .on_select = [ctx_popup, pal, controller, col, pos] {
            ctx_popup.ShowAt(pos, [controller, pal, col](PopupContext ctx) -> View {
              return OfficePopoverShell(RowColSizePopoverBody(controller, pal, ctx, false, col), 248.0F, pal);
            }, PopupOptions{});
          }},
          {.label = l_af, .icon = IconKind::Grid, .on_select = [controller, col] { controller.Spreadsheet().AutoFitSheetColumn(col); }},
          {.is_divider = true},
          {.label = l_asc, .icon = IconKind::SortAsc, .on_select = [controller] { controller.Spreadsheet().SortActiveSheetByColumn(true); }},
          {.label = l_desc, .icon = IconKind::SortDesc, .on_select = [controller] { controller.Spreadsheet().SortActiveSheetByColumn(false); }},
          {.is_divider = true},
          {.label = l_hc, .icon = IconKind::Table, .on_select = [controller] { controller.Spreadsheet().HideActiveColumn(); }},
          {.label = l_unc, .icon = IconKind::Freeze, .on_select = [controller] { controller.Spreadsheet().UnhideAllColumns(); }},
          {.label = l_frz_col, .icon = IconKind::Freeze, .checked = controller.Spreadsheet().IsFirstColumnFrozen(),
           .on_select = [controller] { controller.Spreadsheet().ToggleFreezeFirstColumn(); }},
      }, 228.0F);
      return;
    }

    auto mini = [pal, controller](const PopupContext&) -> View {
      return Row {
        MiniToggle("B", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.Spreadsheet().ToggleActiveCellBold(); }),
        MiniToggle("I", pal, false, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [controller] { controller.Spreadsheet().ToggleActiveCellItalic(); }),
        MiniToggle("U", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [controller] { controller.Spreadsheet().ToggleActiveCellUnderline(); }),
        MiniIconToggle(IconKind::AlignLeft, pal, false, true,
                       [controller] { controller.Spreadsheet().SetActiveCellAlign(ParagraphAlign::Left); }, 24.0F),
        MiniIconToggle(IconKind::AlignCenter, pal, false, true,
                       [controller] { controller.Spreadsheet().SetActiveCellAlign(ParagraphAlign::Center); }, 24.0F),
        MiniIconToggle(IconKind::AlignRight, pal, false, true,
                       [controller] { controller.Spreadsheet().SetActiveCellAlign(ParagraphAlign::Right); }, 24.0F),
        MiniToggle("%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Percent); }, 24.0F),
      }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Center));
    };
    ShowOfficeContextMenuAt(ctx_popup, pos, pal, std::move(mini), {
        {.label = l_cut, .shortcut = "Ctrl+X", .icon = IconKind::Cut, .on_select = [controller, app_handle] {
          const std::string t = controller.CutSelectionText();
          if (!t.empty()) {
            if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) (void)cb->WriteText(t);
          }
        }},
        {.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [controller, app_handle] {
          const std::string t = controller.CopySelectionText();
          if (!t.empty()) {
            if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) (void)cb->WriteText(t);
          }
        }},
        {.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [controller, app_handle] {
          if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
            if (auto sys = cb->ReadText(); sys && !sys->empty()) controller.PasteTextAtSelection(*sys);
          }
        }},
        {.label = l_paste_val, .icon = IconKind::Paste, .on_select = [controller, app_handle] {
          std::string txt;
          if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
            if (auto sys = cb->ReadText(); sys && !sys->empty()) txt = *sys;
          }
          controller.Spreadsheet().PasteSpecial(txt, PasteMode::Values);
        }},
        {.label = l_paste_fml, .icon = IconKind::FormulaFx, .on_select = [controller, app_handle] {
          std::string txt;
          if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
            if (auto sys = cb->ReadText(); sys && !sys->empty()) txt = *sys;
          }
          controller.Spreadsheet().PasteSpecial(txt, PasteMode::Formulas);
        }},
        {.label = l_paste_fmt, .icon = IconKind::Brush, .on_select = [controller] {
          controller.Spreadsheet().PasteSpecial({}, PasteMode::Format);
        }},
        {.label = l_paste_tr, .icon = IconKind::Grid, .on_select = [controller, app_handle] {
          std::string txt;
          if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
            if (auto sys = cb->ReadText(); sys && !sys->empty()) txt = *sys;
          }
          controller.Spreadsheet().PasteSpecial(txt, PasteMode::Transpose);
        }},
        {.label = l_clr, .shortcut = "Del", .icon = IconKind::Close, .on_select = [controller] {
          controller.Spreadsheet().ClearActiveCell();
        }},
        {.is_divider = true},
        {.label = l_fmt_cells, .icon = IconKind::Palette, .on_select = [ctx_popup, pal, controller, pos] {
          ctx_popup.ShowAt(pos, [controller, pal](PopupContext ctx) -> View {
            return OfficePopoverShell(CellFormatPopoverBody(controller, pal, ctx), 296.0F, pal);
          }, PopupOptions{});
        }},
        {.label = l_cmt, .icon = IconKind::Comment, .on_select = [ctx_popup, pal, controller, pos] {
          ctx_popup.ShowAt(pos, [controller, pal](PopupContext ctx) -> View {
            return OfficePopoverShell(CellCommentPopoverBody(controller, pal, ctx), 268.0F, pal);
          }, PopupOptions{});
        }},
        {.is_divider = true},
        {.label = l_ir, .icon = IconKind::RowPlus, .on_select = [controller] { controller.Spreadsheet().InsertRowAtSelection(); }},
        {.label = l_ic, .icon = IconKind::ColPlus, .on_select = [controller] { controller.Spreadsheet().InsertColumnAtSelection(); }},
        {.label = l_dr, .icon = IconKind::Trash, .on_select = [controller] { controller.Spreadsheet().DeleteRowAtSelection(); }},
        {.label = l_dc, .icon = IconKind::Trash, .on_select = [controller] { controller.Spreadsheet().DeleteColumnAtSelection(); }},
        {.is_divider = true},
        {.label = l_sum, .icon = IconKind::AutoSum, .on_select = [controller] { controller.Spreadsheet().AutoSumActiveCell(); }},
        {.label = l_merge, .icon = IconKind::Table, .checked = controller.Spreadsheet().IsActiveSelectionMerged(),
         .on_select = [controller] { controller.Spreadsheet().ToggleMergeAndCenterSelection(); }},
        {.label = l_asc, .icon = IconKind::SortAsc, .on_select = [controller] { controller.Spreadsheet().SortActiveSheetByColumn(true); }},
        {.label = l_desc, .icon = IconKind::SortDesc, .on_select = [controller] { controller.Spreadsheet().SortActiveSheetByColumn(false); }},
        {.label = l_msort, .icon = IconKind::SortAsc, .on_select = [ctx_popup, pal, controller, pos] {
          ctx_popup.ShowAt(pos, [controller, pal](PopupContext ctx) -> View {
            return OfficePopoverShell(MultiSortPopoverBody(controller, pal, ctx), 292.0F, pal);
          }, PopupOptions{});
        }},
        {.label = l_frz, .icon = IconKind::Freeze, .checked = controller.Spreadsheet().IsTopRowFrozen(), .on_select = [controller] { controller.Spreadsheet().ToggleFreezeTopRow(); }},
        {.label = l_frz_col, .icon = IconKind::Freeze, .checked = controller.Spreadsheet().IsFirstColumnFrozen(), .on_select = [controller] { controller.Spreadsheet().ToggleFreezeFirstColumn(); }},
        {.is_divider = true},
        {.label = l_hr, .icon = IconKind::Table, .on_select = [controller] { controller.Spreadsheet().HideActiveRow(); }},
        {.label = l_hc, .icon = IconKind::Table, .on_select = [controller] { controller.Spreadsheet().HideActiveColumn(); }},
        {.label = l_unall, .icon = IconKind::Freeze, .on_select = [controller] {
          controller.Spreadsheet().UnhideAllRows();
          controller.Spreadsheet().UnhideAllColumns();
        }},
    }, 256.0F);
  };

  auto open_filter_popup = [ctx_popup, pal, controller](std::uint32_t col, Point pos) {
    ctx_popup.ShowAt(pos, [controller, pal, col](PopupContext ctx) -> View {
      return OfficePopoverShell(ColumnFilterPopoverBody(controller, pal, ctx, col), 248.0F, pal);
    }, PopupOptions{});
  };

  return internal::SpreadsheetGridSurface(
      controller, options,
      internal::SpreadsheetSurfaceCallbacks{
          .on_context_menu = open_excel_ctx,
          .on_filter_column = open_filter_popup,
          .on_edit_chart = open_sheet_chart_editor,
      });
}

[[huxerui::composable]]
View SheetRenamePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                            std::string current_name) {
  auto name_val = UseState(TextEditingValue::FromText(current_name));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F, {}, pal.surface);
  return Column {
    Text(Tr(strings::menu_rename_sheet))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(name_val)
              .Placeholder(Tr(strings::sheet_rename_placeholder))
              .OnChanged([name_val](const TextEditingValue& v) { name_val = v; })
              .OnSubmitted([controller, name_val, ctx] {
                if (!name_val->text.empty()) controller.Spreadsheet().RenameActiveSheet(name_val->text);
                ctx.Dismiss();
              })),
    Row {
      Spacer(),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(12.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, name_val, ctx] {
            if (!name_val->text.empty()) controller.Spreadsheet().RenameActiveSheet(name_val->text);
            ctx.Dismiss();
          }),
    }.With(CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

namespace {

struct SheetTabEntry {
  std::string name;
  std::string tab_color_rgb;
  bool operator==(const SheetTabEntry&) const = default;
};

struct SpreadsheetTabBarSnapshot {
  bool valid = false;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  std::size_t active_sheet = 0;
  bool allow_add = true;
  std::string locale_probe;
  std::vector<SheetTabEntry> sheets;
  bool operator==(const SpreadsheetTabBarSnapshot&) const = default;
};

SpreadsheetTabBarSnapshot ComputeSpreadsheetTabBarSnapshot(
    const OfficeController& controller, bool allow_add, const std::string& locale_probe) {
  ControllerAccess::SuppressObserveScope no_obs(controller);
  SpreadsheetTabBarSnapshot s;
  s.theme_mode = controller.ThemeMode();
  s.allow_add = allow_add;
  s.locale_probe = locale_probe;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->AsWorkbook()) return s;
  s.valid = true;
  s.active_sheet = controller.Spreadsheet().ActiveSheetIndex();
  const auto& ws_list = doc->AsWorkbook()->sheets;
  s.sheets.reserve(ws_list.size());
  for (const auto& ws : ws_list) {
    s.sheets.push_back(SheetTabEntry{ws.name, ws.tab_color_rgb});
  }
  return s;
}

[[huxerui::composable]]
View SpreadsheetTabBarBody(OfficeController controller, State<SpreadsheetTabBarSnapshot> snap_state) {
  const SpreadsheetTabBarSnapshot snap = snap_state;
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx, snap.theme_mode);
  if (!snap.valid) return Row {}.With(Frame{.height = 30.0F});

  const std::size_t active = snap.active_sheet;
  const bool allow_add = snap.allow_add;
  auto tab_popup = UsePopup();
  auto drag_from = UseState<std::optional<std::size_t>>(std::nullopt);
  auto drag_hover = UseState<std::optional<std::size_t>>(std::nullopt);
  Views tabs;
  tabs.Add(
      Row {
        OfficeIcon(IconKind::ChevronLeft, pal.ink_muted, 13.0F),
        OfficeIcon(IconKind::ChevronRight, pal.ink_muted, 13.0F),
      }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(6.0F, 0.0F)), CrossAlign(CrossAxisAlignment::Center)));

  const auto& sheets = snap.sheets;
  const std::optional<std::size_t> cur_drag = drag_from;
  const std::optional<std::size_t> cur_hover = drag_hover;
  for (std::size_t i = 0; i < sheets.size(); ++i) {
    const bool is_cur = (i == active);
    const bool is_dragging = (cur_drag.has_value() && *cur_drag == i);
    const bool show_drop_before = (cur_drag.has_value() && cur_hover.has_value() && *cur_hover == i && *cur_drag > i);
    const bool show_drop_after = (cur_drag.has_value() && cur_hover.has_value() && *cur_hover == i && *cur_drag < i);
    const std::string tab_hex = sheets[i].tab_color_rgb;
    const Color bar_color = !tab_hex.empty() ? ParseHexColor(tab_hex, pal.accent)
                                             : (is_cur ? pal.accent : Color::Transparent());
    const std::string sname = sheets[i].name;
    Views tab_row_parts;
    if (show_drop_before) {
      tab_row_parts.Add(Column {}.With(Frame{.width = 2.5F, .height = 24.0F}, Background(pal.accent), CornerRadius(1.25F)));
    }
    tab_row_parts.Add(
        Column {
          Row {
            Text(sname)
                .Style(TextStyle{
                    Font::System(12.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                    is_cur ? pal.accent_ink : pal.ink_secondary}),
          }.With(
              Frame{.height = 26.0F},
              Padding(EdgeInsets::Symmetric(14.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center)),
          Column {}.With(
              Frame{.height = !tab_hex.empty() ? 3.0F : 2.0F},
              Background(bar_color)),
        }.With(
            Background(is_dragging ? pal.accent_soft : (is_cur ? pal.surface : Color::Transparent())),
            Border(is_dragging ? pal.accent_border : (is_cur ? pal.hairline : Color::Transparent()), 1.0F),
            CornerRadius(CornerRadii{0.0F, 0.0F, 3.0F, 3.0F}),
            CrossAlign(CrossAxisAlignment::Stretch)));
    if (show_drop_after) {
      tab_row_parts.Add(Column {}.With(Frame{.width = 2.5F, .height = 24.0F}, Background(pal.accent), CornerRadius(1.25F)));
    }
    tabs.Add(
        Row { std::move(tab_row_parts) }.Key(i).With(
            CrossAlign(CrossAxisAlignment::Center),
            PointerCursor(PointerCursorKind::Hand))
            .On<ViewEvents::Hover>([i, drag_from, drag_hover](const HoverEvent& hev) {
              const std::optional<std::size_t> from = drag_from;
              if (!from.has_value()) return;
              if (hev.type == HoverEventType::Leave) {
                const std::optional<std::size_t> hov = drag_hover;
                if (hov.has_value() && *hov == i) drag_hover = std::nullopt;
              } else {
                drag_hover = i;
              }
            })
            .On<ViewEvents::Pointer>([controller, i, drag_from, drag_hover](const PointerEvent& ev) {
              if (ev.changed_button == PointerButton::Secondary) return;
              if (ev.type == PointerEventType::Cancel ||
                  (ev.type == PointerEventType::Move && !ev.IsButtonPressed(PointerButton::Primary))) {
                drag_from = std::nullopt;
                drag_hover = std::nullopt;
                return;
              }
              if (ev.type == PointerEventType::Down) {
                controller.Spreadsheet().SetActiveSheet(i);
                drag_from = i;
                drag_hover = i;
              } else if (ev.type == PointerEventType::Move && ev.IsButtonPressed(PointerButton::Primary)) {
                const std::optional<std::size_t> from = drag_from;
                if (from.has_value()) drag_hover = i;
              } else if (ev.type == PointerEventType::Up) {
                const std::optional<std::size_t> from = drag_from;
                drag_from = std::nullopt;
                drag_hover = std::nullopt;
                if (from.has_value() && *from != i) {
                  controller.Spreadsheet().MoveSheet(*from, i);
                }
              }
            })
            .On<ViewEvents::ContextMenuRequested>(
                [tab_popup, pal, controller, i, sname, sheet_count = sheets.size(),
                 l_new = Tr(strings::btn_new_sheet), l_dup = Tr(strings::btn_dup_sheet),
                 l_ren = Tr(strings::menu_rename_sheet), l_del = Tr(strings::btn_del_sheet),
                 l_clr = Tr(strings::menu_tab_color)](Point pos) {
                  controller.Spreadsheet().SetActiveSheet(i);
                  auto color_row = [pal, controller](const PopupContext& ctx) -> View {
                    Views dots;
                    for (const char* hex : {"217346", "2B579A", "D24726", "D97706", "7C3AED", ""}) {
                      const bool clear = (hex[0] == '\0');
                      const Color c = clear ? pal.surface : ParseHexColor(hex, pal.accent);
                      dots.Add(Column {}.With(
                                   Frame{.width = 18.0F, .height = 18.0F},
                                   Background(c),
                                   Border(clear ? pal.danger : pal.border_strong, 1.0F),
                                   CornerRadius(9.0F),
                                   PointerCursor(PointerCursorKind::Hand))
                                   .OnClick([controller, hex_s = std::string(hex), ctx] {
                                     controller.Spreadsheet().SetActiveSheetTabColor(hex_s);
                                     ctx.Dismiss();
                                   }));
                    }
                    return Row { std::move(dots) }.With(Spacing(5.0F), Padding(EdgeInsets::Symmetric(6.0F, 4.0F)),
                                                        CrossAlign(CrossAxisAlignment::Center));
                  };
                  std::vector<OfficeMenuOption> tab_opts{
                      {.label = l_new, .icon = IconKind::SheetPlus, .on_select = [controller] {
                        controller.Spreadsheet().AddSheet({});
                      }},
                      {.label = l_dup, .icon = IconKind::Duplicate, .on_select = [controller] {
                        controller.Spreadsheet().DuplicateActiveSheet();
                      }},
                      {.label = l_ren, .icon = IconKind::TrackEdit, .on_select = [tab_popup, pos, pal, controller, sname] {
                        tab_popup.ShowAt(Point{pos.x, std::max(40.0F, pos.y - 96.0F)},
                                         [controller, pal, sname](PopupContext ctx) -> View {
                                           return OfficePopoverShell(SheetRenamePopoverBody(controller, pal, ctx, sname), 228.0F, pal);
                                         }, PopupOptions{});
                      }},
                  };
                  if (i > 0) {
                    tab_opts.push_back({.label = "←", .icon = IconKind::ChevronLeft, .on_select = [controller, i] {
                      controller.Spreadsheet().MoveSheet(i, i - 1);
                    }});
                  }
                  if (i + 1 < sheet_count) {
                    tab_opts.push_back({.label = "→", .icon = IconKind::ChevronRight, .on_select = [controller, i] {
                      controller.Spreadsheet().MoveSheet(i, i + 1);
                    }});
                  }
                  tab_opts.push_back({.is_divider = true});
                  tab_opts.push_back({.label = l_del, .icon = IconKind::Trash, .on_select = [controller] {
                    controller.Spreadsheet().DeleteActiveSheet();
                  }});
                  ShowOfficeContextMenuAt(tab_popup, pos, pal, std::move(color_row), std::move(tab_opts), 192.0F);
                  (void)l_clr;
                }));
  }

  if (allow_add) {
    tabs.Add(
        Row {
          OfficeIcon(IconKind::ZoomPlus, pal.ink_secondary, 13.0F),
        }.With(
            Frame{.width = 24.0F, .height = 24.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(pal.surface),
            Border(pal.hairline, 1.0F),
            CornerRadius(12.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller] {
              controller.Spreadsheet().AddSheet({});
            }));
  }
  tabs.Add(Spacer());

  return Row { std::move(tabs) }.With(
      Frame{.height = 30.0F},
      Spacing(2.0F),
      Padding(EdgeInsets::Symmetric(4.0F, 0.0F)),
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Start))
      .On<ViewEvents::Hover>([drag_from, drag_hover](const HoverEvent& hev) {
        if (hev.type == HoverEventType::Leave) {
          drag_from = std::nullopt;
          drag_hover = std::nullopt;
        }
      });
}

} // namespace

[[huxerui::composable]]
View SpreadsheetTabBar(OfficeController controller, bool allow_add) {
  ControllerAccess::BindEvents(controller, UseEvents());
  auto snap_state = UseState<SpreadsheetTabBarSnapshot>({});
  const std::string locale_probe = Tr(strings::btn_new_sheet);
  snap_state = ComputeSpreadsheetTabBarSnapshot(controller, allow_add, locale_probe);

  Lifecycle([controller, allow_add, snap_state, locale_probe] {
    auto sync = [controller, allow_add, snap_state, locale_probe]() mutable {
      snap_state = ComputeSpreadsheetTabBarSnapshot(controller, allow_add, locale_probe);
    };
    sync();
    return ControllerAccess::SubscribeChanges(controller, std::move(sync));
  }, controller, allow_add, locale_probe);

  return SpreadsheetTabBarBody(controller, snap_state);
}

namespace {

struct SlideThumbCanvasModifier;

class SlideThumbCanvasExtension final : public NodeExtension {
public:
  SlideThumbCanvasExtension(ViewNode&, const SlideThumbCanvasModifier& mod);
  ~SlideThumbCanvasExtension() override {
    if (unsubscribe_) unsubscribe_();
  }
  void Update(ViewNode&, const SlideThumbCanvasModifier& mod);

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    ControllerAccess::SuppressObserveScope no_obs(controller_);
    auto doc = ControllerAccess::SharedDoc(controller_);
    if (!doc || !doc->AsPresentation() || slide_index_ >= doc->AsPresentation()->slides.size()) return;
    const auto& pr = *doc->AsPresentation();
    const Rect b = node.ContentBounds();
    internal::PaintSlideContent(labels_, paint, *doc, pr.slides[slide_index_], pr, b);
    if (is_hidden_) {
      paint.DrawRect(b, Color::Rgb(255, 255, 255, 0.48F));
    }
  }

private:
  static std::uint64_t SlideContentFingerprint(const Presentation& pr, std::size_t idx) noexcept {
    std::uint64_t h = 14695981039346656037ULL;
    auto mix = [&](std::uint64_t v) noexcept {
      h ^= v;
      h *= 1099511628211ULL;
    };
    auto mix_str = [&](std::string_view sv) noexcept {
      mix(sv.size());
      for (unsigned char ch : sv) mix(ch);
    };
    auto mix_d = [&](double d) noexcept {
      mix(static_cast<std::uint64_t>(std::llround(d * 100.0)));
    };
    mix(static_cast<std::uint64_t>(pr.theme));
    mix_d(pr.slide_width_pt);
    mix_d(pr.slide_height_pt);
    mix_str(pr.master.background_rgb);
    mix_str(pr.master.accent_rgb);
    mix_str(pr.master.title_color_rgb);
    mix_str(pr.master.body_color_rgb);
    mix_str(pr.master.font_family);
    mix_str(pr.master.header_text);
    mix_str(pr.master.footer_text);
    mix(pr.master.show_slide_number ? 1ULL : 0ULL);
    mix(pr.slides.size());
    if (idx >= pr.slides.size()) return h;
    const Slide& sl = pr.slides[idx];
    mix_str(sl.title);
    mix_str(sl.layout_name);
    mix_str(sl.background_rgb);
    mix(sl.hidden ? 1ULL : 0ULL);
    mix(static_cast<std::uint64_t>(sl.transition));
    mix(sl.elements.size());
    for (const auto& el : sl.elements) {
      mix(static_cast<std::uint64_t>(el.kind));
      mix(static_cast<std::uint64_t>(el.shape_kind));
      mix(static_cast<std::uint64_t>(el.align));
      mix_d(el.x_pt); mix_d(el.y_pt); mix_d(el.width_pt); mix_d(el.height_pt); mix_d(el.rotation_deg);
      mix_str(el.fill_rgb); mix_str(el.stroke_rgb); mix_str(el.text_rgb); mix_str(el.gradient_end_rgb);
      mix(el.has_shadow ? 1ULL : 0ULL);
      mix(el.dashed_stroke ? 1ULL : 0ULL);
      mix(el.paragraphs.size());
      for (const auto& p : el.paragraphs) {
        mix(p.runs.size());
        for (const auto& r : p.runs) {
          mix_str(r.text);
          mix_str(r.color_rgb);
          mix((r.bold ? 1ULL : 0ULL) | (r.italic ? 2ULL : 0ULL) | (r.underline ? 4ULL : 0ULL));
        }
      }
      if (el.table) {
        mix(el.table->rows.size());
        for (const auto& tr : el.table->rows) {
          for (const auto& tc : tr.cells) {
            mix_str(tc.background_rgb);
            for (const auto& tp : tc.paragraphs) {
              for (const auto& r : tp.runs) mix_str(r.text);
            }
          }
        }
      }
      if (el.chart) {
        mix(static_cast<std::uint64_t>(el.chart->kind));
        mix_str(el.chart->title);
        mix(el.chart->values.size());
        for (double v : el.chart->values) mix_d(v);
        mix(el.chart->extra_series.size());
      }
      mix_str(el.image_id);
      if (el.video) mix_str(el.video->title);
    }
    return h;
  }

  std::uint64_t CurrentFingerprint() const {
    ControllerAccess::SuppressObserveScope no_obs(controller_);
    auto doc = ControllerAccess::SharedDoc(controller_);
    if (!doc || !doc->AsPresentation()) return 0;
    return SlideContentFingerprint(*doc->AsPresentation(), slide_index_);
  }

  void Attach() {
    if (unsubscribe_) {
      unsubscribe_();
      unsubscribe_ = nullptr;
    }
    {
      ControllerAccess::SuppressObserveScope no_obs(controller_);
      last_doc_rev_ = ControllerAccess::DocRevision(controller_);
    }
    last_fingerprint_ = CurrentFingerprint();
    unsubscribe_ = ControllerAccess::SubscribeChanges(controller_, [this] {
      std::uint64_t dr = 0;
      {
        ControllerAccess::SuppressObserveScope no_obs(controller_);
        dr = ControllerAccess::DocRevision(controller_);
      }
      if (dr == last_doc_rev_) return;
      last_doc_rev_ = dr;
      const std::uint64_t fp = CurrentFingerprint();
      if (fp != last_fingerprint_) {
        last_fingerprint_ = fp;
        InvalidatePaint();
      }
    });
  }

  OfficeController controller_;
  std::size_t slide_index_ = 0;
  SlidePaintLabels labels_;
  bool is_hidden_ = false;
  std::uint64_t last_doc_rev_ = 0;
  std::uint64_t last_fingerprint_ = 0;
  std::function<void()> unsubscribe_;
};

struct SlideThumbCanvasModifier {
  using Extension = SlideThumbCanvasExtension;
  OfficeController controller;
  std::size_t slide_index = 0;
  SlidePaintLabels labels;
  bool is_hidden = false;
  bool operator==(const SlideThumbCanvasModifier&) const = default;
};

SlideThumbCanvasExtension::SlideThumbCanvasExtension(ViewNode&, const SlideThumbCanvasModifier& mod)
    : controller_(mod.controller), slide_index_(mod.slide_index), labels_(mod.labels), is_hidden_(mod.is_hidden) {
  Attach();
}

void SlideThumbCanvasExtension::Update(ViewNode&, const SlideThumbCanvasModifier& mod) {
  const bool rebind = !(controller_ == mod.controller);
  const bool changed = rebind || slide_index_ != mod.slide_index || !(labels_ == mod.labels) || is_hidden_ != mod.is_hidden;
  controller_ = mod.controller;
  slide_index_ = mod.slide_index;
  labels_ = mod.labels;
  is_hidden_ = mod.is_hidden;
  if (rebind) Attach();
  else if (changed) last_fingerprint_ = CurrentFingerprint();
  if (changed) InvalidatePaint();
}

struct SlideThumbMeta {
  bool hidden = false;
  SlideTransitionEffect transition = SlideTransitionEffect::None;
  bool operator==(const SlideThumbMeta&) const = default;
};

struct SlideThumbnailListSnapshot {
  bool valid = false;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  bool editable = true;
  std::size_t active = 0;
  std::uint64_t meta_rev = 0;
  int thumb_h_q = 86;
  std::string locale_probe;
  std::vector<SlideThumbMeta> slides;
  bool operator==(const SlideThumbnailListSnapshot&) const = default;
};

SlideThumbnailListSnapshot ComputeSlideThumbnailListSnapshot(
    const OfficeController& controller, bool editable, const std::string& locale_probe) {
  ControllerAccess::SuppressObserveScope no_obs(controller);
  SlideThumbnailListSnapshot s;
  s.theme_mode = controller.ThemeMode();
  s.editable = editable;
  s.meta_rev = ControllerAccess::MetaRevision(controller);
  s.locale_probe = locale_probe;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->AsPresentation()) return s;
  s.valid = true;
  const auto& pres = *doc->AsPresentation();
  s.active = controller.Presentation().ActiveSlideIndex();
  const float thumb_h = std::clamp(154.0F * static_cast<float>(pres.slide_height_pt / std::max(1.0, pres.slide_width_pt)), 76.0F, 118.0F);
  s.thumb_h_q = static_cast<int>(std::lround(thumb_h));
  s.slides.reserve(pres.slides.size());
  for (const auto& sl : pres.slides) {
    s.slides.push_back(SlideThumbMeta{sl.hidden, sl.transition});
  }
  return s;
}

[[huxerui::composable]]
View SlideThumbnailListBody(OfficeController controller, State<SlideThumbnailListSnapshot> snap_state) {
  const SlideThumbnailListSnapshot snap = snap_state;
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx, snap.theme_mode);
  if (!snap.valid) return Column {}.With(Frame{.width = 192.0F});

  const bool editable = snap.editable;
  const std::size_t active = snap.active;
  auto thumb_ctx = UsePopup();

  auto open_thumb_ctx = [thumb_ctx, pal, controller,
                         l_new = Tr(strings::ctx_new_slide), l_dup = Tr(strings::ctx_dup_slide),
                         l_lay_t = Tr(strings::layout_title), l_lay_c = Tr(strings::layout_content),
                         l_lay_2 = Tr(strings::layout_two_col), l_lay_b = Tr(strings::layout_blank),
                         l_hide = Tr(strings::ctx_hide_slide),
                         l_up = Tr(strings::ctx_move_up), l_dn = Tr(strings::ctx_move_down),
                         l_del = Tr(strings::ctx_delete_slide), l_play = Tr(strings::ctx_present_from_here)](
                            std::size_t slide_i, Point pos) {
    controller.Presentation().SetActiveSlide(slide_i);
    bool is_hidden = false;
    std::string cur_lay;
    if (const OfficeDocument* d = controller.Document();
        d && d->AsPresentation() && slide_i < d->AsPresentation()->slides.size()) {
      is_hidden = d->AsPresentation()->slides[slide_i].hidden;
      cur_lay = d->AsPresentation()->slides[slide_i].layout_name;
    }
    auto bg_bar = [pal, controller](const PopupContext& ctx) -> View {
      Views dots;
      for (const char* hex : {"", "FFFFFF", "F8FAFC", "EFF6FF", "FEF3C7", "1E293B"}) {
        const bool clear = (hex[0] == '\0');
        dots.Add(Column {}.With(
                     Frame{.width = 18.0F, .height = 18.0F},
                     Background(clear ? Color::White() : ParseHexColor(hex, Color::White())),
                     Border(clear ? pal.danger : pal.border_strong, 1.0F),
                     CornerRadius(9.0F),
                     PointerCursor(PointerCursorKind::Hand))
                     .OnClick([controller, h = std::string(hex), ctx] {
                       controller.Presentation().SetActiveSlideBackground(h);
                       ctx.Dismiss();
                     }));
      }
      return Row { std::move(dots) }.With(Spacing(5.0F), Padding(EdgeInsets::Symmetric(6.0F, 4.0F)),
                                          CrossAlign(CrossAxisAlignment::Center));
    };
    ShowOfficeContextMenuAt(thumb_ctx, pos, pal, std::move(bg_bar), {
        {.label = l_new, .icon = IconKind::SlidePlus, .on_select = [controller] { AddDefaultSlide(controller); }},
        {.label = l_dup, .icon = IconKind::Duplicate, .on_select = [controller] { controller.Presentation().DuplicateActiveSlide(); }},
        {.label = l_hide, .icon = IconKind::Close, .checked = is_hidden,
         .on_select = [controller] { controller.Presentation().ToggleActiveSlideHidden(); }},
        {.is_divider = true},
        {.label = l_lay_t, .checked = (cur_lay == "Title Slide"),
         .on_select = [controller] { controller.Presentation().SetLayout(SlideLayout::TitleSlide); }},
        {.label = l_lay_c, .checked = (cur_lay == "Title & Content" || cur_lay.empty()),
         .on_select = [controller] { controller.Presentation().SetLayout(SlideLayout::TitleAndContent); }},
        {.label = l_lay_2, .checked = (cur_lay == "Two Column"),
         .on_select = [controller] { controller.Presentation().SetLayout(SlideLayout::TwoColumn); }},
        {.label = l_lay_b, .checked = (cur_lay == "Blank"),
         .on_select = [controller] { controller.Presentation().SetLayout(SlideLayout::Blank); }},
        {.is_divider = true},
        {.label = l_up, .icon = IconKind::ArrowUp, .on_select = [controller] { controller.Presentation().MoveActiveSlide(-1); }},
        {.label = l_dn, .icon = IconKind::ArrowDown, .on_select = [controller] { controller.Presentation().MoveActiveSlide(1); }},
        {.is_divider = true},
        {.label = l_play, .icon = IconKind::Play, .on_select = [controller] { controller.Presentation().SetPresenting(true); }},
        {.label = l_del, .icon = IconKind::Trash, .on_select = [controller] { controller.Presentation().DeleteActiveSlide(); }},
    }, 220.0F);
  };

  Views header;
  header.Add(Text(Tr(strings::slides_title))
                 .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
  header.Add(Spacer());
  if (editable) {
    header.Add(MiniIconToggle(IconKind::SlidePlus, pal, false, true, [controller] {
      AddDefaultSlide(controller);
    }, 22.0F));
    header.Add(MiniIconToggle(IconKind::Duplicate, pal, false, true, [controller] {
      controller.Presentation().DuplicateActiveSlide();
    }, 22.0F));
    header.Add(MiniIconToggle(IconKind::ArrowUp, pal, false, active > 0, [controller] {
      controller.Presentation().MoveActiveSlide(-1);
    }, 20.0F));
    header.Add(MiniIconToggle(IconKind::ArrowDown, pal, false, active + 1 < snap.slides.size(), [controller] {
      controller.Presentation().MoveActiveSlide(1);
    }, 20.0F));
    header.Add(MiniIconToggle(IconKind::Trash, pal, false, snap.slides.size() > 1, [controller] {
      controller.Presentation().DeleteActiveSlide();
    }, 20.0F));
  }

  const auto labels = UseSlidePaintLabels();
  const std::uint64_t cur_meta_rev = snap.meta_rev;
  auto last_meta_rev = UseState<std::uint64_t>(std::uint64_t{cur_meta_rev});
  auto drag_from = UseState<std::optional<std::size_t>>(std::nullopt);
  if (last_meta_rev != cur_meta_rev) {
    last_meta_rev = cur_meta_rev;
    drag_from = std::nullopt;
  }
  const float thumb_w = 154.0F;
  const float thumb_h = static_cast<float>(snap.thumb_h_q);

  Views thumbs;
  for (std::size_t i = 0; i < snap.slides.size(); ++i) {
    const bool is_cur = (i == active);
    const auto& slide = snap.slides[i];
    const std::optional<std::size_t> cur_drag = drag_from;
    const bool is_dragging_this = (cur_drag.has_value() && *cur_drag == i);

    thumbs.Add(
        Row {
          Column {
            Text(std::to_string(i + 1))
                .Style(TextStyle{Font::System(11.0F).WithWeight(is_cur ? FontWeight::Bold : FontWeight::Regular),
                                 slide.hidden ? pal.danger : (is_cur ? pal.accent : pal.ink_muted),
                                 slide.hidden ? TextDecoration::StrikeThrough : TextDecoration::None}),
            (slide.transition != SlideTransitionEffect::None)
                ? OfficeIcon(IconKind::Sparkle, pal.accent, 10.0F)
                : View(Column {}.With(Frame{.height = 1.0F})),
          }.With(Frame{.width = 18.0F}, Spacing(3.0F), Padding(EdgeInsets{.top = 4.0F}),
                 CrossAlign(CrossAxisAlignment::Center)),
          Column {}.With(
              Frame{.width = thumb_w, .height = thumb_h},
              Border(is_cur ? pal.accent : pal.border_strong, is_cur ? 2.0F : 1.0F),
              CornerRadius(3.0F),
              Shadow{.color = Color::Rgb(15, 23, 42, 0.08F), .blur_radius = 4.0F},
              SlideThumbCanvasModifier{controller, i, labels, slide.hidden}),
        }.Key(i).With(
            Spacing(4.0F),
            Padding(EdgeInsets::Symmetric(4.0F, 4.0F)),
            Background(is_dragging_this ? Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.16F}
                                        : (is_cur ? pal.accent_soft : Color::Transparent())),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .On<ViewEvents::Pointer>([controller, editable, i, drag_from](const PointerEvent& ev) {
              if (ev.changed_button == PointerButton::Secondary) return;
              if (ev.type == PointerEventType::Cancel ||
                  (ev.type == PointerEventType::Move && !ev.IsButtonPressed(PointerButton::Primary))) {
                drag_from = std::nullopt;
                return;
              }
              if (ev.type == PointerEventType::Down) {
                controller.Presentation().SetActiveSlide(i);
                if (editable) drag_from = i;
              } else if (ev.type == PointerEventType::Up) {
                const std::optional<std::size_t> from = drag_from;
                drag_from = std::nullopt;
                if (editable && from.has_value() && *from != i) {
                  controller.Presentation().MoveSlideTo(*from, i);
                }
              }
            })
            .On<ViewEvents::ContextMenuRequested>([open_thumb_ctx, i](Point pos) {
              open_thumb_ctx(i, pos);
            }));
  }

  return Column {
    Row { std::move(header) }.With(
        Padding(EdgeInsets::Symmetric(8.0F, 8.0F)),
        CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    ScrollView(Column { std::move(thumbs) }.With(
        Spacing(6.0F), Padding(8.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), ScrollBar()),
  }.With(
      Frame{.width = 198.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace

[[huxerui::composable]]
View SlideThumbnailListView(OfficeController controller, bool editable) {
  ControllerAccess::BindEvents(controller, UseEvents());
  auto snap_state = UseState<SlideThumbnailListSnapshot>({});
  const std::string locale_probe = Tr(strings::slides_title);
  snap_state = ComputeSlideThumbnailListSnapshot(controller, editable, locale_probe);

  Lifecycle([controller, editable, snap_state, locale_probe] {
    auto sync = [controller, editable, snap_state, locale_probe]() mutable {
      snap_state = ComputeSlideThumbnailListSnapshot(controller, editable, locale_probe);
    };
    sync();
    return ControllerAccess::SubscribeChanges(controller, std::move(sync));
  }, controller, editable, locale_probe);

  return SlideThumbnailListBody(controller, snap_state);
}

namespace {

struct SlideStageZoomAnchorModifier;

class SlideStageZoomAnchorExtension final : public NodeExtension {
public:
  SlideStageZoomAnchorExtension(ViewNode&, const SlideStageZoomAnchorModifier& mod);
  ~SlideStageZoomAnchorExtension() override {
    if (unsubscribe_) unsubscribe_();
  }

  void Update(ViewNode&, const SlideStageZoomAnchorModifier& mod);

  PaintInvalidation PrepareGeometry(ViewNode&, TextMeasurer&) override {
    if (pending_anchor_) {
      const ScrollMetrics mx = scroll_x_.Metrics();
      const ScrollMetrics my = scroll_y_.Metrics();
      const bool extent_updated =
          (std::fabs(mx.content_extent - old_content_x_) > 1.0F) ||
          (std::fabs(my.content_extent - old_content_y_) > 1.0F);
      const float target_x = std::clamp(anchor_cx_ * mx.content_extent - mx.viewport_extent * 0.5F,
                                        0.0F, mx.maximum_offset);
      const float target_y = std::clamp(anchor_cy_ * my.content_extent - my.viewport_extent * 0.5F,
                                        0.0F, my.maximum_offset);
      (void)scroll_x_.ScrollTo(target_x);
      (void)scroll_y_.ScrollTo(target_y);
      --frames_left_;
      if (extent_updated || frames_left_ <= 0) {
        pending_anchor_ = false;
      }
    }
    return PaintInvalidation::None;
  }

private:
  void CheckZoomChange() {
    ControllerAccess::SuppressObserveScope no_obs(controller_);
    const float cur_zoom = controller_.Zoom();
    const std::size_t cur_slide = controller_.Presentation().ActiveSlideIndex();
    const std::uint64_t cur_meta = ControllerAccess::MetaRevision(controller_);
    if (cur_slide != slide_index_ || cur_meta != meta_rev_) {
      slide_index_ = cur_slide;
      meta_rev_ = cur_meta;
      zoom_ = cur_zoom;
      anchor_cx_ = 0.5F;
      anchor_cy_ = 0.5F;
      pending_anchor_ = false;
      frames_left_ = 0;
      return;
    }
    if (std::fabs(cur_zoom - zoom_) > 0.001F) {
      if (!pending_anchor_) {
        const ScrollMetrics mx = scroll_x_.Metrics();
        const ScrollMetrics my = scroll_y_.Metrics();
        old_content_x_ = mx.content_extent;
        old_content_y_ = my.content_extent;
        anchor_cx_ = (mx.content_extent > 1.0F && mx.viewport_extent > 1.0F)
                         ? std::clamp((mx.offset + mx.viewport_extent * 0.5F) / mx.content_extent, 0.0F, 1.0F)
                         : 0.5F;
        anchor_cy_ = (my.content_extent > 1.0F && my.viewport_extent > 1.0F)
                         ? std::clamp((my.offset + my.viewport_extent * 0.5F) / my.content_extent, 0.0F, 1.0F)
                         : 0.5F;
      }
      zoom_ = cur_zoom;
      pending_anchor_ = true;
      frames_left_ = 4;
      InvalidatePaint();
    }
  }

  void Attach() {
    if (unsubscribe_) {
      unsubscribe_();
      unsubscribe_ = nullptr;
    }
    {
      ControllerAccess::SuppressObserveScope no_obs(controller_);
      zoom_ = controller_.Zoom();
      slide_index_ = controller_.Presentation().ActiveSlideIndex();
      meta_rev_ = ControllerAccess::MetaRevision(controller_);
    }
    unsubscribe_ = ControllerAccess::SubscribeChanges(controller_, [this] { CheckZoomChange(); });
  }

  ScrollController scroll_x_;
  ScrollController scroll_y_;
  OfficeController controller_;
  float zoom_ = 1.0F;
  std::size_t slide_index_ = 0;
  std::uint64_t meta_rev_ = 0;
  float anchor_cx_ = 0.5F;
  float anchor_cy_ = 0.5F;
  float old_content_x_ = 0.0F;
  float old_content_y_ = 0.0F;
  int frames_left_ = 0;
  bool pending_anchor_ = false;
  std::function<void()> unsubscribe_;
};

struct SlideStageZoomAnchorModifier {
  using Extension = SlideStageZoomAnchorExtension;
  ScrollController scroll_x;
  ScrollController scroll_y;
  OfficeController controller;
  std::uint64_t meta_rev = 0;
  bool operator==(const SlideStageZoomAnchorModifier&) const = default;
};

SlideStageZoomAnchorExtension::SlideStageZoomAnchorExtension(ViewNode&, const SlideStageZoomAnchorModifier& mod)
    : scroll_x_(mod.scroll_x), scroll_y_(mod.scroll_y), controller_(mod.controller), meta_rev_(mod.meta_rev) {
  Attach();
}

void SlideStageZoomAnchorExtension::Update(ViewNode&, const SlideStageZoomAnchorModifier& mod) {
  const bool rebind = !(mod.controller == controller_);
  scroll_x_ = mod.scroll_x;
  scroll_y_ = mod.scroll_y;
  if (rebind) {
    controller_ = mod.controller;
    anchor_cx_ = 0.5F;
    anchor_cy_ = 0.5F;
    pending_anchor_ = false;
    frames_left_ = 0;
    Attach();
  } else {
    CheckZoomChange();
  }
}

[[huxerui::composable]]
View SlideSorterGridView(OfficeController controller, OfficePalette pal) {
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) {
    return Column { Text(strings::empty_slides).Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(32.0F), Grow(), Background(pal.desk_bg));
  }
  const auto& pres = *doc->AsPresentation();
  auto doc_sp = internal::ControllerAccess::SharedDoc(controller);
  const auto labels = UseSlidePaintLabels();
  auto sorter_ctx = UsePopup();
  Views grid_rows;
  const std::size_t per_row = 3;
  for (std::size_t r0 = 0; r0 < pres.slides.size(); r0 += per_row) {
    Views row_cards;
    for (std::size_t i = r0; i < std::min(pres.slides.size(), r0 + per_row); ++i) {
      const bool is_cur = (i == controller.Presentation().ActiveSlideIndex());
      const auto& sl = pres.slides[i];
      const std::string caption = std::to_string(i + 1) + ". " + (sl.title.empty() ? Tr(strings::ppt_slide) : sl.title);
      row_cards.Add(
          Column {
            Canvas([doc_sp, i, labels](PaintContext& p, Size s) {
              if (!doc_sp || !doc_sp->AsPresentation() || i >= doc_sp->AsPresentation()->slides.size()) return;
              const auto& pr = *doc_sp->AsPresentation();
              internal::PaintSlideContent(labels, p, *doc_sp, pr.slides[i], pr, {0.0F, 0.0F, s.width, s.height});
            }).With(Frame{.width = 260.0F, .height = 146.0F}),
            Row {
              Text(caption)
                  .LineLimit(1)
                  .Overflow(TextOverflow::Ellipsis)
                  .Style(TextStyle{Font::System(11.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                                   sl.hidden ? pal.danger : pal.ink_secondary,
                                   sl.hidden ? TextDecoration::StrikeThrough : TextDecoration::None})
                  .With(Grow()),
            }.With(Frame{.height = 24.0F}, Padding(EdgeInsets::Symmetric(8.0F, 0.0F)),
                   Background(pal.surface), CrossAlign(CrossAxisAlignment::Center)),
          }.Key(i).With(
              Frame{.width = 262.0F, .height = 172.0F},
              Border(is_cur ? pal.accent : pal.border_strong, is_cur ? 2.5F : 1.0F),
              CornerRadius(6.0F),
              CrossAlign(CrossAxisAlignment::Stretch),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([controller, i] {
                controller.Presentation().SetActiveSlide(i);
                controller.Presentation().SetSlideSorterMode(false);
              })
              .On<ViewEvents::ContextMenuRequested>(
                  [sorter_ctx, pal, controller, i, is_hid = sl.hidden,
                   l_new = Tr(strings::ctx_new_slide), l_dup = Tr(strings::ctx_dup_slide),
                   l_hide = Tr(strings::ctx_hide_slide), l_del = Tr(strings::ctx_delete_slide),
                   l_play = Tr(strings::ctx_present_from_here)](Point pos) {
                    controller.Presentation().SetActiveSlide(i);
                    ShowOfficeContextMenuAt(sorter_ctx, pos, pal, {}, {
                        {.label = l_new, .icon = IconKind::SlidePlus, .on_select = [controller] { AddDefaultSlide(controller); }},
                        {.label = l_dup, .icon = IconKind::Duplicate, .on_select = [controller] { controller.Presentation().DuplicateActiveSlide(); }},
                        {.label = l_hide, .icon = IconKind::Close, .checked = is_hid,
                         .on_select = [controller] { controller.Presentation().ToggleActiveSlideHidden(); }},
                        {.is_divider = true},
                        {.label = l_play, .icon = IconKind::Play, .on_select = [controller] {
                          controller.Presentation().SetSlideSorterMode(false);
                          controller.Presentation().SetPresenting(true);
                        }},
                        {.label = l_del, .icon = IconKind::Trash, .on_select = [controller] { controller.Presentation().DeleteActiveSlide(); }},
                    }, 200.0F);
                  }));
    }
    grid_rows.Add(Row { std::move(row_cards) }.With(Spacing(16.0F)));
  }
  return ScrollView(Column { std::move(grid_rows) }.With(Spacing(16.0F), Padding(24.0F)))
      .With(Grow(), Background(pal.desk_bg), ScrollBar());
}

} // namespace

[[huxerui::composable]]
View SlideStageView(OfficeController controller, bool editable) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx, controller.ThemeMode());
  bool has_slides = (controller.Format() == DocumentFormat::Pptx);
  if (has_slides) {
    ControllerAccess::SuppressObserveScope no_obs(controller);
    const OfficeDocument* doc = controller.Document();
    has_slides = (doc && doc->AsPresentation() && !doc->AsPresentation()->slides.empty());
  }
  if (!has_slides) {
    return Column { Text(strings::empty_slides).Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(32.0F), Grow(), Background(pal.desk_bg));
  }

  if (controller.Presentation().SlideSorterMode()) {
    return SlideSorterGridView(controller, pal);
  }

  auto scroll_x = UseScrollController();
  auto scroll_y = UseScrollController();
  auto stage_ctx = UsePopup();
  auto app_handle = UseApplication();

  auto open_slide_ctx = [stage_ctx, pal, controller, app_handle,
                         l_front = Tr(strings::ctx_bring_front), l_fwd = Tr(strings::ctx_bring_forward),
                         l_bwd = Tr(strings::ctx_send_backward), l_back = Tr(strings::ctx_send_back),
                         l_rot90 = Tr(strings::ctx_rotate_90), l_rotrst = Tr(strings::ctx_rotate_reset),
                         l_al_l = Tr(strings::ctx_align_left), l_al_c = Tr(strings::ctx_align_center),
                         l_al_r = Tr(strings::ctx_align_right), l_al_t = Tr(strings::ctx_align_top),
                         l_al_m = Tr(strings::ctx_align_middle), l_al_b = Tr(strings::ctx_align_bottom),
                         l_dh = Tr(strings::ctx_dist_h), l_dv = Tr(strings::ctx_dist_v),
                         l_rb = Tr(strings::ctx_insert_row_below), l_cr = Tr(strings::ctx_insert_col_right),
                         l_dr = Tr(strings::ctx_delete_row), l_dc = Tr(strings::ctx_delete_col),
                         l_dup_el = Tr(strings::ctx_dup_element), l_del_el = Tr(strings::ctx_del_element),
                         l_copy = Tr(strings::ctx_copy), l_paste = Tr(strings::ctx_paste),
                         l_new = Tr(strings::ctx_new_slide), l_dup = Tr(strings::ctx_dup_slide),
                         l_tb = Tr(strings::ctx_insert_textbox), l_tbl = Tr(strings::ctx_insert_table),
                         l_ch = Tr(strings::ctx_insert_chart), l_play = Tr(strings::ctx_present_from_here),
                         l_del = Tr(strings::ctx_delete_slide),
                         l_play_vid = Tr(strings::ctx_play_video)](std::optional<std::size_t> el_idx, Point pos) {
    std::function<View(const PopupContext&)> mini_bar;
    std::vector<OfficeMenuOption> items;
    if (el_idx.has_value()) {
      const std::size_t ei = *el_idx;
      mini_bar = [pal, controller, ei](const PopupContext& ctx) -> View {
        Views dots;
        for (const char* hex : {"2B579A", "217346", "D24726", "D97706", "7C3AED", "E2E8F0", ""}) {
          const bool clear = (hex[0] == '\0');
          dots.Add(Column {}.With(
                       Frame{.width = 16.0F, .height = 16.0F},
                       Background(clear ? Color::White() : ParseHexColor(hex, pal.accent)),
                       Border(clear ? pal.danger : pal.border_strong, 1.0F),
                       CornerRadius(8.0F),
                       PointerCursor(PointerCursorKind::Hand))
                       .OnClick([controller, ei, h = std::string(hex), ctx] {
                         controller.Presentation().StyleElement(ei, {.fill_rgb = h});
                         ctx.Dismiss();
                       }));
        }
        return Row {
          OfficeIcon(IconKind::FillBucket, pal.ink_secondary, 13.0F),
          Row { std::move(dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(6.0F, 4.0F)), CrossAlign(CrossAxisAlignment::Center));
      };

      // If the right-clicked element is a Video or Table, expose dedicated actions at top
      if (const OfficeDocument* d = controller.Document(); d && d->AsPresentation()) {
        const auto& sls = d->AsPresentation()->slides;
        const std::size_t si = controller.Presentation().ActiveSlideIndex();
        if (si < sls.size() && ei < sls[si].elements.size() &&
            sls[si].elements[ei].kind == SlideElementKind::Video && sls[si].elements[ei].video.has_value()) {
          items.push_back({.label = l_play_vid, .icon = IconKind::Play,
                           .on_select = [stage_ctx, pal, doc = ControllerAccess::SharedDoc(controller), vid = *sls[si].elements[ei].video, pos] {
                             stage_ctx.ShowAt(pos, [doc, vid, pal](PopupContext ctx) -> View {
                               return OfficePopoverShell(OfficeVideoPlayerPopoverBody(doc, vid, pal, ctx), 442.0F, pal);
                             }, PopupOptions{});
                           }});
          items.push_back({.is_divider = true});
        }
        if (si < sls.size() && ei < sls[si].elements.size() && sls[si].elements[ei].table.has_value()) {
          const auto& tbl = *sls[si].elements[ei].table;
          const std::size_t last_r = tbl.rows.empty() ? 0 : (tbl.rows.size() - 1);
          const std::size_t last_c = tbl.ColCount() == 0 ? 0 : (tbl.ColCount() - 1);
          items.push_back({.label = l_rb, .icon = IconKind::RowPlus, .on_select = [controller, ei, last_r] {
            controller.Presentation().InsertTableRow(ei, last_r, true);
          }});
          items.push_back({.label = l_cr, .icon = IconKind::ColPlus, .on_select = [controller, ei, last_c] {
            controller.Presentation().InsertTableColumn(ei, last_c, true);
          }});
          items.push_back({.label = l_dr, .icon = IconKind::Trash, .on_select = [controller, ei, last_r] {
            controller.Presentation().DeleteTableRow(ei, last_r);
          }});
          items.push_back({.label = l_dc, .icon = IconKind::Trash, .on_select = [controller, ei, last_c] {
            controller.Presentation().DeleteTableColumn(ei, last_c);
          }});
          items.push_back({.is_divider = true});
        }
      }

      items.push_back({.label = l_front, .icon = IconKind::ArrowUp, .on_select = [controller, ei] {
        controller.Presentation().ReorderElementZ(ei, true);
      }});
      items.push_back({.label = l_fwd, .icon = IconKind::ArrowUp, .on_select = [controller, ei] {
        controller.Presentation().StepElementZ(ei, true);
      }});
      items.push_back({.label = l_bwd, .icon = IconKind::ArrowDown, .on_select = [controller, ei] {
        controller.Presentation().StepElementZ(ei, false);
      }});
      items.push_back({.label = l_back, .icon = IconKind::ArrowDown, .on_select = [controller, ei] {
        controller.Presentation().ReorderElementZ(ei, false);
      }});
      items.push_back({.is_divider = true});
      items.push_back({.label = l_rot90, .icon = IconKind::Orient, .on_select = [controller] {
        controller.Presentation().RotateSelectedElementsBy(90.0);
      }});
      items.push_back({.label = l_rotrst, .icon = IconKind::Orient, .on_select = [controller, ei] {
        controller.Presentation().RotateElement(ei, 0.0);
      }});
      items.push_back({.label = l_dup_el, .icon = IconKind::Duplicate, .on_select = [controller, ei] {
        controller.Presentation().DuplicateElement(ei);
      }});
      items.push_back({.label = l_del_el, .shortcut = "Del", .icon = IconKind::Trash, .on_select = [controller] {
        controller.Presentation().RemoveSelectedElements();
      }});
      items.push_back({.is_divider = true});
      items.push_back({.label = l_al_l, .icon = IconKind::AlignLeft, .on_select = [controller] {
        controller.Presentation().AlignElements(SlideAlignment::Left);
      }});
      items.push_back({.label = l_al_c, .icon = IconKind::AlignCenter, .on_select = [controller] {
        controller.Presentation().AlignElements(SlideAlignment::Center);
      }});
      items.push_back({.label = l_al_r, .icon = IconKind::AlignRight, .on_select = [controller] {
        controller.Presentation().AlignElements(SlideAlignment::Right);
      }});
      items.push_back({.label = l_al_t, .icon = IconKind::ArrowUp, .on_select = [controller] {
        controller.Presentation().AlignElements(SlideAlignment::Top);
      }});
      items.push_back({.label = l_al_m, .icon = IconKind::AlignCenter, .on_select = [controller] {
        controller.Presentation().AlignElements(SlideAlignment::Middle);
      }});
      items.push_back({.label = l_al_b, .icon = IconKind::ArrowDown, .on_select = [controller] {
        controller.Presentation().AlignElements(SlideAlignment::Bottom);
      }});
      if (controller.Presentation().SelectedElements().size() >= 3) {
        items.push_back({.label = l_dh, .icon = IconKind::AlignCenter, .on_select = [controller] {
          controller.Presentation().AlignElements(SlideAlignment::DistributeHorizontal);
        }});
        items.push_back({.label = l_dv, .icon = IconKind::AlignCenter, .on_select = [controller] {
          controller.Presentation().AlignElements(SlideAlignment::DistributeVertical);
        }});
      }
      items.push_back({.is_divider = true});
    }
    items.push_back({.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [controller, app_handle] {
      const std::string t = controller.CopySelectionText();
      if (!t.empty()) {
        if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) (void)cb->WriteText(t);
      }
    }});
    items.push_back({.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [controller, app_handle] {
      if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
        if (auto sys = cb->ReadText(); sys && !sys->empty()) controller.PasteTextAtSelection(*sys);
      }
    }});
    items.push_back({.is_divider = true});
    items.push_back({.label = l_new, .icon = IconKind::SlidePlus, .on_select = [controller] { AddDefaultSlide(controller); }});
    items.push_back({.label = l_dup, .icon = IconKind::Duplicate, .on_select = [controller] { controller.Presentation().DuplicateActiveSlide(); }});
    items.push_back({.is_divider = true});
    items.push_back({.label = l_tb, .icon = IconKind::TextBox, .on_select = [controller] {
      controller.Presentation().AddTextBox(ActionText(strings::ppt_textbox));
    }});
    items.push_back({.label = l_tbl, .icon = IconKind::Table, .on_select = [controller] { controller.Presentation().AddTable(3, 3); }});
    items.push_back({.label = l_ch, .icon = IconKind::Chart, .on_select = [controller] {
      controller.Presentation().AddChart(ChartKind::Bar, ActionText(strings::doc_metrics));
    }});
    items.push_back({.is_divider = true});
    items.push_back({.label = l_play, .icon = IconKind::Play, .on_select = [controller] { controller.Presentation().SetPresenting(true); }});
    items.push_back({.label = l_del, .icon = IconKind::Trash, .on_select = [controller] { controller.Presentation().DeleteActiveSlide(); }});
    ShowOfficeContextMenuAt(stage_ctx, pos, pal, std::move(mini_bar), std::move(items), 238.0F);
  };

  View stage_canvas = internal::SlideStageSurface(
      controller, editable,
      internal::SlideStageCallbacks{
          .on_context_menu = open_slide_ctx,
          .on_double_click_element = [controller, stage_ctx, pal](std::size_t ei, Rect rect) {
            if (const OfficeDocument* d = controller.Document(); d && d->AsPresentation()) {
              const auto& sls = d->AsPresentation()->slides;
              const std::size_t si = controller.Presentation().ActiveSlideIndex();
              if (si < sls.size() && ei < sls[si].elements.size() &&
                  sls[si].elements[ei].kind == SlideElementKind::Video && sls[si].elements[ei].video.has_value()) {
                stage_ctx.ShowAt({rect.x + rect.width * 0.5F, rect.y + 40.0F},
                                 [doc = ControllerAccess::SharedDoc(controller), vid = *sls[si].elements[ei].video, pal](PopupContext ctx) -> View {
                                   return OfficePopoverShell(OfficeVideoPlayerPopoverBody(doc, vid, pal, ctx), 442.0F, pal);
                                 }, PopupOptions{});
              }
            }
          },
      });

  return ScrollView(std::move(stage_canvas))
      .ScrollBothAxes()
      .FillViewport()
      .Controller(Axis::Horizontal, scroll_x)
      .Controller(Axis::Vertical, scroll_y)
      .With(Grow(), Background(pal.desk_bg), ScrollBar(),
            SlideStageZoomAnchorModifier{scroll_x, scroll_y, controller,
                                         internal::ControllerAccess::MetaRevision(controller)})
      .On<ViewEvents::ScrollInput>([controller](const ScrollInputEvent& ev) {
        return HandleScrollZoom(controller, ev);
      });
}

namespace {

struct SlideNotesSnapshot {
  bool valid = false;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  bool editable = true;
  std::size_t idx = 0;
  std::uint64_t meta_rev = 0;
  std::string notes_text;
  std::string locale_probe;
  bool operator==(const SlideNotesSnapshot&) const = default;
};

SlideNotesSnapshot ComputeSlideNotesSnapshot(
    const OfficeController& controller, bool editable, const std::string& locale_probe) {
  ControllerAccess::SuppressObserveScope no_obs(controller);
  SlideNotesSnapshot s;
  s.theme_mode = controller.ThemeMode();
  s.editable = editable;
  s.meta_rev = ControllerAccess::MetaRevision(controller);
  s.locale_probe = locale_probe;
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->AsPresentation() || doc->AsPresentation()->slides.empty()) return s;
  s.valid = true;
  s.idx = std::min(controller.Presentation().ActiveSlideIndex(), doc->AsPresentation()->slides.size() - 1);
  s.notes_text = doc->AsPresentation()->slides[s.idx].NotesText();
  return s;
}

[[huxerui::composable]]
View SlideNotesBody(OfficeController controller, State<SlideNotesSnapshot> snap_state) {
  const SlideNotesSnapshot snap = snap_state;
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx, snap.theme_mode);
  if (!snap.valid) {
    return Column {}.With(Frame{.height = 0.0F});
  }
  const std::size_t idx = snap.idx;
  const std::string& cur_notes = snap.notes_text;
  const std::uint64_t cur_meta_rev = snap.meta_rev;

  auto notes_val = UseState(TextEditingValue::FromText(cur_notes));
  auto synced_idx = UseState(std::size_t{idx});
  auto synced_meta_rev = UseState<std::uint64_t>(std::uint64_t{cur_meta_rev});
  if (synced_idx != idx || synced_meta_rev != cur_meta_rev || notes_val->text != cur_notes) {
    notes_val = TextEditingValue::FromText(cur_notes);
    synced_idx = idx;
    synced_meta_rev = cur_meta_rev;
  }

  auto theme = CompactInputTheme(pal.accent, true, 12.0F, FontWeight::Regular, pal.ink, 46.0F, {}, pal.surface);
  return Column {
    Row {
      Column {}.With(Frame{.width = 28.0F, .height = 3.0F}, Background(pal.border_strong), CornerRadius(1.5F)),
    }.With(Frame{.height = 9.0F}, MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::notes_label))
          .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted})
          .With(Padding(EdgeInsets{.top = 6.0F, .right = 10.0F, .bottom = 0.0F, .left = 12.0F})),
      Column {}.With(Frame{.width = 1.0F, .height = 46.0F}, Background(pal.hairline)),
      Theme(theme,
            TextField(notes_val)
                .Placeholder(Tr(strings::ppt_notes_placeholder))
                .LineLimits(TextFieldLineLimits::MultiLine(2, 4))
                .OnChanged([controller, notes_val](const TextEditingValue& v) {
                  const bool text_changed = notes_val->text != v.text;
                  notes_val = v;
                  if (text_changed) {
                    controller.Presentation().EditActiveSlideNotes(v.text);
                  }
                })
                .With(Grow(), Padding(EdgeInsets::Symmetric(8.0F, 2.0F)), Enabled{snap.editable})),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Start)),
  }.With(
      Frame{.height = 72.0F},
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace

[[huxerui::composable]]
View SlideNotesView(OfficeController controller, bool editable) {
  ControllerAccess::BindEvents(controller, UseEvents());
  auto snap_state = UseState<SlideNotesSnapshot>({});
  const std::string locale_probe = Tr(strings::notes_label);
  snap_state = ComputeSlideNotesSnapshot(controller, editable, locale_probe);

  Lifecycle([controller, editable, snap_state, locale_probe] {
    auto sync = [controller, editable, snap_state, locale_probe]() mutable {
      snap_state = ComputeSlideNotesSnapshot(controller, editable, locale_probe);
    };
    sync();
    return ControllerAccess::SubscribeChanges(controller, std::move(sync));
  }, controller, editable, locale_probe);

  return SlideNotesBody(controller, snap_state);
}


#undef Tr
} // namespace huxerui::office
