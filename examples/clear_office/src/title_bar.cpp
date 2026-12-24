#include "shell.h"

#include <app_resources.h>

namespace clear_office {

using namespace huxerui;
using namespace huxerui::office;

ShellPalette ResolveShellPalette(OfficeThemeMode mode, DocumentFormat fmt) {
  const Color accent = (fmt == DocumentFormat::Xlsx)
                           ? Color::Rgb(33, 115, 70)
                           : (fmt == DocumentFormat::Pptx ? Color::Rgb(210, 71, 38)
                                                          : Color::Rgb(43, 87, 154));
  if (mode == OfficeThemeMode::Dark) {
    return ShellPalette{
        .accent = (fmt == DocumentFormat::Xlsx)
                      ? Color::Rgb(52, 211, 153)
                      : (fmt == DocumentFormat::Pptx ? Color::Rgb(251, 146, 60) : Color::Rgb(96, 165, 250)),
        .accent_fill = (fmt == DocumentFormat::Xlsx)
                           ? Color::Rgb(21, 128, 61)
                           : (fmt == DocumentFormat::Pptx ? Color::Rgb(194, 65, 12) : Color::Rgb(37, 99, 235)),
        .danger = Color::Rgb(248, 113, 113),
        .chrome_bg = Color::Rgb(26, 32, 44),
        .active_tab_bg = Color::Rgb(42, 51, 68),
        .inactive_tab_bg = Color::Rgb(20, 25, 34),
        .shell_bg = Color::Rgb(17, 22, 31),
        .surface = Color::Rgb(34, 41, 55),
        .border = Color::Rgb(54, 64, 84),
        .ink = Color::Rgb(236, 241, 248),
        .ink_secondary = Color::Rgb(176, 188, 206),
        .ink_muted = Color::Rgb(132, 145, 166),
        .chip_active_bg = Color::Rgb(45, 55, 72),
        .chip_active_border = Color::Rgb(74, 89, 114),
    };
  }
  if (mode == OfficeThemeMode::EyeCare) {
    return ShellPalette{
        .accent = accent,
        .accent_fill = accent,
        .danger = Color::Rgb(196, 43, 28),
        .chrome_bg = Color::Rgb(216, 232, 218),
        .active_tab_bg = Color::Rgb(243, 249, 242),
        .inactive_tab_bg = Color::Rgb(201, 221, 204),
        .shell_bg = Color::Rgb(224, 236, 225),
        .surface = Color::Rgb(243, 249, 242),
        .border = Color::Rgb(178, 200, 181),
        .ink = Color::Rgb(28, 44, 32),
        .ink_secondary = Color::Rgb(62, 84, 68),
        .ink_muted = Color::Rgb(102, 124, 108),
        .chip_active_bg = Color::Rgb(243, 249, 242),
        .chip_active_border = Color::Rgb(166, 192, 170),
    };
  }
  return ShellPalette{
      .accent = accent,
      .accent_fill = accent,
      .danger = Color::Rgb(196, 43, 28),
      .chrome_bg = (fmt == DocumentFormat::Xlsx)
                       ? Color::Rgb(238, 244, 240)
                       : (fmt == DocumentFormat::Pptx ? Color::Rgb(247, 240, 238) : Color::Rgb(239, 243, 249)),
      .active_tab_bg = Color::White(),
      .inactive_tab_bg = (fmt == DocumentFormat::Xlsx)
                             ? Color::Rgb(224, 234, 228)
                             : (fmt == DocumentFormat::Pptx ? Color::Rgb(237, 226, 223) : Color::Rgb(225, 232, 241)),
      .shell_bg = Color::Rgb(234, 237, 242),
      .surface = Color::White(),
      .border = Color::Rgb(203, 210, 219),
      .ink = Color::Rgb(28, 33, 41),
      .ink_secondary = Color::Rgb(74, 83, 94),
      .ink_muted = Color::Rgb(124, 134, 148),
      .chip_active_bg = Color::White(),
      .chip_active_border = Color::Rgb(203, 210, 219),
  };
}

namespace {

ImageResource BadgeForFormat(DocumentFormat fmt) {
  if (fmt == DocumentFormat::Xlsx) return app::images::doc_sheet;
  if (fmt == DocumentFormat::Pptx) return app::images::doc_slide;
  return app::images::doc_word;
}

View TitleActionChip(ImageResource icon, StringVariant label, bool active, const ShellPalette& pal,
                     std::function<void()> on_click, bool show_label = true) {
  const Color fg = active ? pal.accent : pal.ink_secondary;
  Views chip_items;
  chip_items.Add(Image(std::move(icon))
                     .Fit(ImageFit::Contain)
                     .Tint(fg)
                     .With(Frame{.width = 13.5F, .height = 13.5F}));
  if (show_label) {
    chip_items.Add(Text(std::move(label)).Style(TextStyle{
        Font::System(11.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
        fg}));
  }
  return Row { std::move(chip_items) }.With(
      Frame{.height = 24.0F},
      Spacing(5.0F),
      Padding(EdgeInsets::Symmetric(show_label ? 7.0F : 6.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.chip_active_bg : Color::Transparent()),
      Border(active ? pal.chip_active_border : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

constexpr float kTitleTabHeight = 31.0F;
constexpr float kTitleTabGap = 4.0F;
constexpr float kDocumentTabWidth = 192.0F;
constexpr float kOpenButtonWidth = 28.0F;

View TitleTab(ImageResource icon, StringVariant title, bool active, bool dirty, const ShellPalette& pal,
              std::function<void()> on_click = {}, std::function<void()> on_close = {}) {
  Views items;
  items.Add(Image(std::move(icon))
                .Fit(ImageFit::Contain)
                .With(Frame{.width = 16.0F, .height = 16.0F}));
  items.Add(Text(std::move(title))
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{
                    Font::System(12.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                    active ? pal.ink : pal.ink_secondary})
                .With(Grow(on_click ? 1.0F : 0.0F)));
  if (dirty) {
    items.Add(Row {}.With(
        Frame{.width = 6.0F, .height = 6.0F},
        Background(pal.accent),
        CornerRadius(3.0F)));
  }
  if (on_close) {
    items.Add(
        Row {
          Text("×").Style(TextStyle{Font::System(12.0F), pal.ink_muted}),
        }.With(
            Frame{.width = 18.0F, .height = 18.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick(std::move(on_close)));
  }

  View tab = Row { std::move(items) }.With(
      Frame{.height = kTitleTabHeight},
      Spacing(6.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.active_tab_bg : pal.inactive_tab_bg),
      CornerRadius(6.0F));
  if (!on_click) return tab;
  return std::move(tab)
      .With(Frame{.width = kDocumentTabWidth}, PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

Indication AppTouchRipple(const ShellPalette& pal) {
  return Indication{
      .hover = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.05F}},
      .press = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.10F}},
      .ripple = RippleEffect{.color = Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.14F}},
  };
}

struct MenuRows {
  PopupContext popup;
  ShellPalette palette;
  bool touch;

  View Item(ImageResource icon, StringVariant label, std::function<void()> action, bool tint = true) const {
    auto image = Image(std::move(icon)).Fit(ImageFit::Contain);
    if (tint) image = std::move(image).Tint(palette.ink_secondary);
    const float size = touch ? (tint ? 17.0F : 19.0F) : 15.0F;
    View label_view = Text(std::move(label)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(touch ? 13.0F : 12.0F), palette.ink});
    if (touch) label_view = std::move(label_view).With(Grow());
    View row = Row {
      std::move(image).With(Frame{.width = size, .height = size}),
      std::move(label_view),
    }.With(Spacing(touch ? 10.0F : 8.0F),
           Padding(EdgeInsets::Symmetric(10.0F, touch ? 0.0F : 7.0F)),
           CrossAlign(CrossAxisAlignment::Center),
           CornerRadius(touch ? 8.0F : 5.0F),
           PointerCursor(PointerCursorKind::Hand))
        .OnClick([ctx = popup, action = std::move(action)] {
          ctx.Dismiss();
          action();
        });
    if (touch) row = std::move(row).With(Frame{.height = 40.0F}, AppTouchRipple(palette));
    return row;
  }

  void AddDocuments(Views& items, const DocumentActions& actions, bool include_open = true) const {
    auto add = [&](DocumentFormat format, StringResource label) {
      items.Add(Item(BadgeForFormat(format), label, [actions, format] { actions.Create(format); }, false));
    };
    add(DocumentFormat::Docx, app::strings::menu_tab_new_word);
    add(DocumentFormat::Xlsx, app::strings::menu_tab_new_sheet);
    add(DocumentFormat::Pptx, app::strings::menu_tab_new_slide);
    if (!include_open) return;
    if (!touch) items.Add(Row {}.With(Frame{.height = 1.0F}, Background(palette.border)));
    items.Add(Item(app::images::add, app::strings::menu_tab_open_file, [actions] { actions.OpenPicker(); }));
  }

  View Popup(Views items, std::string key, float width, float height) const {
    return ScrollView(Column { std::move(items) }.With(
                          Spacing(2.0F), Padding(6.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .Key(std::move(key))
        .With(PreventFocusChange{},
              Frame{.width = width, .max_height = height},
              Background(palette.surface),
              Border(palette.border, 1.0F),
              CornerRadius(12.0F),
              ClipChildren(),
              Shadow{.color = Color::Rgb(15, 23, 42, 0.20F), .blur_radius = 20.0F},
              ScrollBar());
  }
};

[[huxerui::composable]]
View CompactTitleBar(DocumentActions actions, ShellPanels panels, ShellPalette pal) {
  const auto& session = actions.session;
  const auto& tab = session.Tabs()[session.ActiveIndex()];
  const auto current = tab.controller;
  const auto id = tab.id;
  const auto show_inspector = panels.inspector;
  const auto show_search = panels.search;
  auto cur_doc_name = current.DisplayName().empty() ? UseString(app::strings::app_name) : current.DisplayName();
  auto popup = UsePopup();
  auto doc_switcher_anchor = UseViewHandle();
  auto more_anchor = UseViewHandle();
  auto scene = UseSceneTransition();
  const DocumentFormat fmt = current.Format();
  const bool can_undo = DocumentActions::CanStepHistory(current, false);
  const bool can_redo = DocumentActions::CanStepHistory(current, true);

  auto icon_btn = [&](std::string key, ImageResource icon, bool active, bool enabled, std::function<void()> on_tap,
                      std::optional<ViewHandle> anchor = std::nullopt) {
    const Color fg = !enabled ? Color{pal.ink_secondary.red, pal.ink_secondary.green, pal.ink_secondary.blue, 0.30F}
                              : (active ? pal.accent : pal.ink_secondary);
    View btn = Row {
      Image(std::move(icon)).Fit(ImageFit::Contain).Tint(fg).With(Frame{.width = 17.0F, .height = 17.0F}),
    }.Key(std::move(key))
        .With(
            Frame{.width = 30.0F, .height = 32.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(active ? pal.chip_active_bg : Color::Transparent()),
            CornerRadius(8.0F),
            AppTouchRipple(pal),
            PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default));
    if (anchor.has_value()) {
      btn = std::move(btn).With(*anchor);
    }
    if (enabled && on_tap) {
      btn = std::move(btn).OnClick(std::move(on_tap));
    }
    return btn;
  };

  auto show_file_and_more_menu = [popup, more_anchor, scene, pal, current, fmt, actions, panels, id] {
    popup.Show(
        more_anchor,
        [scene, pal, current, fmt, actions, panels, id](PopupContext ctx) -> View {
          MenuRows menu{ctx, pal, true};
          Views items;
          items.Add(menu.Item(app::images::file_open, app::strings::menu_tab_open_file,
                              [actions] { actions.OpenPicker(); }));
          items.Add(menu.Item(app::images::file_save, app::strings::action_save_as,
                              [actions, id] { actions.Save(id, true); }));
          items.Add(menu.Item(app::images::file_save, app::strings::action_export_pdf,
                              [actions, current] { actions.ExportPdf(current); }));
          items.Add(menu.Item(app::images::print, app::strings::action_print,
                              [actions, current] { actions.Print(current); }));
          items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
          if (fmt == DocumentFormat::Docx) {
            items.Add(menu.Item(app::images::outline, app::strings::action_outline, [panels] { panels.outline = true; }));
          }
          items.Add(menu.Item(app::images::inspector, app::strings::action_inspector, [panels] { panels.inspector = true; }));
          if (fmt == DocumentFormat::Pptx) {
            items.Add(menu.Item(app::images::doc_slide, app::strings::action_present, [current, scene] {
              scene.Run(Transition{ScaleFadeTransition{.incoming_scale = 0.96F}, TweenSpec{.duration = 0.22}},
                        [current] { current.Presentation().SetPresenting(true); });
            }, false));
          }
          items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
          menu.AddDocuments(items, actions, false);
          return menu.Popup(std::move(items), "clear.mobile.more_popup", 236.0F, 380.0F);
        },
        PopupOptions{
            .placement = {AnchorSide::Below, AnchorAlignment::End},
            .gap = 6.0F,
            .viewport_margin = 8.0F,
            .dismiss_on_outside_press = true,
            .dismiss_on_cancel = true,
        });
  };

  return Row {
    Row {
      Image(BadgeForFormat(fmt)).Fit(ImageFit::Contain).With(Frame{.width = 18.0F, .height = 18.0F}),
      Text(std::move(cur_doc_name))
          .LineLimit(1)
          .Overflow(TextOverflow::Ellipsis)
          .Style(TextStyle{Font::System(14.0F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Grow()),
      Text("▾").Style(TextStyle{Font::System(12.0F), pal.ink_muted}),
    }.Key("clear.mobile.doc_switcher")
        .With(
            doc_switcher_anchor,
            Grow(),
            Frame{.height = 34.0F},
            Spacing(5.0F),
            Padding(EdgeInsets::Symmetric(4.0F, 0.0F)),
            CornerRadius(8.0F),
            CrossAlign(CrossAxisAlignment::Center),
            AppTouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
        .OnClick([popup, doc_switcher_anchor, scene, pal, actions] {
          popup.Show(
              doc_switcher_anchor,
              [scene, pal, actions](PopupContext ctx) -> View {
                const auto& session = actions.session;
                const auto& tabs_snap = session.Tabs();
                const auto safe_idx = session.ActiveIndex();
                Views items;
                for (std::size_t ti = 0; ti < tabs_snap.size(); ++ti) {
                  const OfficeController& tc = tabs_snap[ti].controller;
                  const bool is_cur = (ti == safe_idx);
                  const auto id = tabs_snap[ti].id;
                  Views row_items;
                  row_items.Add(Image(BadgeForFormat(tc.Format())).Fit(ImageFit::Contain).With(Frame{.width = 18.0F, .height = 18.0F}));
                  row_items.Add(Text(tc.DisplayName())
                                    .LineLimit(1)
                                    .Overflow(TextOverflow::Ellipsis)
                                    .Style(TextStyle{Font::System(13.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                                                     is_cur ? pal.accent : pal.ink})
                                    .With(Grow()));
                  if (tabs_snap.size() > 1) {
                    row_items.Add(
                        Row {
                          Text("×").Style(TextStyle{Font::System(14.0F), pal.ink_secondary}),
                        }.With(Frame{.width = 28.0F, .height = 28.0F},
                               MainAlign(MainAxisAlignment::Center),
                               CrossAlign(CrossAxisAlignment::Center),
                               CornerRadius(7.0F),
                               AppTouchRipple(pal),
                               PointerCursor(PointerCursorKind::Hand))
                            .OnClick([ctx, actions, id] {
                              ctx.Dismiss();
                              actions.RequestClose(id);
                            }));
                  }
                  items.Add(
                      Row { std::move(row_items) }.Key(id).With(
                          Frame{.height = 40.0F},
                          Spacing(10.0F),
                          Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                          Background(is_cur ? pal.chrome_bg : Color::Transparent()),
                          CornerRadius(8.0F),
                          CrossAlign(CrossAxisAlignment::Center),
                          AppTouchRipple(pal),
                          PointerCursor(PointerCursorKind::Hand))
                          .OnClick([ctx, scene, session, id] {
                            ctx.Dismiss();
                            scene.Run(Transition{FadeTransition{}, TweenSpec{.duration = 0.18}},
                                      [session, id] { session.Activate(id); });
                          }));
                }
                items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
                MenuRows menu{ctx, pal, true};
                menu.AddDocuments(items, actions);
                return menu.Popup(std::move(items), "clear.mobile.doc_switcher_popup", 256.0F, 360.0F);
              },
              PopupOptions{
                  .placement = {AnchorSide::Below, AnchorAlignment::Start},
                  .gap = 6.0F,
                  .viewport_margin = 8.0F,
                  .dismiss_on_outside_press = true,
                  .dismiss_on_cancel = true,
              });
        }),
    icon_btn("clear.mobile.undo", app::images::undo, false, can_undo, [current] { DocumentActions::StepHistory(current, false); }),
    icon_btn("clear.mobile.redo", app::images::redo, false, can_redo, [current] { DocumentActions::StepHistory(current, true); }),
    icon_btn("clear.mobile.search", app::images::search, show_search, true, [show_search] { show_search = !show_search; }),
    icon_btn("clear.mobile.more", app::images::more, show_inspector, true, show_file_and_more_menu, more_anchor),
  }.With(PreventFocusChange{}, Grow(), Spacing(2.0F), Padding(EdgeInsets{.right = 2.0F}), CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
View DesktopTitleBar(DocumentActions actions, ShellPanels panels, ShellPalette pal, ViewportClass viewport,
                     std::string toast) {
  const auto& session = actions.session;
  const auto& tabs_snap = session.Tabs();
  const auto safe_idx = session.ActiveIndex();
  const auto current = tabs_snap[safe_idx].controller;
  const auto fmt = current.Format();
  const auto [show_word_outline, show_inspector, show_search] = panels;
  auto tab_menu_popup = UsePopup();
  auto add_tab_anchor = UseViewHandle();
  auto tab_scroll = UseScrollController();
  // Keep manual scrolling independent of selection and layout changes.
  Lifecycle([tab_scroll, safe_idx] {
    const auto metrics = tab_scroll.Metrics();
    if (metrics.viewport_extent <= 0.0F) return;
    const float left = static_cast<float>(safe_idx) * (kDocumentTabWidth + kTitleTabGap);
    const float right = left + kDocumentTabWidth;
    if (left < metrics.offset || metrics.viewport_extent < kDocumentTabWidth) {
      tab_scroll.ScrollTo(left);
    } else if (right > metrics.offset + metrics.viewport_extent) {
      tab_scroll.ScrollTo(right - metrics.viewport_extent);
    }
  }, safe_idx, tab_scroll.ViewportExtent(), tab_scroll.ContentExtent());

  Views tab_strip_items;
  for (std::size_t i = 0; i < tabs_snap.size(); ++i) {
    const OfficeController& tab_ctrl = tabs_snap[i].controller;
    const auto id = tabs_snap[i].id;
    std::function<void()> close;
    if (tabs_snap.size() > 1) {
      close = [actions, id] { actions.RequestClose(id); };
    }
    tab_strip_items.Add(
        TitleTab(BadgeForFormat(tab_ctrl.Format()), tab_ctrl.DisplayName(), i == safe_idx, tab_ctrl.IsDirty(), pal,
                 [session, id] { session.Activate(id); }, std::move(close))
            .Key(id));
  }

  View open_button = Row {
    Image(app::images::add)
        .Fit(ImageFit::Contain)
        .Tint(pal.ink_secondary)
        .With(Frame{.width = 14.0F, .height = 14.0F}),
  }.Key("clear.tabs.new").With(
      Frame{.width = kOpenButtonWidth, .height = kTitleTabHeight},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      CornerRadius(6.0F),
      PointerCursor(PointerCursorKind::Hand),
      add_tab_anchor)
      .OnClick([tab_menu_popup, add_tab_anchor, pal, actions] {
        tab_menu_popup.Show(
            add_tab_anchor,
            [pal, actions](PopupContext ctx) -> View {
              Views items;
              MenuRows{ctx, pal, false}.AddDocuments(items, actions);
              return Column { std::move(items) }.With(
                  Frame{.min_width = 216.0F, .max_width = 320.0F},
                  Spacing(2.0F),
                  Padding(6.0F),
                  Background(pal.surface),
                  Border(pal.border, 1.0F),
                  CornerRadius(8.0F),
                  ClipChildren(),
                  Shadow{.color = Color::Rgb(15, 23, 42, 0.18F), .blur_radius = 16.0F},
                  CrossAlign(CrossAxisAlignment::Stretch));
            },
            PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
      });

  const float strip_width = static_cast<float>(tabs_snap.size()) * (kDocumentTabWidth + kTitleTabGap) + kOpenButtonWidth;
  Views title_items;
  title_items.Add(TitleTab(app::images::office_brand, app::strings::app_name, false, false, pal));
  title_items.Add(
      Column {
        Row {
          ScrollView(Row { std::move(tab_strip_items) }.With(Spacing(kTitleTabGap)))
              .ScrollAxis(Axis::Horizontal)
              .Controller(tab_scroll)
              .With(Grow(), Frame{.height = kTitleTabHeight}),
          std::move(open_button),
        }.With(Frame{.max_width = strip_width}, Spacing(kTitleTabGap)),
      }.With(Grow(), CrossAlign(CrossAxisAlignment::Start)));

  if (!toast.empty() && viewport == ViewportClass::Expanded) {
    title_items.Add(
        Text(toast)
            .LineLimit(1)
            .Overflow(TextOverflow::Ellipsis)
            .Style(TextStyle{Font::System(11.0F), pal.accent})
            .With(Frame{.max_width = 160.0F},
                  Padding(EdgeInsets::Symmetric(8.0F, 2.0F)),
                  Background(pal.surface),
                  Border(pal.border, 1.0F),
                  CornerRadius(4.0F)));
  }

  const bool show_chip_labels = (viewport == ViewportClass::Expanded);
  Views action_chips;
  if (show_chip_labels) {
    action_chips.Add(TitleActionChip(app::images::print, app::strings::action_print, false, pal, [actions, current] { actions.Print(current); }));
    action_chips.Add(TitleActionChip(app::images::file_save, app::strings::action_save_as, false, pal, [actions, id = tabs_snap[safe_idx].id] { actions.Save(id, true); }));
  }
  action_chips.Add(TitleActionChip(app::images::search, app::strings::action_find_replace, show_search, pal,
                                   [show_search] { show_search = !show_search; }, show_chip_labels));
  if (fmt == DocumentFormat::Docx) {
    action_chips.Add(TitleActionChip(app::images::outline, app::strings::action_outline, show_word_outline, pal,
                                     [show_word_outline] { show_word_outline = !show_word_outline; }, show_chip_labels));
  }
  action_chips.Add(TitleActionChip(app::images::inspector, app::strings::action_inspector, show_inspector, pal,
                                   [show_inspector] { show_inspector = !show_inspector; }, show_chip_labels));
  title_items.Add(Row { std::move(action_chips) }.With(Spacing(3.0F), Padding(EdgeInsets{.right = 8.0F})));
  return WindowTitleBar { std::move(title_items) }.With(
      Padding(EdgeInsets{.left = 12.0F}), Spacing(kTitleTabGap), Background(pal.chrome_bg), ClipChildren());
}

} // namespace

[[huxerui::composable]]
View OfficeTitleBar(DocumentActions actions, ShellPanels panels, ShellPalette pal, ViewportClass viewport,
                    std::string toast) {
  if (viewport != ViewportClass::Compact) {
    return DesktopTitleBar(actions, panels, pal, viewport, std::move(toast));
  }
  return Column {
    WindowTitleBar { CompactTitleBar(actions, panels, pal) }.With(
        Frame{.min_height = 40.0F}, Padding(EdgeInsets{.right = 6.0F, .left = 6.0F}),
        Spacing(2.0F), Background(pal.surface), ClipChildren()),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.border)),
  }.With(CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace clear_office
