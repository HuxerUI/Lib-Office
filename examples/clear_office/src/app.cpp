#include <app_resources.h>
#include "shell.h"
#include "demo/documents.h"
#include <huxerui/file_drop.h>
#include <huxerui/huxerui.h>
#include <huxerui/office.h>
#include <huxerui/print.h>

#include <algorithm>
#include <cctype>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <deque>
#include <filesystem>
#include <memory>
#include <optional>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;
using namespace clear_office;

namespace {

ThemeDefinition MakeAppPopupTheme() {
  PopupStyle style = PopupStyle::Default();
  style.motion = PresentationMotion{
      .initial_scale = 0.94F,
      .slide_distance = 6.0F,
      .enter = TweenSpec{.duration = 0.17, .easing = Easing::EaseOut},
      .exit = TweenSpec{.duration = 0.13, .easing = Easing::EaseIn},
  };
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

ThemeDefinition MakeAppDrawerTheme(const ShellPalette& pal) {
  DrawerStyle style = DrawerStyle::Default();
  style.background = pal.surface;
  style.scrim = Color::Rgb(15, 23, 42, 0.40F);
  style.preferred_width = 292.0F;
  style.minimum_width = 248.0F;
  style.minimum_content_width = 10000.0F;
  style.modal_content_reveal = 48.0F;
  style.corner_radius = 16.0F;
  style.motion = DrawerMotion{
      .open = TweenSpec{.duration = 0.28, .easing = Easing::EaseOut},
      .close = TweenSpec{.duration = 0.20, .easing = Easing::EaseIn},
  };
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

[[huxerui::composable]]
View WithUnlockDialog(View shell, DocumentActions actions, ShellPalette pal) {
  const auto pending_unlock = actions.pending_unlock;
  const auto unlock_pw = actions.unlock_pw;
  const std::optional<PendingUnlock> unlock_snap = pending_unlock;
  if (!unlock_snap.has_value()) return shell;

  const std::string unlock_desc = UseString(app::strings::dlg_unlock_desc, unlock_snap->name);
  const std::string unlock_placeholder = UseString(app::strings::dlg_unlock_placeholder);
  const std::string unlock_title = UseString(app::strings::dlg_unlock_title);
  const std::string unlock_btn = UseString(app::strings::dlg_unlock_btn);
  const std::string unlock_cancel = UseString(app::strings::dlg_unlock_cancel);
  const std::string unlock_wrong = UseString(app::strings::dlg_unlock_wrong);

  auto submit_unlock = [actions] { actions.Unlock(); };
  auto cancel_unlock = [actions] { actions.CancelUnlock(); };

  Views modal_items;
  modal_items.Add(Text(unlock_title)
                      .Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink}));
  modal_items.Add(Text(unlock_desc).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}));
  modal_items.Add(TextField(unlock_pw)
                      .Secure(true)
                      .Placeholder(unlock_placeholder)
                      .OnChanged([unlock_pw](const TextEditingValue& v) { unlock_pw = v; })
                      .OnSubmitted(submit_unlock));
  if (unlock_snap->wrong_password) {
    modal_items.Add(Text(unlock_wrong).Style(TextStyle{Font::System(11.5F), Color::Rgb(196, 43, 28)}));
  }
  modal_items.Add(
      Row {
        Spacer(),
        Row {
          Text(unlock_cancel).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.chrome_bg),
               Border(pal.border, 1.0F), CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick(cancel_unlock),
        Row {
          Text(unlock_btn).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(Padding(EdgeInsets::Symmetric(16.0F, 6.0F)), Background(pal.accent), CornerRadius(5.0F),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick(submit_unlock),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)));

  View modal_card = Column { std::move(modal_items) }.With(
      Frame{.width = 400.0F},
      Spacing(10.0F),
      Padding(20.0F),
      Background(pal.surface),
      Border(pal.border, 1.0F),
      CornerRadius(10.0F),
      Shadow{.color = Color::Rgb(15, 23, 42, 0.28F), .blur_radius = 24.0F},
      CrossAlign(CrossAxisAlignment::Stretch),
      Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
          .Opacity(0.0F, 1.0F)
          .Scale(0.94F, 1.0F));

  return Stack {
    std::move(shell),
    Column { std::move(modal_card) }.With(
        Grow(),
        MainAlign(MainAxisAlignment::Center),
        CrossAlign(CrossAxisAlignment::Center),
        Background(Color::Rgb(15, 23, 42, 0.45F))),
  }.With(Grow())
      .On<ViewEvents::BackRequested>(cancel_unlock);
}

} // namespace

View App() {
  const auto actions = UseDocumentActions();
  const auto& session = actions.session;
  const auto& open_queue = actions.open_queue;
  const auto& resources = actions.resources;
  const auto& owner_win = actions.owner_win;
  const auto& recovery_drafts = actions.recovery_drafts;
  const std::string localized_app_name = UseString(app::strings::app_name);
  Lifecycle([owner_win, localized_app_name] {
    if (!localized_app_name.empty()) owner_win.SetTitle(localized_app_name);
  }, owner_win, localized_app_name);

  if (session.Tabs().empty() && !open_queue->pending && !actions.WaitingForFile()) {
    OfficeController w_ctrl = session.NewController();
    w_ctrl.Load(clear_office::BuildDemoWordDoc(*resources), resources->GetString(app::strings::tab_word_file));
    OfficeController x_ctrl = session.NewController();
    x_ctrl.Load(clear_office::BuildDemoWorkbook(*resources), resources->GetString(app::strings::tab_sheet_file));
    OfficeController p_ctrl = session.NewController();
    p_ctrl.Load(clear_office::BuildDemoDeck(*resources), resources->GetString(app::strings::tab_slide_file));
    session.Add({std::move(w_ctrl)});
    session.Add({std::move(x_ctrl)}, false);
    session.Add({std::move(p_ctrl)}, false);
  }

  auto show_word_outline = UseState(false);
  auto show_inspector = UseState(false);
  auto show_search = UseState(false);
  owner_win.OnCloseRequest([session] { return session.InterceptWindowClose(); });
  auto toast_handle = UseToast();
  const ViewportClass viewport = UseViewportClass();
  const std::string toast = UseStatusText(actions.status_toast);

  Lifecycle([toast_handle, toast, compact_toast = (viewport != ViewportClass::Expanded)] {
    if (compact_toast && !toast.empty()) {
      toast_handle.Show(toast, ToastOptions{.duration = 2.2});
    }
  }, toast, viewport != ViewportClass::Expanded);

  const auto& tabs_snap = session.Tabs();
  if (tabs_snap.empty()) {
    View placeholder = Column { WindowTitleBar { Text(toast) } }.With(Grow(), Background(Color::White()));
    return WithUnlockDialog(std::move(placeholder), actions, ResolveShellPalette(OfficeThemeMode::Light, DocumentFormat::Unknown));
  }
  const std::size_t safe_idx = session.ActiveIndex();
  OfficeController current = tabs_snap[safe_idx].controller;
  Lifecycle([session] { session.SyncRecent(); }, current, current.RecentDocuments());
  const DocumentFormat fmt = current.Format();
  const bool presenting = current.Presentation().IsPresenting() && session.Closing().target == CloseTarget::None &&
                          !actions.pending_unlock->has_value();
  const OfficeThemeMode theme_mode = current.ThemeMode();
  const ShellPalette pal = ResolveShellPalette(theme_mode, fmt);

  auto schedule_current_draft = [actions, tab = tabs_snap[safe_idx]] { actions.ScheduleDraft(tab); };
  const auto edit_revision = internal::ControllerAccess::CellEditRevision(current);
  Lifecycle([schedule_current_draft, edit_revision] {
    if (edit_revision != 0) schedule_current_draft();
  }, current, edit_revision);

  const auto active_id = tabs_snap[safe_idx].id;
  auto open_file_in_new_tab = [actions] { actions.OpenPicker(); };
  auto create_blank_tab = [actions](DocumentFormat format) { actions.Create(format); };
  auto request_close_tab = [actions](TabId id) { actions.RequestClose(id); };
  auto save_current = [actions, active_id] { actions.Save(active_id); };
  auto save_as_current = [actions, active_id] { actions.Save(active_id, true); };
  auto print_current = [actions, current] { actions.Print(current); };
  auto export_pdf_current = [actions, current] { actions.ExportPdf(current); };

  ShellPanels panels{show_word_outline, show_inspector, show_search};
  View title_bar = OfficeTitleBar(actions, panels, pal, viewport, toast);

  if (presenting) {
    return Column {
      std::move(title_bar),
      OfficeView(current),
    }.With(
        Grow(),
        Background(Color::Rgb(16, 18, 22)),
        CrossAlign(CrossAxisAlignment::Stretch))
        .On<ViewEvents::BackRequested>([current] { current.Presentation().SetPresenting(false); });
  }

  OfficeRibbonCallbacks ribbon_cbs{
      .on_open = open_file_in_new_tab,
      .on_save_as = save_as_current,
      .on_new_document = create_blank_tab,
      .on_print = print_current,
      .on_export_pdf = export_pdf_current,
  };

  OfficeViewOptions view_opts;
  view_opts.presentation.show_thumbnails = true;
  auto build_doc_view = [&]() -> View {
    return OfficeView(current, view_opts)
        .On<OfficeEvents::DocumentChanged>(schedule_current_draft);
  };
  View workspace_view = [&]() -> View {
    if (viewport == ViewportClass::Expanded) {
      Views workspace_cols;
      if (show_word_outline && fmt == DocumentFormat::Docx) {
        workspace_cols.Add(WordOutlineView(current));
      }
      workspace_cols.Add(build_doc_view());
      if (show_inspector) {
        workspace_cols.Add(OfficeInspectorView(current));
      }
      return Row { std::move(workspace_cols) }
          .Key("workspace")
          .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
    }
    const bool outline_open = static_cast<bool>(show_word_outline) && fmt == DocumentFormat::Docx;
    const bool inspector_open = show_inspector;
    View start_content = (fmt == DocumentFormat::Docx)
        ? (outline_open
               ? WordOutlineView(current)
               : View(Column {}.Key("drawer.start.idle").With(Frame{.width = 248.0F}, Background(pal.surface))))
        : View{};
    View end_content = inspector_open
        ? OfficeInspectorView(current)
        : View(Column {}.Key("drawer.end.idle").With(Frame{.width = 284.0F}, Background(pal.surface)));
    return Theme {
        MakeAppDrawerTheme(pal),
        DrawerLayout(
            build_doc_view(),
            StartDrawer(std::move(start_content))
                .Open(outline_open)
                .OnOpenChanged([show_word_outline](bool open) { show_word_outline = open; }),
            EndDrawer(std::move(end_content))
                .Open(inspector_open)
                .OnOpenChanged([show_inspector](bool open) { show_inspector = open; }))
            .Key("workspace.drawer")
            .With(Grow()),
    };
  }();

  Views app_rows;
  app_rows.Add(std::move(title_bar).Key("title"));
  if (viewport != ViewportClass::Compact) {
    app_rows.Add(OfficeRibbonView(current, std::move(ribbon_cbs)).Key("ribbon"));
  }

  if (!recovery_drafts->empty()) {
    const auto draft = recovery_drafts->front();
    const std::string rec_prompt = UseString(app::strings::banner_recovery_prompt, draft.name);
    const std::string rec_restore = UseString(app::strings::banner_recovery_restore);
    const std::string rec_dismiss = UseString(app::strings::banner_recovery_dismiss);
    app_rows.Add(
        Row {
          Text(rec_prompt).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Medium), pal.ink}).With(Grow()),
          Row {
            Text(rec_restore).Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
          }.With(Padding(EdgeInsets::Symmetric(10.0F, 4.0F)), Background(pal.accent), CornerRadius(4.0F),
                 PointerCursor(PointerCursorKind::Hand))
              .OnClick([actions, draft] { actions.Restore(draft); }),
          Row {
            Text(rec_dismiss).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}),
          }.With(Padding(EdgeInsets::Symmetric(8.0F, 4.0F)), Background(pal.surface), Border(pal.border, 1.0F),
                 CornerRadius(4.0F), PointerCursor(PointerCursorKind::Hand))
              .OnClick([actions, draft] { actions.Dismiss(draft); }),
        }.Key("recovery")
            .With(Spacing(8.0F),
                  Padding(EdgeInsets::Symmetric(14.0F, 6.0F)),
                  CrossAlign(CrossAxisAlignment::Center),
                  Background(pal.chrome_bg),
                  Border(pal.border, 1.0F)));
  }

  if (show_search) {
    app_rows.Add(OfficeSearchBar(current, [show_search] { show_search = false; }).Key("search"));
  }
  app_rows.Add(std::move(workspace_view));
  app_rows.Add(OfficeStatusBar(current).Key("status"));

  const bool search_open_now = show_search;
  const bool outline_open_now = static_cast<bool>(show_word_outline) && fmt == DocumentFormat::Docx;
  const bool inspector_open_now = show_inspector;
  const auto* cell_edit = internal::ControllerAccess::CellEdit(current);
  const bool any_back_state = search_open_now || outline_open_now || inspector_open_now ||
                              current.PrintPreviewOpen() || current.BackstageOpen() ||
                              (cell_edit && !cell_edit->value.composition);

  auto handle_shell_back = [current, fmt, owner_win, show_search, show_word_outline, show_inspector]() -> bool {
    if (current.PrintPreviewOpen()) {
      current.SetPrintPreviewOpen(false);
      return true;
    }
    if (current.BackstageOpen()) {
      current.SetBackstageOpen(false);
      return true;
    }
    if (show_search) {
      current.SetSearchQuery("", current.ActiveSearchOptions());
      owner_win.HideKeyboard();
      show_search = false;
      return true;
    }
    if (show_inspector) {
      show_inspector = false;
      return true;
    }
    if (show_word_outline && fmt == DocumentFormat::Docx) {
      show_word_outline = false;
      return true;
    }
    if (const auto* edit = internal::ControllerAccess::CellEdit(current); edit && !edit->value.composition) {
      internal::ControllerAccess::CancelCellEdit(current);
      owner_win.HideKeyboard();
      return true;
    }
    return false;
  };

  View content = Column { std::move(app_rows) }.With(
      Grow(),
      Background(pal.shell_bg),
      CrossAlign(CrossAxisAlignment::Stretch),
      FileDropTarget::Accepts(FileDropOptions{.extensions = kOfficeExtensions, .allows_multiple = true}))
      .On<FileDropEvents::Dropped>([open_queue](const std::vector<FileReference>& files, const FileDropEvent&) {
        if (!open_queue || files.empty()) return;
        for (const auto& f : files) {
          if (IsOfficeFile(f)) open_queue->Add(f);
        }
      });
  // Without a focused editor the window dispatches shortcuts only to its root view.
  View shell = Stack { Theme { MakeAppPopupTheme(), std::move(content) } }.With(Grow())
      .On<ViewEvents::KeyIntercept>([open_file_in_new_tab, save_current, save_as_current, print_current,
                                     create_blank_tab, request_close_tab, show_search, handle_shell_back,
                                     current, fmt, id = tabs_snap[safe_idx].id](const KeyEvent& ev) {
        if (ev.type != KeyEventType::Down) return false;
        if (ev.key == Key::Escape &&
            !ev.modifiers.control && !ev.modifiers.meta && !ev.modifiers.alt) {
          if (handle_shell_back()) return true;
        }
        if (ev.key == Key::F5 && !ev.modifiers.control && !ev.modifiers.meta && !ev.modifiers.alt &&
            fmt == DocumentFormat::Pptx) {
          current.Presentation().SetPresenting(true);
          return true;
        }
        if (!(ev.modifiers.control || ev.modifiers.meta) || ev.modifiers.alt) return false;
        if (ev.key == Key::O) { open_file_in_new_tab(); return true; }
        if (ev.key == Key::S) {
          if (ev.modifiers.shift) save_as_current();
          else save_current();
          return true;
        }
        if (ev.key == Key::P) { print_current(); return true; }
        if (ev.key == Key::F || ev.key == Key::H) { show_search = !show_search; return true; }
        if (ev.key == Key::N) { create_blank_tab(fmt); return true; }
        if (ev.key == Key::W) { request_close_tab(id); return true; }
        return false;
      });
  if (any_back_state) {
    shell = std::move(shell).On<ViewEvents::BackRequested>([handle_shell_back] { (void)handle_shell_back(); });
  }

  // Unsaved-changes close confirmation dialog
  const auto request = session.Closing();
  if (const auto* target = session.Find(request.id)) {
    const std::string target_name = target->controller.DisplayName();
    const std::string unsaved_title = UseString(app::strings::dlg_unsaved_title);
    const std::string unsaved_desc = UseString(app::strings::dlg_unsaved_desc, target_name);
    const std::string unsaved_save = UseString(app::strings::dlg_unsaved_save);
    const std::string unsaved_discard = UseString(app::strings::dlg_unsaved_discard);
    const std::string unsaved_cancel = UseString(app::strings::dlg_unlock_cancel);

    View confirm_card = Column {
      Text(unsaved_title).Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
      Text(unsaved_desc).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
      Row {
        Spacer(),
        Row {
          Text(unsaved_cancel).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.chrome_bg), Border(pal.border, 1.0F),
               CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([session] { session.CancelClose(); }),
        Row {
          Text(unsaved_discard).Style(TextStyle{Font::System(12.0F), Color::Rgb(196, 43, 28)}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.surface), Border(pal.border, 1.0F),
               CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([session, owner_win] {
              if (session.DiscardChanges()) owner_win.Close();
            }),
        Row {
          Text(unsaved_save).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(Padding(EdgeInsets::Symmetric(16.0F, 6.0F)), Background(pal.accent), CornerRadius(5.0F),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick([actions, request] {
              actions.session.CancelClose();
              actions.Save(request.id, false, request.target);
            }),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(
        Frame{.width = 410.0F},
        Spacing(12.0F),
        Padding(20.0F),
        Background(pal.surface),
        Border(pal.border, 1.0F),
        CornerRadius(10.0F),
        Shadow{.color = Color::Rgb(15, 23, 42, 0.28F), .blur_radius = 24.0F},
        CrossAlign(CrossAxisAlignment::Stretch),
        Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
            .Opacity(0.0F, 1.0F)
            .Scale(0.94F, 1.0F));

    return Stack {
      std::move(shell),
      Column { std::move(confirm_card) }.With(
          Grow(),
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(Color::Rgb(15, 23, 42, 0.45F))),
    }.With(Grow())
        .On<ViewEvents::BackRequested>([session] { session.CancelClose(); });
  }

  return WithUnlockDialog(std::move(shell), actions, pal);
}

const Application application{
    App,
    {
        .window = {
            .title = "ClearOffice",
            .initial_size = {1440.0F, 880.0F},
            .minimum_size = Size{360.0F, 520.0F},
            .chrome_mode = WindowChromeMode::Custom,
            .title_bar_height = 40.0F,
        },
        .show_debug_overlay = false,
        .single_instance = true,
        .application_hooks = {office::Install, InstallFileActivation},
    }
};
