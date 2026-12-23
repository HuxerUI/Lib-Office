#include "shell.h"

#include <app_resources.h>
#include <huxerui/external_drop.h>

namespace clear_office {

using namespace huxerui;
using namespace huxerui::office;

namespace {

ThemeDefinition MakeAppPopupTheme() {
  PopupStyle style = PopupStyle::Default();
  style.motion = PresentationMotion{
      .enter = PresentationEffect{TweenSpec{.duration = 0.17, .easing = Easing::EaseOut}}
                   .Opacity(0.0F)
                   .Offset({0.0F, 6.0F})
                   .Scale(0.94F),
      .exit = PresentationEffect{TweenSpec{.duration = 0.13, .easing = Easing::EaseIn}}
                  .Opacity(0.0F)
                  .Offset({0.0F, 6.0F})
                  .Scale(0.94F),
  };
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

ThemeDefinition MakeAppDrawerTheme(const ShellPalette& pal) {
  DrawerStyle style = DrawerStyle::Default();
  style.surface = SurfaceStyle{
      .background = pal.surface,
      .shadow = style.surface.shadow,
  };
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

enum class BackAction { None, Preview, Backstage, Search, Inspector, Outline, CellEdit };

BackAction ActiveBackAction(const OfficeController& controller, const ShellPanels& panels) {
  if (controller.PrintPreviewOpen()) return BackAction::Preview;
  if (controller.BackstageOpen()) return BackAction::Backstage;
  if (panels.search) return BackAction::Search;
  if (panels.inspector) return BackAction::Inspector;
  if (panels.outline && controller.Format() == DocumentFormat::Docx) return BackAction::Outline;
  if (DocumentActions::CanCancelCellEdit(controller)) return BackAction::CellEdit;
  return BackAction::None;
}

bool HandleBack(const OfficeController& current, const ShellPanels& panels, const WindowHandle& window) {
  switch (ActiveBackAction(current, panels)) {
    case BackAction::Preview: current.SetPrintPreviewOpen(false); break;
    case BackAction::Backstage: current.SetBackstageOpen(false); break;
    case BackAction::Search:
      current.SetSearchQuery("", current.ActiveSearchOptions());
      window.HideKeyboard();
      panels.search = false;
      break;
    case BackAction::Inspector: panels.inspector = false; break;
    case BackAction::Outline: panels.outline = false; break;
    case BackAction::CellEdit:
      DocumentActions::CancelCellEdit(current);
      window.HideKeyboard();
      break;
    case BackAction::None: return false;
  }
  return true;
}

bool HandleShortcut(const DocumentActions& actions, const DocumentTab& tab, const ShellPanels& panels,
                    const KeyEvent& event) {
  if (event.type != KeyEventType::Down) return false;
  const auto& mods = event.modifiers;
  if (mods.alt) return false;
  const auto& controller = tab.controller;
  if (!mods.control && !mods.meta) {
    if (event.key == Key::Escape) return HandleBack(controller, panels, actions.owner_win);
    if (event.key != Key::F5 || controller.Format() != DocumentFormat::Pptx) return false;
    controller.Presentation().SetPresenting(true);
    return true;
  }
  switch (event.key) {
    case Key::O: actions.OpenPicker(); break;
    case Key::S: actions.Save(tab.id, mods.shift); break;
    case Key::P: actions.Print(controller); break;
    case Key::F:
    case Key::H: panels.search = !panels.search; break;
    case Key::N: actions.Create(controller.Format()); break;
    case Key::W: actions.RequestClose(tab.id); break;
    default: return false;
  }
  return true;
}

[[huxerui::composable]]
View EditorArea(DocumentActions actions, DocumentTab tab, ShellPanels panels, ShellPalette pal, ViewportClass viewport) {
  const auto current = tab.controller;
  const auto fmt = current.Format();
  const auto show_word_outline = panels.outline;
  const auto show_inspector = panels.inspector;
  auto schedule_current_draft = [actions, tab] { actions.ScheduleDraft(tab); };
  const auto edit_revision = DocumentActions::CellEditRevision(current);
  Lifecycle([schedule_current_draft, edit_revision] {
    if (edit_revision != 0) schedule_current_draft();
  }, current, edit_revision);

  OfficeViewOptions view_opts;
  view_opts.presentation.show_thumbnails = true;
  auto build_doc_view = [&]() -> View {
    return OfficeView(current, view_opts)
        .On<OfficeEvents::DocumentChanged>(schedule_current_draft);
  };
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
}

[[huxerui::composable]]
View RecoveryBanner(DocumentActions actions, RecoveryDraft draft, ShellPalette pal) {
  const std::string rec_prompt = UseString(app::strings::banner_recovery_prompt, draft.name);
  const std::string rec_restore = UseString(app::strings::banner_recovery_restore);
  const std::string rec_dismiss = UseString(app::strings::banner_recovery_dismiss);
  return Row {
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
  }
      .With(Spacing(8.0F),
            Padding(EdgeInsets::Symmetric(14.0F, 6.0F)),
            CrossAlign(CrossAxisAlignment::Center),
            Background(pal.chrome_bg),
            Border(pal.border, 1.0F));
}

[[huxerui::composable]]
View DocumentWorkspace(DocumentActions actions, DocumentTab tab, ShellPanels panels, ShellPalette pal,
                       ViewportClass viewport, std::string toast) {
  const auto current = tab.controller;
  View title_bar = OfficeTitleBar(actions, panels, pal, viewport, toast);
  if (current.Presentation().IsPresenting()) {
    return Column {
      std::move(title_bar),
      OfficeView(current),
    }.Key("clear.presenting")
        .With(Grow(), Background(Color::Rgb(16, 18, 22)), CrossAlign(CrossAxisAlignment::Stretch))
        .On<ViewEvents::BackRequested>([current] { current.Presentation().SetPresenting(false); });
  }

  Views app_rows;
  app_rows.Add(std::move(title_bar).Key("title"));
  if (viewport != ViewportClass::Compact) {
    OfficeRibbonCallbacks callbacks{
        .on_open = [actions] { actions.OpenPicker(); },
        .on_save_as = [actions, id = tab.id] { actions.Save(id, true); },
        .on_new_document = [actions](DocumentFormat format) { actions.Create(format); },
        .on_print = [actions, current] { actions.Print(current); },
        .on_export_pdf = [actions, current] { actions.ExportPdf(current); },
    };
    app_rows.Add(OfficeRibbonView(current, std::move(callbacks)).Key("ribbon"));
  }
  if (!actions.recovery_drafts->empty()) {
    app_rows.Add(RecoveryBanner(actions, actions.recovery_drafts->front(), pal).Key("recovery"));
  }
  if (panels.search) {
    app_rows.Add(OfficeSearchBar(current, [panels] { panels.search = false; }).Key("search"));
  }
  app_rows.Add(EditorArea(actions, tab, panels, pal, viewport));
  app_rows.Add(OfficeStatusBar(current).Key("status"));

  View content = Column { std::move(app_rows) }.With(
      Grow(),
      Background(pal.shell_bg),
      CrossAlign(CrossAxisAlignment::Stretch),
      FileDropTarget::Accepts(FileDropOptions{.extensions = kOfficeExtensions, .allows_multiple = true}))
      .On<FileDropEvents::Dropped>([open_queue = actions.open_queue](const std::vector<FileReference>& files, const ExternalDropEvent&) {
        if (!open_queue || files.empty()) return;
        for (const auto& f : files) {
          if (IsOfficeFile(f)) open_queue->Add(f);
        }
      });
  View shell = Stack { Theme { MakeAppPopupTheme(), std::move(content) } }.With(Grow());
  if (ActiveBackAction(current, panels) != BackAction::None) {
    shell = std::move(shell).On<ViewEvents::BackRequested>([current, panels, window = actions.owner_win] {
      HandleBack(current, panels, window);
    });
  }
  return shell;
}

[[huxerui::composable]]
View ShellContent(DocumentActions actions, ShellPanels panels) {
  const auto session = actions.session;
  auto toast_handle = UseToast();
  const ViewportClass viewport = UseViewportClass();
  const std::string toast = UseStatusText(actions.status_toast);

  Lifecycle([toast_handle, toast, compact_toast = (viewport != ViewportClass::Expanded)] {
    if (compact_toast && !toast.empty()) {
      toast_handle.Show(toast, ToastOptions{.duration = 2.2});
    }
  }, toast, viewport != ViewportClass::Expanded);

  if (session.Tabs().empty()) {
    View placeholder = Column { WindowTitleBar { Text(toast) } }.With(Grow(), Background(Color::White()));
    return WithDocumentDialogs(std::move(placeholder), actions,
                               ResolveShellPalette(OfficeThemeMode::Light, DocumentFormat::Unknown));
  }
  const auto& tab = session.Tabs()[session.ActiveIndex()];
  const auto& current = tab.controller;
  Lifecycle([session] { session.SyncRecent(); }, current, current.RecentDocuments());
  const auto pal = ResolveShellPalette(current.ThemeMode(), current.Format());
  auto content = DocumentWorkspace(actions, tab, panels, pal, viewport, toast);
  return WithDocumentDialogs(std::move(content), actions, pal);
}

} // namespace

View OfficeShell(DocumentActions actions, ShellPanels panels) {
  // Unfocused key events reach the application root only, outside the generated composition scopes.
  return Stack { ShellContent(actions, panels) }.With(Grow())
      .On<ViewEvents::KeyIntercept>([actions, panels](const KeyEvent& event) {
        const auto& session = actions.session;
        if (session.Closing().target != CloseTarget::None || actions.pending_unlock->has_value()) {
          if (event.type != KeyEventType::Down || event.key != Key::Escape) return false;
          if (session.Closing().target != CloseTarget::None) session.CancelClose();
          else actions.CancelUnlock();
          return true;
        }
        if (session.Tabs().empty()) return false;
        const auto& tab = session.Tabs()[session.ActiveIndex()];
        if (tab.controller.Presentation().IsPresenting()) return false;
        return HandleShortcut(actions, tab, panels, event);
      });
}

} // namespace clear_office
