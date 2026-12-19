#include "demo/documents.h"
#include "shell.h"

#include <app_resources.h>

using namespace huxerui;
using namespace huxerui::office;
using namespace clear_office;

namespace {

void AddDemoDocuments(const DocumentSession& session, const Resources& resources) {
  auto add = [&](OfficeDocument document, StringResource name) {
    auto controller = session.NewController();
    controller.Load(std::move(document), resources.GetString(name));
    session.Add({std::move(controller)}, false);
  };
  add(BuildDemoWordDoc(resources), app::strings::tab_word_file);
  add(BuildDemoWorkbook(resources), app::strings::tab_sheet_file);
  add(BuildDemoDeck(resources), app::strings::tab_slide_file);
}

} // namespace

View App() {
  const auto actions = UseDocumentActions();
  const auto& session = actions.session;
  const auto& owner_win = actions.owner_win;
  const std::string localized_app_name = UseString(app::strings::app_name);
  Lifecycle([owner_win, localized_app_name] {
    if (!localized_app_name.empty()) owner_win.SetTitle(localized_app_name);
  }, owner_win, localized_app_name);
  owner_win.OnCloseRequest([session] { return session.InterceptWindowClose(); });

  if (session.Tabs().empty() && !actions.open_queue->pending && !actions.WaitingForFile()) {
    AddDemoDocuments(session, *actions.resources);
  }
  return OfficeShell(actions, ShellPanels{UseState(false), UseState(false), UseState(false)});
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
