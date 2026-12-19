#include "ui_test_support.h"
#include "demo/documents.h"
#include "shell.h"

#include <app_resources.h>

#include <algorithm>
#include <filesystem>
#include <thread>

using namespace huxerui;
using namespace huxerui::office;
using namespace huxerui::testing;
using namespace clear_office;

namespace {

using office_test::OfficeResources;

TEST_CASE("ClearOffice demos build with localized formulas, media and editable slides", "[clear][demo]") {
  static std::shared_ptr<Resources> resources;
  Application application([]() -> View {
    resources = UseService<Resources>();
    return Text("Demo");
  });
  for (const auto* locale : {"en-US", "zh-CN"}) {
    CAPTURE(locale);
    UiTest ui(application, {.viewport = {640, 480},
                            .resources = {.locale = Locale::FromLanguageTag(locale)},
                            .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto word = BuildDemoWordDoc(*resources);
    REQUIRE(word.Media().size() == 1);
    CHECK(word.Media().front().bytes.size() > 8);
    const auto excel = BuildDemoWorkbook(*resources);
    const auto& sheets = excel.AsWorkbook()->sheets;
    REQUIRE(sheets.size() == 5);
    CHECK(sheets[3].name == (std::string(locale) == "zh-CN" ? "明细台账（5,000 行）" : "Ledger (5,000 Rows)"));
    REQUIRE(sheets[4].pivot_tables.size() == 1);
    CHECK(sheets[4].pivot_tables.front().source_range == sheets[3].auto_filter_ref);
    CHECK(sheets[3].rows.size() == 5001);
    const auto* count = sheets.front().CellAt(21, 2);
    REQUIRE(count);
    CHECK(count->numeric_value == 5.0);
    const auto ppt = BuildDemoDeck(*resources);
    const auto& slides = ppt.AsPresentation()->slides;
    REQUIRE(slides.size() == 10);
    CHECK(slides[4].transition == SlideTransitionEffect::Morph);
    CHECK(std::ranges::any_of(slides[2].elements, [](const auto& e) { return e.smart_art.has_value(); }));
    CHECK(std::ranges::count(slides[6].elements, SlideShapeKind::Connector, &SlideElement::shape_kind) == 2);
    resources.reset();
  }
}

TEST_CASE("Tab identities survive asynchronous closes and keep window prompts on the right document", "[clear][tabs]") {
  static std::optional<DocumentSession> host;
  Application application([]() -> View {
    host.emplace(UseOfficeController(), UseState(SessionState{}));
    return Text("Session");
  });
  UiTest ui(application, {.viewport = {640, 480}});
  ui.Pump();
  const auto session = *host;
  host.reset();
  const auto first = session.Add({session.NewController()});
  auto word = session.NewController();
  word.Load(OfficeDocument::CreateWord("Draft"));
  word.SetThemeMode(OfficeThemeMode::Dark);
  REQUIRE(word.Word().EditParagraphText(0, "changed"));
  const auto draft = session.Add({word});
  auto other = session.NewController();
  CHECK(other.ThemeMode() == OfficeThemeMode::Dark);
  const auto last = session.Add({other});
  CHECK_FALSE(session.RequestClose(draft));
  CHECK(session.Closing().id == draft);
  session.CloseSaved(first);
  session.Activate(first);
  CHECK(session.Tabs()[session.ActiveIndex()].id == last);
  CHECK(session.Closing().id == draft);
  session.CancelClose();
  REQUIRE(session.InterceptWindowClose());
  CHECK(session.Closing().id == draft);
  CHECK(session.Closing().target == CloseTarget::Window);
  CHECK(session.DiscardChanges());
  CHECK_FALSE(session.InterceptWindowClose());
  REQUIRE(session.Tabs().size() == 1);
  CHECK(session.Tabs().front().id == last);
  CHECK(session.RequestClose(last));
}

TEST_CASE("ClearOffice synchronizes recent files and respects active save guards", "[clear][tabs]") {
  static std::optional<DocumentSession> host;
  Application application([]() -> View {
    host.emplace(UseOfficeController(), UseState(SessionState{}));
    return Text("Session");
  });
  UiTest ui(application, {.viewport = {640, 480}});
  ui.Pump();
  const auto session = *host;
  host.reset();
  auto ctrl = session.NewController();
  ctrl.Load(OfficeDocument::CreateWord("Test"));
  const auto first = session.Add({ctrl});
  ctrl.RecordRecentDocument("Test", "Test.docx", DocumentFormat::Docx);
  const auto next = session.Add({session.NewController()});
  REQUIRE(session.Find(next)->controller.RecentDocuments().size() == 1);
  session.Find(next)->controller.ClearRecentDocuments();
  session.Activate(first);
  CHECK(ctrl.RecentDocuments().empty());
  SaveGuard writing(*session.Find(next)->files);
  CHECK(session.InterceptWindowClose());
  CHECK_FALSE(session.RequestClose(next));
  CHECK(session.Find(next));
}

TEST_CASE("Draft recovery can be retried after failure, cancellation or a wrong password", "[clear][recovery]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    return Text("Recovery");
  }, {.show_debug_overlay = false, .application_hooks = {InstallFileActivation}});
  UiTest ui(application, {.viewport = {640, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto actions = *host;
  const auto file = File((std::filesystem::temp_directory_path() / (internal::UniqueFileId() + ".docx")).u8string());
  const RecoveryDraft draft{file, "Example.docx"};
  actions.recovery_drafts = RecoveryQueue{draft};
  auto wait = [&] {
    ui.PumpUntil([&] {
      if (actions.opening) std::this_thread::sleep_for(std::chrono::milliseconds(1));
      return !actions.opening;
    }, {.timeout = std::chrono::seconds(12), .step = std::chrono::milliseconds(2)});
  };
  actions.Restore(draft);
  wait();
  CHECK(actions.recovery_drafts->size() == 1);
  CHECK(actions.session.Tabs().empty());
  REQUIRE(OfficeDocument::CreateWord("Secret").Save(file, WriteOptions{.password = "correct"}).Succeeded());
  actions.Restore(draft);
  wait();
  REQUIRE(actions.pending_unlock->has_value());
  CHECK(actions.WaitingForFile());
  actions.CancelUnlock();
  CHECK(actions.recovery_drafts->size() == 1);
  actions.Restore(draft);
  wait();
  actions.unlock_pw = TextEditingValue::FromText("wrong");
  actions.Unlock();
  wait();
  REQUIRE(actions.pending_unlock->has_value());
  CHECK(actions.pending_unlock->value().wrong_password);
  CHECK(actions.recovery_drafts->size() == 1);
  actions.unlock_pw = TextEditingValue::FromText("correct");
  actions.Unlock();
  wait();
  REQUIRE(actions.session.Tabs().size() == 1);
  CHECK(actions.session.Tabs().front().controller.IsDirty());
  CHECK(actions.recovery_drafts->empty());
  CHECK_FALSE(actions.WaitingForFile());
  REQUIRE(file.Delete());
  host.reset();
}

TEST_CASE("Print and PDF preparation commit the active spreadsheet draft", "[clear][output]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    return Text("Output");
  }, {.show_debug_overlay = false, .application_hooks = {InstallFileActivation}});
  UiTest ui(application, {.viewport = {640, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto actions = *host;
  actions.Create(DocumentFormat::Xlsx);
  const auto ctrl = actions.session.Tabs().front().controller;
  internal::ControllerAccess::UpdateCellEdit(ctrl, TextEditingValue::FromText("312"));
  REQUIRE(actions.PrepareOutput(ctrl));
  REQUIRE(ctrl.Document()->AsWorkbook()->sheets.front().CellAt(1, 1));
  CHECK(ctrl.Document()->AsWorkbook()->sheets.front().CellAt(1, 1)->numeric_value == 312.0);
  CHECK_FALSE(internal::ControllerAccess::CellEdit(ctrl));
  CHECK(ctrl.ExportPdfToBytes().Succeeded());
  host.reset();
}

TEST_CASE("Desktop and compact title menus create and select the same document kinds", "[clear][title]") {
  static std::optional<DocumentActions> host;
  static bool compact;
  Application application([]() -> View {
    host = UseDocumentActions();
    if (host->session.Tabs().empty()) host->Create(DocumentFormat::Docx);
    ShellPanels panels{UseState(false), UseState(false), UseState(false)};
    const auto mode = compact ? OfficeThemeMode::Dark : OfficeThemeMode::Light;
    const auto viewport = compact ? ViewportClass::Compact : ViewportClass::Expanded;
    return Column {
      OfficeTitleBar(*host, panels, ResolveShellPalette(mode, DocumentFormat::Docx), viewport, {}),
      Spacer(),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }, {.show_debug_overlay = false, .application_hooks = {InstallFileActivation}});
  for (const bool small : {false, true}) {
    compact = small;
    CAPTURE(small);
    UiTest ui(application, {.viewport = {small ? 400.0F : 1280.0F, 640},
                            .resources = {.locale = Locale::FromLanguageTag(small ? "zh-CN" : "en-US")},
                            .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto button = ui.Find(UiSelector::Key(small ? "clear.mobile.doc_switcher" : "clear.tabs.new"));
    REQUIRE(button.Exists());
    button.Tap();
    ui.PumpAndSettle();
    const auto create = ui.Find(UiSelector::Text(small ? "新建电子表格 (.xlsx)" : "New Spreadsheet (.xlsx)"));
    REQUIRE(create.Exists());
    create.Tap();
    ui.PumpAndSettle();
    REQUIRE(host->session.Tabs().size() == 2);
    CHECK(host->session.Tabs()[host->session.ActiveIndex()].controller.Format() == DocumentFormat::Xlsx);
    if (small) {
      ui.Find(UiSelector::Key("clear.mobile.more")).Tap();
      ui.PumpAndSettle();
      CHECK(host->resources->GetString(app::strings::action_export_pdf) == "导出 PDF");
      CHECK(ui.Find(UiSelector::Key("clear.mobile.more_popup")).Exists());
      CHECK(ui.Find(UiSelector::Text("Export PDF")).Count() == 0);
      CHECK(ui.Find(UiSelector::Text("导出 PDF")).Exists());
    }
    host.reset();
  }
}

TEST_CASE("The shell shows a close request over a dirty presentation and resumes it on cancel", "[clear][shell]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    if (host->session.Tabs().empty()) host->Create(DocumentFormat::Pptx);
    return OfficeShell(*host, ShellPanels{UseState(false), UseState(false), UseState(false)});
  }, {.show_debug_overlay = false, .application_hooks = {office::Install, InstallFileActivation}});
  UiTest ui(application, {.viewport = {1260, 720}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto session = host->session;
  const auto controller = session.Tabs().front().controller;
  controller.Presentation().EditActiveSlideNotes("Unsaved notes");
  REQUIRE(controller.IsDirty());
  ui.Pump();
  ui.PressKey(Key::F5);
  ui.Pump();
  REQUIRE(controller.Presentation().IsPresenting());
  REQUIRE(session.InterceptWindowClose());
  ui.Pump();
  ui.Pump(std::chrono::milliseconds(250));
  REQUIRE(ui.Find(UiSelector::Key("clear.dialog.unsaved")).Exists());
  CHECK(ui.Find(UiSelector::Key("clear.presenting")).Exists());
  ui.Find(UiSelector::Text("Cancel")).Tap();
  ui.Pump();
  CHECK(session.Closing().target == CloseTarget::None);
  CHECK(controller.Presentation().IsPresenting());
  CHECK(controller.IsDirty());
  host.reset();
}

TEST_CASE("A protected document can be unlocked before the first tab exists", "[clear][shell]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    return OfficeShell(*host, ShellPanels{UseState(false), UseState(false), UseState(false)});
  }, {.show_debug_overlay = false, .application_hooks = {office::Install, InstallFileActivation}});
  UiTest ui(application, {.viewport = {380, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  auto actions = *host;
  actions.pending_unlock = PendingUnlock{.name = "Protected.docx"};
  ui.Pump();
  ui.Pump(std::chrono::milliseconds(250));
  CHECK(actions.session.Tabs().empty());
  REQUIRE(ui.Find(UiSelector::Key("clear.dialog.unlock")).Exists());
  ui.Find(UiSelector::Text("Cancel")).Tap();
  ui.Pump();
  CHECK_FALSE(actions.WaitingForFile());
  actions.Create(DocumentFormat::Docx);
  ui.Pump();
  CHECK(ui.Find(UiSelector::Key("clear.mobile.doc_switcher")).Exists());
  ui.PressKey(Key::N, {.control = true});
  ui.Pump();
  CHECK(actions.session.Tabs().size() == 2);
  ui.PressKey(Key::W, {.control = true});
  ui.Pump();
  CHECK(actions.session.Tabs().size() == 1);
  host.reset();
}

} // namespace
