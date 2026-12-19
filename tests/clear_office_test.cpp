#include "ui_test_support.h"
#include "document_actions.h"

#include <filesystem>
#include <thread>
#include "demo/documents.h"

#include <app_resources.h>

#include <algorithm>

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
  UiTest ui(application, {.viewport = {640, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  for (const auto* locale : {"en-US", "zh-CN"}) {
    CAPTURE(locale);
    ui.UpdateResourceConfiguration({.locale = Locale::FromLanguageTag(locale)});
    ui.Pump();
    const auto word = BuildDemoWordDoc(*resources);
    REQUIRE(word.Media().size() == 1);
    CHECK(word.Media().front().bytes.size() > 8);
    const auto excel = BuildDemoWorkbook(*resources);
    const auto& sheets = excel.AsWorkbook()->sheets;
    REQUIRE(sheets.size() == 5);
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
  }
  resources.reset();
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
  }, {.application_hooks = {InstallFileActivation}});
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
  }, {.application_hooks = {InstallFileActivation}});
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

} // namespace
