#include "ui_test_support.h"
#include "document_session.h"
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

} // namespace
