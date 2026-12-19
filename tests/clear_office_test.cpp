#include "ui_test_support.h"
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

} // namespace
