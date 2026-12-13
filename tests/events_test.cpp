#include "test_support.h"

#include <huxerui/huxerui.h>
#include <huxerui/testing/ui_test.h>

using namespace huxerui;
using namespace huxerui::office;
using namespace huxerui::testing;

namespace {

class OfficeResources final : public PlatformResources {
public:
  ResourceConfiguration Configuration() const override { return {}; }

  std::optional<InputStream> OpenRead(std::string_view path) override {
    auto stream = File(OFFICE_TEST_RESOURCES).Resolve(path).OpenRead();
    if (stream.Succeeded()) return std::move(stream.Value());
    if (stream.Error().code == IoErrorCode::NotFound) return std::nullopt;
    throw std::runtime_error(stream.Error().message);
  }
};

OfficeController session;
std::vector<std::string> events;

View Workspace() {
  return OfficeView(session)
      .On<OfficeEvents::LinkActivated>([](std::string_view url) { events.emplace_back(url); })
      .On<OfficeEvents::SheetChanged>([](std::size_t index) { events.push_back("sheet " + std::to_string(index)); })
      .On<OfficeEvents::SlideChanged>([](std::size_t index) { events.push_back("slide " + std::to_string(index)); })
      .On<OfficeEvents::CellSelected>([](const CellSelection& range) { events.push_back(range.Address()); })
      .On<OfficeEvents::CellEdited>([](std::uint32_t row, std::uint32_t col, std::string_view input) {
        events.push_back(CellAddress::Format(row, col) + " " + std::string(input));
      })
      .On<OfficeEvents::DocumentChanged>([] { events.emplace_back("edited"); });
}

View Outline() {
  return WordOutlineView(session).On<OfficeEvents::OutlineSelected>([](std::size_t block) {
    events.push_back("heading " + std::to_string(block));
  });
}

View Grid() {
  return SpreadsheetGridView(session).On<OfficeEvents::LinkActivated>([](std::string_view url) {
    events.emplace_back(url);
  });
}

View CustomGrid() {
  return SpreadsheetGridView(session, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F});
}

View WordPages() {
  return WordCanvasView(session, {.page_width = 420.0F});
}

OfficeController editor;

View SlideEditor() {
  editor = UseOfficeController();
  if (!editor.Document()) editor.Load(OfficeDocument::CreatePresentation());
  return OfficeView(editor);
}

void TestSlideStageFit() {
  Application app(SlideEditor);
  constexpr float thumbnails = 198;
  constexpr float notes = 36;
  UiTest ui(app, {.viewport = {1600 + thumbnails, 800 + notes}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto stage = ui.Find(UiSelector::Key("office.slide.stage"));
  auto bounds = stage.One().bounds;
  EXPECT(office_test::Near(bounds.height, 744));
  EXPECT(office_test::Near(bounds.width, 744 * 16.0 / 9.0));
  EXPECT(office_test::Near(bounds.x + bounds.width * 0.5, thumbnails + 800));
  EXPECT(office_test::Near(bounds.y, 28));
  editor.Presentation().SetShowSpeakerNotes(false);
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.height, 744 + notes));
  ui.SetWindowMetrics({.viewport = {560 + thumbnails, 640}});
  ui.Pump();
  bounds = stage.One().bounds;
  EXPECT(office_test::Near(bounds.width, 504));
  EXPECT(office_test::Near(bounds.height, 283.5));
  EXPECT(office_test::Near(bounds.y + bounds.height * 0.5, 320));
  editor.SetZoom(1.5F);
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.width, 756));
  const Point consumed = ui.SendScroll({.position = {300, 320}, .delta_x = 120});
  EXPECT(std::fabs(consumed.x) > 0.0F);
  editor.ResetZoom();
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.x, thumbnails + 28));

  auto deck = OfficeDocument::CreatePresentation();
  deck.AsPresentation()->slide_height_pt = 720;
  editor.Load(std::move(deck));
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.height, 378));
}

void TestWordUndoCaret() {
  auto doc = OfficeDocument::CreateWord();
  auto& paragraph = doc.AsWord()->blocks.front().paragraph;
  paragraph.heading_level = 0;
  paragraph.runs = {{.text = "abcd"}};
  session.Load(std::move(doc));
  session.ResetZoom();
  session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  Application app(WordPages);
  UiTest ui(app, {.viewport = {660, 800}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({252, 150});
  auto input = ui.ActiveTextInput();
  EXPECT(input.has_value());
  if (!input) return;
  auto send = [&](TextInputCommand command) {
    const auto result = ui.SendTextInput({input->session_id, {std::move(command)}});
    EXPECT(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  auto check = [&](std::string_view text, TextOffset offset) {
    EXPECT(session.Document()->AsWord()->blocks.front().paragraph.PlainText() == text);
    auto state = ui.ActiveTextInput();
    EXPECT(state && state->selection.anchor == offset && state->selection.active == offset);
    EXPECT(session.Word().Selection().focus_utf16 == static_cast<std::size_t>(offset));
  };
  send({.kind = TextInputCommandKind::SetSelection, .selection_after = TextSelection{2, 2}});
  send({.kind = TextInputCommandKind::CommitText, .text = "\U0001F600"});
  check("ab\U0001F600cd", 4);
  ui.PressKey(Key::Z, {.control = true});
  check("abcd", 2);
  ui.PressKey(Key::Y, {.control = true});
  check("ab\U0001F600cd", 4);
  ui.PressKey(Key::Z, {.control = true});
  send({.kind = TextInputCommandKind::CommitText, .text = "!"});
  check("ab!cd", 3);
  EXPECT(!session.CanRedo());

  ui.PressKey(Key::Backspace);
  check("abcd", 2);
  ui.PressKey(Key::Z, {.control = true});
  check("ab!cd", 3);
  send({.kind = TextInputCommandKind::SetSelection, .selection_after = TextSelection{4, 1}});
  send({.kind = TextInputCommandKind::CommitText, .text = "x"});
  check("axd", 2);
  ui.PressKey(Key::Z, {.control = true});
  const auto restored = ui.ActiveTextInput();
  EXPECT(restored && restored->selection.anchor == 4 && restored->selection.active == 1);
  EXPECT(session.Word().Selection().anchor_utf16 == 4 && session.Word().Selection().focus_utf16 == 1);
}

void TestWordOverflow() {
  for (bool table : {false, true}) {
    auto doc = OfficeDocument::CreateWord();
    auto& block = doc.AsWord()->blocks.front();
    std::string text;
    for (int i = 0; i < 90; ++i) text.append("A line of text to wrap across pages.\n");
    if (table) {
      block.kind = BlockKind::Table;
      auto& row = block.table.rows.emplace_back();
      row.cant_split = true;
      row.cells.emplace_back().paragraphs.emplace_back().runs.emplace_back().text = text;
    } else {
      block.paragraph.heading_level = 0;
      block.paragraph.keep_lines_together = true;
      block.paragraph.runs.front().text = text;
    }
    session.Load(std::move(doc));
    session.ResetZoom();
    session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
    Application app(WordPages);
    UiTest ui(app, {.viewport = {660, 1180}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    EXPECT(session.Word().PageCount() >= 2);
    ui.TapAt({252, 770});
    ui.Pump();
    EXPECT(session.Word().ActivePage() == 2);
  }
}

void TestEmbeddedCharts() {
  auto check = [](OfficeDocument doc, std::string_view label) {
    session.Load(std::move(doc));
    session.ResetZoom();
    for (bool compact : {false, true}) {
      Application app(compact ? +[]() -> View { return FlatDarkTheme(Workspace()); } : Workspace);
      UiTest ui(app, {.viewport = compact ? Size{560, 640} : Size{1200, 800},
                      .resource_provider = std::make_shared<OfficeResources>()});
      ui.Pump();
      EXPECT(ui.CaptureSnapshot().ToString().find(label) != std::string::npos);
    }
  };

  OfficeChart chart{.kind = ChartKind::Bar, .categories = {"East", "West"}, .values = {10, -5},
                    .anchor_x_pt = 20, .anchor_y_pt = 30, .show_data_labels = true};
  auto word = OfficeDocument::CreateWord();
  word.AsWord()->blocks.push_back(DocumentBlock{.kind = BlockKind::Chart, .chart = chart});
  check(std::move(word), "East");

  auto book = OfficeDocument::CreateWorkbook();
  chart.kind = ChartKind::Line;
  chart.series_name = "Actual";
  chart.extra_series.push_back({"Forecast", {20, 12, 10}, "146C94"});
  book.AsWorkbook()->sheets.front().charts.push_back(chart);
  check(std::move(book), "Forecast");

  auto slides = OfficeDocument::CreatePresentation();
  chart.kind = ChartKind::Pie;
  chart.values = {2, 3};
  slides.AsPresentation()->slides.front().elements.push_back(
      SlideElement{.kind = SlideElementKind::Chart, .width_pt = 400, .height_pt = 200, .chart = chart});
  check(std::move(slides), "East 40%");
}

void TestGridDimensions() {
  session.Load(OfficeDocument::CreateWorkbook());
  session.ResetZoom();
  session.Spreadsheet().SelectCell(4, 4);
  Application app(CustomGrid);
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({250, 78});
  EXPECT(session.Spreadsheet().ActiveCellSelection().Address() == "A1");
  ui.TapAt({355, 110});
  EXPECT(session.Spreadsheet().ActiveCellSelection().Address() == "B2");
}

View SearchBar() {
  return OfficeSearchBar(session);
}

void TestCommentToggle() {
  auto doc = OfficeDocument::CreateWord("Title");
  doc.AsWord()->comments.push_back({.text = "Search marker"});
  session.Load(std::move(doc));
  session.SetSearchQuery("marker", {.search_formulas = false, .search_notes = false, .max_matches = 7});
  Application app(SearchBar);
  UiTest ui(app, {.viewport = {1200, 120}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Find(UiSelector::Text("Comments")).Tap();
  ui.Pump();
  EXPECT(session.SearchMatches().size() == 1);
  ui.Find(UiSelector::Text("Aa")).Tap();
  ui.Pump();
  const auto options = session.ActiveSearchOptions();
  EXPECT(options.case_sensitive && options.search_comments && options.max_matches == 7);
  EXPECT(!options.search_notes && !options.search_formulas);
  ui.Find(UiSelector::Text("Comments")).Tap();
  EXPECT(session.SearchMatches().empty());
  session.SetSearchQuery("");
}

void TestSessionEvents() {
  auto book = OfficeDocument::CreateWorkbook();
  book.AddWorksheet("Other");
  session.Load(std::move(book));
  const auto sheet = session.Spreadsheet();
  {
    Application app(Workspace);
    UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
    EXPECT(events.empty());
    sheet.SetActiveSheet(1);
    sheet.SetActiveSheet(1);
    sheet.SelectRange({{2, 2}, {4, 3}});
    sheet.SelectRange({{2, 2}, {4, 3}});
    EXPECT(!sheet.EditCell(0, 2, "invalid"));
    EXPECT(sheet.CommitFormulaBar("=1+2"));
    EXPECT((events == std::vector<std::string>{"sheet 1", "B2:C4", "edited", "B2 =1+2"}));
    events.clear();
    session.ZoomIn();
    EXPECT(session.Undo());
    EXPECT(session.Redo());
    ui.Pump();
    EXPECT((events == std::vector<std::string>{"edited", "edited"}));
    events.clear();
    EXPECT(sheet.AddSheet("More") == 2);
    EXPECT(session.Undo());
    EXPECT(sheet.ActiveSheetIndex() == 1);
    EXPECT((events == std::vector<std::string>{"sheet 2", "A1", "edited", "sheet 1", "edited"}));
  }
  events.clear();
  sheet.SelectCell(5, 6);
  EXPECT(events.empty());

  auto deck = OfficeDocument::CreatePresentation();
  deck.AddSlide("Second");
  session.Load(std::move(deck));
  Application app(Workspace);
  UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  session.Presentation().NextSlide();
  session.Presentation().NextSlide();
  session.Presentation().PrevSlide();
  EXPECT((events == std::vector<std::string>{"slide 1", "slide 0"}));
}

void TestOutline() {
  events.clear();
  auto doc = OfficeDocument::CreateWord("Title");
  doc.AppendParagraph("Overview", 2);
  session.Load(std::move(doc));
  Application app(Outline);
  UiTest ui(app, {.viewport = {480, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Find(UiSelector::Text("Overview")).Tap();
  EXPECT(session.Word().SelectedBlockIndex() == 1);
  EXPECT((events == std::vector<std::string>{"heading 1"}));
}

void TestSlideLink() {
  events.clear();
  auto deck = OfficeDocument::CreatePresentation("Links");
  deck.AddSlide("Next");
  auto& pres = *deck.AsPresentation();
  SlideElement box;
  box.kind = SlideElementKind::TextBox;
  box.width_pt = pres.slide_width_pt;
  box.height_pt = pres.slide_height_pt;
  box.align = ParagraphAlign::Center;
  box.font_size_pt = 52.0;
  box.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Open guide", .hyperlink = "#guide"}}});
  pres.slides.front().elements.push_back(std::move(box));
  session.Load(std::move(deck));
  session.Presentation().SetPresenting(true);
  Application app(Workspace);
  UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({480, 288});
  EXPECT((events == std::vector<std::string>{"#guide"}));
  EXPECT(session.Presentation().ActiveSlideIndex() == 0);
  ui.TapAt({100, 120});
  EXPECT(session.Presentation().ActiveSlideIndex() == 1);
  session.Presentation().SetPresenting(false);
}

void TestGridLink() {
  events.clear();
  auto doc = OfficeDocument::CreateWorkbook();
  doc.SetCellInput(0, 1, 1, "Guide");
  doc.AsWorkbook()->sheets.front().MutableCellAt(1, 1)->hyperlink = "https://example.com/guide";
  session.Load(std::move(doc));
  Application app(Grid);
  UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.SendPointer({.type = PointerEventType::Down, .pointer_id = 1, .position = {84, 46},
                  .changed_button = PointerButton::Primary, .pressed_buttons = PointerButton::Primary,
                  .modifiers = {.control = true}});
  ui.SendPointer({.type = PointerEventType::Up, .pointer_id = 1, .position = {84, 46},
                  .changed_button = PointerButton::Primary});
  ui.Pump();
  EXPECT((events == std::vector<std::string>{"https://example.com/guide"}));
}

} // namespace

int main() {
  try {
    TestCommentToggle();
    TestSessionEvents();
    TestOutline();
    TestWordUndoCaret();
    TestWordOverflow();
    TestEmbeddedCharts();
    TestGridDimensions();
    TestGridLink();
    TestSlideLink();
    TestSlideStageFit();
  } catch (const std::exception& error) {
    std::cerr << error.what() << '\n';
    return 1;
  }
  return office_test::g_failures ? 1 : 0;
}
