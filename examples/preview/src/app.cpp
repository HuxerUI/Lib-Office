#include <huxerui/huxerui.h>
#include <huxerui/office.h>

#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace {

OfficeDocument BuildDemoWordDoc() {
  OfficeDocument doc = OfficeDocument::CreateWord("HuxerUI WPS Workstation Specification");
  doc.Metadata().creator = "HuxerUI Team";
  doc.Metadata().company = "HuxerUI";

  auto& w = *doc.Word();
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = "This preview recreates a native multi-tab "},
              OfficeRun{.text = "WPS Office Workstation", .bold = true, .color_rgb = "2B579A"},
              OfficeRun{.text = " powered by "},
              OfficeRun{.text = "HuxerUI::Office", .italic = true},
              OfficeRun{.text = " composable views. Click any paragraph on this A4 sheet to edit directly in place, format it from the Ribbon above, inspect live Markdown/JSON/LLM chunks on the right, or switch tabs to explore the 5,000-row Spreadsheet and 16:9 Presentation workspace."},
          }}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "1. Architecture Highlights", .bold = true}},
          .heading_level = 2}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = "Commercial-friendly C++20 stack: ", .bold = true},
              OfficeRun{.text = "backed by HuxerUI::Archive, pugixml, and nlohmann/json with zero GPL/AGPL dependencies."},
          },
          .list = ListInfo{.is_ordered = false, .level = 0, .marker = "-"}}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = "Streaming huge-file engine: ", .bold = true},
              OfficeRun{.text = "OfficePackage and WorkbookReader traverse multi-hundred-MB XLSX files with constant memory."},
          },
          .list = ListInfo{.is_ordered = false, .level = 0, .marker = "-"}}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "2. Suite Component Matrix", .bold = true}},
          .heading_level = 2}});

  OfficeTable tbl;
  OfficeTableRow hdr{.is_header_row = true};
  hdr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Component"}}}}, .is_header = true});
  hdr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "WPS Module"}}}}, .is_header = true});
  hdr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Interactive Capabilities"}}}}, .is_header = true});
  tbl.rows.push_back(hdr);

  auto add_row = [&](const char* a, const char* b, const char* c) {
    OfficeTableRow r;
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = a}}}}});
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = b}}}}});
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = c}}}}});
    tbl.rows.push_back(std::move(r));
  };
  add_row("WordCanvasView", "WPS Writer", "A4 paper, centimeter ruler, inline rich editing, tracked changes");
  add_row("SpreadsheetGridView", "WPS Spreadsheets", "Virtualized 100k+ grid, formula bar, live SUM/AVERAGE engine");
  add_row("SlideStageView", "WPS Presentation", "16:9 canvas, miniature thumbnails, slide reorder, speaker notes");
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "3. Tracked Changes & Review", .bold = true}},
          .heading_level = 2}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = "Q4 infrastructure allocation was revised from "},
              OfficeRun{.text = "$50,000", .is_deletion = true, .revision_author = "Alice"},
              OfficeRun{.text = " "},
              OfficeRun{.text = "$65,000", .is_insertion = true, .revision_author = "Bob"},
              OfficeRun{.text = " following the regional capacity review."},
          }}});
  w.tracked_changes.push_back(TrackedChange{TrackedChange::Kind::Deletion, "1", "Alice", "2026-12-01", "$50,000", "docx:block=8"});
  w.tracked_changes.push_back(TrackedChange{TrackedChange::Kind::Insertion, "2", "Bob", "2026-12-02", "$65,000", "docx:block=8"});
  w.comments.push_back(OfficeComment{
      .id = "1",
      .author = "Alice Chen",
      .text = "Click any paragraph on the page to edit directly, or use Review -> Accept All to finalize tracked changes."});
  return doc;
}

OfficeDocument BuildDemoWorkbook() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("Q4 Financial Model");
  doc.Metadata().creator = "Finance Ops";
  auto& wb = *doc.WorkbookData();
  auto& s1 = wb.sheets[0];
  s1.name = "Revenue";
  s1.frozen_rows = 1;

  s1.SetCellInput(1, 1, "Region");
  s1.SetCellInput(1, 2, "Q3 Actual");
  s1.SetCellInput(1, 3, "Q4 Forecast");
  s1.SetCellInput(1, 4, "YoY Delta");
  s1.SetCellInput(1, 5, "Growth");

  s1.SetCellInput(2, 1, "APAC");
  s1.SetCellInput(2, 2, "128000");
  s1.SetCellInput(2, 3, "156000");
  s1.SetCellInput(2, 4, "=C2-B2");
  s1.SetCellInput(2, 5, "=ROUND((C2-B2)/B2*100,1)");

  s1.SetCellInput(3, 1, "EMEA");
  s1.SetCellInput(3, 2, "94500");
  s1.SetCellInput(3, 3, "112000");
  s1.SetCellInput(3, 4, "=C3-B3");
  s1.SetCellInput(3, 5, "=ROUND((C3-B3)/B3*100,1)");

  s1.SetCellInput(4, 1, "Americas");
  s1.SetCellInput(4, 2, "210000");
  s1.SetCellInput(4, 3, "248500");
  s1.SetCellInput(4, 4, "=C4-B4");
  s1.SetCellInput(4, 5, "=ROUND((C4-B4)/B4*100,1)");

  s1.SetCellInput(5, 1, "Total");
  s1.SetCellInput(5, 2, "=SUM(B2:B4)");
  s1.SetCellInput(5, 3, "=SUM(C2:C4)");
  s1.SetCellInput(5, 4, "=SUM(D2:D4)");
  s1.SetCellInput(5, 5, "=ROUND((C5-B5)/B5*100,1)");

  s1.SetCellInput(6, 1, "Average");
  s1.SetCellInput(6, 2, "=AVERAGE(B2:B4)");
  s1.SetCellInput(6, 3, "=AVERAGE(C2:C4)");
  s1.SetCellInput(6, 4, "=AVERAGE(D2:D4)");

  const std::size_t big_idx = doc.AddWorksheet("Ledger (5,000 Rows)");
  auto& big = wb.sheets[big_idx];
  big.max_row = 5001;
  big.max_col = 6;
  big.rows.reserve(5001);
  big.SetCellInput(1, 1, "Order ID");
  big.SetCellInput(1, 2, "Account");
  big.SetCellInput(1, 3, "Department");
  big.SetCellInput(1, 4, "Amount (USD)");
  big.SetCellInput(1, 5, "Quarter");
  big.SetCellInput(1, 6, "Status");

  static constexpr const char* kDepts[] = {"Platform", "Cloud", "Enterprise", "AI Labs", "Design"};
  static constexpr const char* kStatus[] = {"Settled", "Approved", "Invoiced"};
  for (std::uint32_t r = 2; r <= 5001; ++r) {
    SheetRow sr;
    sr.row_index = r;
    sr.cells.reserve(6);
    sr.cells.push_back(OfficeCell{.row = r, .col = 1, .ref = CellAddress::Format(r, 1), .type = CellValueType::String,
                                  .raw_value = "INV-" + std::to_string(100000 + r),
                                  .formatted_value = "INV-" + std::to_string(100000 + r)});
    sr.cells.push_back(OfficeCell{.row = r, .col = 2, .ref = CellAddress::Format(r, 2), .type = CellValueType::String,
                                  .raw_value = "ACC-" + std::to_string(1000 + (r % 250)),
                                  .formatted_value = "ACC-" + std::to_string(1000 + (r % 250))});
    const char* dept = kDepts[r % 5];
    sr.cells.push_back(OfficeCell{.row = r, .col = 3, .ref = CellAddress::Format(r, 3), .type = CellValueType::String,
                                  .raw_value = dept, .formatted_value = dept});
    const double amt = 1250.0 + static_cast<double>((r * 37) % 9800);
    const std::string amt_s = std::to_string(static_cast<int>(amt));
    sr.cells.push_back(OfficeCell{.row = r, .col = 4, .ref = CellAddress::Format(r, 4), .type = CellValueType::Number,
                                  .raw_value = amt_s, .formatted_value = amt_s, .numeric_value = amt});
    const std::string q = "Q" + std::to_string(1 + (r % 4));
    sr.cells.push_back(OfficeCell{.row = r, .col = 5, .ref = CellAddress::Format(r, 5), .type = CellValueType::String,
                                  .raw_value = q, .formatted_value = q});
    const char* st = kStatus[r % 3];
    sr.cells.push_back(OfficeCell{.row = r, .col = 6, .ref = CellAddress::Format(r, 6), .type = CellValueType::String,
                                  .raw_value = st, .formatted_value = st});
    big.rows.push_back(std::move(sr));
  }
  return doc;
}

OfficeDocument BuildDemoDeck() {
  OfficeDocument doc = OfficeDocument::CreatePresentation("HuxerUI Office Roadmap");
  doc.Metadata().creator = "Product Team";
  doc.SetSlideBodyText(0, "Native C++20 Cross-Platform OOXML Suite for HuxerUI\nDOCX  ·  XLSX  ·  PPTX");
  doc.SetSlideNotes(0, "Welcome to the HuxerUI Lib-Office walkthrough.");
  doc.AddSlide(
      "Zero-GPL Production Engine",
      "• O(1) Central Directory random access & streaming via HuxerUI::Archive\n"
      "• High-speed XML parsing via pugixml and RFC 8259 JSON via nlohmann/json\n"
      "• Constant-memory row streaming and structure-aware RAG/LLM chunking");
  doc.SetSlideNotes(1, "Highlight constant-memory streaming for multi-hundred-MB workbooks.");
  doc.AddSlide(
      "Composable WPS-Grade Views",
      "• Unified A4 Word canvas with centimeter ruler and live inline editing\n"
      "• Virtualized Excel grid with live formula recalculation and AutoSum\n"
      "• 16:9 slide stage with miniature thumbnails and speaker notes");
  doc.SetSlideNotes(2, "Demonstrate editing the title or body directly on the slide canvas.");
  return doc;
}

View FormatBadge(char letter, Color bg, float size = 16.0F) {
  return Row {
    Text(std::string(1, letter))
        .Style(TextStyle{Font::System(size * 0.62F).WithWeight(FontWeight::Bold), Color::White()}),
  }.With(
      Frame{.width = size, .height = size},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(bg),
      CornerRadius(3.0F));
}

View WpsBrandMark() {
  return Canvas([](PaintContext& p, Size s) {
    p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::Rgb(225, 58, 45), CornerRadii{4.0F});
    const StrokeStyle st{.width = 2.0F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
    p.DrawLine({s.width * 0.20F, s.height * 0.28F}, {s.width * 0.34F, s.height * 0.72F}, Color::White(), st);
    p.DrawLine({s.width * 0.34F, s.height * 0.72F}, {s.width * 0.50F, s.height * 0.44F}, Color::White(), st);
    p.DrawLine({s.width * 0.50F, s.height * 0.44F}, {s.width * 0.66F, s.height * 0.72F}, Color::White(), st);
    p.DrawLine({s.width * 0.66F, s.height * 0.72F}, {s.width * 0.80F, s.height * 0.28F}, Color::White(), st);
  }).With(Frame{.width = 22.0F, .height = 22.0F});
}

View TitleActionChip(const std::string& label, bool active, Color accent, std::function<void()> on_click) {
  return Row {
    Text(label).Style(TextStyle{
        Font::System(11.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
        active ? accent : Color::Rgb(74, 83, 94)}),
  }.With(
      Frame{.height = 24.0F},
      Padding(EdgeInsets::Symmetric(9.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? Color::White() : Color::Transparent()),
      Border(active ? Color::Rgb(203, 210, 219) : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

View DocTab(char letter, Color badge_color, const std::string& title, bool active,
            std::function<void()> on_click) {
  return Row {
    FormatBadge(letter, badge_color, 16.0F),
    Text(title)
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{
            Font::System(12.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
            active ? Color::Rgb(31, 35, 40) : Color::Rgb(84, 93, 104)}),
  }.With(
      Frame{.height = 32.0F, .min_width = 136.0F, .max_width = 190.0F},
      Spacing(7.0F),
      Padding(EdgeInsets::Symmetric(11.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? Color::White() : Color::Rgb(223, 229, 237)),
      CornerRadius(CornerRadii::Top(6.0F)),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

} // namespace

View App() {
  auto word_ctrl = UseOfficeController();
  auto sheet_ctrl = UseOfficeController();
  auto slide_ctrl = UseOfficeController();
  auto initialized = UseState(false);

  if (!initialized) {
    word_ctrl.Load(BuildDemoWordDoc(), "Spec.docx");
    sheet_ctrl.Load(BuildDemoWorkbook(), "Financials.xlsx");
    slide_ctrl.Load(BuildDemoDeck(), "Roadmap.pptx");
    initialized = true;
  }

  auto active_tab = UseState<std::size_t>(0);
  auto show_left = UseState(true);
  auto show_right = UseState(true);
  auto show_search = UseState(false);
  auto status_toast = UseState<std::string>("");

  OfficeController current = (active_tab == 0)
                                 ? word_ctrl
                                 : (active_tab == 1 ? sheet_ctrl : slide_ctrl);
  const DocumentFormat fmt = current.Format();
  const Color accent = (fmt == DocumentFormat::Xlsx)
                           ? Color::Rgb(33, 115, 70)
                           : (fmt == DocumentFormat::Pptx ? Color::Rgb(210, 71, 38)
                                                          : Color::Rgb(43, 87, 154));

  // Integrated WPS Window Title Bar + Connected Multi-Document Tabs
  Views title_items;
  title_items.Add(
      Row {
        WpsBrandMark(),
      }.With(Padding(EdgeInsets{.right = 6.0F, .left = 10.0F})));

  title_items.Add(
      Row {
        DocTab('W', Color::Rgb(43, 87, 154), word_ctrl.DisplayName(), active_tab == 0,
               [active_tab] { active_tab = 0; }),
        DocTab('X', Color::Rgb(33, 115, 70), sheet_ctrl.DisplayName(), active_tab == 1,
               [active_tab] { active_tab = 1; }),
        DocTab('P', Color::Rgb(210, 71, 38), slide_ctrl.DisplayName(), active_tab == 2,
               [active_tab] { active_tab = 2; }),
      }.With(
          Spacing(3.0F),
          Padding(EdgeInsets{.top = 8.0F, .left = 4.0F}),
          CrossAlign(CrossAxisAlignment::End)));

  title_items.Add(
      Row {
        TitleActionChip("+ W", false, Color::Rgb(43, 87, 154), [word_ctrl, active_tab] {
          word_ctrl.Load(OfficeDocument::CreateWord("Untitled Document"), "Untitled.docx");
          active_tab = 0;
        }),
        TitleActionChip("+ X", false, Color::Rgb(33, 115, 70), [sheet_ctrl, active_tab] {
          sheet_ctrl.Load(OfficeDocument::CreateWorkbook("Untitled Workbook"), "Untitled.xlsx");
          active_tab = 1;
        }),
        TitleActionChip("+ P", false, Color::Rgb(210, 71, 38), [slide_ctrl, active_tab] {
          slide_ctrl.Load(OfficeDocument::CreatePresentation("Untitled Deck"), "Untitled.pptx");
          active_tab = 2;
        }),
      }.With(Spacing(2.0F), Padding(EdgeInsets{.left = 8.0F})));

  title_items.Add(Spacer());

  if (!status_toast->empty()) {
    const std::string& toast = status_toast;
    title_items.Add(
        Text(toast)
            .Style(TextStyle{Font::System(11.0F), accent})
            .With(Padding(EdgeInsets::Symmetric(8.0F, 2.0F)),
                  Background(Color::White()),
                  Border(Color::Rgb(210, 216, 224), 1.0F),
                  CornerRadius(3.0F)));
  }

  title_items.Add(
      Row {
        TitleActionChip("Export OOXML", false, accent, [current, status_toast] {
          auto bytes = current.SaveToBytes();
          if (bytes.Succeeded()) {
            status_toast = "Saved " + current.DisplayName() + " (" +
                           std::to_string(bytes.Value().size()) + " B)";
          } else {
            status_toast = "Export failed: " + bytes.Error().message;
          }
        }),
        TitleActionChip("Find", show_search, accent, [show_search] { show_search = !show_search; }),
        TitleActionChip("Outline", show_left, accent, [show_left] { show_left = !show_left; }),
        TitleActionChip("Inspector", show_right, accent, [show_right] { show_right = !show_right; }),
      }.With(Spacing(3.0F), Padding(EdgeInsets{.right = 8.0F})));

  View title_bar = WindowTitleBar { std::move(title_items) }.With(
      Background(Color::Rgb(233, 238, 244)));

  // Center 3-Column WPS Workspace
  Views workspace_cols;
  if (show_left && fmt == DocumentFormat::Docx) {
    workspace_cols.Add(WordOutlineView(current));
  }
  OfficeViewOptions view_opts;
  view_opts.presentation.show_thumbnails = show_left;
  workspace_cols.Add(OfficeView(current, view_opts));
  if (show_right) {
    workspace_cols.Add(OfficeInspectorView(current));
  }

  Views app_rows;
  app_rows.Add(std::move(title_bar));
  app_rows.Add(OfficeRibbonView(current));
  if (show_search) {
    app_rows.Add(OfficeSearchBar(current));
  }
  app_rows.Add(Row { std::move(workspace_cols) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
  app_rows.Add(OfficeStatusBar(current));

  return Column { std::move(app_rows) }.With(
      Grow(),
      Background(Color::Rgb(234, 237, 242)),
      CrossAlign(CrossAxisAlignment::Stretch));
}

const Application application{
    App,
    {
        .window = {
            .title = "WPS Office - HuxerUI",
            .initial_size = {1440.0F, 880.0F},
            .minimum_size = Size{960.0F, 620.0F},
            .chrome_mode = WindowChromeMode::Custom,
            .title_bar_height = 40.0F,
        },
        .show_debug_overlay = false,
    }
};
