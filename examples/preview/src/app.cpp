#include <huxerui/huxerui.h>
#include <huxerui/office.h>

#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office; // Zero collisions with huxerui::*!

namespace {

OfficeDocument BuildDemoWordDoc() {
  OfficeDocument doc = OfficeDocument::CreateWord("HuxerUI WPS Workstation Spec");
  doc.Metadata().creator = "HuxerUI Team";
  doc.Metadata().company = "HuxerUI";

  auto& w = *doc.Word();
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = "This demo recreates a multi-tab "},
              OfficeRun{.text = "WPS Office Workstation", .bold = true},
              OfficeRun{.text = " powered purely by HuxerUI::Office composable views (Word / Spreadsheet / Presentation) with live editing, Undo/Redo, Ctrl+F search, and Agent/LLM chunk inspection."},
          }}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "1. Architecture Highlights", .bold = true}},
          .heading_level = 2}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "Zero GPL/AGPL dependencies (HuxerUI::Archive + pugixml + nlohmann/json)."}},
          .list = ListInfo{.is_ordered = false, .level = 0, .marker = "-"}}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "Streaming OfficePackage & WorkbookReader for huge multi-hundred-MB XLSX files."}},
          .list = ListInfo{.is_ordered = false, .level = 0, .marker = "-"}}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "2. Feature Matrix", .bold = true}},
          .heading_level = 2}});

  OfficeTable tbl;
  OfficeTableRow hdr{.is_header_row = true};
  hdr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Module"}}}}, .is_header = true});
  hdr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "WPS Equivalent"}}}}, .is_header = true});
  hdr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Capabilities"}}}}, .is_header = true});
  tbl.rows.push_back(hdr);

  auto add_row = [&](const char* a, const char* b, const char* c) {
    OfficeTableRow r;
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = a}}}}});
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = b}}}}});
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = c}}}}});
    tbl.rows.push_back(std::move(r));
  };
  add_row("WordCanvasView", "WPS 文字", "A4 Page/Web Flow, Outline, Live Edit, Tracked Changes");
  add_row("SpreadsheetGridView", "WPS 表格", "Virtualized 100k+ Rows, Formula Bar, Live SUM/AVG");
  add_row("SlideStageView", "WPS 演示", "Thumbnails, Stage Editor, Reorder, Speaker Notes");
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = "Revision sample: budget updated from "},
              OfficeRun{.text = "$50k", .is_deletion = true, .revision_author = "Alice"},
              OfficeRun{.text = "$65k", .is_insertion = true, .revision_author = "Bob"},
              OfficeRun{.text = " for Q4."},
          }}});
  w.tracked_changes.push_back(TrackedChange{TrackedChange::Kind::Deletion, "1", "Alice", "2026-12-01", "$50k", "docx:block=7"});
  w.tracked_changes.push_back(TrackedChange{TrackedChange::Kind::Insertion, "2", "Bob", "2026-12-02", "$65k", "docx:block=7"});
  w.comments.push_back(OfficeComment{.id = "1", .author = "Reviewer", .text = "Try editing any paragraph above or accepting tracked changes in the right Inspector!"});
  return doc;
}

OfficeDocument BuildDemoWorkbook() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("Q4 Financial Model (5,000 Rows)");
  doc.Metadata().creator = "Finance Ops";
  auto& wb = *doc.WorkbookData();
  auto& s1 = wb.sheets[0];
  s1.name = "Revenue";
  s1.frozen_rows = 1;

  s1.SetCellInput(1, 1, "Region");
  s1.SetCellInput(1, 2, "Q3");
  s1.SetCellInput(1, 3, "Q4");
  s1.SetCellInput(1, 4, "YoY Delta");

  s1.SetCellInput(2, 1, "APAC");
  s1.SetCellInput(2, 2, "128000");
  s1.SetCellInput(2, 3, "156000");
  s1.SetCellInput(2, 4, "=C2-B2");

  s1.SetCellInput(3, 1, "EMEA");
  s1.SetCellInput(3, 2, "94500");
  s1.SetCellInput(3, 3, "112000");
  s1.SetCellInput(3, 4, "=C3-B3");

  s1.SetCellInput(4, 1, "Americas");
  s1.SetCellInput(4, 2, "210000");
  s1.SetCellInput(4, 3, "248500");
  s1.SetCellInput(4, 4, "=C4-B4");

  s1.SetCellInput(5, 1, "Total");
  s1.SetCellInput(5, 2, "=SUM(B2:B4)");
  s1.SetCellInput(5, 3, "=SUM(C2:C4)");
  s1.SetCellInput(5, 4, "=SUM(D2:D4)");

  s1.SetCellInput(6, 1, "Average");
  s1.SetCellInput(6, 2, "=AVERAGE(B2:B4)");
  s1.SetCellInput(6, 3, "=AVERAGE(C2:C4)");
  s1.SetCellInput(6, 4, "=AVERAGE(D2:D4)");

  // Add a second 5,000-row sheet demonstrating smooth VirtualList scrolling!
  const std::size_t big_idx = doc.AddWorksheet("LargeDataset_5000");
  auto& big = wb.sheets[big_idx];
  big.rows.reserve(5001);
  big.rows.push_back(SheetRow{
      .row_index = 1,
      .cells = {
          OfficeCell{.row = 1, .col = 1, .ref = "A1", .type = CellValueType::String, .raw_value = "OrderID", .formatted_value = "OrderID"},
          OfficeCell{.row = 1, .col = 2, .ref = "B1", .type = CellValueType::String, .raw_value = "Region", .formatted_value = "Region"},
          OfficeCell{.row = 1, .col = 3, .ref = "C1", .type = CellValueType::String, .raw_value = "Amount", .formatted_value = "Amount"},
      }});
  static constexpr const char* kRegions[] = {"APAC", "EMEA", "NA", "LATAM"};
  for (std::uint32_t r = 2; r <= 5001; ++r) {
    const double amt = 100.0 + static_cast<double>((r * 37) % 9500);
    big.rows.push_back(SheetRow{
        .row_index = r,
        .cells = {
            OfficeCell{.row = r, .col = 1, .ref = CellAddress::Format(r, 1), .type = CellValueType::String,
                       .raw_value = "ORD-" + std::to_string(r), .formatted_value = "ORD-" + std::to_string(r)},
            OfficeCell{.row = r, .col = 2, .ref = CellAddress::Format(r, 2), .type = CellValueType::String,
                       .raw_value = kRegions[r % 4], .formatted_value = kRegions[r % 4]},
            OfficeCell{.row = r, .col = 3, .ref = CellAddress::Format(r, 3), .type = CellValueType::Number,
                       .raw_value = std::to_string(static_cast<int>(amt)),
                       .formatted_value = std::to_string(static_cast<int>(amt)),
                       .numeric_value = amt},
        }});
  }
  big.max_row = 5001;
  big.max_col = 3;
  return doc;
}

OfficeDocument BuildDemoDeck() {
  OfficeDocument doc = OfficeDocument::CreatePresentation("HuxerUI Lib-Office Roadmap");
  doc.SetSlideBodyText(0, "Unified C++20 OOXML Engine + WPS-Grade UI Components\nBuilt for Desktop, Mobile, Web, and Agent/LLM Apps.");
  doc.SetSlideNotes(0, "Welcome slide: demonstrate live title/body/notes editing and slide reordering.");
  doc.AddSlide("Streaming Huge Files", "OfficePackage + WorkbookReader::StreamRows handles 500MB+ XLSX in constant RAM.\nDocumentChunker::StreamChunks streams directly into RAG/Agent pipelines.");
  doc.SetSlideNotes(1, "Mention HuxerUI::Archive O(1) entry streams + pugixml fragment parsing.");
  doc.AddSlide("Live Interactive Editing", "Edit Word paragraphs, Excel formulas (=SUM, =AVERAGE), and Slides with Undo/Redo.\nSave back to standards-compliant .docx / .xlsx / .pptx.");
  return doc;
}

} // namespace

View App() {
  const auto& colors = UseTheme().colors;

  // Three independent WPS document controllers (Word / Spreadsheet / Presentation tabs)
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

  // Top WPS Multi-Document Tab Bar
  View tab_bar = Row {
    Text("HuxerUI WPS", TextRole::Title)
        .Style(TextStyle{Font::System(15.0F).WithWeight(FontWeight::Bold), colors.primary}),
    Chip("W  Spec.docx", active_tab == 0).OnChanged([active_tab](bool) { active_tab = 0; }),
    Chip("X  Financials.xlsx", active_tab == 1).OnChanged([active_tab](bool) { active_tab = 1; }),
    Chip("P  Roadmap.pptx", active_tab == 2).OnChanged([active_tab](bool) { active_tab = 2; }),
    Spacer(),
    Button("New Word").OnClick([word_ctrl, active_tab] {
      word_ctrl.Load(OfficeDocument::CreateWord("New Document"), "Untitled.docx");
      active_tab = 0;
    }),
    Button("New Sheet").OnClick([sheet_ctrl, active_tab] {
      sheet_ctrl.Load(OfficeDocument::CreateWorkbook("New Workbook"), "Untitled.xlsx");
      active_tab = 1;
    }),
    Button("New Deck").OnClick([slide_ctrl, active_tab] {
      slide_ctrl.Load(OfficeDocument::CreatePresentation("New Presentation"), "Untitled.pptx");
      active_tab = 2;
    }),
  }.With(
      Spacing(8.0F),
      Padding(8.0F),
      Background(colors.surface_container_highest),
      CrossAlign(CrossAxisAlignment::Center));

  // WPS Ribbon Toolbar
  Views ribbon_items;
  ribbon_items.Add(Button("Undo").OnClick([current] { current.Undo(); }).With(Enabled{current.CanUndo()}));
  ribbon_items.Add(Button("Redo").OnClick([current] { current.Redo(); }).With(Enabled{current.CanRedo()}));
  ribbon_items.Add(Button("Export Package").OnClick([current, status_toast] {
    auto bytes = current.SaveToBytes();
    if (bytes.Succeeded()) {
      status_toast = "Serialized " + current.DisplayName() + " (" +
                     std::to_string(bytes.Value().size()) + " bytes OOXML)";
    } else {
      status_toast = "Export error: " + bytes.Error().message;
    }
  }));

  if (fmt == DocumentFormat::Docx) {
    const bool is_page = (current.WordMode() == WordLayoutMode::PageLayout);
    ribbon_items.Add(Button(is_page ? "Mode: Page" : "Mode: Web").OnClick([current, is_page] {
      current.SetWordMode(is_page ? WordLayoutMode::WebFlow : WordLayoutMode::PageLayout);
    }));
    ribbon_items.Add(Button(current.ShowTrackedChanges() ? "Revisions: On" : "Revisions: Off")
                         .OnClick([current] {
                           current.SetShowTrackedChanges(!current.ShowTrackedChanges());
                         }));
  } else if (fmt == DocumentFormat::Xlsx) {
    ribbon_items.Add(Button(current.ShowGridLines() ? "Grid: On" : "Grid: Off").OnClick([current] {
      current.SetShowGridLines(!current.ShowGridLines());
    }));
  } else if (fmt == DocumentFormat::Pptx) {
    ribbon_items.Add(Button(current.ShowSpeakerNotes() ? "Notes: On" : "Notes: Off").OnClick([current] {
      current.SetShowSpeakerNotes(!current.ShowSpeakerNotes());
    }));
  }

  ribbon_items.Add(Spacer());
  if (!status_toast->empty()) {
    const std::string& toast_text = status_toast;
    ribbon_items.Add(Text(toast_text)
                         .Style(TextStyle{Font::System(12.0F), colors.primary}));
  }
  ribbon_items.Add(Chip("Find", show_search).OnChanged([show_search](bool v) { show_search = v; }));
  ribbon_items.Add(Chip("Sidebar", show_left).OnChanged([show_left](bool v) { show_left = v; }));
  ribbon_items.Add(Chip("Inspector", show_right).OnChanged([show_right](bool v) { show_right = v; }));

  View ribbon = Row { std::move(ribbon_items) }.With(
      Spacing(6.0F),
      Padding(6.0F),
      Background(colors.surface_container_low),
      Border(colors.outline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));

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
  app_rows.Add(tab_bar);
  app_rows.Add(ribbon);
  if (show_search) {
    app_rows.Add(OfficeSearchBar(current));
  }
  app_rows.Add(Row { std::move(workspace_cols) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
  app_rows.Add(OfficeStatusBar(current));

  return Column { std::move(app_rows) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

const Application application{
    App,
    {
        .window = {
            .title = "HuxerUI WPS Office Workstation (Lib-Office Preview)",
        }
    }
};
