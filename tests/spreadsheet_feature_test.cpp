#include "test_support.h"

#include <string>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

OfficeController MakeSalesWorkbook() {
  OfficeController c(OfficeDocument::CreateWorkbook("Sales"));
  c.Spreadsheet().EditCell(1, 1, "Region");
  c.Spreadsheet().EditCell(1, 2, "Revenue");
  c.Spreadsheet().EditCell(2, 1, "APAC");
  c.Spreadsheet().EditCell(2, 2, "120");
  c.Spreadsheet().EditCell(3, 1, "EMEA");
  c.Spreadsheet().EditCell(3, 2, "80");
  c.Spreadsheet().EditCell(4, 1, "AMER");
  c.Spreadsheet().EditCell(4, 2, "200");
  return c;
}

const Worksheet& ActiveSheet(const OfficeController& c) {
  return c.Document()->AsWorkbook()->sheets[c.Spreadsheet().ActiveSheetIndex()];
}

void TestStructuredSheets() {
  auto doc = OfficeDocument::CreateWorkbook("Data");
  auto& sheets = doc.AsWorkbook()->sheets;
  auto& data = sheets.front();
  data.show_grid_lines = false;
  data.show_zeros = false;
  data.zoom_percent = 125;
  data.hidden_cols = {5};
  data.default_row_height_pt = 13;
  data.default_col_width_px = 48;
  data.col_widths_pt[1] = 4;
  data.rows.push_back({.row_index = 2, .height_pt = 6});
  data.tables.push_back({.name = "Sales", .display_name = "Sales", .range = {{1, 1}, {3, 2}},
                         .columns = {"Period", "Total"}, .style_name = "TableStyleMedium2"});
  data.drawings.push_back({.text = "Notes", .x_pt = 30, .y_pt = 12, .width_pt = 90, .height_pt = 40});
  auto& tab = sheets.emplace_back();
  tab.name = "Trend";
  tab.chart_sheet = true;
  auto& chart = tab.charts.emplace_back();
  chart.kind = ChartKind::Line;
  chart.categories = {"A", "B"};
  chart.values = {12, 34};
  chart.series_ranges = {"Data!$B$2:$B$3"};
  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());
  if (!bytes.Succeeded()) return;
  auto opened = OfficeDocument::Open(bytes.Value());
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return;
  const auto& tabs = opened->AsWorkbook()->sheets;
  EXPECT(tabs.size() == 2);
  if (tabs.size() != 2) return;
  EXPECT(tabs[0].default_row_height_pt == 13 && tabs[0].rows.size() == 1 && tabs[0].rows.front().height_pt == 6);
  EXPECT(tabs[0].hidden_cols == std::vector<std::uint32_t>{5} && !tabs[0].show_zeros);
  EXPECT(Near(tabs[0].col_widths_pt.at(1), 4) && Near(*tabs[0].default_col_width_px, 48));
  OfficeController view(opened.Value());
  EXPECT(!view.Spreadsheet().ShowGridLines() && Near(view.Zoom(), 1.25));
  view.Spreadsheet().SetActiveSheet(1);
  EXPECT(view.Spreadsheet().ShowGridLines() && Near(view.Zoom(), 1.0));
  EXPECT(tabs[0].tables.size() == 1 && tabs[0].tables.front().columns == std::vector<std::string>({"Period", "Total"}));
  EXPECT(tabs[0].drawings.size() == 1 && tabs[0].drawings[0].text == "Notes" && tabs[0].drawings[0].x_pt == 30);
  EXPECT(tabs[1].chart_sheet && tabs[1].charts.size() == 1 && tabs[1].charts[0].series_ranges == chart.series_ranges);
}

void TestReversedSparseSelection() {
  OfficeController c(OfficeDocument::CreateWorkbook());
  auto sheet = c.Spreadsheet();
  EXPECT(sheet.EditCell(1, 1, "10"));
  EXPECT(sheet.EditCell(3, 2, "20"));
  EXPECT(sheet.EditCell(3, 3, "30"));
  sheet.SelectCell(1, 1);
  EXPECT(sheet.ToggleActiveCellBold());
  sheet.SelectRange({{3, 2}, {1, 1}});
  EXPECT(sheet.ToggleActiveCellBold());
  EXPECT(!ActiveSheet(c).CellAt(1, 1)->bold && !ActiveSheet(c).CellAt(3, 2)->bold);
  EXPECT(sheet.ToggleActiveCellItalic());
  EXPECT(ActiveSheet(c).CellAt(1, 1)->italic && ActiveSheet(c).CellAt(3, 2)->italic);
  EXPECT(!ActiveSheet(c).CellAt(3, 3)->italic);
  EXPECT(sheet.FormatNumber(NumberFormatPreset::Fixed2));
  EXPECT(ActiveSheet(c).CellAt(3, 2)->DisplayText() == "20.00");
  EXPECT(ActiveSheet(c).CellAt(3, 3)->DisplayText() == "30");
  EXPECT(ActiveSheet(c).CellAt(2, 1) == nullptr);
  EXPECT(sheet.SetActiveCellFillColor("217346"));
  EXPECT(ActiveSheet(c).CellAt(2, 1) && ActiveSheet(c).CellAt(2, 1)->fill_rgb == "217346");
  EXPECT(c.Undo());
  EXPECT(ActiveSheet(c).CellAt(2, 1) == nullptr);
}

void TestLiteralFormatting() {
  OfficeController c(OfficeDocument::CreateWorkbook());
  auto sheet = c.Spreadsheet();
  sheet.SelectCell(1, 1);
  EXPECT(sheet.EditCell(1, 1, "-1234567.25"));
  EXPECT(sheet.FormatNumber(NumberFormatPreset::Currency));
  EXPECT(ActiveSheet(c).CellAt(1, 1)->DisplayText() == "$-1,234,567.25");
  EXPECT(sheet.EditCell(1, 1, "-0"));
  EXPECT(sheet.FormatNumber(NumberFormatPreset::Comma));
  EXPECT(ActiveSheet(c).CellAt(1, 1)->DisplayText() == "0");
  EXPECT(sheet.EditCell(1, 1, "tRuE"));
  const auto* cell = ActiveSheet(c).CellAt(1, 1);
  EXPECT(cell && cell->bool_value == true && !cell->numeric_value && cell->DisplayText() == "TRUE");
}

void TestSheetChartEditResizeMoveRefresh() {
  std::cout << "Running TestSheetChartEditResizeMoveRefresh...\n";
  OfficeController c = MakeSalesWorkbook();
  c.Spreadsheet().SelectRange({{2, 1}, {4, 2}});
  EXPECT(c.Spreadsheet().InsertChartFromSelection(ChartKind::Bar));
  EXPECT(ActiveSheet(c).charts.size() == 1);
  EXPECT(ActiveSheet(c).charts[0].values.size() == 3);

  EXPECT(c.Spreadsheet().MoveSheetChart(0, 0.0, 0.0));
  EXPECT(Near(ActiveSheet(c).charts[0].anchor_x_pt, 4.0));
  EXPECT(Near(ActiveSheet(c).charts[0].anchor_y_pt, 4.0));

  EXPECT(c.Spreadsheet().ResizeSheetChart(0, 10.0, 5000.0));
  EXPECT(Near(ActiveSheet(c).charts[0].width_pt, 220.0));
  EXPECT(Near(ActiveSheet(c).charts[0].height_pt, 640.0));

  EXPECT(c.Spreadsheet().EditSheetChart(0, "Revenue by Region", ChartKind::Pie, "A2:B4", {"X", "Y"}, {1.0, 2.0}));
  EXPECT(ActiveSheet(c).charts[0].title == "Revenue by Region");
  EXPECT(ActiveSheet(c).charts[0].kind == ChartKind::Pie);
  EXPECT(ActiveSheet(c).charts[0].values.size() == 2);

  c.Spreadsheet().EditCell(3, 2, "95");
  EXPECT(c.Spreadsheet().RefreshSheetChartFromRange(0, "$A$2:$B$4"));
  EXPECT(ActiveSheet(c).charts[0].values.size() == 3);
  EXPECT(Near(ActiveSheet(c).charts[0].values[1], 95.0));
  EXPECT(ActiveSheet(c).charts[0].categories[2] == "AMER");
  EXPECT(ActiveSheet(c).charts[0].source_range == "A2:B4");

  EXPECT(!c.Spreadsheet().RefreshSheetChartFromRange(0, "not-a-range"));
  EXPECT(!c.Spreadsheet().ResizeSheetChart(5, 300.0, 200.0));
  EXPECT(c.Spreadsheet().SetSheetChartKind(0, ChartKind::Line));
  EXPECT(ActiveSheet(c).charts[0].kind == ChartKind::Line);
  EXPECT(c.Undo());
  EXPECT(ActiveSheet(c).charts[0].kind == ChartKind::Pie);
  EXPECT(c.Spreadsheet().RemoveSheetChart(0));
  EXPECT(ActiveSheet(c).charts.empty());
}

void TestFormulaResultTransitions() {
  Worksheet sheet;
  EXPECT(sheet.SetCellInput(1, 1, "=5/2"));
  auto* cell = sheet.MutableCellAt(1, 1);
  EXPECT(cell && cell->numeric_value == 2.5 && cell->has_cached_value);
  if (!cell) return;
  cell->number_format = "0.00";
  sheet.RecalculateFormulas();
  EXPECT(cell->raw_value == "2.5" && cell->formatted_value == "2.50");
  cell->formula = "1=1";
  sheet.RecalculateFormulas();
  EXPECT(cell->bool_value == true && !cell->numeric_value && cell->DisplayText() == "TRUE");
  cell->formula = "\"text\"";
  sheet.RecalculateFormulas();
  EXPECT(!cell->bool_value && !cell->numeric_value && cell->DisplayText() == "text");
  cell->formula = "1/0";
  cell->has_cached_value = false;
  sheet.RecalculateFormulas();
  EXPECT(cell->type == CellValueType::Error && !cell->has_cached_value && sheet.formula_error_count == 1);
  cell->formula = "3";
  sheet.RecalculateFormulas();
  EXPECT(cell->type == CellValueType::Formula && cell->has_cached_value && sheet.formula_error_count == 0);
  EXPECT(cell->DisplayText() == "3.00");
}

void TestExpandedFormulaEngineAndAbsoluteFill() {
  std::cout << "Running TestExpandedFormulaEngineAndAbsoluteFill...\n";
  OfficeController c = MakeSalesWorkbook();
  c.Spreadsheet().EditCell(1, 3, "Tier");
  c.Spreadsheet().EditCell(2, 3, "A");
  c.Spreadsheet().EditCell(3, 3, "B");
  c.Spreadsheet().EditCell(4, 3, "A");
  c.Spreadsheet().EditCell(1, 4, "Tax");
  c.Spreadsheet().EditCell(2, 4, "0.1");

  c.Spreadsheet().EditCell(6, 1, "=XLOOKUP(\"EMEA\", A2:A4, B2:B4, \"None\")");
  EXPECT(Near(*ActiveSheet(c).CellAt(6, 1)->numeric_value, 80.0));
  c.Spreadsheet().EditCell(6, 2, "=XLOOKUP(\"Missing\", A2:A4, B2:B4, \"Fallback\")");
  EXPECT(ActiveSheet(c).CellAt(6, 2)->DisplayText() == "Fallback");

  c.Spreadsheet().EditCell(6, 3, "=INDEX(B2:B4, MATCH(\"AMER\", A2:A4, 0))");
  EXPECT(Near(*ActiveSheet(c).CellAt(6, 3)->numeric_value, 200.0));
  c.Spreadsheet().EditCell(6, 4, "=HLOOKUP(\"Revenue\", A1:C4, 3, FALSE)");
  EXPECT(Near(*ActiveSheet(c).CellAt(6, 4)->numeric_value, 80.0));

  c.Spreadsheet().EditCell(7, 1, "=SUMIFS(B2:B4, C2:C4, \"A\", B2:B4, \">150\")");
  EXPECT(Near(*ActiveSheet(c).CellAt(7, 1)->numeric_value, 200.0));
  c.Spreadsheet().EditCell(7, 2, "=COUNTIFS(C2:C4, \"A\", B2:B4, \">=100\")");
  EXPECT(Near(*ActiveSheet(c).CellAt(7, 2)->numeric_value, 2.0));
  c.Spreadsheet().EditCell(7, 3, "=AVERAGEIF(C2:C4, \"A\", B2:B4)");
  EXPECT(Near(*ActiveSheet(c).CellAt(7, 3)->numeric_value, 160.0));
  c.Spreadsheet().EditCell(7, 4, "=SUMPRODUCT(B2:B4, B2:B4)");
  EXPECT(Near(*ActiveSheet(c).CellAt(7, 4)->numeric_value, 120.0 * 120.0 + 80.0 * 80.0 + 200.0 * 200.0));

  c.Spreadsheet().EditCell(8, 1, "=IFERROR(1/0, 99)");
  EXPECT(Near(*ActiveSheet(c).CellAt(8, 1)->numeric_value, 99.0));
  c.Spreadsheet().EditCell(8, 2, "=AND(B2>100, NOT(B3>100), OR(B4=200, FALSE))");
  EXPECT(ActiveSheet(c).CellAt(8, 2)->bool_value.value_or(false));
  c.Spreadsheet().EditCell(8, 3, "=ISERROR(1/0)");
  EXPECT(ActiveSheet(c).CellAt(8, 3)->bool_value.value_or(false));
  c.Spreadsheet().EditCell(8, 4, "=ISNUMBER(B2)");
  EXPECT(ActiveSheet(c).CellAt(8, 4)->bool_value.value_or(false));
  c.Spreadsheet().EditCell(8, 5, "=ISBLANK(Z99)");
  EXPECT(ActiveSheet(c).CellAt(8, 5)->bool_value.value_or(false));

  c.Spreadsheet().EditCell(9, 1, "=MID(\"HuxerUI-Office\", 9, 6)");
  EXPECT(ActiveSheet(c).CellAt(9, 1)->DisplayText() == "Office");
  c.Spreadsheet().EditCell(9, 2, "=TRIM(\"  hello   world  \")");
  EXPECT(ActiveSheet(c).CellAt(9, 2)->DisplayText() == "hello world");
  c.Spreadsheet().EditCell(9, 3, "=SUBSTITUTE(\"a-b-c\", \"-\", \":\")");
  EXPECT(ActiveSheet(c).CellAt(9, 3)->DisplayText() == "a:b:c");
  c.Spreadsheet().EditCell(9, 4, "=FIND(\"UI\", \"HuxerUI\")");
  EXPECT(Near(*ActiveSheet(c).CellAt(9, 4)->numeric_value, 6.0));
  c.Spreadsheet().EditCell(9, 5, "=SEARCH(\"ui\", \"HuxerUI\")");
  EXPECT(Near(*ActiveSheet(c).CellAt(9, 5)->numeric_value, 6.0));
  c.Spreadsheet().EditCell(9, 6, "=TEXTJOIN(\"|\", TRUE, A2:A4)");
  EXPECT(ActiveSheet(c).CellAt(9, 6)->DisplayText() == "APAC|EMEA|AMER");

  c.Spreadsheet().EditCell(10, 1, "=ROUNDUP(3.141, 2)");
  EXPECT(Near(*ActiveSheet(c).CellAt(10, 1)->numeric_value, 3.15));
  c.Spreadsheet().EditCell(10, 2, "=ROUNDDOWN(3.199, 2)");
  EXPECT(Near(*ActiveSheet(c).CellAt(10, 2)->numeric_value, 3.19));
  c.Spreadsheet().EditCell(10, 3, "=MOD(17, 5)");
  EXPECT(Near(*ActiveSheet(c).CellAt(10, 3)->numeric_value, 2.0));
  c.Spreadsheet().EditCell(10, 4, "=INT(4.9)");
  EXPECT(Near(*ActiveSheet(c).CellAt(10, 4)->numeric_value, 4.0));
  c.Spreadsheet().EditCell(10, 5, "=PMT(0.01, 12, 1200)");
  EXPECT(Near(*ActiveSheet(c).CellAt(10, 5)->numeric_value, -106.6185, 0.05));
  c.Spreadsheet().EditCell(10, 6, "=NPV(0.1, 110, 121)");
  EXPECT(Near(*ActiveSheet(c).CellAt(10, 6)->numeric_value, 200.0));
  c.Spreadsheet().EditCell(10, 7, "=STDEV(B2:B4)");
  EXPECT(Near(*ActiveSheet(c).CellAt(10, 7)->numeric_value, 61.101, 0.05));
  c.Spreadsheet().EditCell(10, 8, "=TODAY()");
  EXPECT(*ActiveSheet(c).CellAt(10, 8)->numeric_value > 45000.0);
  c.Spreadsheet().EditCell(10, 9, "=NOW()");
  EXPECT(*ActiveSheet(c).CellAt(10, 9)->numeric_value >= *ActiveSheet(c).CellAt(10, 8)->numeric_value);

  // Absolute & mixed references preserved during AutoFill, and sheet-name prefixes untouched
  c.Spreadsheet().AddSheet("Rates");
  c.Spreadsheet().EditCell(2, 1, "2");
  c.Spreadsheet().SetActiveSheet(0);
  c.Spreadsheet().EditCell(2, 5, "=B2*$D$2+Rates!$A$2");
  EXPECT(c.Spreadsheet().AutoFill({{2, 5}, {2, 5}}, {{2, 5}, {4, 5}}));
  EXPECT(ActiveSheet(c).CellAt(3, 5)->formula == "B3*$D$2+Rates!$A$2");
  EXPECT(ActiveSheet(c).CellAt(4, 5)->formula == "B4*$D$2+Rates!$A$2");
  EXPECT(Near(*ActiveSheet(c).CellAt(4, 5)->numeric_value, 22.0));
}

void TestTsvPasteAutoFitRowValidationTextToColsNamesAndCf() {
  std::cout << "Running TestTsvPasteAutoFitRowValidationTextToColsNamesAndCf...\n";
  OfficeController c = MakeSalesWorkbook();

  // Multi-row/col TSV paste from external Excel/WPS
  c.Spreadsheet().SelectCell(6, 1);
  EXPECT(c.PasteTextAtSelection("P1\t10\t20\r\nP2\t30\t40\n"));
  EXPECT(ActiveSheet(c).CellAt(6, 1)->DisplayText() == "P1");
  EXPECT(Near(*ActiveSheet(c).CellAt(7, 3)->numeric_value, 40.0));

  // Multiline text + AutoFitSheetRow
  c.Spreadsheet().EditCell(8, 1, "Line 1\nLine 2\nLine 3");
  EXPECT(c.Spreadsheet().AutoFitSheetRow(8));
  bool found_h = false;
  for (const auto& sr : ActiveSheet(c).rows) {
    if (sr.row_index == 8 && sr.height_pt) {
      EXPECT(*sr.height_pt >= 60.0);
      found_h = true;
    }
  }
  EXPECT(found_h);

  // Text to Columns
  c.Spreadsheet().EditCell(9, 1, "Alice, Engineering, Lead");
  c.Spreadsheet().EditCell(10, 1, "Bob, Design, Senior");
  c.Spreadsheet().SelectRange({{9, 1}, {10, 1}});
  EXPECT(c.Spreadsheet().SplitSelectionTextToColumns(",") == 2);
  EXPECT(ActiveSheet(c).CellAt(9, 2)->DisplayText() == "Engineering");
  EXPECT(ActiveSheet(c).CellAt(10, 3)->DisplayText() == "Senior");

  // Data validation dropdowns
  c.Spreadsheet().SelectRange({{2, 5}, {4, 5}});
  EXPECT(c.Spreadsheet().SetSelectionDataValidation({"Open", "Closed"}));
  EXPECT(c.Spreadsheet().CellValidationOptions(3, 5).size() == 2);
  EXPECT(c.Spreadsheet().CellValidationOptions(3, 5)[0] == "Open");
  EXPECT(c.Spreadsheet().CellValidationOptions(1, 5).empty());
  EXPECT(c.Spreadsheet().SetSelectionDataValidation({}));
  EXPECT(c.Spreadsheet().CellValidationOptions(3, 5).empty());

  // Named range + Name Box jump
  EXPECT(c.Spreadsheet().DefineNamedRange("SalesData", "A2:B4"));
  EXPECT(c.Spreadsheet().SelectCellByAddress("SalesData"));
  const CellSelection sel = c.Spreadsheet().ActiveCellSelection();
  EXPECT(sel.anchor_row == 2 && sel.anchor_col == 1 && sel.end_row == 4 && sel.end_col == 2);
  EXPECT(c.Spreadsheet().RemoveNamedRange("SalesData"));
  EXPECT(!c.Spreadsheet().SelectCellByAddress("SalesData"));

  // Print area & ColorScale / DuplicateValues conditional rules
  EXPECT(c.Spreadsheet().SetActiveSheetPrintArea("A1:D10"));
  EXPECT(ActiveSheet(c).print_area_ref == "A1:D10");
  c.Spreadsheet().SelectRange({{2, 2}, {4, 2}});
  EXPECT(c.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::ColorScale, 0.0, ""));
  EXPECT(c.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::DuplicateValues, 0.0, "FFDDE0", "9C0006"));
  EXPECT(ActiveSheet(c).conditional_rules.size() == 2);
  EXPECT(c.Spreadsheet().ClearConditionalFormatRules());
  EXPECT(ActiveSheet(c).conditional_rules.empty());
}

void TestXlsxChartPersistenceAndMultiSeries() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("ChartRoundTrip");
  OfficeController c(doc);
  c.Spreadsheet().EditCell(1, 1, "Quarter");
  c.Spreadsheet().EditCell(1, 2, "Revenue");
  c.Spreadsheet().EditCell(1, 3, "Cost");
  c.Spreadsheet().EditCell(2, 1, "Q1");
  c.Spreadsheet().EditCell(2, 2, "120");
  c.Spreadsheet().EditCell(2, 3, "80");
  c.Spreadsheet().EditCell(3, 1, "Q2");
  c.Spreadsheet().EditCell(3, 2, "185");
  c.Spreadsheet().EditCell(3, 3, "110");
  c.Spreadsheet().EditCell(4, 1, "Q3");
  c.Spreadsheet().EditCell(4, 2, "240");
  c.Spreadsheet().EditCell(4, 3, "140");

  // Multi-column selection populates primary series + extra_series automatically
  c.Spreadsheet().SelectRange({{1, 1}, {4, 3}});
  EXPECT(c.Spreadsheet().InsertChartFromSelection(ChartKind::Bar));
  EXPECT(ActiveSheet(c).charts.size() == 1);
  EXPECT(ActiveSheet(c).charts[0].series_name == "Revenue");
  EXPECT(ActiveSheet(c).charts[0].values.size() == 3);
  EXPECT(ActiveSheet(c).charts[0].extra_series.size() == 1);
  EXPECT(ActiveSheet(c).charts[0].extra_series[0].name == "Cost");
  EXPECT(std::fabs(ActiveSheet(c).charts[0].extra_series[0].values[2] - 140.0) < 1e-6);

  EXPECT(c.Spreadsheet().MoveSheetChart(0, 312.5, 84.0));
  EXPECT(c.Spreadsheet().ResizeSheetChart(0, 420.0, 260.0));
  EXPECT(c.Spreadsheet().SetSheetChartDisplayOptions(0, true, true));
  EXPECT(c.Spreadsheet().AddSheetChartSeries(0, ChartSeries{.name = "Profit", .values = {40.0, 75.0, 100.0}, .color_rgb = "217346"}));

  // Add a second Pie chart + ColorScale / DuplicateValues rules to verify full XLSX round-trip
  c.Spreadsheet().SelectRange({{2, 1}, {4, 2}});
  EXPECT(c.Spreadsheet().InsertChartFromSelection(ChartKind::Pie));
  EXPECT(c.Spreadsheet().EditSheetChart(1, "Revenue Mix", ChartKind::Pie, "A2:B4", {"Q1", "Q2", "Q3"}, {120.0, 185.0, 240.0}));
  EXPECT(c.Spreadsheet().SetSheetChartDisplayOptions(1, true, false));
  c.Spreadsheet().SelectRange({{2, 2}, {4, 2}});
  EXPECT(c.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::ColorScale, 0.0, ""));
  EXPECT(c.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::DuplicateValues, 0.0, "FFDDE0", "9C0006"));

  auto saved = c.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto opened = OfficeDocument::Open(saved.Value());
  EXPECT(opened.Succeeded());
  const Workbook* wb = opened->AsWorkbook();
  EXPECT(wb != nullptr && !wb->sheets.empty());
  const Worksheet& ws = wb->sheets[0];
  EXPECT(ws.charts.size() == 2);

  const OfficeChart& bar = ws.charts[0];
  EXPECT(bar.kind == ChartKind::Bar);
  EXPECT(bar.series_name == "Revenue");
  EXPECT(bar.source_range == "A1:C4");
  EXPECT(bar.categories.size() == 3 && bar.categories[0] == "Q1" && bar.categories[2] == "Q3");
  EXPECT(bar.values.size() == 3 && std::fabs(bar.values[1] - 185.0) < 1e-6);
  EXPECT(bar.extra_series.size() == 2);
  EXPECT(bar.extra_series[0].name == "Cost");
  EXPECT(bar.extra_series[1].name == "Profit");
  EXPECT(bar.extra_series[1].color_rgb == "217346");
  EXPECT(bar.show_data_labels);
  EXPECT(bar.show_legend);
  EXPECT(std::fabs(bar.anchor_x_pt - 312.5) < 0.5);
  EXPECT(std::fabs(bar.anchor_y_pt - 84.0) < 0.5);
  EXPECT(std::fabs(bar.width_pt - 420.0) < 0.5);
  EXPECT(std::fabs(bar.height_pt - 260.0) < 0.5);

  const OfficeChart& pie = ws.charts[1];
  EXPECT(pie.kind == ChartKind::Pie);
  EXPECT(pie.title == "Revenue Mix");
  EXPECT(pie.show_data_labels);
  EXPECT(!pie.show_legend);

  EXPECT(ws.conditional_rules.size() == 2);
  EXPECT(ws.conditional_rules[0].kind == ConditionalRuleKind::ColorScale);
  EXPECT(ws.conditional_rules[1].kind == ConditionalRuleKind::DuplicateValues);
}

void TestWorksheetPrintArea() {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto grid = ctrl.Spreadsheet();
  EXPECT(grid.AddSheet("O'Brien! Q2") == 1);
  EXPECT(grid.EditCell(210, 13, "Last"));
  const print::PageGeometry geometry{
      .paper_size = {600, 300},
      .printable_area = {30, 20, 540, 251},
  };
  auto pages = ctrl.BuildPrintableDocument().paginate(geometry);
  EXPECT(pages.Succeeded() && pages->size() == 42);
  EXPECT(!grid.SetActiveSheetPrintArea("A0:B1"));
  EXPECT(!grid.SetActiveSheetPrintArea("$$A$1:B1"));
  EXPECT(!grid.SetActiveSheetPrintArea("A1:XFD1048577"));
  EXPECT(!grid.SetActiveSheetPrintArea("A1:XFE2"));
  EXPECT(!grid.SetActiveSheetPrintArea("A1:B2,D1:E2"));
  EXPECT(grid.SetActiveSheetPrintArea("$M$210 : $L$201"));
  EXPECT(ActiveSheet(ctrl).print_area_ref == "L201:M210");
  auto snapshot = ctrl.BuildPrintableDocument();
  EXPECT(ctrl.Undo() && ActiveSheet(ctrl).print_area_ref.empty());
  EXPECT(ctrl.Redo());
  pages = snapshot.paginate(geometry);
  EXPECT(pages.Succeeded() && pages->size() == 1);

  auto bytes = ctrl.SaveToBytes();
  EXPECT(bytes.Succeeded());
  if (!bytes.Succeeded()) return;
  auto parsed = OfficeDocument::Open(bytes.Value());
  EXPECT(parsed.Succeeded());
  if (!parsed.Succeeded()) return;
  const auto& sheets = parsed->AsWorkbook()->sheets;
  EXPECT(sheets.size() == 2 && sheets[0].print_area_ref.empty() && sheets[1].print_area_ref == "L201:M210");
  ctrl.Load(std::move(parsed.Value()));
  grid.SetActiveSheet(1);
  EXPECT(grid.SetActiveSheetPrintArea(""));
  pages = ctrl.BuildPrintableDocument().paginate(geometry);
  EXPECT(pages.Succeeded() && pages->size() == 42);
  EXPECT(!snapshot.paginate({.paper_size = {40, 40}, .printable_area = {0, 0, 40, 40}}).Succeeded());
  EXPECT(grid.SetActiveSheetPrintArea("A1:XFD1048576"));
  pages = ctrl.BuildPrintableDocument().paginate(geometry);
  EXPECT(!pages.Succeeded() && pages.Error().code == print::PrintErrorCode::InvalidPageRange);
}

void TestUtf8TextFormulasAndValidationFilterRoundTrip() {
  OfficeController ctrl(OfficeDocument::CreateWorkbook("Phase 1 Sheet"));
  auto sheet = ctrl.Spreadsheet();
  EXPECT(sheet.EditCell(1, 1, "产品名称"));
  EXPECT(sheet.EditCell(1, 2, "状态"));
  EXPECT(sheet.EditCell(2, 1, "中文测试ABC"));
  EXPECT(sheet.EditCell(2, 2, "Open"));
  EXPECT(sheet.EditCell(3, 1, "测试二"));
  EXPECT(sheet.EditCell(3, 2, "Closed"));

  // UTF-8 codepoint-aware text formulas
  EXPECT(sheet.EditCell(2, 3, "=LEN(A2)"));
  EXPECT(sheet.EditCell(2, 4, "=LEFT(A2,2)"));
  EXPECT(sheet.EditCell(2, 5, "=RIGHT(A2,4)"));
  EXPECT(sheet.EditCell(2, 6, "=MID(A2,2,3)"));
  EXPECT(sheet.EditCell(2, 7, "=FIND(\"测\",A2)"));
  EXPECT(sheet.EditCell(2, 8, "=SEARCH(\"abc\",A2)"));
  const auto& ws = ActiveSheet(ctrl);
  EXPECT(ws.CellAt(2, 3) && ws.CellAt(2, 3)->DisplayText() == "7");
  EXPECT(ws.CellAt(2, 4) && ws.CellAt(2, 4)->DisplayText() == "中文");
  EXPECT(ws.CellAt(2, 5) && ws.CellAt(2, 5)->DisplayText() == "试ABC");
  EXPECT(ws.CellAt(2, 6) && ws.CellAt(2, 6)->DisplayText() == "文测试");
  EXPECT(ws.CellAt(2, 7) && ws.CellAt(2, 7)->DisplayText() == "3");
  EXPECT(ws.CellAt(2, 8) && ws.CellAt(2, 8)->DisplayText() == "5");

  // Data validation + active AutoFilter round-trip
  sheet.SelectRange({{2, 2}, {5, 2}});
  EXPECT(sheet.SetSelectionDataValidation({"Open", "Pending", "Closed"}));
  EXPECT(sheet.ToggleAutoFilter());
  EXPECT(sheet.ApplyColumnFilter(2, {"Open"}));

  auto bytes = ctrl.SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rws = reopened->AsWorkbook()->sheets.front();
  EXPECT(rws.validations.size() == 1);
  if (!rws.validations.empty()) {
    EXPECT(rws.validations[0].start_row == 2 && rws.validations[0].end_row == 5 &&
           rws.validations[0].start_col == 2 && rws.validations[0].allowed_values.size() == 3 &&
           rws.validations[0].allowed_values[1] == "Pending");
  }
  EXPECT(rws.active_column_filters.count(2) == 1 && rws.active_column_filters.at(2).size() == 1 &&
         rws.active_column_filters.at(2)[0] == "Open");
}

void TestPhase3DagFormulasDefinedNamesTablesAndProFeatures() {
  OfficeController ctrl(OfficeDocument::CreateWorkbook("Phase 3 Pro"));
  auto sheet = ctrl.Spreadsheet();

  // 1. 6-hop reverse-order formula chain (converges in a SINGLE DAG pass!)
  EXPECT(sheet.EditCell(1, 1, "=A2+1"));
  EXPECT(sheet.EditCell(2, 1, "=A3+1"));
  EXPECT(sheet.EditCell(3, 1, "=A4+1"));
  EXPECT(sheet.EditCell(4, 1, "=A5+1"));
  EXPECT(sheet.EditCell(5, 1, "=A6+1"));
  EXPECT(sheet.EditCell(6, 1, "10"));
  EXPECT(ActiveSheet(ctrl).CellAt(1, 1) && Near(*ActiveSheet(ctrl).CellAt(1, 1)->numeric_value, 15.0));

  // 2. Exact circular reference detection (#CIRC!)
  EXPECT(sheet.EditCell(1, 2, "=B2+1"));
  EXPECT(sheet.EditCell(2, 2, "=B1+1"));
  EXPECT(ActiveSheet(ctrl).CellAt(1, 2) && ActiveSheet(ctrl).CellAt(1, 2)->type == CellValueType::Error &&
         ActiveSheet(ctrl).CellAt(1, 2)->raw_value == "#CIRC!");

  // 3. DefinedName + Wildcard SUMIF/COUNTIF + Structured Table[Col] references
  EXPECT(sheet.EditCell(1, 3, "Item"));
  EXPECT(sheet.EditCell(1, 4, "Amount"));
  EXPECT(sheet.EditCell(2, 3, "Apple Pro"));
  EXPECT(sheet.EditCell(2, 4, "100"));
  EXPECT(sheet.EditCell(3, 3, "Apple Air"));
  EXPECT(sheet.EditCell(3, 4, "250"));
  EXPECT(sheet.EditCell(4, 3, "Banana"));
  EXPECT(sheet.EditCell(4, 4, "50"));
  EXPECT(sheet.DefineNamedRange("TaxRate", "0.1"));
  EXPECT(sheet.DefineNamedRange("Amounts", "D2:D4"));
  EXPECT(sheet.EditCell(5, 4, "=SUM(Amounts)*(1+TaxRate)"));
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(5, 4)->numeric_value, 440.0));
  EXPECT(sheet.EditCell(6, 4, "=SUMIF(C2:C4,\"Apple*\",D2:D4)"));
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(6, 4)->numeric_value, 350.0));

  // Structured Table reference Sales[Amount]
  {
    OfficeDocument doc = *ctrl.Document();
    doc.AsWorkbook()->sheets[0].tables.push_back(SheetTable{
        .name = "Sales", .display_name = "Sales",
        .range = CellRange{{1, 3}, {4, 4}}, .columns = {"Item", "Amount"}, .header = true});
    ctrl.Load(std::move(doc));
  }
  EXPECT(sheet.EditCell(7, 4, "=SUM(Sales[Amount])"));
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(7, 4)->numeric_value, 400.0));

  // 4. Expanded functions: DATE/YEAR/MONTH/DAY/EDATE/EOMONTH/DATEDIF/NETWORKDAYS/IFS/SWITCH/TEXT/REPT/PROPER/LARGE/RANK/UNIQUE/SORT/IRR/PI/ROW
  EXPECT(sheet.EditCell(1, 6, "=DATE(2026,1,15)"));
  EXPECT(sheet.EditCell(2, 6, "=YEAR(F1)"));
  EXPECT(sheet.EditCell(3, 6, "=MONTH(EDATE(F1,2))"));
  EXPECT(sheet.EditCell(4, 6, "=DAY(EOMONTH(F1,1))"));
  EXPECT(sheet.EditCell(5, 6, "=DATEDIF(DATE(2020,1,1),DATE(2026,1,15),\"Y\")"));
  EXPECT(sheet.EditCell(6, 6, "=NETWORKDAYS(DATE(2026,1,5),DATE(2026,1,9))"));
  EXPECT(sheet.EditCell(7, 6, "=IFS(1>2,\"No\",5>3,\"Yes\")"));
  EXPECT(sheet.EditCell(8, 6, "=SWITCH(\"B\",\"A\",1,\"B\",2,0)"));
  EXPECT(sheet.EditCell(9, 6, "=PROPER(\"hello world\")"));
  EXPECT(sheet.EditCell(10, 6, "=REPT(\"ab\",3)"));
  EXPECT(sheet.EditCell(11, 6, "=LARGE(D2:D4,2)"));
  EXPECT(sheet.EditCell(12, 6, "=RANK(250,D2:D4)"));
  EXPECT(sheet.EditCell(13, 6, "=ROW()"));
  EXPECT(sheet.EditCell(14, 7, "=UNIQUE(C2:C4)"));
  EXPECT(sheet.EditCell(15, 6, "=PRODUCT(2,3,4)"));
  const auto& ws = ActiveSheet(ctrl);
  EXPECT(Near(*ws.CellAt(2, 6)->numeric_value, 2026.0));
  EXPECT(Near(*ws.CellAt(3, 6)->numeric_value, 3.0));
  EXPECT(Near(*ws.CellAt(4, 6)->numeric_value, 28.0));
  EXPECT(Near(*ws.CellAt(5, 6)->numeric_value, 6.0));
  EXPECT(Near(*ws.CellAt(6, 6)->numeric_value, 5.0));
  EXPECT(ws.CellAt(7, 6)->DisplayText() == "Yes");
  EXPECT(Near(*ws.CellAt(8, 6)->numeric_value, 2.0));
  EXPECT(ws.CellAt(9, 6)->DisplayText() == "Hello World");
  EXPECT(ws.CellAt(10, 6)->DisplayText() == "ababab");
  EXPECT(Near(*ws.CellAt(11, 6)->numeric_value, 100.0));
  EXPECT(Near(*ws.CellAt(12, 6)->numeric_value, 1.0));
  EXPECT(Near(*ws.CellAt(13, 6)->numeric_value, 13.0));
  EXPECT(ws.CellAt(14, 7)->DisplayText() == "Apple Pro");
  EXPECT(ws.CellAt(15, 7) && ws.CellAt(15, 7)->DisplayText() == "Apple Air" && ws.CellAt(15, 7)->is_spilled);
  EXPECT(ws.CellAt(16, 7) && ws.CellAt(16, 7)->DisplayText() == "Banana" && ws.CellAt(16, 7)->is_spilled);
  EXPECT(Near(*ws.CellAt(15, 6)->numeric_value, 24.0));

  // 5. Arbitrary Freeze Panes, MoveSheet & ValidateCellValue
  sheet.SelectCell(8, 6);
  EXPECT(sheet.FreezeAtActiveCell());
  EXPECT(ActiveSheet(ctrl).frozen_rows == 7 && ActiveSheet(ctrl).frozen_cols == 5);
  EXPECT(sheet.UnfreezePanes());
  EXPECT(ActiveSheet(ctrl).frozen_rows == 0 && ActiveSheet(ctrl).frozen_cols == 0);
  EXPECT(sheet.AddSheet("Second").has_value());
  EXPECT(sheet.MoveSheet(1, 0));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].name == "Second" && sheet.ActiveSheetIndex() == 0);
  sheet.SelectRange({{1, 1}, {2, 1}});
  EXPECT(sheet.SetSelectionDataValidation({"Yes", "No"}));
  EXPECT(sheet.ValidateCellValue(1, 1, "Yes"));
  EXPECT(!sheet.ValidateCellValue(1, 1, "Maybe"));
  EXPECT(sheet.ValidateCellValue(1, 1, "=SUM(B1:B2)"));

  // Phase 6: Real dynamic array spill (SEQUENCE/TRANSPOSE/SORT/FILTER + #SPILL!) & incremental dirty-subgraph recalc
  {
    OfficeDocument d2 = OfficeDocument::CreateWorkbook("Phase 6 Arrays");
    OfficeController c2(d2);
    auto s2 = c2.Spreadsheet();
    EXPECT(s2.EditCell(1, 1, "=SEQUENCE(3,2,10,5)"));
    EXPECT(s2.EditCell(5, 1, "=SUM(A1:B3)"));
    EXPECT(s2.EditCell(1, 4, "=TRANSPOSE(A1:B3)"));
    const auto& w2 = ActiveSheet(c2);
    EXPECT(Near(*w2.CellAt(1, 1)->numeric_value, 10.0) && !w2.CellAt(1, 1)->is_spilled);
    EXPECT(Near(*w2.CellAt(1, 2)->numeric_value, 15.0) && w2.CellAt(1, 2)->is_spilled);
    EXPECT(Near(*w2.CellAt(3, 2)->numeric_value, 35.0) && w2.CellAt(3, 2)->is_spilled);
    EXPECT(Near(*w2.CellAt(5, 1)->numeric_value, 135.0));
    EXPECT(Near(*w2.CellAt(1, 4)->numeric_value, 10.0));
    EXPECT(Near(*w2.CellAt(1, 6)->numeric_value, 30.0) && w2.CellAt(1, 6)->is_spilled);
    EXPECT(Near(*w2.CellAt(2, 6)->numeric_value, 35.0) && w2.CellAt(2, 6)->is_spilled);

    // Block B2 -> triggers #SPILL! on A1 without overwriting B2; clearing B2 restores the spill
    EXPECT(s2.EditCell(2, 2, "BLOCKER"));
    EXPECT(ActiveSheet(c2).CellAt(1, 1)->raw_value == "#SPILL!");
    EXPECT(ActiveSheet(c2).CellAt(2, 2)->DisplayText() == "BLOCKER");
    EXPECT(s2.EditCell(2, 2, ""));
    EXPECT(Near(*ActiveSheet(c2).CellAt(1, 1)->numeric_value, 10.0));
    EXPECT(Near(*ActiveSheet(c2).CellAt(2, 2)->numeric_value, 25.0) && ActiveSheet(c2).CellAt(2, 2)->is_spilled);

    // FILTER with inline comparison expression + SORT descending
    EXPECT(s2.EditCell(8, 1, "Alpha")); EXPECT(s2.EditCell(8, 2, "50"));
    EXPECT(s2.EditCell(9, 1, "Beta"));  EXPECT(s2.EditCell(9, 2, "200"));
    EXPECT(s2.EditCell(10, 1, "Gamma")); EXPECT(s2.EditCell(10, 2, "150"));
    EXPECT(s2.EditCell(8, 4, "=FILTER(A8:A10,B8:B10>100)"));
    EXPECT(ActiveSheet(c2).CellAt(8, 4)->DisplayText() == "Beta");
    EXPECT(ActiveSheet(c2).CellAt(9, 4) && ActiveSheet(c2).CellAt(9, 4)->DisplayText() == "Gamma");
    EXPECT(s2.EditCell(8, 6, "=SORT(B8:B10,1,-1)"));
    EXPECT(Near(*ActiveSheet(c2).CellAt(8, 6)->numeric_value, 200.0));
    EXPECT(Near(*ActiveSheet(c2).CellAt(9, 6)->numeric_value, 150.0));
    EXPECT(Near(*ActiveSheet(c2).CellAt(10, 6)->numeric_value, 50.0));

    // Incremental dirty-subgraph recalculation: only dependent chain A1->A2->A3 is evaluated, NOT unrelated Z1->Z2->Z3
    OfficeDocument inc = OfficeDocument::CreateWorkbook("IncDAG");
    auto& iws = inc.AsWorkbook()->sheets[0];
    iws.SetCellInput(1, 1, "5");
    iws.SetCellInput(2, 1, "=A1*2");
    iws.SetCellInput(3, 1, "=A2+1");
    iws.SetCellInput(1, 26, "100");
    iws.SetCellInput(2, 26, "=Z1*2");
    iws.SetCellInput(3, 26, "=Z2+1");
    iws.MutableCellAt(1, 1)->numeric_value = 20.0;
    iws.MutableCellAt(1, 1)->raw_value = "20";
    iws.MutableCellAt(1, 1)->formatted_value = "20";
    const std::size_t evaluated = iws.RecalculateCellDependents(1, 1, inc.AsWorkbook());
    EXPECT(evaluated == 2);
    EXPECT(Near(*iws.CellAt(2, 1)->numeric_value, 40.0));
    EXPECT(Near(*iws.CellAt(3, 1)->numeric_value, 41.0));
    EXPECT(Near(*iws.CellAt(3, 26)->numeric_value, 201.0));
  }
}

void TestCsvImportAndPasteSpecial() {
  // 1. UTF-8 BOM + RFC 4180 quoted multiline + escaped quotes + safe formula literal default
  const std::string csv_bom =
      "\xEF\xBB\xBF"
      "Region,Notes,Amount,Tag\r\n"
      "APAC,\"Line 1\nLine \"\"2\"\"\",12500,=SUM(C2:C2)\r\n"
      "EMEA,\"Paris, France\",8400,Active\r\n";
  auto parsed = OfficeDocument::OpenCsv(csv_bom, CsvImportOptions{.sheet_name = "Sales"});
  EXPECT(parsed.Succeeded() && parsed->AsWorkbook() != nullptr);
  if (parsed.Succeeded() && parsed->AsWorkbook()) {
    const auto& ws = parsed->AsWorkbook()->sheets[0];
    EXPECT(ws.name == "Sales");
    EXPECT(ws.CellAt(1, 1) && ws.CellAt(1, 1)->DisplayText() == "Region");
    EXPECT(ws.CellAt(2, 2) && ws.CellAt(2, 2)->DisplayText() == "Line 1\nLine \"2\"");
    EXPECT(ws.CellAt(2, 3) && ws.CellAt(2, 3)->numeric_value && Near(*ws.CellAt(2, 3)->numeric_value, 12500.0));
    EXPECT(ws.CellAt(2, 4) && ws.CellAt(2, 4)->formula.empty() && ws.CellAt(2, 4)->DisplayText() == "=SUM(C2:C2)");
    EXPECT(ws.CellAt(3, 2) && ws.CellAt(3, 2)->DisplayText() == "Paris, France");
  }

  // 2. Formula evaluation opt-in + TSV & semicolon auto-detection
  auto parsed_fml = OfficeDocument::OpenCsv("A;B;Total\n10;25;=A2+B2\n",
                                            CsvImportOptions{.interpret_formulas = true});
  EXPECT(parsed_fml.Succeeded() && parsed_fml->AsWorkbook() != nullptr);
  if (parsed_fml.Succeeded() && parsed_fml->AsWorkbook()) {
    const auto& ws = parsed_fml->AsWorkbook()->sheets[0];
    EXPECT(ws.CellAt(2, 3) && ws.CellAt(2, 3)->numeric_value && Near(*ws.CellAt(2, 3)->numeric_value, 35.0));
  }
  auto parsed_tsv = OfficeDocument::OpenCsv("Item\tQty\tPrice\nPen\t4\t2.5\n");
  EXPECT(parsed_tsv.Succeeded() && parsed_tsv->AsWorkbook() != nullptr);
  if (parsed_tsv.Succeeded() && parsed_tsv->AsWorkbook()) {
    const auto& ws = parsed_tsv->AsWorkbook()->sheets[0];
    EXPECT(ws.CellAt(2, 1) && ws.CellAt(2, 1)->DisplayText() == "Pen");
    EXPECT(ws.CellAt(2, 3) && ws.CellAt(2, 3)->numeric_value && Near(*ws.CellAt(2, 3)->numeric_value, 2.5));
  }

  // 3. Controller ImportCsv (replaces empty sheet, then adds a second sheet)
  OfficeController imp_ctrl(OfficeDocument::CreateWorkbook("ImportHost"));
  auto sh_idx0 = imp_ctrl.Spreadsheet().ImportCsv("K,V\nAlpha,10\n", CsvImportOptions{.sheet_name = "First"});
  EXPECT(sh_idx0.has_value() && *sh_idx0 == 0);
  EXPECT(imp_ctrl.Document()->AsWorkbook()->sheets.size() == 1);
  EXPECT(ActiveSheet(imp_ctrl).name == "First");
  auto sh_idx1 = imp_ctrl.Spreadsheet().ImportCsv("X,Y\n1,2\n", CsvImportOptions{.sheet_name = "Second"});
  EXPECT(sh_idx1.has_value() && *sh_idx1 == 1);
  EXPECT(imp_ctrl.Document()->AsWorkbook()->sheets.size() == 2);
  EXPECT(imp_ctrl.Undo() && imp_ctrl.Document()->AsWorkbook()->sheets.size() == 1);

  // 4. Paste Special: Values, Formulas (with relative/absolute ref shift), Formats (2D), Transpose
  OfficeController ctrl(OfficeDocument::CreateWorkbook("PasteSpecial"));
  auto s = ctrl.Spreadsheet();
  EXPECT(s.EditCell(1, 1, "10"));
  EXPECT(s.EditCell(1, 2, "=A1*2+$A$1"));
  EXPECT(s.EditCell(2, 1, "20"));
  EXPECT(s.EditCell(2, 2, "=A2*2+$A$1"));
  s.SelectCell(1, 1);
  EXPECT(s.ToggleActiveCellBold());
  EXPECT(s.SetActiveCellFillColor("D9E1F2"));
  s.SelectCell(2, 2);
  EXPECT(s.SetActiveCellTextColor("217346"));

  // Copy A1:B2
  s.SelectRange({{1, 1}, {2, 2}});
  const std::string copied_tsv = ctrl.CopySelectionText();
  EXPECT(!copied_tsv.empty());

  // 4a. Paste Values at D1 -> D1=10, E1=30 (no formula), D2=20, E2=50 (no formula)
  s.SelectCell(1, 4);
  EXPECT(s.PasteSpecial(copied_tsv, PasteMode::Values));
  EXPECT(ActiveSheet(ctrl).CellAt(1, 5) && ActiveSheet(ctrl).CellAt(1, 5)->formula.empty());
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(1, 5)->numeric_value, 30.0));
  EXPECT(ActiveSheet(ctrl).CellAt(2, 5) && ActiveSheet(ctrl).CellAt(2, 5)->formula.empty());
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(2, 5)->numeric_value, 50.0));

  // 4b. Paste Formulas at D4 -> shifts A1 -> D4, keeps $A$1!
  EXPECT(s.EditCell(4, 4, "100"));
  EXPECT(s.EditCell(5, 4, "200"));
  s.SelectCell(4, 4);
  EXPECT(s.PasteSpecial(copied_tsv, PasteMode::Formulas));
  EXPECT(ActiveSheet(ctrl).CellAt(4, 5) && ActiveSheet(ctrl).CellAt(4, 5)->formula == "D4*2+$A$1");
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(4, 5)->numeric_value, 30.0));
  EXPECT(s.EditCell(4, 4, "100"));
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(4, 5)->numeric_value, 210.0));

  // 4c. Paste Formats at G1:H2 preserves target values while transferring 2D styling
  EXPECT(s.EditCell(1, 7, "KeepMe"));
  EXPECT(s.EditCell(2, 8, "KeepMe2"));
  s.SelectCell(1, 7);
  EXPECT(s.PasteSpecial(copied_tsv, PasteMode::Format));
  EXPECT(ActiveSheet(ctrl).CellAt(1, 7)->DisplayText() == "KeepMe");
  EXPECT(ActiveSheet(ctrl).CellAt(1, 7)->bold && ActiveSheet(ctrl).CellAt(1, 7)->fill_rgb == "D9E1F2");
  EXPECT(ActiveSheet(ctrl).CellAt(2, 8)->DisplayText() == "KeepMe2");
  EXPECT(ActiveSheet(ctrl).CellAt(2, 8)->text_rgb == "217346");

  // 4d. Paste Transpose (internal 2x2 -> transposed 2x2 at A8)
  s.SelectCell(8, 1);
  EXPECT(s.PasteSpecial(copied_tsv, PasteMode::Transpose));
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(8, 1)->numeric_value, 10.0));
  EXPECT(ActiveSheet(ctrl).CellAt(8, 1)->bold && ActiveSheet(ctrl).CellAt(8, 1)->fill_rgb == "D9E1F2");
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(8, 2)->numeric_value, 20.0));
  EXPECT(!ActiveSheet(ctrl).CellAt(9, 1)->formula.empty());

  // 4e. Paste Transpose from external TSV (2x3 -> 3x2 at D8)
  s.SelectCell(8, 4);
  EXPECT(s.PasteSpecial("H1\tH2\tH3\n1\t2\t3", PasteMode::Transpose));
  EXPECT(ActiveSheet(ctrl).CellAt(8, 4)->DisplayText() == "H1");
  EXPECT(ActiveSheet(ctrl).CellAt(9, 4)->DisplayText() == "H2");
  EXPECT(ActiveSheet(ctrl).CellAt(10, 4)->DisplayText() == "H3");
  EXPECT(Near(*ActiveSheet(ctrl).CellAt(10, 5)->numeric_value, 3.0));
}

TEST_CASE("Rich cell edits survive replacement, conversion and clearing", "[spreadsheet][rich_cell]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto sheet = ctrl.Spreadsheet();
  REQUIRE(sheet.EditCell(1, 2, "=LEN(A1)"));
  REQUIRE(sheet.SetActiveCellRichRuns({{.text = "Alpha", .bold = true}, {.text = "Beta", .italic = true}}));
  REQUIRE(sheet.SetActiveCellFillColor("AABBCC"));
  REQUIRE(sheet.SetActiveCellComment("Editor", "Keep this comment"));
  auto cell = [&]() -> const OfficeCell& { return *ActiveSheet(ctrl).CellAt(1, 1); };
  CHECK(ActiveSheet(ctrl).CellAt(1, 2)->numeric_value == 9);
  REQUIRE(sheet.CommitFormulaBar("AlphaNew"));
  CHECK(cell().raw_value == "AlphaNew");
  REQUIRE(cell().rich_runs.size() == 2);
  CHECK(cell().rich_runs.front().bold);
  CHECK(cell().rich_runs.back().text == "New");
  CHECK(cell().rich_runs.back().italic);
  CHECK(ActiveSheet(ctrl).CellAt(1, 2)->numeric_value == 8);
  REQUIRE(ctrl.Undo());
  CHECK(cell().rich_runs.back().text == "Beta");
  REQUIRE(ctrl.Redo());
  CHECK(cell().rich_runs.back().text == "New");

  for (const auto& input : {"42", "TRUE", "=6*7"}) {
    REQUIRE(sheet.EditCell(1, 1, input));
    CHECK(cell().rich_runs.empty());
    CHECK(cell().FormulaBarText() == input);
    CHECK(cell().fill_rgb == "AABBCC");
    CHECK(cell().comment == "Keep this comment");
    REQUIRE(ctrl.Undo());
  }
  REQUIRE(sheet.ClearActiveCell());
  CHECK(cell().type == CellValueType::Empty);
  CHECK(cell().rich_runs.empty());
  CHECK(cell().raw_value.empty());
  CHECK(cell().formatted_value.empty());
  CHECK(cell().fill_rgb == "AABBCC");
  CHECK(cell().comment == "Keep this comment");
  auto saved = ctrl.SaveToBytes();
  REQUIRE(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  REQUIRE(reopened.Succeeded());
  const auto* blank = reopened->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(blank);
  CHECK(blank->DisplayText().empty());
  CHECK(blank->fill_rgb == "AABBCC");
  CHECK(blank->comment == "Keep this comment");
  CHECK(blank->rich_runs.empty());
}

TEST_CASE("Workbook clipboard preserves rich text only for content copies", "[spreadsheet][rich_cell]") {
  OfficeController source(OfficeDocument::CreateWorkbook());
  const auto sheet = source.Spreadsheet();
  REQUIRE(sheet.SetActiveCellRichRuns({{.text = "Alpha", .bold = true}, {.text = "\nBeta", .italic = true}}));
  REQUIRE(sheet.SetActiveCellFillColor("112233"));
  sheet.SelectCell(1, 2);
  REQUIRE(sheet.SetActiveCellRichRuns({{.text = "=literal", .underline = true}}));
  sheet.SelectRange({{1, 1}, {1, 2}});
  const auto text = source.CopySelectionText();
  CHECK(source.HasRichClipboard());
  auto target = source.CreateSession();
  target.Load(OfficeDocument::CreateWorkbook());
  const auto grid = target.Spreadsheet();
  REQUIRE(target.PasteRichAtSelection(text));
  auto at = [&](std::uint32_t row, std::uint32_t col) -> const OfficeCell& {
    return *ActiveSheet(target).CellAt(row, col);
  };
  CHECK(at(1, 1).rich_runs == ActiveSheet(source).CellAt(1, 1)->rich_runs);
  CHECK(at(1, 1).fill_rgb == "112233");
  CHECK(at(1, 2).type == CellValueType::String);
  CHECK(at(1, 2).raw_value == "=literal");
  CHECK(target.UndoCount() == 1);
  REQUIRE(target.Undo());
  CHECK(ActiveSheet(target).rows.empty());
  REQUIRE(target.Redo());
  grid.SelectCell(3, 1);
  REQUIRE(grid.PasteSpecial(text, PasteMode::Transpose));
  REQUIRE(at(3, 1).rich_runs.size() == 2);
  CHECK(at(3, 1).rich_runs[1].italic);
  REQUIRE(at(4, 1).rich_runs.size() == 1);
  CHECK(at(4, 1).rich_runs.front().underline);
  grid.SelectCell(1, 1);
  REQUIRE(grid.SetActiveCellFillColor("AABBCC"));
  REQUIRE(grid.PasteSpecial(text, PasteMode::Values));
  CHECK(at(1, 1).raw_value == "Alpha\nBeta");
  CHECK(at(1, 1).rich_runs.empty());
  CHECK(at(1, 1).fill_rgb == "AABBCC");
  CHECK(at(1, 2).rich_runs.empty());
  CHECK(at(1, 2).formula.empty());
  CHECK(at(1, 2).raw_value == "=literal");
  grid.SelectCell(3, 1);
  REQUIRE(grid.PasteSpecial(text, PasteMode::Format));
  CHECK(at(3, 1).rich_runs.size() == 2);
  grid.SelectCell(3, 1);
  REQUIRE(target.PasteRichAtSelection("external"));
  CHECK(at(3, 1).raw_value == "external");
  CHECK(at(3, 1).rich_runs.empty());
  grid.SelectCell(4, 1);
  REQUIRE(target.PasteRichAtSelection("plain", true));
  CHECK(at(4, 1).rich_runs.empty());
  CHECK(at(4, 1).raw_value == "plain");
}

TEST_CASE("A protected paste leaves the entire rich range unchanged", "[spreadsheet][rich_cell]") {
  auto book = OfficeDocument::CreateWorkbook();
  auto& sheet = book.AsWorkbook()->sheets.front();
  REQUIRE(sheet.SetCellInput(1, 1, "first"));
  REQUIRE(sheet.SetCellInput(1, 2, "second"));
  REQUIRE(sheet.SetCellInput(2, 1, "target"));
  sheet.MutableCellAt(1, 1)->rich_runs = {{.text = "first", .bold = true}};
  sheet.MutableCellAt(2, 1)->locked = false;
  sheet.protection.enabled = true;
  OfficeController ctrl(std::move(book));
  const auto grid = ctrl.Spreadsheet();
  grid.SelectRange({{1, 1}, {1, 2}});
  const auto copied = ctrl.CopySelectionText();
  grid.SelectCell(2, 1);
  CHECK_FALSE(ctrl.PasteRichAtSelection(copied));
  CHECK_FALSE(grid.PasteSpecial(copied, PasteMode::Values));
  CHECK_FALSE(grid.PasteSpecial("a\nb", PasteMode::Transpose));
  CHECK(ActiveSheet(ctrl).CellAt(2, 1)->raw_value == "target");
  CHECK_FALSE(ctrl.CanUndo());
  CHECK_FALSE(ctrl.IsDirty());
}

TEST_CASE("Search replaces each rich cell match with the corresponding style", "[spreadsheet][rich_cell]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto sheet = ctrl.Spreadsheet();
  REQUIRE(sheet.SetActiveCellRichRuns({{.text = "cat", .bold = true}, {.text = "\u4e2d", .underline = true},
                                       {.text = "cat", .italic = true}}));
  auto cell = [&]() -> const OfficeCell& { return *ActiveSheet(ctrl).CellAt(1, 1); };
  ctrl.SetSearchQuery("cat");
  REQUIRE(ctrl.ReplaceCurrentSearchMatch("kitten"));
  CHECK(cell().raw_value == "kitten\u4e2dcat");
  REQUIRE(cell().rich_runs.size() == 3);
  CHECK(cell().rich_runs.front().bold);
  CHECK(cell().rich_runs.back().text == "cat");
  REQUIRE(ctrl.Undo());
  REQUIRE(ctrl.ReplaceAll("cat", "dog") == 2);
  CHECK(cell().raw_value == "dog\u4e2ddog");
  REQUIRE(cell().rich_runs.size() == 3);
  CHECK(cell().rich_runs.front().bold);
  CHECK(cell().rich_runs[1].underline);
  CHECK(cell().rich_runs.back().italic);
  REQUIRE(ctrl.ReplaceAll("g\u4e2dd", "X") == 1);
  CHECK(cell().raw_value == "doXog");
  REQUIRE(cell().rich_runs.size() == 2);
  CHECK(cell().rich_runs.front().text == "doX");
  CHECK(cell().rich_runs.back().text == "og");
  const auto bytes = ctrl.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  const auto* saved = reopened->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(saved);
  CHECK(saved->raw_value == "doXog");
  REQUIRE(saved->rich_runs.size() == 2);
  CHECK(saved->rich_runs[0].bold);
  CHECK(saved->rich_runs[1].italic);
  REQUIRE(ctrl.ReplaceAll("doXog", "100") == 1);
  CHECK(cell().rich_runs.empty());
  CHECK(cell().numeric_value == 100);
}

TEST_CASE("Filling and merging cells carries the source character styles", "[spreadsheet][rich_cell]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto sheet = ctrl.Spreadsheet();
  REQUIRE(sheet.SetActiveCellRichRuns({{.text = "Item ", .bold = true}, {.text = "1", .italic = true}}));
  REQUIRE(sheet.AutoFill("A1", "A1:A2"));
  REQUIRE(sheet.AutoFill("A1", "A1:B1"));
  for (const auto pos : {CellPosition{2, 1}, CellPosition{1, 2}}) {
    const auto* cell = ActiveSheet(ctrl).CellAt(pos.row, pos.col);
    REQUIRE(cell);
    CHECK(cell->raw_value == "Item 2");
    REQUIRE(cell->rich_runs.size() == 2);
    CHECK(cell->rich_runs.front().bold);
    CHECK(cell->rich_runs.back().text == "2");
    CHECK(cell->rich_runs.back().italic);
  }
  REQUIRE(sheet.ClearActiveCell());
  sheet.SelectRange({{1, 1}, {2, 1}});
  REQUIRE(sheet.ToggleMergeAndCenterSelection());
  const auto* anchor = ActiveSheet(ctrl).CellAt(1, 1);
  REQUIRE(anchor);
  CHECK(anchor->raw_value == "Item 2");
  REQUIRE(anchor->rich_runs.size() == 2);
  CHECK(anchor->rich_runs[1].italic);
}

TEST_CASE("Direct worksheet writes cannot serialize obsolete rich text", "[spreadsheet][rich_cell]") {
  auto doc = OfficeDocument::CreateWorkbook();
  auto& sheet = doc.AsWorkbook()->sheets.front();
  REQUIRE(sheet.SetCellInput(1, 1, "old"));
  sheet.MutableCellAt(1, 1)->rich_runs = {{.text = "old", .bold = true}};
  REQUIRE(sheet.SetCellInput(1, 1, "new"));
  CHECK(sheet.CellAt(1, 1)->rich_runs.empty());
  sheet.MutableCellAt(1, 1)->rich_runs = {{.text = "stale", .bold = true}};
  const auto bytes = doc.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  const auto* saved = reopened->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(saved);
  CHECK(saved->raw_value == "new");
  CHECK(saved->rich_runs.empty());
}

void TestCellRichRunsRotationIndentShrinkAndBorderStyles() {
  OfficeController ctrl(OfficeDocument::CreateWorkbook("RichCellStyles"));
  auto s = ctrl.Spreadsheet();

  // 1. Per-cell multi-style rich-text runs
  s.SelectCell(1, 1);
  EXPECT(s.SetActiveCellRichRuns({
      OfficeRun{.text = "Total: ", .bold = true, .color_rgb = "1B5E20"},
      OfficeRun{.text = "$12,500", .italic = true, .underline = true, .font_family = "Consolas", .font_size_pt = 13.0, .color_rgb = "B91C1C"},
  }));
  EXPECT(ActiveSheet(ctrl).CellAt(1, 1)->DisplayText() == "Total: $12,500");
  EXPECT(ActiveSheet(ctrl).CellAt(1, 1)->rich_runs.size() == 2);

  // 2. Text rotation (45, -45, 255 vertical), indent (0..15), shrink_to_fit
  EXPECT(s.EditCell(1, 2, "Quarter Header"));
  s.SelectCell(1, 2);
  EXPECT(s.SetActiveCellTextRotation(45));
  EXPECT(s.SetActiveCellIndent(3));
  EXPECT(s.AdjustActiveCellIndent(-1));
  EXPECT(s.ToggleActiveCellShrinkToFit());

  EXPECT(s.EditCell(1, 3, "Clockwise"));
  s.SelectCell(1, 3);
  EXPECT(s.SetActiveCellTextRotation(-60));

  EXPECT(s.EditCell(1, 4, "Vertical"));
  s.SelectCell(1, 4);
  EXPECT(s.SetActiveCellTextRotation(255));

  // 3. Multi-style borders (Double bottom, Thick outer, Dashed + Diagonal)
  EXPECT(s.EditCell(2, 1, "Accounting Total"));
  s.SelectCell(2, 1);
  EXPECT(s.SetBorderStyle(CellBorderPreset::Bottom, CellBorderStyle::Double, "111827"));

  EXPECT(s.EditCell(2, 2, "Corner Header"));
  s.SelectCell(2, 2);
  EXPECT(s.SetBorderStyle(CellBorderPreset::All, CellBorderStyle::Dashed, "2563EB"));
  EXPECT(s.SetDiagonalBorders(CellBorderStyle::Thick, CellBorderStyle::Thin, "DC2626"));

  // Full XLSX OOXML round-trip verification!
  auto saved = ctrl.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto opened = OfficeDocument::Open(saved.Value());
  EXPECT(opened.Succeeded() && opened->AsWorkbook() != nullptr);
  if (opened.Succeeded() && opened->AsWorkbook()) {
    const auto& ws = opened->AsWorkbook()->sheets[0];
    const auto* c11 = ws.CellAt(1, 1);
    EXPECT(c11 != nullptr && c11->DisplayText() == "Total: $12,500");
    EXPECT(c11 != nullptr && c11->rich_runs.size() == 2);
    if (c11 && c11->rich_runs.size() == 2) {
      EXPECT(c11->rich_runs[0].bold && c11->rich_runs[0].color_rgb == "1B5E20");
      EXPECT(c11->rich_runs[1].italic && c11->rich_runs[1].underline &&
             c11->rich_runs[1].font_family == "Consolas" && c11->rich_runs[1].color_rgb == "B91C1C");
    }
    const auto* c12 = ws.CellAt(1, 2);
    EXPECT(c12 && c12->text_rotation_deg == 45 && c12->indent_level == 2 && c12->shrink_to_fit);
    const auto* c13 = ws.CellAt(1, 3);
    EXPECT(c13 && c13->text_rotation_deg == -60);
    const auto* c14 = ws.CellAt(1, 4);
    EXPECT(c14 && c14->text_rotation_deg == 255);

    const auto* c21 = ws.CellAt(2, 1);
    EXPECT(c21 && c21->EffectiveBorderBottom() == CellBorderStyle::Double && c21->border_rgb == "111827");
    const auto* c22 = ws.CellAt(2, 2);
    EXPECT(c22 && c22->EffectiveBorderTop() == CellBorderStyle::Dashed &&
           c22->border_diag_down_style == CellBorderStyle::Thick &&
           c22->border_diag_up_style == CellBorderStyle::Thick);
  }
}

void TestOutlinesProtectionSparklinesAndPrintTitles() {
  std::printf("Running TestOutlinesProtectionSparklinesAndPrintTitles...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("Q4Plan");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  // Populate data rows so Sparklines & Print Titles operate on real values
  EXPECT(sh.EditCell(1, 1, "Region"));
  EXPECT(sh.EditCell(1, 2, "Q1"));
  EXPECT(sh.EditCell(1, 3, "Q2"));
  EXPECT(sh.EditCell(1, 4, "Q3"));
  EXPECT(sh.EditCell(1, 5, "Q4"));
  EXPECT(sh.EditCell(2, 1, "North"));
  EXPECT(sh.EditCell(2, 2, "10"));
  EXPECT(sh.EditCell(2, 3, "25"));
  EXPECT(sh.EditCell(2, 4, "-5"));
  EXPECT(sh.EditCell(2, 5, "40"));

  // 1. Row & Column Outline grouping + collapse/expand
  EXPECT(sh.GroupRows(2, 4));
  EXPECT(sh.GroupRows(3, 4));
  EXPECT(sh.ToggleRowGroupCollapsed(3, 4));
  EXPECT(sh.GroupColumns(2, 4));
  EXPECT(sh.ToggleColGroupCollapsed(2, 4));
  {
    const auto& ws = ctrl.Document()->AsWorkbook()->sheets[0];
    bool found_r3 = false;
    for (const auto& r : ws.rows) {
      if (r.row_index == 3) {
        found_r3 = true;
        EXPECT(r.outline_level == 2 && r.collapsed && r.hidden);
      }
    }
    EXPECT(found_r3);
    EXPECT(ws.col_outline_levels.at(2) == 1);
    EXPECT(ws.col_collapsed.at(2));
  }
  EXPECT(sh.UngroupRows(3, 4));
  EXPECT(sh.ToggleColGroupCollapsed(2, 4)); // expand cols back

  // 2. Worksheet Protection + Unlocked cell override + password verification
  sh.SelectCell(2, 2);
  EXPECT(sh.SetActiveCellLocked(false, true)); // B2 unlocked, formula hidden
  EXPECT(sh.ProtectActiveSheet("secret123", true, true));
  EXPECT(sh.IsActiveSheetProtected());
  EXPECT(!sh.EditCell(1, 1, "Blocked")); // locked cell rejected
  EXPECT(sh.EditCell(2, 2, "12"));       // unlocked cell allowed!
  EXPECT(!sh.UnprotectActiveSheet("wrong"));
  EXPECT(sh.IsActiveSheetProtected());

  // 3. In-cell Sparklines (Line, Column, WinLoss)
  EXPECT(sh.AddSparkline(SparklineKind::Line, "B2:E2", "F2", "2563EB"));
  EXPECT(sh.AddSparkline(SparklineKind::Column, "B2:E2", "G2", "10B981"));
  EXPECT(sh.AddSparkline(SparklineKind::WinLoss, "B2:E2", "H2", "F59E0B"));

  // 4. Repeating Print Titles (_xlnm.Print_Titles)
  EXPECT(sh.SetPrintTitles("1:1", "A:A"));

  // 5. Full OOXML round-trip verification
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  auto wb_xml = pkg->ReadPart("xl/workbook.xml");
  EXPECT(wb_xml.Succeeded());
  const std::string wb_str(reinterpret_cast<const char*>(wb_xml->data()), wb_xml->size());
  EXPECT(wb_str.find("_xlnm.Print_Titles") != std::string::npos);

  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rws = reopened->AsWorkbook()->sheets[0];
  EXPECT(rws.protection.enabled);
  EXPECT(!rws.protection.password_hash.empty());
  EXPECT(rws.protection.allow_sort && rws.protection.allow_filter);
  const auto* rb2 = rws.CellAt(2, 2);
  EXPECT(rb2 != nullptr && !rb2->locked && rb2->formula_hidden);
  EXPECT(rws.sparklines.size() == 3);
  EXPECT(rws.sparklines[0].kind == SparklineKind::Line && rws.sparklines[0].target_cell == "F2");
  EXPECT(rws.sparklines[1].kind == SparklineKind::Column && rws.sparklines[1].target_cell == "G2");
  EXPECT(rws.sparklines[2].kind == SparklineKind::WinLoss && rws.sparklines[2].target_cell == "H2");
  EXPECT(rws.print_title_rows == "1:1" && rws.print_title_cols == "A:A");
  EXPECT(rws.col_outline_levels.at(2) == 1);

  // Unlock with correct password
  EXPECT(sh.UnprotectActiveSheet("secret123"));
  EXPECT(!sh.IsActiveSheetProtected());
  EXPECT(sh.EditCell(1, 1, "RegionUpdated"));
  EXPECT(sh.ClearSparklines());

  // 6. Export multi-page PDF with Print Titles
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 500);
}

void TestIconSetsFormulaCfValidationTracerAndPageBreakPreview() {
  std::printf("Running TestIconSetsFormulaCfValidationTracerAndPageBreakPreview...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("AuditSheet");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  EXPECT(sh.EditCell(1, 1, "10"));
  EXPECT(sh.EditCell(2, 1, "50"));
  EXPECT(sh.EditCell(3, 1, "90"));
  EXPECT(sh.EditCell(4, 1, "=SUM(A1:A3)"));
  EXPECT(sh.EditCell(5, 1, "=A4*2"));

  // 1. IconSet + Formula conditional formatting rules
  sh.SelectRange(CellRange{{1, 1}, {3, 1}});
  EXPECT(sh.AddConditionalFormatRule(ConditionalRuleKind::IconSet));
  EXPECT(sh.AddFormulaConditionalRule("=A1>40", "DCFCE7", "166534", true));

  // 2. Full Data Validation kinds (WholeNumber, Decimal, Date, TextLength, CustomFormula)
  {
    DataValidationRule dv_whole;
    dv_whole.start_row = dv_whole.end_row = 1;
    dv_whole.start_col = dv_whole.end_col = 2;
    dv_whole.kind = ValidationKind::WholeNumber;
    dv_whole.op = ValidationOperator::Between;
    dv_whole.formula1 = "1";
    dv_whole.formula2 = "100";
    dv_whole.input_title = "Quantity";
    dv_whole.input_prompt = "Enter 1..100";
    dv_whole.error_title = "Invalid Qty";
    dv_whole.error_message = "Must be an integer in [1, 100]";
    EXPECT(sh.SetDataValidationRule(dv_whole));
    EXPECT(sh.ValidateCellValue(1, 2, "42"));
    EXPECT(!sh.ValidateCellValue(1, 2, "42.5"));
    EXPECT(!sh.ValidateCellValue(1, 2, "105"));

    DataValidationRule dv_date;
    dv_date.start_row = dv_date.end_row = 2;
    dv_date.start_col = dv_date.end_col = 2;
    dv_date.kind = ValidationKind::Date;
    dv_date.op = ValidationOperator::GreaterOrEqual;
    dv_date.formula1 = "2026-01-01";
    EXPECT(sh.SetDataValidationRule(dv_date));
    EXPECT(sh.ValidateCellValue(2, 2, "2026-06-15"));
    EXPECT(!sh.ValidateCellValue(2, 2, "2025-12-31"));

    DataValidationRule dv_len;
    dv_len.start_row = dv_len.end_row = 3;
    dv_len.start_col = dv_len.end_col = 2;
    dv_len.kind = ValidationKind::TextLength;
    dv_len.op = ValidationOperator::LessOrEqual;
    dv_len.formula1 = "5";
    EXPECT(sh.SetDataValidationRule(dv_len));
    EXPECT(sh.ValidateCellValue(3, 2, "ABCDE"));
    EXPECT(!sh.ValidateCellValue(3, 2, "ABCDEF"));

    DataValidationRule dv_custom;
    dv_custom.start_row = dv_custom.end_row = 4;
    dv_custom.start_col = dv_custom.end_col = 2;
    dv_custom.kind = ValidationKind::CustomFormula;
    dv_custom.formula1 = "=B4>A1";
    EXPECT(sh.SetDataValidationRule(dv_custom));
    EXPECT(sh.ValidateCellValue(4, 2, "25"));
    EXPECT(!sh.ValidateCellValue(4, 2, "5"));
  }

  // 3. Formula Precedents & Dependents Tracing + UI toggle state
  const auto prec_a4 = sh.TraceFormulaPrecedents(4, 1);
  EXPECT(prec_a4.size() == 3);
  EXPECT(prec_a4[0].row == 1 && prec_a4[0].col == 1);
  EXPECT(prec_a4[2].row == 3 && prec_a4[2].col == 1);
  const auto dep_a4 = sh.TraceFormulaDependents(4, 1);
  EXPECT(dep_a4.size() == 1 && dep_a4[0].row == 5 && dep_a4[0].col == 1);
  const auto dep_a2 = sh.TraceFormulaDependents(2, 1);
  EXPECT(dep_a2.size() == 1 && dep_a2[0].row == 4 && dep_a2[0].col == 1);

  sh.SetFormulaTraceCell(4, 1);
  EXPECT(sh.FormulaTraceCell().has_value() && sh.FormulaTraceCell()->row == 4 && sh.FormulaTraceCell()->col == 1);
  sh.ClearFormulaTrace();
  EXPECT(!sh.FormulaTraceCell().has_value());

  // 4. Page Break Preview toggle
  EXPECT(!sh.PageBreakPreviewMode());
  sh.SetPageBreakPreviewMode(true);
  EXPECT(sh.PageBreakPreviewMode());

  // 5. Full OOXML round-trip of IconSet, Formula CF, and all DataValidation types + prompts/errors
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rws = reopened->AsWorkbook()->sheets[0];
  EXPECT(rws.conditional_rules.size() == 2);
  EXPECT(rws.conditional_rules[0].kind == ConditionalRuleKind::IconSet);
  EXPECT(rws.conditional_rules[1].kind == ConditionalRuleKind::Formula);
  EXPECT(rws.conditional_rules[1].formula_expr == "=A1>40");
  EXPECT(rws.validations.size() == 4);
  EXPECT(rws.validations[0].kind == ValidationKind::WholeNumber && rws.validations[0].op == ValidationOperator::Between &&
         rws.validations[0].input_title == "Quantity" && rws.validations[0].error_title == "Invalid Qty");
  EXPECT(rws.validations[1].kind == ValidationKind::Date && rws.validations[1].op == ValidationOperator::GreaterOrEqual);
  EXPECT(rws.validations[2].kind == ValidationKind::TextLength && rws.validations[2].op == ValidationOperator::LessOrEqual);
  EXPECT(rws.validations[3].kind == ValidationKind::CustomFormula && rws.validations[3].formula1 == "=B4>A1");
}

void TestPivotTableEngineSlicerFilterAndRoundTrip() {
  std::printf("Running TestPivotTableEngineSlicerFilterAndRoundTrip...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("SalesData");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  // Source table A1:E7
  const char* headers[5] = {"Region", "Product", "Quarter", "Revenue", "Units"};
  for (std::uint32_t c = 0; c < 5; ++c) EXPECT(sh.EditCell(1, c + 1, headers[c]));
  const char* rows[6][5] = {
      {"East", "Pro", "Q1", "100", "2"},
      {"East", "Basic", "Q1", "40", "4"},
      {"East", "Pro", "Q2", "150", "3"},
      {"West", "Pro", "Q1", "200", "5"},
      {"West", "Basic", "Q2", "60", "6"},
      {"West", "Pro", "Q2", "300", "10"},
  };
  for (std::uint32_t r = 0; r < 6; ++r) {
    for (std::uint32_t c = 0; c < 5; ++c) {
      EXPECT(sh.EditCell(r + 2, c + 1, rows[r][c]));
    }
  }

  // Create PivotTable on a dedicated sheet: rows=Region, cols=Quarter, values=Sum(Revenue)
  PivotTable spec;
  spec.name = "RegionalSales";
  spec.source_sheet_index = 0;
  spec.source_range = "A1:E7";
  spec.target_row = 1;
  spec.target_col = 1;
  spec.row_fields = {"Region"};
  spec.col_fields = {"Quarter"};
  spec.value_fields = {PivotValueField{.field_name = "Revenue", .aggregation = PivotAggregation::Sum}};
  spec.show_grand_totals = true;

  auto pidx = sh.CreatePivotTable(spec, true);
  EXPECT(pidx.has_value() && *pidx == 0);
  EXPECT(sh.ActiveSheetIndex() == 1);
  {
    const auto& pws = ctrl.Document()->AsWorkbook()->sheets[1];
    // Headers: Region | Q1 - Sum of Revenue | Q2 - Sum of Revenue | Grand Total - Sum of Revenue
    // Rows: East (140, 150, 290), West (200, 360, 560), Grand Total (340, 510, 850)
    EXPECT(pws.CellAt(2, 1) && pws.CellAt(2, 1)->DisplayText() == "East");
    EXPECT(pws.CellAt(2, 2) && Near(pws.CellAt(2, 2)->numeric_value.value_or(0.0), 140.0));
    EXPECT(pws.CellAt(2, 3) && Near(pws.CellAt(2, 3)->numeric_value.value_or(0.0), 150.0));
    EXPECT(pws.CellAt(2, 4) && Near(pws.CellAt(2, 4)->numeric_value.value_or(0.0), 290.0));
    EXPECT(pws.CellAt(3, 1) && pws.CellAt(3, 1)->DisplayText() == "West");
    EXPECT(pws.CellAt(3, 4) && Near(pws.CellAt(3, 4)->numeric_value.value_or(0.0), 560.0));
    EXPECT(pws.CellAt(4, 1) && pws.CellAt(4, 1)->DisplayText() == "Grand Total");
    EXPECT(pws.CellAt(4, 4) && Near(pws.CellAt(4, 4)->numeric_value.value_or(0.0), 850.0));
  }

  // Apply Slicer filter Product = {"Pro"} -> East Q1=100, Q2=150 (250); West Q1=200, Q2=300 (500); Total=750
  EXPECT(sh.SetPivotSlicerFilter(0, "Product", {"Pro"}));
  {
    const auto& pws = ctrl.Document()->AsWorkbook()->sheets[1];
    EXPECT(pws.CellAt(2, 2) && Near(pws.CellAt(2, 2)->numeric_value.value_or(0.0), 100.0));
    EXPECT(pws.CellAt(4, 4) && Near(pws.CellAt(4, 4)->numeric_value.value_or(0.0), 750.0));
  }

  // Edit source sheet cell D2 (100 -> 150) and RefreshAllPivotTables() -> Grand Total becomes 800
  sh.SetActiveSheet(0);
  EXPECT(sh.EditCell(2, 4, "150"));
  EXPECT(sh.RefreshAllPivotTables() == 1);
  sh.SetActiveSheet(1);
  {
    const auto& pws = ctrl.Document()->AsWorkbook()->sheets[1];
    EXPECT(pws.CellAt(4, 4) && Near(pws.CellAt(4, 4)->numeric_value.value_or(0.0), 800.0));
  }

  // Round-trip save & reopen
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rpws = reopened->AsWorkbook()->sheets[1];
  EXPECT(rpws.pivot_tables.size() == 1);
  EXPECT(rpws.pivot_tables[0].name == "RegionalSales");
  EXPECT(rpws.pivot_tables[0].filter_selections.at("Product").size() == 1);
  EXPECT(rpws.pivot_tables[0].filter_selections.at("Product")[0] == "Pro");
  EXPECT(rpws.CellAt(4, 4) && Near(rpws.CellAt(4, 4)->numeric_value.value_or(0.0), 800.0));

  // Delete PivotTable clears output & metadata
  EXPECT(sh.DeletePivotTable(0));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables.empty());
}

void TestSpreadsheetSafetyFormulasSortAndPivotRegressions() {
  std::printf("Running TestSpreadsheetSafetyFormulasSortAndPivotRegressions...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("SafetyBook");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  // 1. Mixed numeric + text + empty sort (previously violated strict weak ordering)
  EXPECT(sh.EditCell(1, 1, "Key"));
  EXPECT(sh.EditCell(2, 1, "10"));
  EXPECT(sh.EditCell(3, 1, "2text"));
  EXPECT(sh.EditCell(4, 1, "3"));
  EXPECT(sh.EditCell(5, 1, ""));
  EXPECT(sh.EditCell(6, 1, "100"));
  EXPECT(sh.EditCell(7, 1, "alpha"));
  sh.SelectCell(2, 1);
  EXPECT(sh.SortActiveSheetByColumn(true));
  EXPECT(sh.SortActiveSheetByColumn(false));
  EXPECT(sh.SortActiveSheetMultiColumn(1, true, 2, false));

  // 2. Dynamic =SORT() on mixed types + recursion / OOM / O(1) NETWORKDAYS formula guards
  EXPECT(sh.EditCell(1, 3, "=SORT(A2:A7)"));
  const auto* ws = &ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws->CellAt(1, 3) && ws->CellAt(1, 3)->type != CellValueType::Error);

  const std::string deep_parens = "=" + std::string(80, '(') + "1" + std::string(80, ')');
  EXPECT(sh.EditCell(1, 5, deep_parens));
  ws = &ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws->CellAt(1, 5) && ws->CellAt(1, 5)->raw_value == "#VALUE!");

  const std::string deep_unary = "=" + std::string(80, '-') + "1";
  EXPECT(sh.EditCell(2, 5, deep_unary));
  ws = &ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws->CellAt(2, 5) && ws->CellAt(2, 5)->raw_value == "#VALUE!");

  EXPECT(sh.EditCell(3, 5, "=COUNTBLANK(A1:Z100000)"));
  EXPECT(sh.EditCell(4, 5, "=REPT(\"ABCDEF\",100000)"));
  EXPECT(sh.EditCell(5, 5, "=NETWORKDAYS(1,500000)"));
  ws = &ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws->CellAt(3, 5) && ws->CellAt(3, 5)->raw_value == "#VALUE!");
  EXPECT(ws->CellAt(4, 5) && ws->CellAt(4, 5)->raw_value == "#VALUE!");
  EXPECT(ws->CellAt(5, 5) && ws->CellAt(5, 5)->numeric_value.has_value() && *ws->CellAt(5, 5)->numeric_value > 350000.0);

  // 3. HideActiveRow preserves sorted ws.rows invariant for CellAt binary search
  EXPECT(sh.EditCell(20, 1, "Row20"));
  sh.SelectCell(12, 1);
  EXPECT(sh.HideActiveRow());
  ws = &ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws->CellAt(20, 1) && ws->CellAt(20, 1)->DisplayText() == "Row20");

  // 4. Failed CreatePivotTable with on_new_sheet must not leave active_sheet out of bounds
  PivotTable bad_pt;
  bad_pt.source_range = "InvalidRange";
  bad_pt.value_fields = {PivotValueField{.field_name = "Sales", .aggregation = PivotAggregation::Sum}};
  EXPECT(!sh.CreatePivotTable(bad_pt, true).has_value());
  EXPECT(sh.ActiveSheetIndex() < ctrl.Document()->AsWorkbook()->sheets.size());

  // 5. SelectCell clears stale formula draft when formula pick is inactive
  sh.SetFormulaEditingDraft(false, "=SUM(A1");
  sh.SelectCell(3, 3);
  EXPECT(sh.ActiveFormulaDraft().empty());

  // 6. Huge selection copy stays bounded (no OOM)
  sh.SelectRange({{1, 1}, {50000, 20}});
  const std::string tsv = ctrl.CopySelectionText();
  EXPECT(!tsv.empty() && tsv.size() < 200'000);
}

void TestModernExcelFunctionsLetAndTextSplitBeforeAfter() {
  std::printf("Running TestModernExcelFunctionsLetAndTextSplitBeforeAfter...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("ModernFn");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  // Source data for LET + range + UTF-8 text tests
  EXPECT(sh.EditCell(1, 1, "10"));
  EXPECT(sh.EditCell(2, 1, "20"));
  EXPECT(sh.EditCell(3, 1, "30"));
  EXPECT(sh.EditCell(4, 1, "40"));
  EXPECT(sh.EditCell(5, 1, "华东-上海-浦东新区"));
  EXPECT(sh.EditCell(6, 1, "Alpha::Beta::Gamma"));

  // 1. LET: chained variables, nested shadowing, range binding, IFERROR on bound error, invalid names
  EXPECT(sh.EditCell(1, 2, "=LET(x, 5, y, x * 3, x + y)"));
  EXPECT(sh.EditCell(2, 2, "=LET(x, 10, LET(x, 4, x * 2) + x)"));
  EXPECT(sh.EditCell(3, 2, "=LET(rng, A1:A4, SUM(rng) + AVERAGE(rng))"));
  EXPECT(sh.EditCell(4, 2, "=LET(bad, 1/0, IFERROR(bad, 99))"));
  EXPECT(sh.EditCell(5, 2, "=LET(A1, 5, A1)"));
  EXPECT(sh.EditCell(6, 2, "=LET(x, 5)"));
  EXPECT(sh.EditCell(7, 2, "=_xlfn.LET(a, 7, a * 6)"));

  {
    const auto& ws = ctrl.Document()->AsWorkbook()->sheets[0];
    EXPECT(ws.CellAt(1, 2) && Near(ws.CellAt(1, 2)->numeric_value.value_or(0.0), 20.0));
    EXPECT(ws.CellAt(2, 2) && Near(ws.CellAt(2, 2)->numeric_value.value_or(0.0), 18.0));
    EXPECT(ws.CellAt(3, 2) && Near(ws.CellAt(3, 2)->numeric_value.value_or(0.0), 125.0));
    EXPECT(ws.CellAt(4, 2) && Near(ws.CellAt(4, 2)->numeric_value.value_or(0.0), 99.0));
    EXPECT(ws.CellAt(5, 2) && ws.CellAt(5, 2)->raw_value == "#NAME?");
    EXPECT(ws.CellAt(6, 2) && ws.CellAt(6, 2)->raw_value == "#VALUE!");
    EXPECT(ws.CellAt(7, 2) && Near(ws.CellAt(7, 2)->numeric_value.value_or(0.0), 42.0));
  }

  // 2. TEXTBEFORE & TEXTAFTER (UTF-8, negative instance, match_mode, match_end, if_not_found, empty delim, _xlfn.)
  EXPECT(sh.EditCell(1, 3, "=TEXTBEFORE(A5, \"-\")"));
  EXPECT(sh.EditCell(2, 3, "=TEXTBEFORE(A5, \"-\", 2)"));
  EXPECT(sh.EditCell(3, 3, "=TEXTBEFORE(A5, \"-\", -1)"));
  EXPECT(sh.EditCell(4, 3, "=TEXTAFTER(A5, \"-\")"));
  EXPECT(sh.EditCell(5, 3, "=TEXTAFTER(A5, \"-\", -1)"));
  EXPECT(sh.EditCell(6, 3, "=TEXTBEFORE(A6, \"beta\", 1, 1)"));
  EXPECT(sh.EditCell(7, 3, "=TEXTAFTER(A6, \"BETA\", 1, 1)"));
  EXPECT(sh.EditCell(8, 3, "=TEXTBEFORE(\"NoDelim\", \",\", 1, 0, 1)"));
  EXPECT(sh.EditCell(9, 3, "=TEXTAFTER(\"NoDelim\", \",\", 1, 0, 1)"));
  EXPECT(sh.EditCell(10, 3, "=TEXTBEFORE(\"NoDelim\", \",\", 1, 0, 0, \"MISSING\")"));
  EXPECT(sh.EditCell(11, 3, "=TEXTBEFORE(\"NoDelim\", \",\")"));
  EXPECT(sh.EditCell(12, 3, "=TEXTBEFORE(\"abc\", \"-\", 0)"));
  EXPECT(sh.EditCell(13, 3, "=_xlfn.TEXTAFTER(\"A/B/C\", \"/\", -1)"));
  EXPECT(sh.EditCell(14, 3, "=TEXTBEFORE(\"Hello\", \"\", -1)"));

  {
    const auto& ws = ctrl.Document()->AsWorkbook()->sheets[0];
    EXPECT(ws.CellAt(1, 3) && ws.CellAt(1, 3)->DisplayText() == "华东");
    EXPECT(ws.CellAt(2, 3) && ws.CellAt(2, 3)->DisplayText() == "华东-上海");
    EXPECT(ws.CellAt(3, 3) && ws.CellAt(3, 3)->DisplayText() == "华东-上海");
    EXPECT(ws.CellAt(4, 3) && ws.CellAt(4, 3)->DisplayText() == "上海-浦东新区");
    EXPECT(ws.CellAt(5, 3) && ws.CellAt(5, 3)->DisplayText() == "浦东新区");
    EXPECT(ws.CellAt(6, 3) && ws.CellAt(6, 3)->DisplayText() == "Alpha::");
    EXPECT(ws.CellAt(7, 3) && ws.CellAt(7, 3)->DisplayText() == "::Gamma");
    EXPECT(ws.CellAt(8, 3) && ws.CellAt(8, 3)->DisplayText() == "NoDelim");
    EXPECT(ws.CellAt(9, 3) && ws.CellAt(9, 3)->DisplayText().empty());
    EXPECT(ws.CellAt(10, 3) && ws.CellAt(10, 3)->DisplayText() == "MISSING");
    EXPECT(ws.CellAt(11, 3) && ws.CellAt(11, 3)->raw_value == "#N/A");
    EXPECT(ws.CellAt(12, 3) && ws.CellAt(12, 3)->raw_value == "#VALUE!");
    EXPECT(ws.CellAt(13, 3) && ws.CellAt(13, 3)->DisplayText() == "C");
    EXPECT(ws.CellAt(14, 3) && ws.CellAt(14, 3)->DisplayText() == "Hello");
  }

  // 3. TEXTSPLIT: horizontal spill, vertical-only spill, 2D ragged split with pad_with, ignore_empty, and LET+SUM
  EXPECT(sh.EditCell(1, 5, "=TEXTSPLIT(\"Red,,Green,Blue\", \",\", , TRUE)"));
  EXPECT(sh.EditCell(3, 5, "=TEXTSPLIT(\"K1=10;K2=20;K3\", \"=\", \";\", FALSE, 0, \"-\")"));
  EXPECT(sh.EditCell(7, 5, "=_xlfn.TEXTSPLIT(\"Row1|Row2|Row3\", , \"|\")"));
  EXPECT(sh.EditCell(11, 5, "=SUM(TEXTSPLIT(\"10,20,30\", \",\"))"));
  EXPECT(sh.EditCell(12, 5, "=LET(parts, TEXTSPLIT(\"a,b,c\", \",\"), TEXTJOIN(\"-\", TRUE, parts))"));

  {
    const auto& ws = ctrl.Document()->AsWorkbook()->sheets[0];
    // Horizontal spill at E1:G1
    EXPECT(ws.CellAt(1, 5) && ws.CellAt(1, 5)->DisplayText() == "Red");
    EXPECT(ws.CellAt(1, 6) && ws.CellAt(1, 6)->DisplayText() == "Green" && ws.CellAt(1, 6)->is_spilled);
    EXPECT(ws.CellAt(1, 7) && ws.CellAt(1, 7)->DisplayText() == "Blue" && ws.CellAt(1, 7)->is_spilled);

    // 2D ragged spill at E3:F5
    EXPECT(ws.CellAt(3, 5) && ws.CellAt(3, 5)->DisplayText() == "K1");
    EXPECT(ws.CellAt(3, 6) && ws.CellAt(3, 6)->DisplayText() == "10");
    EXPECT(ws.CellAt(4, 5) && ws.CellAt(4, 5)->DisplayText() == "K2");
    EXPECT(ws.CellAt(4, 6) && ws.CellAt(4, 6)->DisplayText() == "20");
    EXPECT(ws.CellAt(5, 5) && ws.CellAt(5, 5)->DisplayText() == "K3");
    EXPECT(ws.CellAt(5, 6) && ws.CellAt(5, 6)->DisplayText() == "-");

    // Vertical-only spill at E7:E9
    EXPECT(ws.CellAt(7, 5) && ws.CellAt(7, 5)->DisplayText() == "Row1");
    EXPECT(ws.CellAt(8, 5) && ws.CellAt(8, 5)->DisplayText() == "Row2");
    EXPECT(ws.CellAt(9, 5) && ws.CellAt(9, 5)->DisplayText() == "Row3");

    // Composition with SUM and LET+TEXTJOIN
    EXPECT(ws.CellAt(11, 5) && Near(ws.CellAt(11, 5)->numeric_value.value_or(0.0), 60.0));
    EXPECT(ws.CellAt(12, 5) && ws.CellAt(12, 5)->DisplayText() == "a-b-c");
  }

  // Round-trip save & reopen
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  auto& rws = reopened->AsWorkbook()->sheets[0];
  rws.RecalculateFormulas(reopened->AsWorkbook());
  EXPECT(rws.CellAt(3, 2) && Near(rws.CellAt(3, 2)->numeric_value.value_or(0.0), 125.0));
  EXPECT(rws.CellAt(5, 3) && rws.CellAt(5, 3)->DisplayText() == "浦东新区");
  EXPECT(rws.CellAt(5, 6) && rws.CellAt(5, 6)->DisplayText() == "-");
}

void TestComboChartAndSecondaryAxisAcrossFormatsAndPdf() {
  std::printf("Running TestComboChartAndSecondaryAxisAcrossFormatsAndPdf...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("ComboBook");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  // Revenue (thousands) vs Margin (%)
  EXPECT(sh.EditCell(1, 1, "Quarter"));
  EXPECT(sh.EditCell(1, 2, "Revenue"));
  EXPECT(sh.EditCell(1, 3, "Margin"));
  EXPECT(sh.EditCell(2, 1, "Q1")); EXPECT(sh.EditCell(2, 2, "1200")); EXPECT(sh.EditCell(2, 3, "18.5"));
  EXPECT(sh.EditCell(3, 1, "Q2")); EXPECT(sh.EditCell(3, 2, "1650")); EXPECT(sh.EditCell(3, 3, "21.0"));
  EXPECT(sh.EditCell(4, 1, "Q3")); EXPECT(sh.EditCell(4, 2, "1480")); EXPECT(sh.EditCell(4, 3, "19.2"));
  EXPECT(sh.EditCell(5, 1, "Q4")); EXPECT(sh.EditCell(5, 2, "2100")); EXPECT(sh.EditCell(5, 3, "24.8"));

  sh.SelectRange({{1, 1}, {5, 3}});
  EXPECT(sh.InsertChartFromSelection(ChartKind::Combo));
  EXPECT(sh.SetSheetChartAxisTitles(0, "Revenue ($K)", "Margin (%)"));

  {
    const auto& ch = ctrl.Document()->AsWorkbook()->sheets[0].charts[0];
    EXPECT(ch.kind == ChartKind::Combo);
    EXPECT(ch.IsComboOrDualAxis());
    EXPECT(ch.HasSecondaryAxis());
    EXPECT(ch.EffectivePrimaryKind() == ChartKind::Bar);
    EXPECT(ch.extra_series.size() == 1);
    EXPECT(ch.EffectiveExtraSeriesKind(0) == ChartKind::Line);
    EXPECT(ch.extra_series[0].secondary_axis);
    EXPECT(ch.primary_axis_title == "Revenue ($K)");
    EXPECT(ch.secondary_axis_title == "Margin (%)");
  }

  // Reconfigure extra series to Area on secondary axis, then Undo back to Line
  EXPECT(sh.SetSheetChartSeriesConfig(0, 0, ChartKind::Area, true));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].charts[0].EffectiveExtraSeriesKind(0) == ChartKind::Area);
  EXPECT(ctrl.Undo());
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].charts[0].EffectiveExtraSeriesKind(0) == ChartKind::Line);

  // RefreshSheetChartFromRange preserves combo config
  EXPECT(sh.EditCell(5, 2, "2250"));
  {
    const auto& chart = ctrl.Document()->AsWorkbook()->sheets[0].charts[0];
    REQUIRE(chart.extra_series.size() == 1);
    CHECK(Near(chart.values.at(3), 2250.0));
    CHECK(Near(chart.extra_series.front().values.at(3), 24.8));
    auto sheet = ctrl.Document()->AsWorkbook()->sheets[0];
    sheet.MutableCellAt(5, 3)->numeric_value = 30.5;
    sheet.RecalculateCellDependents(5, 3);
    CHECK(Near(sheet.charts[0].values.at(3), 2250.0));
    CHECK(Near(sheet.charts[0].extra_series.at(0).values.at(3), 30.5));
    CHECK(sheet.charts[0].extra_series.at(0).secondary_axis);
    const ChartSeries manual{.name = "Manual", .values = {1, 2, 3, 4}};
    sheet.charts[0].extra_series.push_back(manual);
    sheet.RecalculateFormulas();
    CHECK(sheet.charts[0].extra_series.at(1) == manual);
  }
  EXPECT(sh.RefreshSheetChartFromRange(0, "A1:C5"));
  {
    const auto& ch = ctrl.Document()->AsWorkbook()->sheets[0].charts[0];
    EXPECT(Near(ch.values[3], 2250.0));
    EXPECT(ch.extra_series.size() == 1);
    EXPECT(ch.extra_series[0].secondary_axis);
    EXPECT(ch.EffectiveExtraSeriesKind(0) == ChartKind::Line);
  }

  // XLSX round-trip: verify ECMA-376 dual plotArea + dual valAx survive save & reopen
  auto xbytes = ctrl.Document()->SaveToBytes();
  EXPECT(xbytes.Succeeded());
  auto xreopened = OfficeDocument::Open(xbytes.Value());
  EXPECT(xreopened.Succeeded());
  {
    const auto& rch = xreopened->AsWorkbook()->sheets[0].charts[0];
    EXPECT(rch.kind == ChartKind::Combo);
    EXPECT(rch.HasSecondaryAxis());
    EXPECT(rch.extra_series.size() == 1);
    EXPECT(rch.EffectiveExtraSeriesKind(0) == ChartKind::Line);
    EXPECT(rch.extra_series[0].secondary_axis);
    EXPECT(rch.primary_axis_title == "Revenue ($K)");
    EXPECT(rch.secondary_axis_title == "Margin (%)");
    EXPECT(Near(rch.values[3], 2250.0));
    EXPECT(Near(rch.extra_series[0].values[3], 24.8));
  }

  // Vector PDF export with Combo / Dual-Axis chart
  auto pdf = OfficeExporter::ToPdf(*ctrl.Document());
  EXPECT(pdf.Succeeded());
  EXPECT(pdf->size() > 1000);

  // DOCX & PPTX combo chart round-trip
  OfficeChart combo_ch = ctrl.Document()->AsWorkbook()->sheets[0].charts[0];
  {
    OfficeDocument wdoc = OfficeDocument::CreateWord("ComboWord");
    DocumentBlock blk;
    blk.kind = BlockKind::Chart;
    blk.chart = combo_ch;
    wdoc.AsWord()->blocks.push_back(blk);
    auto wb = wdoc.SaveToBytes();
    EXPECT(wb.Succeeded());
    auto wop = OfficeDocument::Open(wb.Value());
    EXPECT(wop.Succeeded());
    bool found_combo = false;
    for (const auto& b : wop->AsWord()->blocks) {
      if (b.kind == BlockKind::Chart && b.chart.kind == ChartKind::Combo && b.chart.HasSecondaryAxis() &&
          b.chart.primary_axis_title == "Revenue ($K)" && b.chart.secondary_axis_title == "Margin (%)") {
        found_combo = true;
      }
    }
    EXPECT(found_combo);
  }
  {
    OfficeDocument pdoc = OfficeDocument::CreatePresentation("ComboDeck");
    SlideElement el;
    el.kind = SlideElementKind::Chart;
    el.chart = combo_ch;
    pdoc.AsPresentation()->slides[0].elements.push_back(el);
    auto pb = pdoc.SaveToBytes();
    EXPECT(pb.Succeeded());
    auto pop = OfficeDocument::Open(pb.Value());
    EXPECT(pop.Succeeded());
    bool found_combo = false;
    for (const auto& e : pop->AsPresentation()->slides[0].elements) {
      if (e.kind == SlideElementKind::Chart && e.chart.has_value() && e.chart->kind == ChartKind::Combo &&
          e.chart->HasSecondaryAxis() && e.chart->primary_axis_title == "Revenue ($K)" &&
          e.chart->secondary_axis_title == "Margin (%)") {
        found_combo = true;
      }
    }
    EXPECT(found_combo);
  }
}

void TestInteractivePivotFieldPanelControllerWorkflow() {
  std::printf("Running TestInteractivePivotFieldPanelControllerWorkflow...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("PivotPanel");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  EXPECT(sh.EditCell(1, 1, "Region"));
  EXPECT(sh.EditCell(1, 2, "Quarter"));
  EXPECT(sh.EditCell(1, 3, "Product"));
  EXPECT(sh.EditCell(1, 4, "Revenue"));
  EXPECT(sh.EditCell(2, 1, "East")); EXPECT(sh.EditCell(2, 2, "Q1")); EXPECT(sh.EditCell(2, 3, "Pro")); EXPECT(sh.EditCell(2, 4, "100"));
  EXPECT(sh.EditCell(3, 1, "East")); EXPECT(sh.EditCell(3, 2, "Q2")); EXPECT(sh.EditCell(3, 3, "Pro")); EXPECT(sh.EditCell(3, 4, "200"));
  EXPECT(sh.EditCell(4, 1, "West")); EXPECT(sh.EditCell(4, 2, "Q1")); EXPECT(sh.EditCell(4, 3, "Lite")); EXPECT(sh.EditCell(4, 4, "50"));
  EXPECT(sh.EditCell(5, 1, "West")); EXPECT(sh.EditCell(5, 2, "Q2")); EXPECT(sh.EditCell(5, 3, "Pro")); EXPECT(sh.EditCell(5, 4, "150"));

  // Auto-detect table from single active cell A1 and create PivotTable on new sheet
  sh.SelectCell(1, 1);
  auto pidx = sh.CreatePivotTableFromSelection(true);
  EXPECT(pidx.has_value() && *pidx == 0);
  EXPECT(sh.ActiveSheetIndex() == 1);

  // Verify available fields and unique slicer values
  const auto fields = sh.PivotTableAvailableFields(0);
  EXPECT((fields == std::vector<std::string>{"Region", "Quarter", "Product", "Revenue"}));
  const auto regions = sh.PivotTableFieldValues(0, "Region");
  EXPECT((regions == std::vector<std::string>{"East", "West"}));

  // Initial Pivot: Row=Region, Value=Sum(Revenue) -> East=300, West=200, Grand Total=500
  {
    const auto& pws = ctrl.Document()->AsWorkbook()->sheets[1];
    EXPECT(pws.CellAt(2, 2) && Near(pws.CellAt(2, 2)->numeric_value.value_or(0.0), 300.0));
    EXPECT(pws.CellAt(3, 2) && Near(pws.CellAt(3, 2)->numeric_value.value_or(0.0), 200.0));
    EXPECT(pws.CellAt(4, 2) && Near(pws.CellAt(4, 2)->numeric_value.value_or(0.0), 500.0));
  }

  // Cannot remove the only value field
  EXPECT(!sh.TogglePivotField(0, "Revenue", PivotFieldArea::Values));

  // Add Quarter to Columns -> East Q1=100, Q2=200, Grand Total=300
  EXPECT(sh.TogglePivotField(0, "Quarter", PivotFieldArea::Columns));
  {
    const auto& pws = ctrl.Document()->AsWorkbook()->sheets[1];
    EXPECT(pws.pivot_tables[0].col_fields == std::vector<std::string>{"Quarter"});
    EXPECT(pws.CellAt(2, 2) && Near(pws.CellAt(2, 2)->numeric_value.value_or(0.0), 100.0));
    EXPECT(pws.CellAt(2, 3) && Near(pws.CellAt(2, 3)->numeric_value.value_or(0.0), 200.0));
    EXPECT(pws.CellAt(2, 4) && Near(pws.CellAt(2, 4)->numeric_value.value_or(0.0), 300.0));
  }

  // Move Quarter from Columns to Rows (automatically removes from Columns)
  EXPECT(sh.TogglePivotField(0, "Quarter", PivotFieldArea::Rows));
  {
    const auto& pt = ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0];
    EXPECT(pt.col_fields.empty());
    EXPECT((pt.row_fields == std::vector<std::string>{"Region", "Quarter"}));
  }
  // Remove Quarter from Rows so we're back to Region rows
  EXPECT(sh.TogglePivotField(0, "Quarter", PivotFieldArea::Rows));

  // Cycle aggregation: Sum -> Count -> Average -> Min -> Max -> Sum
  EXPECT(sh.CyclePivotValueAggregation(0, 0));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0].value_fields[0].aggregation == PivotAggregation::Count);
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[1].CellAt(2, 2)->numeric_value.value_or(0.0), 2.0));

  EXPECT(sh.CyclePivotValueAggregation(0, 0));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0].value_fields[0].aggregation == PivotAggregation::Average);
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[1].CellAt(2, 2)->numeric_value.value_or(0.0), 150.0));

  EXPECT(sh.CyclePivotValueAggregation(0, 0));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0].value_fields[0].aggregation == PivotAggregation::Min);
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[1].CellAt(2, 2)->numeric_value.value_or(0.0), 100.0));

  EXPECT(sh.CyclePivotValueAggregation(0, 0));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0].value_fields[0].aggregation == PivotAggregation::Max);
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[1].CellAt(2, 2)->numeric_value.value_or(0.0), 200.0));

  // Toggle Grand Totals off, then Undo restores it
  EXPECT(sh.SetPivotShowGrandTotals(0, false));
  EXPECT(!ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0].show_grand_totals);
  EXPECT(ctrl.Undo());
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0].show_grand_totals);
}

void TestExtendedChartsDoughnutRadarStackedLabelsAndTrendline() {
  std::printf("Running TestExtendedChartsDoughnutRadarStackedLabelsAndTrendline...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("ExtCharts");
  auto* wb = doc.AsWorkbook();
  EXPECT(wb != nullptr);

  OfficeChart donut;
  donut.kind = ChartKind::Doughnut;
  donut.title = "Market Share";
  donut.categories = {"Alpha", "Beta", "Gamma"};
  donut.values = {45.0, 35.0, 20.0};
  donut.show_data_labels = true;

  OfficeChart radar;
  radar.kind = ChartKind::Radar;
  radar.title = "Skills Matrix";
  radar.categories = {"Speed", "Quality", "Cost", "Scale", "UX"};
  radar.values = {90.0, 85.0, 70.0, 80.0, 95.0};
  radar.extra_series.push_back(ChartSeries{.name = "Target", .values = {85.0, 90.0, 80.0, 85.0, 90.0}});

  OfficeChart trend;
  trend.kind = ChartKind::Bar;
  trend.title = "Growth Trend";
  trend.categories = {"Q1", "Q2", "Q3", "Q4"};
  trend.values = {100.0, 125.0, 140.0, 180.0};
  trend.show_data_labels = true;
  trend.show_trendline = true;

  wb->sheets[0].charts = {donut, radar, trend};

  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rcharts = reopened->AsWorkbook()->sheets[0].charts;
  EXPECT(rcharts.size() == 3);
  if (rcharts.size() == 3) {
    EXPECT(rcharts[0].kind == ChartKind::Doughnut && rcharts[0].show_data_labels);
    EXPECT(rcharts[1].kind == ChartKind::Radar && rcharts[1].extra_series.size() == 1);
    EXPECT(rcharts[2].kind == ChartKind::Bar && rcharts[2].show_data_labels && rcharts[2].show_trendline);
  }

  // Export vector PDF with all 3 extended chart types
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 800);
}

void TestModernExcelOffsetVstackTakeXirrCorrelAndLambda() {
  std::printf("Running TestModernExcelOffsetVstackTakeXirrCorrelAndLambda...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("ModernArrayPack");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  // Base table A1:B3
  EXPECT(sh.EditCell(1, 1, "10")); EXPECT(sh.EditCell(1, 2, "20"));
  EXPECT(sh.EditCell(2, 1, "30")); EXPECT(sh.EditCell(2, 2, "40"));
  EXPECT(sh.EditCell(3, 1, "50")); EXPECT(sh.EditCell(3, 2, "60"));

  // OFFSET + dynamic sum
  EXPECT(sh.EditCell(1, 4, "=SUM(OFFSET(A1,1,0,2,2))")); // 30+40+50+60 = 180
  // VSTACK / HSTACK / TAKE / DROP / CHOOSECOLS / TOCOL
  EXPECT(sh.EditCell(2, 4, "=SUM(VSTACK(A1:A2, B2:B3))")); // 10+30+40+60 = 140
  EXPECT(sh.EditCell(3, 4, "=SUM(TAKE(A1:B3, -2, 1))"));   // 30+50 = 80
  EXPECT(sh.EditCell(4, 4, "=SUM(DROP(A1:B3, 1, 1))"));    // 40+60 = 100
  EXPECT(sh.EditCell(5, 4, "=SUM(CHOOSECOLS(A1:B3, 2))")); // 20+40+60 = 120
  EXPECT(sh.EditCell(6, 4, "=SUM(TOCOL(A1:B2))"));         // 10+20+30+40 = 100

  // LAMBDA immediate call, LET-bound LAMBDA, MAP, REDUCE, SCAN, BYROW, BYCOL
  EXPECT(sh.EditCell(7, 4, "=LAMBDA(x, y, x*x + y)(4, 5)"));                    // 21
  EXPECT(sh.EditCell(8, 4, "=LET(dbl, LAMBDA(v, v*2), dbl(21))"));              // 42
  EXPECT(sh.EditCell(9, 4, "=SUM(MAP(A1:A3, LAMBDA(x, x/10)))"));               // 1+3+5 = 9
  EXPECT(sh.EditCell(10, 4, "=REDUCE(100, A1:A3, LAMBDA(acc, v, acc + v))"));   // 190
  EXPECT(sh.EditCell(11, 4, "=SUM(BYROW(A1:B3, LAMBDA(r, MAX(r))))"));          // 20+40+60 = 120
  EXPECT(sh.EditCell(12, 4, "=SUM(BYCOL(A1:B3, LAMBDA(c, MIN(c))))"));          // 10+20 = 30

  // Financial & Statistical: XNPV, XIRR, CORREL, FORECAST.LINEAR
  EXPECT(sh.EditCell(1, 6, "-1000")); EXPECT(sh.EditCell(1, 7, "45000"));
  EXPECT(sh.EditCell(2, 6, "550"));   EXPECT(sh.EditCell(2, 7, "45365"));
  EXPECT(sh.EditCell(3, 6, "605"));   EXPECT(sh.EditCell(3, 7, "45730"));
  EXPECT(sh.EditCell(13, 4, "=XNPV(0.1, F1:F3, G1:G3)")); // -1000 + 550/1.1 + 605/1.21 = 0
  EXPECT(sh.EditCell(14, 4, "=XIRR(F1:F3, G1:G3)"));      // 0.10 (10%)
  EXPECT(sh.EditCell(15, 4, "=CORREL(A1:A3, B1:B3)"));    // 1.0 (perfect linear)
  EXPECT(sh.EditCell(16, 4, "=FORECAST.LINEAR(70, B1:B3, A1:A3)")); // 80.0

  const auto& ws = ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws.CellAt(1, 4) && Near(ws.CellAt(1, 4)->numeric_value.value_or(0.0), 180.0));
  EXPECT(ws.CellAt(2, 4) && Near(ws.CellAt(2, 4)->numeric_value.value_or(0.0), 140.0));
  EXPECT(ws.CellAt(3, 4) && Near(ws.CellAt(3, 4)->numeric_value.value_or(0.0), 80.0));
  EXPECT(ws.CellAt(4, 4) && Near(ws.CellAt(4, 4)->numeric_value.value_or(0.0), 100.0));
  EXPECT(ws.CellAt(5, 4) && Near(ws.CellAt(5, 4)->numeric_value.value_or(0.0), 120.0));
  EXPECT(ws.CellAt(6, 4) && Near(ws.CellAt(6, 4)->numeric_value.value_or(0.0), 100.0));
  EXPECT(ws.CellAt(7, 4) && Near(ws.CellAt(7, 4)->numeric_value.value_or(0.0), 21.0));
  EXPECT(ws.CellAt(8, 4) && Near(ws.CellAt(8, 4)->numeric_value.value_or(0.0), 42.0));
  EXPECT(ws.CellAt(9, 4) && Near(ws.CellAt(9, 4)->numeric_value.value_or(0.0), 9.0));
  EXPECT(ws.CellAt(10, 4) && Near(ws.CellAt(10, 4)->numeric_value.value_or(0.0), 190.0));
  EXPECT(ws.CellAt(11, 4) && Near(ws.CellAt(11, 4)->numeric_value.value_or(0.0), 120.0));
  EXPECT(ws.CellAt(12, 4) && Near(ws.CellAt(12, 4)->numeric_value.value_or(0.0), 30.0));
  EXPECT(ws.CellAt(13, 4) && Near(ws.CellAt(13, 4)->numeric_value.value_or(99.0), 0.0, 1e-3));
  EXPECT(ws.CellAt(14, 4) && Near(ws.CellAt(14, 4)->numeric_value.value_or(0.0), 0.10, 1e-3));
  EXPECT(ws.CellAt(15, 4) && Near(ws.CellAt(15, 4)->numeric_value.value_or(0.0), 1.0, 1e-6));
  EXPECT(ws.CellAt(16, 4) && Near(ws.CellAt(16, 4)->numeric_value.value_or(0.0), 80.0, 1e-6));
}

void TestStructuredTablesTotalsExtendedConditionalRulesAndPdfSparklines() {
  std::printf("Running TestStructuredTablesTotalsExtendedConditionalRulesAndPdfSparklines...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("TableCfSpark");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  EXPECT(sh.EditCell(1, 1, "Region")); EXPECT(sh.EditCell(1, 2, "Revenue")); EXPECT(sh.EditCell(1, 3, "Trend"));
  EXPECT(sh.EditCell(2, 1, "APAC Priority")); EXPECT(sh.EditCell(2, 2, "120"));
  EXPECT(sh.EditCell(3, 1, "EMEA Core"));     EXPECT(sh.EditCell(3, 2, "250"));
  EXPECT(sh.EditCell(4, 1, "AMER Priority")); EXPECT(sh.EditCell(4, 2, "80"));

  // 1. Format selection as structured table + evaluate structured reference formula
  sh.SelectRange({{1, 1}, {4, 2}});
  auto tidx = sh.CreateTableFromSelection("SalesTbl", "TableStyleMedium2");
  EXPECT(tidx.has_value() && *tidx == 0);
  EXPECT(sh.EditCell(1, 5, "=SUM(SalesTbl[Revenue])"));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 5)->numeric_value.has_value());
  EXPECT(Near(*ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 5)->numeric_value, 450.0));

  // 2. Toggle automatic totals row ON (=SUBTOTAL(109, B2:B4)) and verify
  EXPECT(sh.ToggleTableTotalsRow(0, true));
  {
    const auto& ws = ctrl.Document()->AsWorkbook()->sheets[0];
    EXPECT(ws.tables[0].totals);
    EXPECT(ws.tables[0].range.end.row == 5);
    EXPECT(ws.CellAt(5, 1) && ws.CellAt(5, 1)->DisplayText() == "Total");
    EXPECT(ws.CellAt(5, 2) && ws.CellAt(5, 2)->numeric_value.has_value() &&
           Near(*ws.CellAt(5, 2)->numeric_value, 450.0));
  }

  // 3. Add extended Conditional Formatting rules (TopN, BottomN, AboveAverage, TextContains) + Sparklines
  EXPECT(sh.AddConditionalRule(ConditionalRule{
      .kind = ConditionalRuleKind::TopN, .start_row = 2, .start_col = 2, .end_row = 4, .end_col = 2,
      .threshold = 1.0, .fill_rgb = "DCFCE7", .text_rgb = "166534", .bold = true}));
  EXPECT(sh.AddConditionalRule(ConditionalRule{
      .kind = ConditionalRuleKind::BottomN, .start_row = 2, .start_col = 2, .end_row = 4, .end_col = 2,
      .threshold = 1.0, .fill_rgb = "FEE2E2", .text_rgb = "991B1B"}));
  EXPECT(sh.AddConditionalRule(ConditionalRule{
      .kind = ConditionalRuleKind::AboveAverage, .start_row = 2, .start_col = 2, .end_row = 4, .end_col = 2,
      .fill_rgb = "DBEAFE", .text_rgb = "1E40AF"}));
  EXPECT(sh.AddConditionalRule(ConditionalRule{
      .kind = ConditionalRuleKind::TextContains, .start_row = 2, .start_col = 1, .end_row = 4, .end_col = 1,
      .fill_rgb = "FEF3C7", .text_rgb = "92400E", .text_match = "Priority"}));
  EXPECT(sh.AddSparkline(SparklineKind::Line, "B2:B4", "C2", "2563EB"));
  EXPECT(sh.AddSparkline(SparklineKind::Column, "B2:B4", "C3", "16A34A"));

  // 4. Round-trip XLSX save & reopen verifying xl/tables/table1.xml and all 4 new CF rule kinds
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  EXPECT(pkg->ReadPart("xl/tables/table1.xml").Succeeded());

  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rws = reopened->AsWorkbook()->sheets[0];
  EXPECT(rws.tables.size() == 1 && rws.tables[0].name == "SalesTbl" && rws.tables[0].totals);
  EXPECT(rws.conditional_rules.size() == 4);
  if (rws.conditional_rules.size() == 4) {
    EXPECT(rws.conditional_rules[0].kind == ConditionalRuleKind::TopN && Near(rws.conditional_rules[0].threshold, 1.0));
    EXPECT(rws.conditional_rules[1].kind == ConditionalRuleKind::BottomN && Near(rws.conditional_rules[1].threshold, 1.0));
    EXPECT(rws.conditional_rules[2].kind == ConditionalRuleKind::AboveAverage);
    EXPECT(rws.conditional_rules[3].kind == ConditionalRuleKind::TextContains &&
           rws.conditional_rules[3].text_match == "Priority");
  }
  EXPECT(rws.sparklines.size() == 2);

  // 5. Export vector PDF exercising table styling + extended CF rules + sparkline rendering
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 900);

  // 6. Toggle totals OFF and RemoveTable cleanly
  EXPECT(sh.ToggleTableTotalsRow(0, false));
  EXPECT(!ctrl.Document()->AsWorkbook()->sheets[0].tables[0].totals);
  EXPECT(sh.RemoveTable(0));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].tables.empty());
}

void TestSpreadsheetSchemaOrderScatterChainedArrayAndProtectionRegressions() {
  std::cout << "Running TestSpreadsheetSchemaOrderScatterChainedArrayAndProtectionRegressions...\n";
  OfficeController ctrl;
  OfficeDocument doc = OfficeDocument::CreateWorkbook("Regressions");
  auto* wb = doc.AsWorkbook();
  auto& ws = wb->sheets[0];
  ws.SetCellInput(1, 1, "10");
  ws.SetCellInput(1, 2, "20");
  ws.SetCellInput(2, 1, "30");
  ws.SetCellInput(2, 2, "40");
  if (OfficeCell* link_cell = ws.MutableCellAt(1, 1)) link_cell->hyperlink = "https://example.com";

  // Validation with both input title+prompt and error title+message must NOT emit duplicate XML attributes
  DataValidationRule dv;
  dv.start_row = 1; dv.end_row = 2; dv.start_col = 1; dv.end_col = 1;
  dv.kind = ValidationKind::WholeNumber;
  dv.op = ValidationOperator::Between;
  dv.formula1 = "1"; dv.formula2 = "100";
  dv.input_title = "Hint"; dv.input_prompt = "Enter 1..100";
  dv.error_title = "Invalid"; dv.error_message = "Out of range";
  ws.validations.push_back(std::move(dv));

  // Sparkline triggers <extLst> alongside <hyperlinks> and <drawing>
  SparklineGroup sg;
  sg.kind = SparklineKind::Line;
  sg.data_range = "A1:B1";
  sg.target_cell = "C1";
  ws.sparklines.push_back(std::move(sg));
  // Scatter chart emits <c:xVal>/<c:yVal> and dual <c:valAx>
  OfficeChart sc;
  sc.kind = ChartKind::Scatter;
  sc.title = "XY Scatter";
  sc.categories = {"1", "2", "3"};
  sc.values = {10.0, 25.0, 40.0};
  ws.charts.push_back(std::move(sc));

  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  auto sxml = pkg->ReadPart("xl/worksheets/sheet1.xml");
  EXPECT(sxml.Succeeded());
  const std::string sstr(reinterpret_cast<const char*>(sxml->data()), sxml->size());
  // Valid XML: only 1 showInputMessage and 1 showErrorMessage, and <extLst> comes AFTER <hyperlinks> and <drawing>
  EXPECT(sstr.find("showInputMessage=\"1\"") != std::string::npos);
  const std::size_t first_in = sstr.find("showInputMessage");
  EXPECT(sstr.find("showInputMessage", first_in + 1) == std::string::npos);
  const std::size_t first_err = sstr.find("showErrorMessage");
  EXPECT(first_err != std::string::npos && sstr.find("showErrorMessage", first_err + 1) == std::string::npos);
  const std::size_t pos_hl = sstr.find("<hyperlinks>");
  const std::size_t pos_ext = sstr.find("<extLst>");
  EXPECT(pos_hl != std::string::npos && pos_ext != std::string::npos && pos_hl < pos_ext);

  auto cxml = pkg->ReadPart("xl/charts/chart1.xml");
  EXPECT(cxml.Succeeded());
  const std::string cstr(reinterpret_cast<const char*>(cxml->data()), cxml->size());
  EXPECT(cstr.find("<c:xVal>") != std::string::npos && cstr.find("<c:yVal>") != std::string::npos);
  EXPECT(cstr.find("<c:catAx>") == std::string::npos);

  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  const auto& rch = reopened->AsWorkbook()->sheets[0].charts[0];
  EXPECT(rch.kind == ChartKind::Scatter);
  EXPECT(rch.categories.size() == 3 && rch.values.size() == 3);
  EXPECT(Near(rch.values[2], 40.0));

  // Chained dynamic array =TRANSPOSE(SEQUENCE(2,3)) and uninvoked LAMBDA -> #CALC!
  ctrl.Load(std::move(reopened.Value()));
  auto sh = ctrl.Spreadsheet();
  EXPECT(sh.EditCell(5, 1, "=TRANSPOSE(SEQUENCE(2,3))"));
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(5, 1)->numeric_value.value_or(0.0), 1.0));
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(5, 2)->numeric_value.value_or(0.0), 4.0));
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(7, 1)->numeric_value.value_or(0.0), 3.0));
  EXPECT(Near(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(7, 2)->numeric_value.value_or(0.0), 6.0));
  EXPECT(sh.EditCell(10, 1, "=LAMBDA(x,x+1)"));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(10, 1)->DisplayText() == "#CALC!");

  // Protection enforcement & formula_hidden
  sh.SelectCell(5, 1);
  EXPECT(sh.SetActiveCellLocked(true, true));
  EXPECT(sh.ProtectActiveSheet("pw", false, false));
  EXPECT(sh.ActiveFormulaBarText().empty());
  EXPECT(!sh.ClearActiveCell());
  EXPECT(!sh.SortActiveSheetByColumn(true));
  EXPECT(!sh.DeleteRowAtSelection());
  EXPECT(sh.UnprotectActiveSheet("pw"));
  EXPECT(!sh.ActiveFormulaBarText().empty());
}

void TestFormulaDependencyGraphAndPcre2RegexFunctions() {
  std::printf("Running TestFormulaDependencyGraphAndPcre2RegexFunctions...\n");
  OfficeDocument doc = OfficeDocument::CreateWorkbook("FormulaRegexAndDeps");
  doc.AddWorksheet("Sheet2");
  auto* wb = doc.AsWorkbook();
  EXPECT(wb != nullptr);

  // 1. Worksheet::FormulaPrecedents / FormulaDependents (ignoring string literals and cross-sheet refs)
  wb->sheets[0].SetCellInput(1, 1, "10");
  wb->sheets[0].SetCellInput(2, 1, "20");
  wb->sheets[0].SetCellInput(1, 2, "=SUM(A1:A2) + IF(\"A9\"=\"A9\", 5, 0) + Sheet2!A1");
  wb->sheets[0].SetCellInput(2, 2, "=B1 * 2");
  wb->RecalculateFormulas();

  const auto precs = wb->sheets[0].FormulaPrecedents(1, 2);
  EXPECT(precs.size() == 2);
  EXPECT(precs[0] == CellPosition{1, 1});
  EXPECT(precs[1] == CellPosition{2, 1});

  const auto deps_a1 = wb->sheets[0].FormulaDependents(1, 1);
  EXPECT(deps_a1.size() == 1 && deps_a1[0] == CellPosition{1, 2});
  const auto deps_b1 = wb->sheets[0].FormulaDependents(1, 2);
  EXPECT(deps_b1.size() == 1 && deps_b1[0] == CellPosition{2, 2});
  EXPECT(wb->sheets[0].FormulaPrecedents(1, 1).empty());

  // 2. Excel 365 PCRE2 Regex Functions: REGEXMATCH / REGEXTEST / REGEXEXTRACT / REGEXREPLACE
  auto& ws = wb->sheets[0];
  ws.SetCellInput(4, 1, "Order #A-2026-8841 (VIP)");
  ws.SetCellInput(5, 1, "2026-12-15");
  ws.SetCellInput(6, 1, "\xE8\xAE\xA2\xE5\x8D\x95: 42\xE5\x85\x83, \xE6\x8A\x98\xE6\x89\xA3: 8\xE5\x85\x83"); // "订单: 42元, 折扣: 8元"

  // REGEXMATCH / REGEXTEST (case-sensitive vs case-insensitive + invalid regex error)
  ws.SetCellInput(4, 2, "=REGEXMATCH(A4, \"#[A-Z]-\\d{4}-\\d{4}\")");
  ws.SetCellInput(4, 3, "=REGEXMATCH(A4, \"vip\", 0)");
  ws.SetCellInput(4, 4, "=REGEXTEST(A4, \"vip\", 1)");
  ws.SetCellInput(4, 5, "=REGEXMATCH(A4, \"[unclosed\")");

  // REGEXEXTRACT: mode 0 (first match), mode 2 (capture groups spill), mode 1 (all matches spill), no match -> #N/A
  ws.SetCellInput(5, 2, "=REGEXEXTRACT(A4, \"[A-Z]-\\d{4}-\\d{4}\")");
  ws.SetCellInput(5, 3, "=REGEXEXTRACT(A5, \"(\\d{4})-(\\d{2})-(\\d{2})\", 2)"); // spills C5="2026", D5="12", E5="15"
  ws.SetCellInput(6, 2, "=REGEXEXTRACT(A6, \"\\d+\", 1)"); // spills B6="42", C6="8"
  ws.SetCellInput(6, 5, "=REGEXEXTRACT(A4, \"NOTFOUND\")");

  // REGEXREPLACE: all matches, 1st match, last match (-1), backreferences ($1/$2), case-insensitive
  ws.SetCellInput(7, 1, "=REGEXREPLACE(A5, \"(\\d{4})-(\\d{2})-(\\d{2})\", \"$3/$2/$1\")");
  ws.SetCellInput(7, 2, "=REGEXREPLACE(\"a1 b2 c3\", \"\\d\", \"X\", 0)");
  ws.SetCellInput(7, 3, "=REGEXREPLACE(\"a1 b2 c3\", \"\\d\", \"X\", 2)");
  ws.SetCellInput(7, 4, "=REGEXREPLACE(\"a1 b2 c3\", \"\\d\", \"X\", -1)");
  ws.SetCellInput(7, 5, "=REGEXREPLACE(\"Hello WORLD\", \"world\", \"Office\", 0, 1)");
  ws.SetCellInput(7, 6, "=REGEXREPLACE(\"abc\", \"(\", \"X\")");

  wb->RecalculateFormulas();

  EXPECT(ws.CellAt(4, 2) && ws.CellAt(4, 2)->bool_value == true && ws.CellAt(4, 2)->DisplayText() == "TRUE");
  EXPECT(ws.CellAt(4, 3) && ws.CellAt(4, 3)->bool_value == false && ws.CellAt(4, 3)->DisplayText() == "FALSE");
  EXPECT(ws.CellAt(4, 4) && ws.CellAt(4, 4)->bool_value == true && ws.CellAt(4, 4)->DisplayText() == "TRUE");
  EXPECT(ws.CellAt(4, 5) && ws.CellAt(4, 5)->type == CellValueType::Error && ws.CellAt(4, 5)->DisplayText() == "#VALUE!");

  EXPECT(ws.CellAt(5, 2) && ws.CellAt(5, 2)->DisplayText() == "A-2026-8841");
  EXPECT(ws.CellAt(5, 3) && ws.CellAt(5, 3)->DisplayText() == "2026");
  EXPECT(ws.CellAt(5, 4) && ws.CellAt(5, 4)->DisplayText() == "12");
  EXPECT(ws.CellAt(5, 5) && ws.CellAt(5, 5)->DisplayText() == "15");
  EXPECT(ws.CellAt(6, 2) && ws.CellAt(6, 2)->DisplayText() == "42");
  EXPECT(ws.CellAt(6, 3) && ws.CellAt(6, 3)->DisplayText() == "8");
  EXPECT(ws.CellAt(6, 5) && ws.CellAt(6, 5)->type == CellValueType::Error && ws.CellAt(6, 5)->DisplayText() == "#N/A");

  EXPECT(ws.CellAt(7, 1) && ws.CellAt(7, 1)->DisplayText() == "15/12/2026");
  EXPECT(ws.CellAt(7, 2) && ws.CellAt(7, 2)->DisplayText() == "aX bX cX");
  EXPECT(ws.CellAt(7, 3) && ws.CellAt(7, 3)->DisplayText() == "a1 bX c3");
  EXPECT(ws.CellAt(7, 4) && ws.CellAt(7, 4)->DisplayText() == "a1 b2 cX");
  EXPECT(ws.CellAt(7, 5) && ws.CellAt(7, 5)->DisplayText() == "Hello Office");
  EXPECT(ws.CellAt(7, 6) && ws.CellAt(7, 6)->type == CellValueType::Error && ws.CellAt(7, 6)->DisplayText() == "#VALUE!");
}

void TestFormulaEngineF1CoreSyntaxAndBroadcasting() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("Q1");
  auto* wb = doc.AsWorkbook();
  EXPECT(wb != nullptr);
  wb->sheets[0].name = "Q1";

  // Add Q2, Q3, Q4 sheets for 3D reference tests
  wb->sheets.push_back(Worksheet{.name = "Q2"});
  wb->sheets.push_back(Worksheet{.name = "Q3"});
  wb->sheets.push_back(Worksheet{.name = "Q4"});

  auto& q1 = wb->sheets[0];
  auto& q2 = wb->sheets[1];
  auto& q3 = wb->sheets[2];
  auto& q4 = wb->sheets[3];

  q1.SetCellInput(1, 1, "10");
  q1.SetCellInput(2, 1, "20");
  q1.SetCellInput(3, 1, "30");
  q1.SetCellInput(4, 1, "40");
  q1.SetCellInput(1, 2, "2");
  q1.SetCellInput(2, 2, "3");
  q1.SetCellInput(3, 2, "4");
  q1.SetCellInput(4, 2, "5");
  q1.SetCellInput(2, 3, "100");
  q1.SetCellInput(2, 4, "200");

  q2.SetCellInput(1, 1, "25");
  q3.SetCellInput(1, 1, "35");
  q4.SetCellInput(1, 1, "50");

  // 1. Whole-column & whole-row references
  q1.SetCellInput(6, 1, "=SUM(A:A)");
  q1.SetCellInput(6, 2, "=COUNTA(B:B)");
  q1.SetCellInput(6, 3, "=SUM(2:2)");

  // 2. Postfix percent operator & error literals
  q1.SetCellInput(7, 1, "=50%");
  q1.SetCellInput(7, 2, "=A2*10%");
  q1.SetCellInput(7, 3, "=(1+5%)^2");
  q1.SetCellInput(7, 4, "=IFERROR(#N/A, 77)");
  q1.SetCellInput(7, 5, "=IFNA(#DIV/0!, 99)");
  q1.SetCellInput(7, 6, "=ISERROR(#VALUE!)");

  // 3. Array constants & element-wise broadcasting + SUMPRODUCT array expressions
  q1.SetCellInput(8, 1, "=SUM({1,2,3;4,5,6})");
  q1.SetCellInput(8, 2, "=SUM({10,20,30}*2)");
  q1.SetCellInput(8, 3, "=SUM((A1:A4>15)*(B1:B4))");
  q1.SetCellInput(8, 4, "=SUMPRODUCT((A1:A4>=20)*(B1:B4))");
  q1.SetCellInput(8, 5, "=SUM(IFERROR({10,20}/{2,0}, 5))");
  q1.SetCellInput(8, 6, "=TEXTJOIN(\",\", TRUE, IF(A1:A4>20, \"Hi\", \"Lo\"))");

  // 4. Spill range operator '#' (A10:A13 = 5, 10, 15, 20; keep A11:A13 clear!)
  q1.SetCellInput(10, 1, "=SEQUENCE(4, 1, 5, 5)");
  q1.SetCellInput(10, 3, "=SUM(A10#)");
  q1.SetCellInput(10, 4, "=SUM(A10#*2)");

  // 5. 3D cross-sheet references (placed on row 15 so A10:A13 spill is unobstructed)
  q1.SetCellInput(15, 1, "=SUM(Q1:Q4!A1)");
  q1.SetCellInput(15, 2, "=AVERAGE('Q1':'Q4'!A1)");
  q1.SetCellInput(15, 3, "=COUNTA('Q1:Q3'!A1)");

  // 6. Excel 365 _xlfn. + _xlpm. prefixes
  q1.SetCellInput(16, 1, "=_xlfn.LET(_xlpm.k, 12, _xlfn.LAMBDA(_xlpm.x, _xlpm.x * _xlpm.k)(5))");

  // 7. Full structured table syntax: [#Headers], [#Totals], [#All], [[#Data],[Col1]:[Col2]], unqualified [@Col]
  auto& ts = q2;
  ts.SetCellInput(1, 2, "Item");
  ts.SetCellInput(1, 3, "Price");
  ts.SetCellInput(1, 4, "Qty");
  ts.SetCellInput(1, 5, "Subtotal");
  ts.SetCellInput(2, 2, "Pen");
  ts.SetCellInput(2, 3, "10");
  ts.SetCellInput(2, 4, "3");
  ts.SetCellInput(2, 5, "=[@Price]*[@Qty]");
  ts.SetCellInput(3, 2, "Book");
  ts.SetCellInput(3, 3, "25");
  ts.SetCellInput(3, 4, "2");
  ts.SetCellInput(3, 5, "=[@Price]*[@Qty]");
  ts.SetCellInput(4, 2, "Total");
  ts.SetCellInput(4, 3, "35");
  ts.SetCellInput(4, 4, "5");
  ts.SetCellInput(4, 5, "=SUM(Orders[Subtotal])");
  ts.tables.push_back(SheetTable{
      .name = "Orders",
      .display_name = "Orders",
      .range = {{1, 2}, {4, 5}},
      .columns = {"Item", "Price", "Qty", "Subtotal"},
      .header = true,
      .totals = true,
  });
  ts.SetCellInput(6, 2, "=COUNTA(Orders[#Headers])");
  ts.SetCellInput(6, 3, "=SUM(Orders[#Totals])");
  ts.SetCellInput(6, 4, "=SUM(Orders[[#Data],[Price]:[Qty]])");
  ts.SetCellInput(6, 5, "=COUNTA(Orders[#All])");

  wb->RecalculateFormulas();

  // Verify 1: whole-col/row (note A6 itself is a formula in col A? wait: A6 is in col A so SUM(A:A) would be circular!
  // Let's keep whole-column formula in col E/F instead!)
  EXPECT(q1.CellAt(6, 1) && q1.CellAt(6, 1)->raw_value == "#CIRC!");
  q1.SetCellInput(6, 1, "");
  q1.SetCellInput(1, 6, "=SUM(A:A)");
  q1.SetCellInput(2, 6, "=COUNTA(B:B)");
  q1.SetCellInput(3, 6, "=SUM(2:2)");
  wb->RecalculateFormulas();

  // A1:A4 = 10+20+30+40 = 100, plus A10:A13 = 5+10+15+20 = 50, A11 = 120, A12 = 60 -> let's test clean column on Q3!
  q3.SetCellInput(1, 2, "11");
  q3.SetCellInput(2, 2, "22");
  q3.SetCellInput(3, 2, "33");
  q3.SetCellInput(1, 4, "=SUM(B:B)");
  q3.SetCellInput(4, 1, "5");
  q3.SetCellInput(4, 2, "6");
  q3.SetCellInput(4, 3, "7");
  q3.SetCellInput(5, 4, "=SUM(4:4)");
  wb->RecalculateFormulas();

  EXPECT(q3.CellAt(1, 4) && Near(q3.CellAt(1, 4)->numeric_value.value_or(0.0), 72.0)); // 11+22+33+6
  EXPECT(q3.CellAt(5, 4) && Near(q3.CellAt(5, 4)->numeric_value.value_or(0.0), 18.0)); // 5+6+7

  // Verify 2: % and error literals
  EXPECT(q1.CellAt(7, 1) && Near(q1.CellAt(7, 1)->numeric_value.value_or(0.0), 0.5));
  EXPECT(q1.CellAt(7, 2) && Near(q1.CellAt(7, 2)->numeric_value.value_or(0.0), 2.0));
  EXPECT(q1.CellAt(7, 3) && Near(q1.CellAt(7, 3)->numeric_value.value_or(0.0), 1.1025));
  EXPECT(q1.CellAt(7, 4) && Near(q1.CellAt(7, 4)->numeric_value.value_or(0.0), 77.0));
  EXPECT(q1.CellAt(7, 5) && q1.CellAt(7, 5)->raw_value == "#DIV/0!");
  EXPECT(q1.CellAt(7, 6) && q1.CellAt(7, 6)->bool_value == true);

  // Verify 3: Array constants & broadcasting
  EXPECT(q1.CellAt(8, 1) && Near(q1.CellAt(8, 1)->numeric_value.value_or(0.0), 21.0));
  EXPECT(q1.CellAt(8, 2) && Near(q1.CellAt(8, 2)->numeric_value.value_or(0.0), 120.0));
  EXPECT(q1.CellAt(8, 3) && Near(q1.CellAt(8, 3)->numeric_value.value_or(0.0), 12.0)); // 3+4+5
  EXPECT(q1.CellAt(8, 4) && Near(q1.CellAt(8, 4)->numeric_value.value_or(0.0), 12.0));
  EXPECT(q1.CellAt(8, 5) && Near(q1.CellAt(8, 5)->numeric_value.value_or(0.0), 10.0)); // 5 + 5
  EXPECT(q1.CellAt(8, 6) && q1.CellAt(8, 6)->DisplayText() == "Lo,Lo,Hi,Hi");

  // Verify 4: Spill range '#'
  EXPECT(q1.CellAt(10, 3) && Near(q1.CellAt(10, 3)->numeric_value.value_or(0.0), 50.0));
  EXPECT(q1.CellAt(10, 4) && Near(q1.CellAt(10, 4)->numeric_value.value_or(0.0), 100.0));

  // Verify 5: 3D cross-sheet
  EXPECT(q1.CellAt(15, 1) && Near(q1.CellAt(15, 1)->numeric_value.value_or(0.0), 120.0)); // 10+25+35+50
  EXPECT(q1.CellAt(15, 2) && Near(q1.CellAt(15, 2)->numeric_value.value_or(0.0), 30.0));
  EXPECT(q1.CellAt(15, 3) && Near(q1.CellAt(15, 3)->numeric_value.value_or(0.0), 3.0));

  // Verify 6: _xlfn. + _xlpm.
  EXPECT(q1.CellAt(16, 1) && Near(q1.CellAt(16, 1)->numeric_value.value_or(0.0), 60.0));

  // Verify 7: Full structured table syntax
  EXPECT(ts.CellAt(2, 5) && Near(ts.CellAt(2, 5)->numeric_value.value_or(0.0), 30.0));
  EXPECT(ts.CellAt(3, 5) && Near(ts.CellAt(3, 5)->numeric_value.value_or(0.0), 50.0));
  EXPECT(ts.CellAt(4, 5) && Near(ts.CellAt(4, 5)->numeric_value.value_or(0.0), 80.0));
  EXPECT(ts.CellAt(6, 2) && Near(ts.CellAt(6, 2)->numeric_value.value_or(0.0), 4.0));   // 4 headers
  EXPECT(ts.CellAt(6, 3) && Near(ts.CellAt(6, 3)->numeric_value.value_or(0.0), 120.0)); // 35+5+80
  EXPECT(ts.CellAt(6, 4) && Near(ts.CellAt(6, 4)->numeric_value.value_or(0.0), 40.0));  // 10+3+25+2
  EXPECT(ts.CellAt(6, 5) && Near(ts.CellAt(6, 5)->numeric_value.value_or(0.0), 16.0));  // 4x4 cells
}

void TestFormulaEngineF2LookupDynamicArrayAndAggregate() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("LookupLab");
  auto* wb = doc.AsWorkbook();
  EXPECT(wb != nullptr);
  wb->sheets[0].name = "Data";
  wb->sheets.push_back(Worksheet{.name = "Summary"});
  wb->sheets.push_back(Worksheet{.name = "Archive"});

  auto& ws = wb->sheets[0];
  // Table A1:D7 (Region, Quarter, Name, Sales)
  ws.SetCellInput(1, 1, "Region"); ws.SetCellInput(1, 2, "Quarter"); ws.SetCellInput(1, 3, "Name"); ws.SetCellInput(1, 4, "Sales");
  ws.SetCellInput(2, 1, "East");   ws.SetCellInput(2, 2, "Q1");      ws.SetCellInput(2, 3, "Alice"); ws.SetCellInput(2, 4, "100");
  ws.SetCellInput(3, 1, "West");   ws.SetCellInput(3, 2, "Q1");      ws.SetCellInput(3, 3, "Bob");   ws.SetCellInput(3, 4, "250");
  ws.SetCellInput(4, 1, "East");   ws.SetCellInput(4, 2, "Q2");      ws.SetCellInput(4, 3, "Cara");  ws.SetCellInput(4, 4, "150");
  ws.SetCellInput(5, 1, "West");   ws.SetCellInput(5, 2, "Q2");      ws.SetCellInput(5, 3, "Dan");   ws.SetCellInput(5, 4, "200");
  ws.SetCellInput(6, 1, "East");   ws.SetCellInput(6, 2, "Q1");      ws.SetCellInput(6, 3, "Eve");   ws.SetCellInput(6, 4, "50");

  // 1. XMATCH: exact, next smaller (-1), next larger (1), wildcard (2), reverse (-1), binary search (2)
  ws.SetCellInput(1, 6, "=XMATCH(\"Cara\", C2:C6)");
  ws.SetCellInput(2, 6, "=XMATCH(120, {50,100,150,200,250}, -1)");
  ws.SetCellInput(3, 6, "=XMATCH(120, {50,100,150,200,250}, 1)");
  ws.SetCellInput(4, 6, "=XMATCH(\"E*\", C2:C6, 2)");
  ws.SetCellInput(5, 6, "=XMATCH(\"East\", A2:A6, 0, -1)");
  ws.SetCellInput(6, 6, "=XMATCH(200, {50,100,150,200,250}, 0, 2)");

  // 2. SORTBY: sort names by Region asc, then Sales desc
  ws.SetCellInput(1, 8, "=SORTBY(C2:C6, A2:A6, 1, D2:D6, -1)"); // H1:H5 = Cara(150), Alice(100), Eve(50), Bob(250), Dan(200)

  // 3. EXPAND, WRAPROWS, WRAPCOLS
  ws.SetCellInput(1, 10, "=EXPAND({1,2}, 2, 3, 0)");       // J1:L2 -> {1,2,0; 0,0,0}
  ws.SetCellInput(4, 10, "=WRAPROWS({1,2,3,4,5}, 2, -1)"); // J4:K6 -> {1,2; 3,4; 5,-1}
  ws.SetCellInput(8, 10, "=WRAPCOLS({1,2,3,4,5}, 2, 0)");  // J8:L9 -> {1,3,5; 2,4,0}

  // 4. GROUPBY & PIVOTBY (on Summary sheet for clean layout)
  auto& sum_ws = wb->sheets[1];
  sum_ws.SetCellInput(1, 1, "=GROUPBY(Data!A1:A6, Data!D1:D6, SUM, 3, 1, -2)");
  sum_ws.SetCellInput(8, 1, "=PIVOTBY(Data!A1:A6, Data!B1:B6, Data!D1:D6, SUM, 3, 1, 0, 1)");

  // 5. AGGREGATE: ignore errors (6), ignore hidden rows (5), LARGE(14), QUARTILE.INC(17)
  ws.SetCellInput(10, 1, "10");
  ws.SetCellInput(11, 1, "=1/0"); // error cell
  ws.SetCellInput(12, 1, "30");
  ws.SetCellInput(13, 1, "20");
  ws.SetCellInput(14, 1, "40");
  // Hide row 13 (value 20)
  for (auto& r : ws.rows) {
    if (r.row_index == 13) r.hidden = true;
  }
  ws.SetCellInput(10, 3, "=AGGREGATE(9, 6, A10:A14)");      // SUM ignore errors: 10+30+20+40 = 100
  ws.SetCellInput(11, 3, "=AGGREGATE(9, 7, A10:A14)");      // SUM ignore hidden & errors: 10+30+40 = 80
  ws.SetCellInput(12, 3, "=AGGREGATE(14, 6, A10:A14, 2)");  // 2nd LARGE ignoring errors: 30
  ws.SetCellInput(13, 3, "=AGGREGATE(17, 6, A10:A14, 2)");  // Median/Q2 ignoring errors: 25

  // 6. ADDRESS, FORMULATEXT, SHEET, SHEETS, HYPERLINK, AREAS
  ws.SetCellInput(15, 1, "=ADDRESS(2, 3)");
  ws.SetCellInput(15, 2, "=ADDRESS(2, 3, 4, TRUE, \"My Sheet\")");
  ws.SetCellInput(15, 3, "=ADDRESS(2, 3, 2, FALSE)");
  ws.SetCellInput(15, 4, "=FORMULATEXT(C10)");
  ws.SetCellInput(15, 5, "=SHEET()");
  ws.SetCellInput(15, 6, "=SHEET(\"Archive\")");
  ws.SetCellInput(15, 7, "=SHEETS()");
  ws.SetCellInput(15, 8, "=SHEETS(Data:Summary!A1)");
  ws.SetCellInput(16, 1, "=HYPERLINK(\"https://example.com\", \"Docs\")");
  ws.SetCellInput(16, 2, "=AREAS((A1:B2, C3:D4, E5))");

  // 7. RAND, RANDBETWEEN, RANDARRAY
  ws.SetCellInput(17, 1, "=RAND()");
  ws.SetCellInput(17, 2, "=RANDBETWEEN(10, 20)");
  ws.SetCellInput(18, 1, "=RANDARRAY(2, 3, 1, 5, TRUE)");

  wb->RecalculateFormulas();

  // Verify 1: XMATCH
  EXPECT(ws.CellAt(1, 6) && Near(ws.CellAt(1, 6)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(2, 6) && Near(ws.CellAt(2, 6)->numeric_value.value_or(0.0), 2.0));
  EXPECT(ws.CellAt(3, 6) && Near(ws.CellAt(3, 6)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(4, 6) && Near(ws.CellAt(4, 6)->numeric_value.value_or(0.0), 5.0));
  EXPECT(ws.CellAt(5, 6) && Near(ws.CellAt(5, 6)->numeric_value.value_or(0.0), 5.0));
  EXPECT(ws.CellAt(6, 6) && Near(ws.CellAt(6, 6)->numeric_value.value_or(0.0), 4.0));

  // Verify 2: SORTBY
  EXPECT(ws.CellAt(1, 8) && ws.CellAt(1, 8)->DisplayText() == "Cara");
  EXPECT(ws.CellAt(2, 8) && ws.CellAt(2, 8)->DisplayText() == "Alice");
  EXPECT(ws.CellAt(3, 8) && ws.CellAt(3, 8)->DisplayText() == "Eve");
  EXPECT(ws.CellAt(4, 8) && ws.CellAt(4, 8)->DisplayText() == "Bob");
  EXPECT(ws.CellAt(5, 8) && ws.CellAt(5, 8)->DisplayText() == "Dan");

  // Verify 3: EXPAND, WRAPROWS, WRAPCOLS
  EXPECT(ws.CellAt(1, 10) && Near(ws.CellAt(1, 10)->numeric_value.value_or(0.0), 1.0));
  EXPECT(ws.CellAt(1, 12) && Near(ws.CellAt(1, 12)->numeric_value.value_or(0.0), 0.0));
  EXPECT(ws.CellAt(2, 11) && Near(ws.CellAt(2, 11)->numeric_value.value_or(0.0), 0.0));
  EXPECT(ws.CellAt(6, 10) && Near(ws.CellAt(6, 10)->numeric_value.value_or(0.0), 5.0));
  EXPECT(ws.CellAt(6, 11) && Near(ws.CellAt(6, 11)->numeric_value.value_or(0.0), -1.0));
  EXPECT(ws.CellAt(8, 11) && Near(ws.CellAt(8, 11)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(9, 12) && Near(ws.CellAt(9, 12)->numeric_value.value_or(0.0), 0.0));

  // Verify 4: GROUPBY (Header + West=450, East=300, Total=750) & PIVOTBY
  EXPECT(sum_ws.CellAt(1, 1) && sum_ws.CellAt(1, 1)->DisplayText() == "Region");
  EXPECT(sum_ws.CellAt(2, 1) && sum_ws.CellAt(2, 1)->DisplayText() == "West");
  EXPECT(sum_ws.CellAt(2, 2) && Near(sum_ws.CellAt(2, 2)->numeric_value.value_or(0.0), 450.0));
  EXPECT(sum_ws.CellAt(3, 1) && sum_ws.CellAt(3, 1)->DisplayText() == "East");
  EXPECT(sum_ws.CellAt(3, 2) && Near(sum_ws.CellAt(3, 2)->numeric_value.value_or(0.0), 300.0));
  EXPECT(sum_ws.CellAt(4, 1) && sum_ws.CellAt(4, 1)->DisplayText() == "Total");
  EXPECT(sum_ws.CellAt(4, 2) && Near(sum_ws.CellAt(4, 2)->numeric_value.value_or(0.0), 750.0));
  // PIVOTBY: Row 8 hdr (Region, Q1, Q2, Total), Row 9 East (150, 150, 300), Row 10 West (250, 200, 450), Row 11 Total (400, 350, 750)
  EXPECT(sum_ws.CellAt(9, 2) && Near(sum_ws.CellAt(9, 2)->numeric_value.value_or(0.0), 150.0));
  EXPECT(sum_ws.CellAt(10, 4) && Near(sum_ws.CellAt(10, 4)->numeric_value.value_or(0.0), 450.0));
  EXPECT(sum_ws.CellAt(11, 4) && Near(sum_ws.CellAt(11, 4)->numeric_value.value_or(0.0), 750.0));

  // Verify 5: AGGREGATE
  EXPECT(ws.CellAt(10, 3) && Near(ws.CellAt(10, 3)->numeric_value.value_or(0.0), 100.0));
  EXPECT(ws.CellAt(11, 3) && Near(ws.CellAt(11, 3)->numeric_value.value_or(0.0), 80.0));
  EXPECT(ws.CellAt(12, 3) && Near(ws.CellAt(12, 3)->numeric_value.value_or(0.0), 30.0));
  EXPECT(ws.CellAt(13, 3) && Near(ws.CellAt(13, 3)->numeric_value.value_or(0.0), 25.0));

  // Verify 6: ADDRESS, FORMULATEXT, SHEET, SHEETS, HYPERLINK, AREAS
  EXPECT(ws.CellAt(15, 1) && ws.CellAt(15, 1)->DisplayText() == "$C$2");
  EXPECT(ws.CellAt(15, 2) && ws.CellAt(15, 2)->DisplayText() == "'My Sheet'!C2");
  EXPECT(ws.CellAt(15, 3) && ws.CellAt(15, 3)->DisplayText() == "R2C[3]");
  EXPECT(ws.CellAt(15, 4) && ws.CellAt(15, 4)->DisplayText() == "=AGGREGATE(9, 6, A10:A14)");
  EXPECT(ws.CellAt(15, 5) && Near(ws.CellAt(15, 5)->numeric_value.value_or(0.0), 1.0));
  EXPECT(ws.CellAt(15, 6) && Near(ws.CellAt(15, 6)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(15, 7) && Near(ws.CellAt(15, 7)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(15, 8) && Near(ws.CellAt(15, 8)->numeric_value.value_or(0.0), 2.0));
  EXPECT(ws.CellAt(16, 1) && ws.CellAt(16, 1)->DisplayText() == "Docs");
  EXPECT(ws.CellAt(16, 2) && Near(ws.CellAt(16, 2)->numeric_value.value_or(0.0), 3.0));

  // Verify 7: RAND, RANDBETWEEN, RANDARRAY
  EXPECT(ws.CellAt(17, 1) && ws.CellAt(17, 1)->numeric_value.has_value() &&
         *ws.CellAt(17, 1)->numeric_value >= 0.0 && *ws.CellAt(17, 1)->numeric_value < 1.0);
  EXPECT(ws.CellAt(17, 2) && ws.CellAt(17, 2)->numeric_value.has_value() &&
         *ws.CellAt(17, 2)->numeric_value >= 10.0 && *ws.CellAt(17, 2)->numeric_value <= 20.0);
  for (std::uint32_t r = 18; r <= 19; ++r) {
    for (std::uint32_t c = 1; c <= 3; ++c) {
      EXPECT(ws.CellAt(r, c) && ws.CellAt(r, c)->numeric_value.has_value());
      const double v = *ws.CellAt(r, c)->numeric_value;
      EXPECT(v >= 1.0 && v <= 5.0 && std::fabs(v - std::round(v)) < 1e-9);
    }
  }
}

void TestFormulaEngineF3FinancialAndDateTime() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("FinDate");
  auto* wb = doc.AsWorkbook();
  EXPECT(wb != nullptr);
  auto& ws = wb->sheets[0];

  // Cash flows for MIRR: A1:A6 = -120000, 39000, 30000, 21000, 37000, 46000 (Microsoft Excel docs example: MIRR = 12.6094%)
  ws.SetCellInput(1, 1, "-120000");
  ws.SetCellInput(2, 1, "39000");
  ws.SetCellInput(3, 1, "30000");
  ws.SetCellInput(4, 1, "21000");
  ws.SetCellInput(5, 1, "37000");
  ws.SetCellInput(6, 1, "46000");

  // 1. Financial TVM (with type=0 and type=1, omitted optional fv)
  ws.SetCellInput(1, 2, "=PMT(8%/12, 10, 10000)");                  // -1037.0321
  ws.SetCellInput(2, 2, "=PMT(8%/12, 10, 10000, , 1)");             // -1030.1643
  ws.SetCellInput(3, 2, "=NPER(12%/12, -100, -1000, 10000, 1)");    // 59.673865
  ws.SetCellInput(4, 2, "=RATE(48, -200, 8000)");                   // 0.00770147 (0.77%/mo)
  ws.SetCellInput(5, 2, "=IPMT(10%/12, 1, 36, 8000)");              // -66.666667
  ws.SetCellInput(6, 2, "=PPMT(10%/12, 1, 36, 8000)");              // -191.4708
  ws.SetCellInput(7, 2, "=IPMT(10%/12, 1, 36, 8000) + PPMT(10%/12, 1, 36, 8000) - PMT(10%/12, 36, 8000)"); // 0
  ws.SetCellInput(8, 2, "=CUMIPMT(9%/12, 360, 125000, 13, 24, 0)"); // -11135.2321
  ws.SetCellInput(9, 2, "=CUMPRINC(9%/12, 360, 125000, 13, 24, 0)");// -934.1071

  // 2. MIRR, EFFECT, NOMINAL, Depreciation (DDB, SYD, DB, VDB), FVSCHEDULE
  ws.SetCellInput(1, 3, "=MIRR(A1:A6, 10%, 12%)");                  // 0.12609413
  ws.SetCellInput(2, 3, "=EFFECT(5.25%, 4)");                       // 0.05354267
  ws.SetCellInput(3, 3, "=NOMINAL(EFFECT(5.25%, 4), 4)");           // 0.0525
  ws.SetCellInput(4, 3, "=DDB(2400, 300, 10, 1, 2)");               // 480
  ws.SetCellInput(5, 3, "=SYD(30000, 7500, 10, 1)");                // 4090.9091
  ws.SetCellInput(6, 3, "=DB(1000000, 100000, 6, 1, 7)");           // 186083.3333
  ws.SetCellInput(7, 3, "=VDB(2400, 300, 10, 0, 1)");               // 480
  ws.SetCellInput(8, 3, "=FVSCHEDULE(1000, {0.09, 0.11, 0.10})");   // 1330.89

  // 3. Date & Time: WORKDAY, WORKDAY.INTL, NETWORKDAYS (+holidays), NETWORKDAYS.INTL, WEEKNUM, ISOWEEKNUM, YEARFRAC, DAYS360, DATEVALUE, TIMEVALUE
  ws.SetCellInput(10, 1, "=DATE(2026, 1, 1)"); // Holiday: Thu Jan 1, 2026
  ws.SetCellInput(1, 4, "=WORKDAY(DATE(2025, 12, 31), 2, A10)");                          // Mon Jan 5, 2026 (skips Jan 1 + Sat/Sun)
  ws.SetCellInput(2, 4, "=WORKDAY.INTL(DATE(2026, 1, 1), 3, \"0000110\")");               // Fri/Sat weekend -> Jan 2(Fri,wknd), Jan 3(Sat,wknd), Jan 4(Sun,1), Jan 5(Mon,2), Jan 6(Tue,3)
  ws.SetCellInput(3, 4, "=NETWORKDAYS(DATE(2025, 12, 29), DATE(2026, 1, 2), A10)");       // 4 workdays (Mon..Fri minus Thu Jan 1)
  ws.SetCellInput(4, 4, "=NETWORKDAYS.INTL(DATE(2026, 1, 1), DATE(2026, 1, 7), 11)");     // Sun-only weekend -> 6 workdays
  ws.SetCellInput(5, 4, "=WEEKNUM(DATE(2026, 1, 5), 2)");                                 // Week 2 (Mon start)
  ws.SetCellInput(6, 4, "=ISOWEEKNUM(DATE(2026, 1, 1))");                                 // ISO week 1 of 2026 (Thu)
  ws.SetCellInput(7, 4, "=DAYS360(DATE(2026, 1, 30), DATE(2026, 3, 31), FALSE)");         // 60
  ws.SetCellInput(8, 4, "=YEARFRAC(DATE(2026, 1, 1), DATE(2026, 7, 1), 0)");              // 0.5
  ws.SetCellInput(9, 4, "=DATEVALUE(\"2026-06-15\") - DATE(2026, 6, 15)");                // 0
  ws.SetCellInput(10, 4, "=DATEVALUE(\"2026\xE5\xB9\xB4" "6\xE6\x9C\x88" "15\xE6\x97\xA5\") - DATE(2026, 6, 15)"); // 0
  ws.SetCellInput(11, 4, "=TIMEVALUE(\"2:30 PM\")");                                      // 14.5 / 24 = 0.60416667

  wb->RecalculateFormulas();

  auto near_tol = [](double a, double b, double tol) { return std::fabs(a - b) <= tol; };

  // Verify Financial
  EXPECT(ws.CellAt(1, 2) && near_tol(ws.CellAt(1, 2)->numeric_value.value_or(0.0), -1037.0321, 1e-3));
  EXPECT(ws.CellAt(2, 2) && near_tol(ws.CellAt(2, 2)->numeric_value.value_or(0.0), -1030.1643, 1e-3));
  EXPECT(ws.CellAt(3, 2) && near_tol(ws.CellAt(3, 2)->numeric_value.value_or(0.0), 59.6739, 1e-3));
  EXPECT(ws.CellAt(4, 2) && near_tol(ws.CellAt(4, 2)->numeric_value.value_or(0.0), 0.00770147, 1e-5));
  EXPECT(ws.CellAt(5, 2) && near_tol(ws.CellAt(5, 2)->numeric_value.value_or(0.0), -66.6667, 1e-3));
  EXPECT(ws.CellAt(6, 2) && near_tol(ws.CellAt(6, 2)->numeric_value.value_or(0.0), -191.4708, 1e-3));
  EXPECT(ws.CellAt(7, 2) && near_tol(ws.CellAt(7, 2)->numeric_value.value_or(1.0), 0.0, 1e-6));
  EXPECT(ws.CellAt(8, 2) && near_tol(ws.CellAt(8, 2)->numeric_value.value_or(0.0), -11135.2321, 1e-2));
  EXPECT(ws.CellAt(9, 2) && near_tol(ws.CellAt(9, 2)->numeric_value.value_or(0.0), -934.1071, 1e-2));

  EXPECT(ws.CellAt(1, 3) && near_tol(ws.CellAt(1, 3)->numeric_value.value_or(0.0), 0.126094, 1e-4));
  EXPECT(ws.CellAt(2, 3) && near_tol(ws.CellAt(2, 3)->numeric_value.value_or(0.0), 0.0535427, 1e-5));
  EXPECT(ws.CellAt(3, 3) && near_tol(ws.CellAt(3, 3)->numeric_value.value_or(0.0), 0.0525, 1e-6));
  EXPECT(ws.CellAt(4, 3) && near_tol(ws.CellAt(4, 3)->numeric_value.value_or(0.0), 480.0, 1e-6));
  EXPECT(ws.CellAt(5, 3) && near_tol(ws.CellAt(5, 3)->numeric_value.value_or(0.0), 4090.9091, 1e-3));
  EXPECT(ws.CellAt(6, 3) && near_tol(ws.CellAt(6, 3)->numeric_value.value_or(0.0), 186083.3333, 1e-2));
  EXPECT(ws.CellAt(7, 3) && near_tol(ws.CellAt(7, 3)->numeric_value.value_or(0.0), 480.0, 1e-6));
  EXPECT(ws.CellAt(8, 3) && near_tol(ws.CellAt(8, 3)->numeric_value.value_or(0.0), 1330.89, 1e-4));

  // Verify Date & Time
  ws.SetCellInput(12, 4, "=DATE(2026, 1, 5)");
  ws.SetCellInput(13, 4, "=DATE(2026, 1, 6)");
  wb->RecalculateFormulas();
  EXPECT(ws.CellAt(1, 4) && Near(ws.CellAt(1, 4)->numeric_value.value_or(0.0), ws.CellAt(12, 4)->numeric_value.value_or(-1.0)));
  EXPECT(ws.CellAt(2, 4) && Near(ws.CellAt(2, 4)->numeric_value.value_or(0.0), ws.CellAt(13, 4)->numeric_value.value_or(-1.0)));
  EXPECT(ws.CellAt(3, 4) && Near(ws.CellAt(3, 4)->numeric_value.value_or(0.0), 4.0));
  EXPECT(ws.CellAt(4, 4) && Near(ws.CellAt(4, 4)->numeric_value.value_or(0.0), 6.0));
  EXPECT(ws.CellAt(5, 4) && Near(ws.CellAt(5, 4)->numeric_value.value_or(0.0), 2.0));
  EXPECT(ws.CellAt(6, 4) && Near(ws.CellAt(6, 4)->numeric_value.value_or(0.0), 1.0));
  EXPECT(ws.CellAt(7, 4) && Near(ws.CellAt(7, 4)->numeric_value.value_or(0.0), 60.0));
  EXPECT(ws.CellAt(8, 4) && Near(ws.CellAt(8, 4)->numeric_value.value_or(0.0), 0.5));
  EXPECT(ws.CellAt(9, 4) && Near(ws.CellAt(9, 4)->numeric_value.value_or(1.0), 0.0));
  EXPECT(ws.CellAt(10, 4) && Near(ws.CellAt(10, 4)->numeric_value.value_or(1.0), 0.0));
  EXPECT(ws.CellAt(11, 4) && near_tol(ws.CellAt(11, 4)->numeric_value.value_or(0.0), 14.5 / 24.0, 1e-6));
}

void TestFormulaEngineF4StatsDistributionsRegressionAndMatrix() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("StatsLab");
  auto* wb = doc.AsWorkbook();
  EXPECT(wb != nullptr);
  auto& ws = wb->sheets[0];

  // Sample dataset A1:A6 = 2, 4, 4, 4, 5, 5, 7, 9
  const double sample[8] = {2, 4, 4, 4, 5, 5, 7, 9};
  for (std::uint32_t i = 0; i < 8; ++i) ws.SetCellInput(i + 1, 1, std::to_string(static_cast<int>(sample[i])));

  // Paired regression data: X in B1:B5 = 1,2,3,4,5; Y in C1:C5 = 3,5,7,9,11 (exact y = 2x + 1)
  for (std::uint32_t i = 0; i < 5; ++i) {
    ws.SetCellInput(i + 1, 2, std::to_string(i + 1));
    ws.SetCellInput(i + 1, 3, std::to_string(2 * (i + 1) + 1));
  }

  // 1. Descriptive stats & ranking
  ws.SetCellInput(1, 5, "=STDEV.P(A1:A8)");                   // 2.0
  ws.SetCellInput(2, 5, "=VAR.P(A1:A8)");                     // 4.0
  ws.SetCellInput(3, 5, "=STDEV.S(A1:A8)");                   // sqrt(32/7) = 2.13809
  ws.SetCellInput(4, 5, "=VAR.S(A1:A8)");                     // 32/7 = 4.571429
  ws.SetCellInput(5, 5, "=MODE.SNGL(A1:A8)");                 // 4
  ws.SetCellInput(6, 5, "=QUARTILE.INC(A1:A8, 3)");           // 5.5
  ws.SetCellInput(7, 5, "=PERCENTILE.EXC({1,2,3,4}, 0.5)");   // 2.5
  ws.SetCellInput(8, 5, "=PERCENTRANK.INC({1,2,3,4,5}, 3)");  // 0.5
  ws.SetCellInput(9, 5, "=RANK.AVG(4, A1:A8, 1)");            // positions 2,3,4 -> avg 3.0
  ws.SetCellInput(10, 5, "=GEOMEAN({4, 16})");                // 8
  ws.SetCellInput(11, 5, "=HARMEAN({2, 6})");                 // 3
  ws.SetCellInput(12, 5, "=TRIMMEAN({1,2,3,4,5,100}, 0.4)");  // trims 1 from each end -> mean(2,3,4,5) = 3.5
  ws.SetCellInput(13, 5, "=DEVSQ(A1:A8)");                    // 32
  ws.SetCellInput(14, 5, "=AVEDEV(A1:A8)");                   // 1.5
  ws.SetCellInput(15, 5, "=SKEW({3,4,5,2,3,4,5,6,4,7})");     // 0.359543
  ws.SetCellInput(16, 5, "=KURT({3,4,5,2,3,4,5,6,4,7})");     // -0.1517996
  ws.SetCellInput(17, 5, "=FREQUENCY(A1:A8, {4, 6})");        // spills E17:E19 -> 4, 2, 2

  // 2. Regression & covariance
  ws.SetCellInput(1, 6, "=SLOPE(C1:C5, B1:B5)");              // 2.0
  ws.SetCellInput(2, 6, "=INTERCEPT(C1:C5, B1:B5)");          // 1.0
  ws.SetCellInput(3, 6, "=RSQ(C1:C5, B1:B5)");                // 1.0
  ws.SetCellInput(4, 6, "=COVARIANCE.P(B1:B5, C1:C5)");       // 4.0
  ws.SetCellInput(5, 6, "=COVARIANCE.S(B1:B5, C1:C5)");       // 5.0
  ws.SetCellInput(6, 6, "=STEYX({2,3,9,1,8,7,5}, {6,5,11,7,5,4,4})"); // 3.305719 (Excel docs example)
  ws.SetCellInput(7, 6, "=LINEST(C1:C5, B1:B5)");             // spills F7=2, G7=1
  ws.SetCellInput(9, 6, "=TREND(C1:C5, B1:B5, {6; 7})");      // spills F9=13, F10=15
  ws.SetCellInput(12, 6, "=GROWTH({2;4;8;16}, {1;2;3;4}, {5})"); // 32

  // 3. Probability distributions
  ws.SetCellInput(1, 8, "=NORM.S.DIST(1.95996398454, TRUE)"); // 0.975
  ws.SetCellInput(2, 8, "=NORM.S.INV(0.975)");                // 1.959964
  ws.SetCellInput(3, 8, "=NORM.DIST(42, 40, 1.5, TRUE)");     // 0.90878878
  ws.SetCellInput(4, 8, "=NORM.INV(0.90878878, 40, 1.5)");    // 42.0
  ws.SetCellInput(5, 8, "=CONFIDENCE.NORM(0.05, 2.5, 50)");   // 0.692952
  ws.SetCellInput(6, 8, "=T.DIST.2T(2.22813885, 10)");        // 0.05
  ws.SetCellInput(7, 8, "=T.INV.2T(0.05, 10)");               // 2.228139
  ws.SetCellInput(8, 8, "=CHISQ.DIST(18.307038, 10, TRUE)");  // 0.95
  ws.SetCellInput(9, 8, "=BINOM.DIST(6, 10, 0.5, FALSE)");    // 0.205078125
  ws.SetCellInput(10, 8, "=POISSON.DIST(2, 5, TRUE)");        // 0.12465202

  // 4. Matrix algebra: MMULT, MDETERM, MINVERSE
  ws.SetCellInput(1, 10, "=MDETERM({1,3,8,5; 1,3,6,1; 1,1,1,0; 7,3,10,2})"); // 88 (Excel docs example)
  ws.SetCellInput(3, 10, "=MMULT({1,2;3,4}, {5,6;7,8})");                   // J3:K4 = {19,22; 43,50}
  ws.SetCellInput(6, 10, "=MINVERSE({4,7; 2,6})");                          // J6:K7 = {0.6,-0.7; -0.2,0.4}
  ws.SetCellInput(9, 10, "=SUM(MMULT({4,7;2,6}, MINVERSE({4,7;2,6})))");    // Trace of I_2 = 2.0

  wb->RecalculateFormulas();

  auto near_tol = [](double a, double b, double tol) { return std::fabs(a - b) <= tol; };

  // Verify 1: Descriptive stats
  EXPECT(ws.CellAt(1, 5) && near_tol(ws.CellAt(1, 5)->numeric_value.value_or(0.0), 2.0, 1e-6));
  EXPECT(ws.CellAt(2, 5) && near_tol(ws.CellAt(2, 5)->numeric_value.value_or(0.0), 4.0, 1e-6));
  EXPECT(ws.CellAt(3, 5) && near_tol(ws.CellAt(3, 5)->numeric_value.value_or(0.0), 2.13809, 1e-4));
  EXPECT(ws.CellAt(4, 5) && near_tol(ws.CellAt(4, 5)->numeric_value.value_or(0.0), 4.571429, 1e-4));
  EXPECT(ws.CellAt(5, 5) && Near(ws.CellAt(5, 5)->numeric_value.value_or(0.0), 4.0));
  EXPECT(ws.CellAt(6, 5) && Near(ws.CellAt(6, 5)->numeric_value.value_or(0.0), 5.5));
  EXPECT(ws.CellAt(7, 5) && Near(ws.CellAt(7, 5)->numeric_value.value_or(0.0), 2.5));
  EXPECT(ws.CellAt(8, 5) && Near(ws.CellAt(8, 5)->numeric_value.value_or(0.0), 0.5));
  EXPECT(ws.CellAt(9, 5) && Near(ws.CellAt(9, 5)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(10, 5) && Near(ws.CellAt(10, 5)->numeric_value.value_or(0.0), 8.0));
  EXPECT(ws.CellAt(11, 5) && Near(ws.CellAt(11, 5)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(12, 5) && Near(ws.CellAt(12, 5)->numeric_value.value_or(0.0), 3.5));
  EXPECT(ws.CellAt(13, 5) && Near(ws.CellAt(13, 5)->numeric_value.value_or(0.0), 32.0));
  EXPECT(ws.CellAt(14, 5) && Near(ws.CellAt(14, 5)->numeric_value.value_or(0.0), 1.5));
  EXPECT(ws.CellAt(15, 5) && near_tol(ws.CellAt(15, 5)->numeric_value.value_or(0.0), 0.359543, 1e-4));
  EXPECT(ws.CellAt(16, 5) && near_tol(ws.CellAt(16, 5)->numeric_value.value_or(0.0), -0.1517996, 1e-4));
  EXPECT(ws.CellAt(17, 5) && Near(ws.CellAt(17, 5)->numeric_value.value_or(0.0), 4.0));
  EXPECT(ws.CellAt(18, 5) && Near(ws.CellAt(18, 5)->numeric_value.value_or(0.0), 2.0));
  EXPECT(ws.CellAt(19, 5) && Near(ws.CellAt(19, 5)->numeric_value.value_or(0.0), 2.0));

  // Verify 2: Regression
  EXPECT(ws.CellAt(1, 6) && Near(ws.CellAt(1, 6)->numeric_value.value_or(0.0), 2.0));
  EXPECT(ws.CellAt(2, 6) && Near(ws.CellAt(2, 6)->numeric_value.value_or(0.0), 1.0));
  EXPECT(ws.CellAt(3, 6) && Near(ws.CellAt(3, 6)->numeric_value.value_or(0.0), 1.0));
  EXPECT(ws.CellAt(4, 6) && Near(ws.CellAt(4, 6)->numeric_value.value_or(0.0), 4.0));
  EXPECT(ws.CellAt(5, 6) && Near(ws.CellAt(5, 6)->numeric_value.value_or(0.0), 5.0));
  EXPECT(ws.CellAt(6, 6) && near_tol(ws.CellAt(6, 6)->numeric_value.value_or(0.0), 3.305719, 1e-4));
  EXPECT(ws.CellAt(7, 6) && Near(ws.CellAt(7, 6)->numeric_value.value_or(0.0), 2.0));
  EXPECT(ws.CellAt(7, 7) && Near(ws.CellAt(7, 7)->numeric_value.value_or(0.0), 1.0));
  EXPECT(ws.CellAt(9, 6) && Near(ws.CellAt(9, 6)->numeric_value.value_or(0.0), 13.0));
  EXPECT(ws.CellAt(10, 6) && Near(ws.CellAt(10, 6)->numeric_value.value_or(0.0), 15.0));
  EXPECT(ws.CellAt(12, 6) && near_tol(ws.CellAt(12, 6)->numeric_value.value_or(0.0), 32.0, 1e-6));

  // Verify 3: Distributions
  EXPECT(ws.CellAt(1, 8) && near_tol(ws.CellAt(1, 8)->numeric_value.value_or(0.0), 0.975, 1e-6));
  EXPECT(ws.CellAt(2, 8) && near_tol(ws.CellAt(2, 8)->numeric_value.value_or(0.0), 1.959964, 1e-5));
  EXPECT(ws.CellAt(3, 8) && near_tol(ws.CellAt(3, 8)->numeric_value.value_or(0.0), 0.90878878, 1e-6));
  EXPECT(ws.CellAt(4, 8) && near_tol(ws.CellAt(4, 8)->numeric_value.value_or(0.0), 42.0, 1e-4));
  EXPECT(ws.CellAt(5, 8) && near_tol(ws.CellAt(5, 8)->numeric_value.value_or(0.0), 0.692952, 1e-4));
  EXPECT(ws.CellAt(6, 8) && near_tol(ws.CellAt(6, 8)->numeric_value.value_or(0.0), 0.05, 1e-5));
  EXPECT(ws.CellAt(7, 8) && near_tol(ws.CellAt(7, 8)->numeric_value.value_or(0.0), 2.228139, 1e-4));
  EXPECT(ws.CellAt(8, 8) && near_tol(ws.CellAt(8, 8)->numeric_value.value_or(0.0), 0.95, 1e-5));
  EXPECT(ws.CellAt(9, 8) && near_tol(ws.CellAt(9, 8)->numeric_value.value_or(0.0), 0.205078125, 1e-6));
  EXPECT(ws.CellAt(10, 8) && near_tol(ws.CellAt(10, 8)->numeric_value.value_or(0.0), 0.12465202, 1e-6));

  // Verify 4: Matrix algebra
  EXPECT(ws.CellAt(1, 10) && near_tol(ws.CellAt(1, 10)->numeric_value.value_or(0.0), 88.0, 1e-6));
  EXPECT(ws.CellAt(3, 10) && Near(ws.CellAt(3, 10)->numeric_value.value_or(0.0), 19.0));
  EXPECT(ws.CellAt(3, 11) && Near(ws.CellAt(3, 11)->numeric_value.value_or(0.0), 22.0));
  EXPECT(ws.CellAt(4, 10) && Near(ws.CellAt(4, 10)->numeric_value.value_or(0.0), 43.0));
  EXPECT(ws.CellAt(4, 11) && Near(ws.CellAt(4, 11)->numeric_value.value_or(0.0), 50.0));
  EXPECT(ws.CellAt(6, 10) && near_tol(ws.CellAt(6, 10)->numeric_value.value_or(0.0), 0.6, 1e-6));
  EXPECT(ws.CellAt(6, 11) && near_tol(ws.CellAt(6, 11)->numeric_value.value_or(0.0), -0.7, 1e-6));
  EXPECT(ws.CellAt(7, 10) && near_tol(ws.CellAt(7, 10)->numeric_value.value_or(0.0), -0.2, 1e-6));
  EXPECT(ws.CellAt(7, 11) && near_tol(ws.CellAt(7, 11)->numeric_value.value_or(0.0), 0.4, 1e-6));
  EXPECT(ws.CellAt(9, 10) && near_tol(ws.CellAt(9, 10)->numeric_value.value_or(0.0), 2.0, 1e-6));
}

void TestFormulaEngineF5MathTextInfoDatabaseAndEngineering() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("EngLab");
  auto* wb = doc.AsWorkbook();
  EXPECT(wb != nullptr);
  auto& ws = wb->sheets[0];

  // 1. Math & Trig
  ws.SetCellInput(1, 1, "=MROUND(10, 3)");                  // 9
  ws.SetCellInput(2, 1, "=CEILING.MATH(-5.5, 2, 1)");       // -6 (away from zero)
  ws.SetCellInput(3, 1, "=FLOOR.MATH(-5.5, 2, 1)");         // -4 (toward zero)
  ws.SetCellInput(4, 1, "=TRUNC(8.9456, 2)");               // 8.94
  ws.SetCellInput(5, 1, "=QUOTIENT(17, 5)");                // 3
  ws.SetCellInput(6, 1, "=GCD(24, 36, 60)");                // 12
  ws.SetCellInput(7, 1, "=LCM(4, 6, 15)");                  // 60
  ws.SetCellInput(8, 1, "=FACT(5)");                        // 120
  ws.SetCellInput(9, 1, "=COMBIN(8, 2)");                   // 28
  ws.SetCellInput(10, 1, "=PERMUT(5, 3)");                  // 60
  ws.SetCellInput(11, 1, "=EVEN(3.1)");                     // 4
  ws.SetCellInput(12, 1, "=ODD(-2.2)");                     // -3
  ws.SetCellInput(13, 1, "=SUMSQ(3, 4)");                   // 25
  ws.SetCellInput(14, 1, "=SUMXMY2({2,3,9}, {6,5,11})");    // 16+4+4 = 24
  ws.SetCellInput(15, 1, "=DEGREES(ATAN2(1, 1))");          // 45
  ws.SetCellInput(16, 1, "=SINH(0) + COSH(0)");             // 1
  ws.SetCellInput(17, 1, "=ROMAN(2026)");                   // MMXXVI
  ws.SetCellInput(18, 1, "=ARABIC(\"MMXXVI\")");            // 2026
  ws.SetCellInput(19, 1, "=BASE(255, 16, 4)");              // 00FF
  ws.SetCellInput(20, 1, "=DECIMAL(\"FF\", 16)");           // 255

  // 2. Text & Information
  ws.SetCellInput(1, 2, "=NUMBERVALUE(\"1.234,56%\", \",\", \".\")"); // 12.3456
  ws.SetCellInput(2, 2, "=VALUETOTEXT(\"Hi\", 1)");                   // "\"Hi\""
  ws.SetCellInput(3, 2, "=ARRAYTOTEXT({1,2;3,4}, 1)");                // "{1,2;3,4}"
  ws.SetCellInput(4, 2, "=UNICODE(\"\xE4\xB8\xAD\")");                // 20013 (U+4E2D '中')
  ws.SetCellInput(5, 2, "=UNICHAR(20013)");                           // "中"
  ws.SetCellInput(6, 2, "=FIXED(1234.567, 1)");                       // "1,234.6"
  ws.SetCellInput(7, 2, "=DOLLAR(-1234.5, 2)");                       // "($1,234.50)"
  ws.SetCellInput(8, 2, "=T(\"abc\") & N(TRUE)");                     // "abc1"
  ws.SetCellInput(9, 2, "=ENCODEURL(\"a b&c\")");                     // "a%20b%26c"
  ws.SetCellInput(10, 2, "=ISERR(#DIV/0!)");                          // TRUE
  ws.SetCellInput(11, 2, "=ISERR(#N/A)");                             // FALSE
  ws.SetCellInput(12, 2, "=ISNA(#N/A)");                              // TRUE
  ws.SetCellInput(13, 2, "=ISFORMULA(A1)");                           // TRUE
  ws.SetCellInput(14, 2, "=ISEVEN(4) & ISODD(5)");                    // "TRUETRUE"
  ws.SetCellInput(15, 2, "=ERROR.TYPE(#REF!)");                       // 4
  ws.SetCellInput(16, 2, "=TYPE({1,2})");                             // 64
  ws.SetCellInput(17, 2, "=CELL(\"address\", C5)");                   // "$C$5"

  // 3. Database functions (Database in D1:F6, Criteria in H1:I3)
  ws.SetCellInput(1, 4, "Tree");   ws.SetCellInput(1, 5, "Height"); ws.SetCellInput(1, 6, "Yield");
  ws.SetCellInput(2, 4, "Apple");  ws.SetCellInput(2, 5, "18");     ws.SetCellInput(2, 6, "14");
  ws.SetCellInput(3, 4, "Pear");   ws.SetCellInput(3, 5, "12");     ws.SetCellInput(3, 6, "10");
  ws.SetCellInput(4, 4, "Cherry"); ws.SetCellInput(4, 5, "13");     ws.SetCellInput(4, 6, "9");
  ws.SetCellInput(5, 4, "Apple");  ws.SetCellInput(5, 5, "14");     ws.SetCellInput(5, 6, "10");
  ws.SetCellInput(6, 4, "Pear");   ws.SetCellInput(6, 5, "9");      ws.SetCellInput(6, 6, "8");
  // Criteria: Tree="Apple" AND Height>15, OR Tree="Cherry" -> matches row 2 (Yield=14) and row 4 (Yield=9)
  ws.SetCellInput(1, 8, "Tree");   ws.SetCellInput(1, 9, "Height");
  ws.SetCellInput(2, 8, "Apple");  ws.SetCellInput(2, 9, ">15");
  ws.SetCellInput(3, 8, "Cherry");
  // Single-match criteria for DGET in H5:I6
  ws.SetCellInput(5, 8, "Tree");   ws.SetCellInput(5, 9, "Height");
  ws.SetCellInput(6, 8, "Apple");  ws.SetCellInput(6, 9, ">15");

  ws.SetCellInput(8, 4, "=DSUM(D1:F6, \"Yield\", H1:I3)");     // 14 + 9 = 23
  ws.SetCellInput(9, 4, "=DAVERAGE(D1:F6, 3, H1:I3)");         // 11.5
  ws.SetCellInput(10, 4, "=DCOUNT(D1:F6, \"Yield\", H1:I3)");  // 2
  ws.SetCellInput(11, 4, "=DMAX(D1:F6, \"Height\", H1:I3)");   // 18
  ws.SetCellInput(12, 4, "=DMIN(D1:F6, \"Yield\", H1:I3)");    // 9
  ws.SetCellInput(13, 4, "=DGET(D1:F6, \"Yield\", H5:I6)");    // 14

  // 4. Base conversion, Bitwise, and Unit CONVERT
  ws.SetCellInput(1, 11, "=DEC2HEX(255, 4)");                  // "00FF"
  ws.SetCellInput(2, 11, "=HEX2DEC(\"FFFFFFFFFF\")");          // -1 (signed 40-bit two's complement)
  ws.SetCellInput(3, 11, "=DEC2BIN(13, 8)");                   // "00001101"
  ws.SetCellInput(4, 11, "=BIN2DEC(\"1111111111\")");          // -1 (signed 10-bit)
  ws.SetCellInput(5, 11, "=BITAND(13, 25)");                   // 9
  ws.SetCellInput(6, 11, "=BITOR(23, 10)");                    // 31
  ws.SetCellInput(7, 11, "=BITXOR(5, 3)");                     // 6
  ws.SetCellInput(8, 11, "=BITLSHIFT(4, 2)");                  // 16
  ws.SetCellInput(9, 11, "=BITRSHIFT(13, 2)");                 // 3
  ws.SetCellInput(10, 11, "=CONVERT(100, \"C\", \"F\")");      // 212
  ws.SetCellInput(11, 11, "=CONVERT(1, \"mi\", \"km\")");      // 1.609344
  ws.SetCellInput(12, 11, "=CONVERT(1, \"GB\", \"MB\")");      // 1024

  wb->RecalculateFormulas();

  auto near_tol = [](double a, double b, double tol) { return std::fabs(a - b) <= tol; };

  // Verify 1: Math & Trig
  EXPECT(ws.CellAt(1, 1) && Near(ws.CellAt(1, 1)->numeric_value.value_or(0.0), 9.0));
  EXPECT(ws.CellAt(2, 1) && Near(ws.CellAt(2, 1)->numeric_value.value_or(0.0), -6.0));
  EXPECT(ws.CellAt(3, 1) && Near(ws.CellAt(3, 1)->numeric_value.value_or(0.0), -4.0));
  EXPECT(ws.CellAt(4, 1) && Near(ws.CellAt(4, 1)->numeric_value.value_or(0.0), 8.94));
  EXPECT(ws.CellAt(5, 1) && Near(ws.CellAt(5, 1)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(6, 1) && Near(ws.CellAt(6, 1)->numeric_value.value_or(0.0), 12.0));
  EXPECT(ws.CellAt(7, 1) && Near(ws.CellAt(7, 1)->numeric_value.value_or(0.0), 60.0));
  EXPECT(ws.CellAt(8, 1) && Near(ws.CellAt(8, 1)->numeric_value.value_or(0.0), 120.0));
  EXPECT(ws.CellAt(9, 1) && Near(ws.CellAt(9, 1)->numeric_value.value_or(0.0), 28.0));
  EXPECT(ws.CellAt(10, 1) && Near(ws.CellAt(10, 1)->numeric_value.value_or(0.0), 60.0));
  EXPECT(ws.CellAt(11, 1) && Near(ws.CellAt(11, 1)->numeric_value.value_or(0.0), 4.0));
  EXPECT(ws.CellAt(12, 1) && Near(ws.CellAt(12, 1)->numeric_value.value_or(0.0), -3.0));
  EXPECT(ws.CellAt(13, 1) && Near(ws.CellAt(13, 1)->numeric_value.value_or(0.0), 25.0));
  EXPECT(ws.CellAt(14, 1) && Near(ws.CellAt(14, 1)->numeric_value.value_or(0.0), 24.0));
  EXPECT(ws.CellAt(15, 1) && near_tol(ws.CellAt(15, 1)->numeric_value.value_or(0.0), 45.0, 1e-6));
  EXPECT(ws.CellAt(16, 1) && Near(ws.CellAt(16, 1)->numeric_value.value_or(0.0), 1.0));
  EXPECT(ws.CellAt(17, 1) && ws.CellAt(17, 1)->DisplayText() == "MMXXVI");
  EXPECT(ws.CellAt(18, 1) && Near(ws.CellAt(18, 1)->numeric_value.value_or(0.0), 2026.0));
  EXPECT(ws.CellAt(19, 1) && ws.CellAt(19, 1)->DisplayText() == "00FF");
  EXPECT(ws.CellAt(20, 1) && Near(ws.CellAt(20, 1)->numeric_value.value_or(0.0), 255.0));

  // Verify 2: Text & Info
  EXPECT(ws.CellAt(1, 2) && near_tol(ws.CellAt(1, 2)->numeric_value.value_or(0.0), 12.3456, 1e-6));
  EXPECT(ws.CellAt(2, 2) && ws.CellAt(2, 2)->DisplayText() == "\"Hi\"");
  EXPECT(ws.CellAt(3, 2) && ws.CellAt(3, 2)->DisplayText() == "{1,2;3,4}");
  EXPECT(ws.CellAt(4, 2) && Near(ws.CellAt(4, 2)->numeric_value.value_or(0.0), 20013.0));
  EXPECT(ws.CellAt(5, 2) && ws.CellAt(5, 2)->DisplayText() == "\xE4\xB8\xAD");
  EXPECT(ws.CellAt(6, 2) && ws.CellAt(6, 2)->DisplayText() == "1,234.6");
  EXPECT(ws.CellAt(7, 2) && ws.CellAt(7, 2)->DisplayText() == "($1,234.50)");
  EXPECT(ws.CellAt(8, 2) && ws.CellAt(8, 2)->DisplayText() == "abc1");
  EXPECT(ws.CellAt(9, 2) && ws.CellAt(9, 2)->DisplayText() == "a%20b%26c");
  EXPECT(ws.CellAt(10, 2) && ws.CellAt(10, 2)->bool_value == true);
  EXPECT(ws.CellAt(11, 2) && ws.CellAt(11, 2)->bool_value == false);
  EXPECT(ws.CellAt(12, 2) && ws.CellAt(12, 2)->bool_value == true);
  EXPECT(ws.CellAt(13, 2) && ws.CellAt(13, 2)->bool_value == true);
  EXPECT(ws.CellAt(14, 2) && ws.CellAt(14, 2)->DisplayText() == "TRUETRUE");
  EXPECT(ws.CellAt(15, 2) && Near(ws.CellAt(15, 2)->numeric_value.value_or(0.0), 4.0));
  EXPECT(ws.CellAt(16, 2) && Near(ws.CellAt(16, 2)->numeric_value.value_or(0.0), 64.0));
  EXPECT(ws.CellAt(17, 2) && ws.CellAt(17, 2)->DisplayText() == "$C$5");

  // Verify 3: Database
  EXPECT(ws.CellAt(8, 4) && Near(ws.CellAt(8, 4)->numeric_value.value_or(0.0), 23.0));
  EXPECT(ws.CellAt(9, 4) && Near(ws.CellAt(9, 4)->numeric_value.value_or(0.0), 11.5));
  EXPECT(ws.CellAt(10, 4) && Near(ws.CellAt(10, 4)->numeric_value.value_or(0.0), 2.0));
  EXPECT(ws.CellAt(11, 4) && Near(ws.CellAt(11, 4)->numeric_value.value_or(0.0), 18.0));
  EXPECT(ws.CellAt(12, 4) && Near(ws.CellAt(12, 4)->numeric_value.value_or(0.0), 9.0));
  EXPECT(ws.CellAt(13, 4) && Near(ws.CellAt(13, 4)->numeric_value.value_or(0.0), 14.0));

  // Verify 4: Base, Bitwise, CONVERT
  EXPECT(ws.CellAt(1, 11) && ws.CellAt(1, 11)->DisplayText() == "00FF");
  EXPECT(ws.CellAt(2, 11) && Near(ws.CellAt(2, 11)->numeric_value.value_or(0.0), -1.0));
  EXPECT(ws.CellAt(3, 11) && ws.CellAt(3, 11)->DisplayText() == "00001101");
  EXPECT(ws.CellAt(4, 11) && Near(ws.CellAt(4, 11)->numeric_value.value_or(0.0), -1.0));
  EXPECT(ws.CellAt(5, 11) && Near(ws.CellAt(5, 11)->numeric_value.value_or(0.0), 9.0));
  EXPECT(ws.CellAt(6, 11) && Near(ws.CellAt(6, 11)->numeric_value.value_or(0.0), 31.0));
  EXPECT(ws.CellAt(7, 11) && Near(ws.CellAt(7, 11)->numeric_value.value_or(0.0), 6.0));
  EXPECT(ws.CellAt(8, 11) && Near(ws.CellAt(8, 11)->numeric_value.value_or(0.0), 16.0));
  EXPECT(ws.CellAt(9, 11) && Near(ws.CellAt(9, 11)->numeric_value.value_or(0.0), 3.0));
  EXPECT(ws.CellAt(10, 11) && near_tol(ws.CellAt(10, 11)->numeric_value.value_or(0.0), 212.0, 1e-6));
  EXPECT(ws.CellAt(11, 11) && near_tol(ws.CellAt(11, 11)->numeric_value.value_or(0.0), 1.609344, 1e-6));
  EXPECT(ws.CellAt(12, 11) && near_tol(ws.CellAt(12, 11)->numeric_value.value_or(0.0), 1024.0, 1e-6));
}

void TestXlsxAndSharedChartRoundTripFidelity() {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("RoundTrip");
  auto& ws = doc.AsWorkbook()->sheets.front();
  ws.SetCellInput(1, 1, "=SEQUENCE(4,1,10,5)");
  ws.SetCellInput(1, 3, "Plain");
  if (auto* b = ws.MutableCellAt(1, 3)) {
    b->border_bottom_style = CellBorderStyle::Thin;
  }
  // Empty styled + hyperlinked cell + ISO date cell
  ws.rows.push_back(SheetRow{.row_index = 6, .outline_level = 1, .collapsed = true});
  ws.col_collapsed[4] = true;
  {
    SheetRow r5{.row_index = 5};
    r5.cells.push_back(OfficeCell{.row = 5, .col = 1, .ref = "A5", .type = CellValueType::Empty,
                                  .hyperlink = "https://huxerui.dev"});
    r5.cells.push_back(OfficeCell{.row = 5, .col = 2, .ref = "B5", .type = CellValueType::Date,
                                  .raw_value = "2026-12-25", .formatted_value = "2026-12-25"});
    ws.rows.push_back(std::move(r5));
  }
  // Range-based list validation
  DataValidationRule dv;
  dv.start_row = 1; dv.end_row = 4; dv.start_col = 5; dv.end_col = 5;
  dv.kind = ValidationKind::List;
  dv.formula1 = "=$A$1:$A$4";
  ws.validations.push_back(std::move(dv));
  // Table with custom accent
  SheetTable tbl;
  tbl.name = "Metrics";
  tbl.display_name = "Metrics";
  tbl.range = {{1, 1}, {4, 3}};
  tbl.columns = {"A", "B", "C"};
  tbl.style_name = "TableStyleMedium9";
  tbl.accent_rgb = "217346";
  ws.tables.push_back(std::move(tbl));
  // Scatter chart with primary Y title + 2 series (must NOT misclassify Y-axis as secondary)
  OfficeChart sc;
  sc.kind = ChartKind::Scatter;
  sc.title = "XY";
  sc.categories = {"1", "2", "3"};
  sc.values = {10.0, 20.0, 30.0};
  sc.primary_axis_title = "Primary Y";
  sc.source_range = "Sheet1!$A$1:$A$3";
  sc.extra_series.push_back(ChartSeries{.name = "S2", .values = {5.0, 15.0, 25.0}, .color_rgb = "DC2626", .secondary_axis = false});
  ws.charts.push_back(std::move(sc));
  // Stacked line chart
  OfficeChart ln;
  ln.kind = ChartKind::Line;
  ln.categories = {"Q1", "Q2"};
  ln.values = {10.0, 20.0};
  ln.stacked = true;
  ln.percent_stacked = true;
  ln.accent_rgb = "2563EB";
  ws.charts.push_back(std::move(ln));
  // Interleaved combo chart (Bar0, Line1, Bar2)
  OfficeChart combo;
  combo.kind = ChartKind::Combo;
  combo.categories = {"Q1", "Q2"};
  combo.series_name = "Bar0";
  combo.values = {10.0, 20.0};
  combo.extra_series.push_back(ChartSeries{.name = "Line1", .values = {1.0, 2.0}, .kind_override = ChartKind::Line, .secondary_axis = true});
  combo.extra_series.push_back(ChartSeries{.name = "Bar2", .values = {30.0, 40.0}, .kind_override = ChartKind::Bar, .secondary_axis = false});
  ws.charts.push_back(std::move(combo));

  auto bytes1 = doc.SaveToBytes();
  REQUIRE(bytes1.Succeeded());
  auto open1 = OfficeDocument::Open(bytes1.Value());
  REQUIRE(open1.Succeeded());
  const auto& ws1 = open1->AsWorkbook()->sheets.front();

  // 1. Spilled cells remain numeric + is_spilled, and recalculation does not trigger #SPILL!
  REQUIRE(ws1.CellAt(2, 1));
  EXPECT(ws1.CellAt(2, 1)->is_spilled);
  EXPECT(ws1.CellAt(2, 1)->numeric_value == 15.0);
  EXPECT(ws1.CellAt(4, 1) && ws1.CellAt(4, 1)->is_spilled && ws1.CellAt(4, 1)->numeric_value == 25.0);
  OfficeController ctrl(open1.Value());
  REQUIRE(ctrl.Spreadsheet().EditCell(1, 2, "42"));
  const auto& ws_recalc = ctrl.Document()->AsWorkbook()->sheets.front();
  EXPECT(ws_recalc.CellAt(1, 1)->type != CellValueType::Error);
  EXPECT(ws_recalc.CellAt(2, 1) && ws_recalc.CellAt(2, 1)->is_spilled && ws_recalc.CellAt(2, 1)->numeric_value == 15.0);

  // 2. Default cell does not get stamped with font_family/font_size_pt/"General" or border_rgb="374151"
  REQUIRE(ws1.CellAt(1, 3));
  EXPECT(ws1.CellAt(1, 3)->font_family.empty());
  EXPECT(!ws1.CellAt(1, 3)->font_size_pt.has_value());
  EXPECT(ws1.CellAt(1, 3)->number_format.empty());
  EXPECT(ws1.CellAt(1, 3)->border_rgb.empty());

  // 3. Empty hyperlinked cell, ISO date cell, empty outline row, col_collapsed, range DV
  EXPECT(ws1.CellAt(5, 1) && ws1.CellAt(5, 1)->hyperlink == "https://huxerui.dev");
  EXPECT(ws1.CellAt(5, 2) && ws1.CellAt(5, 2)->type == CellValueType::Date && ws1.CellAt(5, 2)->raw_value == "2026-12-25");
  EXPECT(ws1.col_collapsed.contains(4) && ws1.col_collapsed.at(4));
  bool found_outline_row6 = false;
  for (const auto& r : ws1.rows) {
    if (r.row_index == 6 && r.outline_level == 1 && r.collapsed) found_outline_row6 = true;
  }
  EXPECT(found_outline_row6);
  REQUIRE(ws1.validations.size() == 1);
  EXPECT(ws1.validations[0].formula1 == "=$A$1:$A$4");

  // 4. Charts: Scatter primary Y-axis, Line stacking, Combo interleaved series order
  REQUIRE(ws1.charts.size() == 3);
  EXPECT(ws1.charts[0].kind == ChartKind::Scatter);
  EXPECT(ws1.charts[0].primary_axis_title == "Primary Y");
  EXPECT(ws1.charts[0].secondary_axis_title.empty());
  EXPECT(ws1.charts[0].source_range == "Sheet1!$A$1:$A$3");
  REQUIRE(ws1.charts[0].extra_series.size() == 1);
  EXPECT(!ws1.charts[0].extra_series[0].secondary_axis);

  EXPECT(ws1.charts[1].kind == ChartKind::Line);
  EXPECT(ws1.charts[1].stacked && ws1.charts[1].percent_stacked);

  EXPECT(ws1.charts[2].kind == ChartKind::Combo);
  EXPECT(ws1.charts[2].series_name == "Bar0");
  REQUIRE(ws1.charts[2].extra_series.size() == 2);
  EXPECT(ws1.charts[2].extra_series[0].name == "Line1");
  EXPECT(ws1.charts[2].extra_series[1].name == "Bar2");

  // 5. Updating table accent_rgb on an already-opened workbook updates theme1.xml
  OfficeDocument doc2 = open1.Value();
  doc2.AsWorkbook()->sheets.front().tables.front().accent_rgb = "7C3AED";
  auto bytes2 = doc2.SaveToBytes();
  REQUIRE(bytes2.Succeeded());
  auto open2 = OfficeDocument::Open(bytes2.Value());
  REQUIRE(open2.Succeeded());
  EXPECT(open2->AsWorkbook()->sheets.front().tables.front().accent_rgb == "7C3AED");
}

} // namespace

TEST_CASE("Spreadsheet: Structured sheets", "[spreadsheet]") { TestStructuredSheets(); }
TEST_CASE("Spreadsheet: Reversed sparse selection", "[spreadsheet]") { TestReversedSparseSelection(); }
TEST_CASE("Spreadsheet: Literal formatting", "[spreadsheet]") { TestLiteralFormatting(); }
TEST_CASE("Spreadsheet: Worksheet print area", "[spreadsheet]") { TestWorksheetPrintArea(); }
TEST_CASE("Spreadsheet: UTF-8 text formulas and validation filter round-trip", "[spreadsheet]") { TestUtf8TextFormulasAndValidationFilterRoundTrip(); }
TEST_CASE("Spreadsheet: DAG formulas, defined names, and tables", "[spreadsheet]") { TestPhase3DagFormulasDefinedNamesTablesAndProFeatures(); }
TEST_CASE("Spreadsheet: Chart edit, resize, move, and refresh", "[spreadsheet]") { TestSheetChartEditResizeMoveRefresh(); }
TEST_CASE("Spreadsheet: Formula result transitions", "[spreadsheet]") { TestFormulaResultTransitions(); }
TEST_CASE("Spreadsheet: Expanded formula engine and absolute fill", "[spreadsheet]") { TestExpandedFormulaEngineAndAbsoluteFill(); }
TEST_CASE("Spreadsheet: TSV paste, autofit, validation, text-to-cols, and CF", "[spreadsheet]") { TestTsvPasteAutoFitRowValidationTextToColsNamesAndCf(); }
TEST_CASE("Spreadsheet: Chart persistence and multi-series", "[spreadsheet]") { TestXlsxChartPersistenceAndMultiSeries(); }
TEST_CASE("Spreadsheet: CSV import and paste special", "[spreadsheet]") { TestCsvImportAndPasteSpecial(); }
TEST_CASE("Spreadsheet: Rich runs, rotation, indent, shrink, and border styles", "[spreadsheet]") { TestCellRichRunsRotationIndentShrinkAndBorderStyles(); }
TEST_CASE("Spreadsheet: Outlines, protection, sparklines, and print titles", "[spreadsheet]") { TestOutlinesProtectionSparklinesAndPrintTitles(); }
TEST_CASE("Spreadsheet: Icon sets, formula CF, validation, tracer, and page breaks", "[spreadsheet]") { TestIconSetsFormulaCfValidationTracerAndPageBreakPreview(); }
TEST_CASE("Spreadsheet: PivotTable engine, slicer filter, and round-trip", "[spreadsheet]") { TestPivotTableEngineSlicerFilterAndRoundTrip(); }
TEST_CASE("Spreadsheet: Safety, formulas, sort, and PivotTable regressions", "[spreadsheet][regression]") { TestSpreadsheetSafetyFormulasSortAndPivotRegressions(); }
TEST_CASE("Spreadsheet: Modern Excel functions LET, TEXTSPLIT, TEXTBEFORE, TEXTAFTER", "[spreadsheet][formula]") { TestModernExcelFunctionsLetAndTextSplitBeforeAfter(); }
TEST_CASE("Spreadsheet: Combo charts and secondary axis across XLSX/DOCX/PPTX/PDF", "[spreadsheet][chart]") { TestComboChartAndSecondaryAxisAcrossFormatsAndPdf(); }
TEST_CASE("Spreadsheet: Interactive PivotTable field panel workflow", "[spreadsheet][pivot]") { TestInteractivePivotFieldPanelControllerWorkflow(); }
TEST_CASE("Spreadsheet: Extended charts (Doughnut, Radar, stacked, labels, trendline)", "[spreadsheet][chart]") { TestExtendedChartsDoughnutRadarStackedLabelsAndTrendline(); }
TEST_CASE("Spreadsheet: Modern Excel OFFSET, VSTACK, TAKE, XIRR, CORREL, and LAMBDA", "[spreadsheet][formula]") { TestModernExcelOffsetVstackTakeXirrCorrelAndLambda(); }
TEST_CASE("Spreadsheet: Structured tables, totals row, extended CF rules, and PDF sparklines", "[spreadsheet][table][cf][sparkline]") { TestStructuredTablesTotalsExtendedConditionalRulesAndPdfSparklines(); }
TEST_CASE("Spreadsheet: Schema order, Scatter xVal/yVal, chained arrays, and protection regressions", "[spreadsheet][regression]") { TestSpreadsheetSchemaOrderScatterChainedArrayAndProtectionRegressions(); }
TEST_CASE("Spreadsheet: Formula dependency graph and PCRE2 REGEX functions", "[spreadsheet][formula][regex]") { TestFormulaDependencyGraphAndPcre2RegexFunctions(); }
TEST_CASE("Spreadsheet: F1 formula engine core syntax, array broadcasting, 3D and structured refs", "[spreadsheet][formula]") { TestFormulaEngineF1CoreSyntaxAndBroadcasting(); }
TEST_CASE("Spreadsheet: F2 lookup, dynamic array, GROUPBY/PIVOTBY, AGGREGATE and RAND functions", "[spreadsheet][formula]") { TestFormulaEngineF2LookupDynamicArrayAndAggregate(); }
TEST_CASE("Spreadsheet: F3 financial TVM/depreciation and date/time functions", "[spreadsheet][formula]") { TestFormulaEngineF3FinancialAndDateTime(); }
TEST_CASE("Spreadsheet: F4 statistics, probability distributions, regression and matrix functions", "[spreadsheet][formula]") { TestFormulaEngineF4StatsDistributionsRegressionAndMatrix(); }
TEST_CASE("Spreadsheet: F5 math/trig, text/info, database, base/bitwise and CONVERT functions", "[spreadsheet][formula]") { TestFormulaEngineF5MathTextInfoDatabaseAndEngineering(); }
TEST_CASE("Spreadsheet: XLSX and shared chart round-trip fidelity", "[spreadsheet][chart][regression]") { TestXlsxAndSharedChartRoundTripFidelity(); }

} // namespace office_test
