#include "../test_support.h"


using namespace huxerui;
using namespace huxerui::office;

namespace {

void CheckReportValue(const OfficeDocument& doc, double expected) {
  const auto* book = doc.AsWorkbook();
  REQUIRE(book);
  REQUIRE(book->sheets.size() == 2);
  const auto* result = book->sheets[1].CellAt(1, 1);
  REQUIRE(result);
  CAPTURE(result->formula, result->formatted_value, expected);
  CHECK(result->numeric_value == expected);
}

TEST_CASE("A cross-sheet formula follows a renamed source through recalculation and save", "[scenario][spreadsheet][X01-01]") {
  OfficeController controller(OfficeDocument::CreateWorkbook("Book"));
  auto grid = controller.Spreadsheet();
  REQUIRE(grid.RenameActiveSheet("Raw"));
  REQUIRE(grid.EditCell(1, 1, "10"));
  REQUIRE(grid.AddSheet("Report").has_value());
  grid.SetActiveSheet(1);
  REQUIRE(grid.EditCell(1, 1, "=Raw!A1*2"));
  CheckReportValue(*controller.Document(), 20.0);

  grid.SetActiveSheet(0);
  REQUIRE(grid.RenameActiveSheet("Sales"));
  REQUIRE(grid.EditCell(1, 1, "12"));
  CheckReportValue(*controller.Document(), 24.0);

  const auto bytes = controller.Document()->SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  CheckReportValue(reopened.Value(), 24.0);
}

TEST_CASE("Rename distinguishes quoted worksheet references from literal and external text", "[scenario][X01-02]") {
  auto doc = OfficeDocument::CreateWorkbook();
  REQUIRE(doc.RenameWorksheet(0, "Raw"));
  REQUIRE(doc.AddWorksheet("Report"));
  REQUIRE(doc.SetCellInput(0, 1, 1, "4"));
  REQUIRE(doc.SetCellInput(1, 1, 1, "='Raw'!$A$1+raw!A1"));
  auto& wb = *doc.AsWorkbook();
  wb.defined_names.push_back({"Rate", "Raw!$A$1"});
  wb.defined_names.push_back({"Other", R"f("Raw!A1"&Draw!A1&[old.xlsx]Raw!A1&'C:\[old.xlsx]Raw'!A1)f"});
  const auto untouched = wb.defined_names.back().formula;
  wb.sheets[1].conditional_rules.push_back({.formula_expr = "Raw!A1>1"});
  wb.sheets[1].validations.push_back({.formula1 = "Raw!A1:A9"});
  REQUIRE(doc.RenameWorksheet(0, "O'Brien 华东"));
  const std::string prefix = "'O''Brien 华东'!";
  CHECK(wb.defined_names[0].formula == prefix + "$A$1");
  CHECK(wb.defined_names[1].formula == untouched);
  CHECK(wb.sheets[1].conditional_rules[0].formula_expr == prefix + "A1>1");
  CHECK(wb.sheets[1].validations[0].formula1 == prefix + "A1:A9");
  REQUIRE(doc.SetCellInput(0, 1, 1, "7"));
  CheckReportValue(doc, 14.0);
  REQUIRE(doc.RenameWorksheet(0, "Next"));
  CheckReportValue(doc, 14.0);
}

TEST_CASE("Worksheet names are unambiguous and failures preserve undo", "[scenario][X01-03][X01-08]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto grid = ctrl.Spreadsheet();
  CHECK_FALSE(grid.DeleteActiveSheet());
  CHECK_FALSE(grid.MoveSheet(0, 0));
  CHECK_FALSE(grid.MoveSheet(0, 99));
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(grid.RenameActiveSheet("Data"));
  REQUIRE(grid.AddSheet("Report"));
  const auto before = ctrl.UndoCount();
  for (const auto* name : {"Data", "dAtA", "", "bad/name", "bad:tab", "'unbalanced"}) {
    CAPTURE(name);
    CHECK_FALSE(grid.RenameActiveSheet(name));
    CHECK(ctrl.UndoCount() == before);
    CHECK(ctrl.Document()->AsWorkbook()->sheets.back().name == "Report");
  }
}

TEST_CASE("A deleted source never reconnects a report to an unrelated replacement", "[scenario][X01-06]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.RenameActiveSheet("Report"));
  REQUIRE(grid.AddSheet("Raw"));
  REQUIRE(grid.EditCell(1, 1, "5"));
  grid.SetActiveSheet(0);
  REQUIRE(grid.EditCell(1, 1, "=Raw!A1*2"));
  grid.SetActiveSheet(1);
  REQUIRE(grid.DeleteActiveSheet());
  REQUIRE(grid.AddSheet("Raw"));
  REQUIRE(grid.EditCell(1, 1, "100"));
  const auto* value = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 1);
  REQUIRE(value);
  CHECK(std::string(value->DisplayText()) == "#REF!");
  CHECK(value->formula.find("Raw") == std::string::npos);
  REQUIRE(ctrl.Undo());
  REQUIRE(ctrl.Undo());
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 1)->numeric_value == 10);
}

TEST_CASE("Reordering and cloning sheets keep local names and pivot sources bound", "[scenario][X01-04][X01-05][X01-07]") {
  auto doc = OfficeDocument::CreateWorkbook();
  REQUIRE(doc.RenameWorksheet(0, "Data"));
  REQUIRE(doc.AddWorksheet("Report"));
  auto& wb = *doc.AsWorkbook();
  wb.defined_names.push_back({"Sales", "Data!A1", 0});
  wb.sheets[1].pivot_tables.push_back({.source_sheet_index = 0, .source_range = "A1:B5"});
  OfficeController ctrl(std::move(doc));
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.MoveSheet(0, 1));
  auto check = [&](std::size_t source) {
    const auto& book = *ctrl.Document()->AsWorkbook();
    CHECK(book.defined_names.front().local_sheet_id == source);
    REQUIRE_FALSE(book.sheets.front().pivot_tables.empty());
    CHECK(book.sheets.front().pivot_tables[0].source_sheet_index == source);
    CHECK(book.sheets[source].name == "Data");
  };
  check(1);
  grid.SetActiveSheet(0);
  REQUIRE(grid.DuplicateActiveSheet());
  check(2);
  grid.SetActiveSheet(0);
  REQUIRE(grid.DuplicateActiveSheet());
  check(3);
  const auto& sheets = ctrl.Document()->AsWorkbook()->sheets;
  CHECK(sheets[1].name != sheets[2].name);
  CHECK(sheets[1].sheet_id != sheets[2].sheet_id);
  REQUIRE(ctrl.Undo());
  check(2);
  REQUIRE(ctrl.Redo());
  check(3);
}

TEST_CASE("Structural edits move anchored references, ranges and dependents", "[scenario][X02-01][X02-02]") {
  auto doc = OfficeDocument::CreateWorkbook();
  REQUIRE(doc.RenameWorksheet(0, "Raw"));
  REQUIRE(doc.AddWorksheet("Totals"));
  REQUIRE(doc.SetCellInput(0, 1, 1, "10"));
  REQUIRE(doc.SetCellInput(0, 2, 1, "20"));
  REQUIRE(doc.SetCellInput(0, 3, 1, "=SUM(A1:A2)"));
  REQUIRE(doc.SetCellInput(1, 1, 1, "=Raw!$A$2+Raw!A$1"));
  REQUIRE(doc.SetCellInput(1, 1, 2, "=\"Raw!A2\""));
  doc.AsWorkbook()->sheets[0].print_area_ref = "A1:A3";
  OfficeController ctrl(std::move(doc));
  auto grid = ctrl.Spreadsheet();
  grid.SelectCell(2, 1);
  REQUIRE(grid.InsertRowAtSelection());
  REQUIRE(grid.EditCell(2, 1, "7"));
  auto check = [](const OfficeDocument& value) {
    auto& sheets = value.AsWorkbook()->sheets;
    REQUIRE(sheets[0].CellAt(4, 1));
    CHECK(sheets[0].CellAt(4, 1)->numeric_value == 37);
    CHECK(sheets[0].CellAt(4, 1)->formula == "SUM(A1:A3)");
    CHECK(sheets[1].CellAt(1, 1)->numeric_value == 30);
    CHECK(sheets[1].CellAt(1, 1)->formula == "Raw!$A$3+Raw!A$1");
    CHECK(sheets[1].CellAt(1, 2)->formula == "\"Raw!A2\"");
  };
  check(*ctrl.Document());
  CHECK(ctrl.Document()->AsWorkbook()->sheets[0].print_area_ref == "A1:A4");
  auto bytes = ctrl.Document()->SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto loaded = OfficeDocument::Open(bytes.Value());
  REQUIRE(loaded.Succeeded());
  check(loaded.Value());
  grid.SelectCell(2, 1);
  REQUIRE(grid.InsertColumnAtSelection());
  CHECK(ctrl.Document()->AsWorkbook()->sheets[1].CellAt(1, 1)->formula == "Raw!$B$3+Raw!B$1");
  REQUIRE(grid.DeleteColumnAtSelection());
  REQUIRE(grid.DeleteRowAtSelection());
  CHECK(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(3, 1)->numeric_value == 30);
  CHECK(ctrl.Document()->AsWorkbook()->sheets[1].CellAt(1, 1)->formula == "Raw!$A$2+Raw!A$1");
}

TEST_CASE("Protected range operations reject the entire write before touching unlocked cells", "[scenario][X02-05]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.EditCell(1, 1, "123"));
  REQUIRE(grid.EditCell(2, 1, "456"));
  grid.SelectCell(1, 1);
  REQUIRE(grid.SetActiveCellLocked(false));
  REQUIRE(grid.ProtectActiveSheet("guard"));
  grid.SelectRange({{1, 1}, {2, 1}});
  const auto depth = ctrl.UndoCount();
  SECTION("Merge") { CHECK_FALSE(grid.ToggleMergeAndCenterSelection()); }
  SECTION("Clear") { CHECK_FALSE(grid.ClearActiveCell()); }
  SECTION("Fill") { CHECK_FALSE(grid.AutoFill("A1", "A1:A2")); }
  SECTION("Paste") { CHECK_FALSE(ctrl.PasteTextAtSelection("a\nb")); }
  CHECK(ctrl.UndoCount() == depth);
  auto& sheet = ctrl.Document()->AsWorkbook()->sheets[0];
  CHECK(sheet.merged_ranges.empty());
  REQUIRE(sheet.CellAt(1, 1));
  REQUIRE(sheet.CellAt(2, 1));
  CHECK(sheet.CellAt(1, 1)->raw_value == "123");
  CHECK(sheet.CellAt(2, 1)->raw_value == "456");
}

TEST_CASE("Sort and filter permissions are independent", "[scenario][X02-06]") {
  for (const bool sort : {false, true}) {
    auto doc = OfficeDocument::OpenCsv("Group,Value\nB,10\nA,20\n");
    REQUIRE(doc.Succeeded());
    OfficeController ctrl(std::move(doc.Value()));
    auto grid = ctrl.Spreadsheet();
    grid.SelectCell(1, 1);
    REQUIRE(grid.ProtectActiveSheet("guard", sort, !sort));
    CHECK(grid.SortActiveSheetByColumn(true) == sort);
    CHECK(grid.SortActiveSheetMultiColumn(1, true, 2, false) == sort);
    CHECK(grid.ApplyColumnFilter(1, {"A"}) == !sort);
    CHECK_FALSE(grid.UnprotectActiveSheet("wrong"));
    REQUIRE(grid.UnprotectActiveSheet("guard"));
    CHECK(grid.EditCell(2, 1, "C"));
  }
}

TEST_CASE("Selection totals are independent of drag direction and empty gaps", "[scenario][X02-08]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.EditCell(1, 1, "10"));
  REQUIRE(grid.EditCell(3, 2, "-3"));
  REQUIRE(grid.EditCell(4, 2, "=1/0"));
  REQUIRE(grid.EditCell(1, 3, "Label"));
  grid.SelectRange({{1, 1}, {7, 3}});
  const auto metrics = grid.ActiveSelectionMetrics();
  grid.SelectRange({{7, 3}, {1, 1}});
  CHECK(grid.ActiveSelectionMetrics() == metrics);
  CHECK(metrics.non_empty_count == 4);
  CHECK(metrics.numeric_count == 2);
  CHECK(metrics.average == 3.5);
  CHECK(metrics.min_value == -3);
  CHECK(metrics.max_value == 10);
  CHECK(metrics.sum == 7);
}

TEST_CASE("AutoSum stops at a gap and refuses a first-row target", "[scenario][X03-01]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  CHECK_FALSE(grid.AutoSumActiveCell());
  REQUIRE(grid.EditCell(1, 1, "999"));
  REQUIRE(grid.EditCell(3, 1, "10"));
  REQUIRE(grid.EditCell(4, 1, "12"));
  grid.SelectCell(5, 1);
  REQUIRE(grid.AutoSumActiveCell());
  const auto* sum = ctrl.Document()->AsWorkbook()->sheets[0].CellByRef("A5");
  REQUIRE(sum);
  CHECK(sum->formula == "SUM(A3:A4)");
  CHECK(sum->numeric_value == 22);
}

TEST_CASE("Dependent formulas recover from cycles and agree with full recalculation", "[scenario][X03-02][X03-03]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.RenameActiveSheet("Input"));
  REQUIRE(grid.EditCell(1, 1, "2"));
  REQUIRE(grid.EditCell(1, 2, "=A1*3"));
  REQUIRE(grid.AddSheet("Calc"));
  REQUIRE(grid.EditCell(1, 1, "=Input!A1+Input!B1"));
  REQUIRE(grid.EditCell(1, 2, "=A1+Input!B1"));
  auto check = [&](int n) {
    auto copy = *ctrl.Document()->AsWorkbook();
    copy.RecalculateFormulas();
    auto& report = ctrl.Document()->AsWorkbook()->sheets[1];
    CHECK(report.CellByRef("A1")->numeric_value == n * 4);
    CHECK(report.CellByRef("B1")->numeric_value == n * 7);
    CHECK(copy.sheets[1].CellByRef("B1")->numeric_value == report.CellByRef("B1")->numeric_value);
  };
  check(2);
  grid.SetActiveSheet(0);
  REQUIRE(grid.EditCell(1, 1, "5"));
  check(5);
  REQUIRE(ctrl.Undo());
  check(2);
  REQUIRE(ctrl.Redo());
  check(5);
  REQUIRE(grid.EditCell(1, 1, "=Calc!A1"));
  CHECK_FALSE(ctrl.Document()->AsWorkbook()->sheets[1].CellByRef("A1")->numeric_value);
  REQUIRE(grid.EditCell(1, 1, "7"));
  check(7);
}

TEST_CASE("Typed formula results and lazy error branches survive saving", "[scenario][X03-04][X03-06]") {
  auto doc = OfficeDocument::CreateWorkbook();
  for (auto [input, expected] : {std::pair{"=IF(1,42,1/0)", "42"}, {"=\"Text\"", "Text"},
                                 {"=1/0", "#DIV/0!"}, {"=\"\"", ""}, {"=IFERROR(1/0,9)", "9"}}) {
    CAPTURE(input);
    REQUIRE(doc.SetCellInput(0, 1, 1, input));
    auto data = doc.SaveToBytes();
    REQUIRE(data.Succeeded());
    auto opened = OfficeDocument::Open(data.Value());
    REQUIRE(opened.Succeeded());
    auto cell = opened->AsWorkbook()->sheets.front().CellByRef("A1");
    REQUIRE(cell);
    CHECK(std::string(cell->DisplayText()) == expected);
    CHECK(cell->formula == input + 1);
    doc = std::move(opened.Value());
  }
}

TEST_CASE("Refreshing pivot measures preserves the other measures and other reports", "[scenario][X05-01][X05-03][X05-04]") {
  auto doc = OfficeDocument::OpenCsv("Region,Qty,Price\nEast,1,10\nEast,3,20\nWest,4,50\n");
  REQUIRE(doc.Succeeded());
  OfficeController ctrl(std::move(doc.Value()));
  auto grid = ctrl.Spreadsheet();
  PivotTable pivot{.source_range = "A1:C4", .row_fields = {"Region"},
                   .value_fields = {{.field_name = "Qty"}, {.field_name = "Price"}}};
  REQUIRE(grid.CreatePivotTable(pivot, true));
  REQUIRE(grid.CreatePivotTable(pivot, true));
  auto pair = [&](std::size_t index, double qty, double price) {
    auto& report = ctrl.Document()->AsWorkbook()->sheets[index];
    REQUIRE(report.CellByRef("B2"));
    REQUIRE(report.CellByRef("C2"));
    CHECK(report.CellByRef("B2")->numeric_value == qty);
    CHECK(report.CellByRef("C2")->numeric_value == price);
  };
  pair(1, 4, 30);
  REQUIRE(grid.SetPivotValueAggregation(0, 0, PivotAggregation::Count));
  pair(2, 2, 30);
  REQUIRE(grid.SetPivotValueAggregation(0, 1, PivotAggregation::Average));
  pair(2, 2, 15);
  REQUIRE(ctrl.Undo());
  pair(2, 2, 30);
  REQUIRE(grid.SetPivotSlicerFilter(0, "Region", {"East"}));
  grid.SetActiveSheet(0);
  REQUIRE(grid.EditCell(3, 3, "45"));
  REQUIRE(grid.EditCell(4, 1, "North"));
  REQUIRE(grid.RefreshAllPivotTables() == 2);
  pair(1, 4, 55);
  pair(2, 2, 55);
  const auto& sheets = ctrl.Document()->AsWorkbook()->sheets;
  CHECK(sheets[1].CellByRef("A3")->raw_value == "North");
  CHECK(sheets[2].CellByRef("A3")->raw_value != "North");
}

TEST_CASE("Pivot relocation clears the old footprint and never overwrites unrelated values", "[scenario][X05-02]") {
  auto doc = OfficeDocument::OpenCsv("Region,Value\nEast,1\nWest,2\n");
  REQUIRE(doc.Succeeded());
  OfficeController ctrl(std::move(doc.Value()));
  auto grid = ctrl.Spreadsheet();
  PivotTable spec{.source_range = "A1:B3", .row_fields = {"Region"}, .value_fields = {{.field_name = "Value"}}};
  REQUIRE(grid.CreatePivotTable(spec, true));
  REQUIRE(grid.EditCell(1, 5, "Keep"));
  auto target = [&]() -> const Worksheet& { return ctrl.Document()->AsWorkbook()->sheets[1]; };
  const auto before = target();
  spec.target_col = 5;
  CHECK_FALSE(grid.UpdatePivotTable(0, spec));
  CHECK(target() == before);
  spec.target_col = 8;
  REQUIRE(grid.UpdatePivotTable(0, spec));
  REQUIRE(target().CellByRef("E1"));
  CHECK(target().CellByRef("E1")->raw_value == "Keep");
  REQUIRE(target().CellByRef("H1"));
  CHECK(target().CellByRef("H1")->raw_value == "Region");
  CHECK((!target().CellByRef("A1") || target().CellByRef("A1")->DisplayText().empty()));
  spec.source_range = "Invalid";
  const auto moved = target();
  CHECK_FALSE(grid.UpdatePivotTable(0, spec));
  CHECK(target() == moved);
}

TEST_CASE("Chart bindings follow inserted data and keep the requested display settings", "[scenario][X05-06][X05-07]") {
  auto doc = OfficeDocument::OpenCsv("Quarter,Profit\nQ1,0\nQ2,-4\nQ3,8\n");
  REQUIRE(doc.Succeeded());
  OfficeController ctrl(std::move(doc.Value()));
  auto grid = ctrl.Spreadsheet();
  grid.SelectRange({{1, 1}, {4, 2}});
  REQUIRE(grid.InsertChartFromSelection(ChartKind::Bar));
  REQUIRE(grid.SetSheetChartTrendline(0, true));
  grid.SelectCell(3, 1);
  REQUIRE(grid.InsertRowAtSelection());
  REQUIRE(grid.EditCell(3, 1, "Extra"));
  REQUIRE(grid.EditCell(3, 2, "10"));
  auto& charts = ctrl.Document()->AsWorkbook()->sheets[0].charts;
  REQUIRE(charts.size() == 1);
  CHECK(charts[0].show_trendline);
  CHECK(charts[0].source_range == "A1:B5");
  CHECK(charts[0].values == std::vector<double>{0, 10, -4, 8});
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets[0].charts[0].values == std::vector<double>{0, -4, 8});
}

TEST_CASE("CSV imports keep literal formulas separate from opt-in evaluation", "[scenario][X06-01]") {
  for (bool eval : {false, true}) {
    auto doc = OfficeDocument::OpenCsv("=3+4, =4+5,00123\n", {.interpret_formulas = eval});
    REQUIRE(doc.Succeeded());
    auto& sheet = doc->AsWorkbook()->sheets[0];
    CHECK(sheet.CellByRef("A1")->formula.empty() == !eval);
    CHECK(sheet.CellByRef("A1")->raw_value == (eval ? "7" : "=3+4"));
    CHECK(sheet.CellByRef("B1")->formula.empty());
    CHECK(sheet.CellByRef("C1")->raw_value == "00123");
  }
}

TEST_CASE("CSV detects real separators outside escaped fields and preserves trailing columns", "[scenario][X06-02][X06-03]") {
  for (const char sep : {',', ';', '\t'}) {
    CAPTURE(sep);
    std::string text = "\xEF\xBB\xBF";
    text += sep;
    text += "\"first,,;\t\nsecond \"\"quoted\"\"\"";
    text += sep;
    text += std::string(9000, 'x') + "中文";
    text += sep;
    auto doc = OfficeDocument::OpenCsv(text);
    REQUIRE(doc.Succeeded());
    const auto& sheet = doc->AsWorkbook()->sheets.front();
    CHECK(sheet.max_col == 4);
    CHECK(OfficeExporter::SheetToCsv(sheet, {.delimiter = sep}).ends_with(std::string(1, sep) + "\n"));
    REQUIRE(sheet.CellByRef("B1"));
    CHECK(sheet.CellByRef("B1")->raw_value == "first,,;\t\nsecond \"quoted\"");
    REQUIRE(sheet.CellByRef("C1"));
    CHECK(sheet.CellByRef("C1")->raw_value.ends_with("中文"));
  }
}

TEST_CASE("Formula visibility and page break preview never rewrite cell contents", "[scenario][X06-08]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.EditCell(1, 1, "=2+3"));
  const auto depth = ctrl.UndoCount();
  for (bool visible : {false, true}) {
    grid.SetShowFormulaBar(visible);
    grid.SetShowFormulas(visible);
    grid.SetPageBreakPreviewMode(visible);
    CHECK(grid.ShowFormulaBar() == visible);
    CHECK(grid.ShowFormulas() == visible);
    CHECK(grid.PageBreakPreviewMode() == visible);
    CHECK(ctrl.Document()->AsWorkbook()->sheets.front().CellByRef("A1")->formula == "2+3");
    CHECK(ctrl.UndoCount() == depth);
  }
}

TEST_CASE("Quoted TSV survives plain and transposed paste without overwriting the following row", "[scenario][X04-06]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.EditCell(3, 1, "Keep"));
  grid.SelectCell(1, 1);
  const std::string tsv = "\"A\tB\"\t\"one\ntwo\"\t\r\n\"say \"\"hi\"\"\"\t12\tend\r\n";
  REQUIRE(ctrl.PasteTextAtSelection(tsv));
  CHECK(grid.ActiveCellSelection() == CellSelection{1, 1, 2, 3});
  auto& sheet = ctrl.Document()->AsWorkbook()->sheets.front();
  CHECK(sheet.CellByRef("A1")->raw_value == "A\tB");
  CHECK(sheet.CellByRef("B1")->raw_value == "one\ntwo");
  CHECK(sheet.CellByRef("A2")->raw_value == "say \"hi\"");
  CHECK(sheet.CellByRef("A3")->raw_value == "Keep");
  CHECK(ctrl.CopySelectionText() == "\"A\tB\"\t\"one\ntwo\"\t\n\"say \"\"hi\"\"\"\t12\tend");
  grid.SelectCell(4, 1);
  REQUIRE(grid.PasteSpecial(tsv, PasteMode::Transpose));
  const auto& pasted = ctrl.Document()->AsWorkbook()->sheets.front();
  CHECK(pasted.CellByRef("A5")->raw_value == "one\ntwo");
  CHECK(pasted.CellByRef("B6")->raw_value == "end");
}

TEST_CASE("CSV import retains padded identifiers without treating a trailing blank as a formula", "[scenario][A02-05][X06-01]") {
  const auto doc = OfficeDocument::OpenCsv("0012,0.25,=1+2,\n", {.interpret_formulas = true});
  REQUIRE(doc.Succeeded());
  const auto& sheet = doc->AsWorkbook()->sheets.at(0);
  CHECK(sheet.CellAt(1, 1)->type == CellValueType::String);
  CHECK(sheet.CellAt(1, 1)->raw_value == "0012");
  CHECK(sheet.CellAt(1, 2)->numeric_value == 0.25);
  CHECK(sheet.CellAt(1, 3)->formula == "1+2");
  CHECK(sheet.CellAt(1, 4));
}

TEST_CASE("Filtering skips hidden rows for copy and cut without shifting formula origins", "[scenario][spreadsheet][X04-07]") {
  auto data = OfficeDocument::OpenCsv("Group,Amount\nY,1\nN,8\nY,3\n");
  REQUIRE(data.Succeeded());
  OfficeController ctrl(data.Value());
  auto sheet = ctrl.Spreadsheet();
  REQUIRE(sheet.EditCell(2, 3, "=B2*2"));
  REQUIRE(sheet.EditCell(3, 3, "=B3*2"));
  REQUIRE(sheet.EditCell(4, 3, "=B4*2"));
  sheet.SelectCell(4, 3);
  REQUIRE(sheet.SetActiveCellFillColor("112233"));
  REQUIRE(sheet.ApplyColumnFilter(1, {"Y"}));
  sheet.SelectRange({{2, 2}, {4, 3}});
  const auto text = ctrl.CopySelectionText();
  CHECK(text == "1\t2\n3\t6");
  for (auto mode : {PasteMode::Values, PasteMode::Formulas, PasteMode::Format}) {
    CAPTURE(mode);
    sheet.SelectCell(6, 2);
    REQUIRE(sheet.PasteSpecial(text, mode));
    const auto& result = ctrl.Document()->AsWorkbook()->sheets.at(0);
    const auto* last = result.CellAt(7, 3);
    REQUIRE(last);
    CHECK_FALSE(result.CellAt(8, 3));
    CHECK(last->formula == (mode == PasteMode::Formulas ? "B7*2" : ""));
    if (mode == PasteMode::Format) {
      CHECK(last->fill_rgb == "112233");
      CHECK(last->raw_value.empty());
    } else {
      CHECK(last->numeric_value == 6);
    }
    REQUIRE(ctrl.Undo());
  }
  sheet.SelectRange({{2, 2}, {4, 3}});
  CHECK(ctrl.CutSelectionText() == text);
  const auto& cut = ctrl.Document()->AsWorkbook()->sheets.at(0);
  REQUIRE(cut.CellAt(3, 2));
  CHECK(cut.CellAt(3, 2)->numeric_value == 8);
  CHECK_FALSE(cut.CellAt(2, 2));
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets.at(0).CellAt(2, 2)->numeric_value == 1);
}

TEST_CASE("Sorted records retain relative formulas, fixed references, comments and stable duplicate keys",
          "[scenario][spreadsheet][X02-03][C05-07]") {
  auto data = OfficeDocument::OpenCsv("Key,Amount\nB,10\nA,20\nA,30\n,50\n");
  REQUIRE(data.Succeeded());
  OfficeController ctrl(data.Value());
  auto grid = ctrl.Spreadsheet();
  for (unsigned row = 2; row <= 5; ++row) REQUIRE(grid.EditCell(row, 3, "=B" + std::to_string(row) + "+$B$5"));
  grid.SelectCell(2, 1);
  REQUIRE(grid.SetActiveCellComment("User", "B comment"));
  REQUIRE(grid.SetActiveCellFillColor("123456"));
  REQUIRE(grid.SortActiveSheetByColumn(true));
  REQUIRE(grid.RenameActiveSheet("Sorted"));
  const auto bytes = ctrl.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto copy = OfficeDocument::Open(bytes.Value());
  REQUIRE(copy.Succeeded());
  const auto& sheet = copy->AsWorkbook()->sheets.at(0);
  CHECK(sheet.CellAt(2, 2)->numeric_value == 20);
  CHECK(sheet.CellAt(3, 2)->numeric_value == 30);
  CHECK(sheet.CellAt(4, 2)->numeric_value == 10);
  CHECK(sheet.CellAt(4, 1)->comment == "B comment");
  CHECK(sheet.CellAt(4, 1)->fill_rgb == "123456");
  CHECK(sheet.CellAt(4, 3)->formula == "B4+$B$5");
  CHECK(sheet.CellAt(4, 3)->numeric_value == 60);
}

TEST_CASE("Filtering, sorting and deduplication undo as separate operations", "[scenario][spreadsheet][X02-04]") {
  auto data = OfficeDocument::OpenCsv("Key,Amount\nB,3\nA,2\nA,2\nB,4\n");
  REQUIRE(data.Succeeded());
  OfficeController ctrl(data.Value());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.ApplyColumnFilter(1, {"A"}));
  const auto filtered = ctrl.Document()->AsWorkbook()->sheets.front().rows;
  REQUIRE(grid.SortActiveSheetMultiColumn(1, true, 2, false));
  const auto sorted = ctrl.Document()->AsWorkbook()->sheets.front().rows;
  REQUIRE(grid.RemoveDuplicateRows() == 1);
  CHECK(ctrl.Document()->AsWorkbook()->sheets.front().rows.size() == 4);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets.front().rows == sorted);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets.front().rows == filtered);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets.front().rows == data->AsWorkbook()->sheets.front().rows);
  CHECK_FALSE(ctrl.IsDirty());
}

TEST_CASE("Pasted formulas preserve quoted sheet names and invalidate references beyond the first row",
          "[scenario][spreadsheet][X02-02]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto grid = ctrl.Spreadsheet();
  REQUIRE(grid.RenameActiveSheet("Q1"));
  REQUIRE(grid.EditCell(1, 1, "10"));
  REQUIRE(grid.EditCell(2, 2, "='Q1'!A1+$A$1"));
  grid.SelectCell(2, 2);
  const auto formula = ctrl.CopySelectionText();
  grid.SelectCell(3, 2);
  REQUIRE(grid.PasteSpecial(formula, PasteMode::Formulas));
  CHECK(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(3, 2)->formula == "'Q1'!A2+$A$1");
  grid.SelectCell(1, 2);
  REQUIRE(grid.PasteSpecial(formula, PasteMode::Formulas));
  CHECK(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 2)->formula.find("#REF!") != std::string::npos);
}

TEST_CASE("Fractional dates in either Excel epoch reopen on the same calendar day", "[scenario][spreadsheet][X03-07][C03-02]") {
  for (bool epoch : {false, true}) {
    auto doc = OfficeDocument::CreateWorkbook();
    auto& book = *doc.AsWorkbook();
    book.date_system_1904 = epoch;
    const double serial = epoch ? 24106.5 : 25568.5;
    REQUIRE(doc.SetCellInput(0, 1, 1, std::to_string(serial)));
    book.sheets.front().MutableCellAt(1, 1)->number_format = "yyyy-mm-dd hh:mm";
    const auto bytes = doc.SaveToBytes();
    REQUIRE(bytes.Succeeded());
    const auto package = OfficePackage::Open(bytes.Value());
    REQUIRE(package.Succeeded());
    for (bool format : {true, false}) {
      const auto reopened = package->ReadDocument({.evaluate_number_formats = format});
      REQUIRE(reopened.Succeeded());
      CHECK(reopened->AsWorkbook()->date_system_1904 == epoch);
      const auto* date = reopened->AsWorkbook()->sheets.at(0).CellAt(1, 1);
      REQUIRE(date);
      CHECK(date->numeric_value == serial);
      if (format) {
        CHECK(date->formatted_value.find("1969-12-31") != std::string::npos);
        CHECK(date->formatted_value.find("12:00") != std::string::npos);
      } else {
        CHECK(date->formatted_value.find("1969") == std::string::npos);
      }
    }
  }
}

TEST_CASE("Array outputs respect merged cells on both recalculation passes", "[scenario][spreadsheet][X03-05]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto grid = ctrl.Spreadsheet();
  const auto sheet = [&]() -> const Worksheet& { return ctrl.Document()->AsWorkbook()->sheets.front(); };
  REQUIRE(grid.EditCell(1, 5, "=SEQUENCE(2,1)"));
  grid.SelectRange({{2, 2}, {2, 3}});
  REQUIRE(grid.ToggleMergeAndCenterSelection());
  REQUIRE(grid.EditCell(1, 1, "=SEQUENCE(2,2)"));
  const auto blocked = [&] {
    REQUIRE(sheet().CellAt(1, 1));
    CHECK(sheet().CellAt(1, 1)->raw_value == "#SPILL!");
    CHECK(sheet().formula_error_count == 1);
    CHECK_FALSE((sheet().CellAt(2, 2) && sheet().CellAt(2, 2)->is_spilled));
    REQUIRE(sheet().CellAt(2, 5));
    CHECK(sheet().CellAt(2, 5)->numeric_value == 2);
  };
  blocked();
  grid.SelectCell(2, 2);
  REQUIRE(grid.ToggleMergeAndCenterSelection());
  REQUIRE(sheet().CellAt(2, 2));
  CHECK(sheet().CellAt(2, 2)->numeric_value == 4);
  CHECK(sheet().formula_error_count == 0);
  REQUIRE(ctrl.Undo());
  blocked();
  REQUIRE(ctrl.Redo());
  REQUIRE(grid.EditCell(2, 2, "Obstacle"));
  blocked();
  CHECK(sheet().CellAt(2, 2)->raw_value == "Obstacle");
  REQUIRE(grid.EditCell(2, 2, ""));
  REQUIRE(sheet().CellAt(2, 2));
  CHECK(sheet().CellAt(2, 2)->numeric_value == 4);
}

} // namespace
