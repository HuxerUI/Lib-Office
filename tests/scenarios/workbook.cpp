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

} // namespace
