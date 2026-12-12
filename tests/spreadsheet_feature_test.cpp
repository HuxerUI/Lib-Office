#include "test_support.h"

#include <string>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

OfficeController MakeSalesWorkbook() {
  OfficeController c(OfficeDocument::CreateWorkbook("Sales"));
  c.EditCell(1, 1, "Region");
  c.EditCell(1, 2, "Revenue");
  c.EditCell(2, 1, "APAC");
  c.EditCell(2, 2, "120");
  c.EditCell(3, 1, "EMEA");
  c.EditCell(3, 2, "80");
  c.EditCell(4, 1, "AMER");
  c.EditCell(4, 2, "200");
  return c;
}

const Worksheet& ActiveSheet(const OfficeController& c) {
  return c.Document()->WorkbookData()->sheets[c.ActiveSheetIndex()];
}

void TestSheetChartEditResizeMoveRefresh() {
  std::cout << "Running TestSheetChartEditResizeMoveRefresh...\n";
  OfficeController c = MakeSalesWorkbook();
  c.SelectRange(2, 1, 4, 2);
  EXPECT(c.InsertChartFromSelection(ChartKind::Bar));
  EXPECT(ActiveSheet(c).charts.size() == 1);
  EXPECT(ActiveSheet(c).charts[0].values.size() == 3);

  EXPECT(c.MoveSheetChart(0, 0.0, 0.0));
  EXPECT(Near(ActiveSheet(c).charts[0].anchor_x_pt, 4.0));
  EXPECT(Near(ActiveSheet(c).charts[0].anchor_y_pt, 4.0));

  EXPECT(c.ResizeSheetChart(0, 10.0, 5000.0));
  EXPECT(Near(ActiveSheet(c).charts[0].width_pt, 220.0));
  EXPECT(Near(ActiveSheet(c).charts[0].height_pt, 640.0));

  EXPECT(c.EditSheetChart(0, "Revenue by Region", ChartKind::Pie, "A2:B4", {"X", "Y"}, {1.0, 2.0}));
  EXPECT(ActiveSheet(c).charts[0].title == "Revenue by Region");
  EXPECT(ActiveSheet(c).charts[0].kind == ChartKind::Pie);
  EXPECT(ActiveSheet(c).charts[0].values.size() == 2);

  c.EditCell(3, 2, "95");
  EXPECT(c.RefreshSheetChartFromRange(0, "$A$2:$B$4"));
  EXPECT(ActiveSheet(c).charts[0].values.size() == 3);
  EXPECT(Near(ActiveSheet(c).charts[0].values[1], 95.0));
  EXPECT(ActiveSheet(c).charts[0].categories[2] == "AMER");
  EXPECT(ActiveSheet(c).charts[0].source_range == "A2:B4");

  EXPECT(!c.RefreshSheetChartFromRange(0, "not-a-range"));
  EXPECT(!c.ResizeSheetChart(5, 300.0, 200.0));
  EXPECT(c.SetSheetChartKind(0, ChartKind::Line));
  EXPECT(ActiveSheet(c).charts[0].kind == ChartKind::Line);
  EXPECT(c.Undo());
  EXPECT(ActiveSheet(c).charts[0].kind == ChartKind::Pie);
  EXPECT(c.RemoveSheetChart(0));
  EXPECT(ActiveSheet(c).charts.empty());
}

} // namespace

void RunSpreadsheetFeatureTests() {
  TestSheetChartEditResizeMoveRefresh();
}

} // namespace office_test
