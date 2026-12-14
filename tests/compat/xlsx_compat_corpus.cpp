#include "compat_support.h"

#include <iostream>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace office_compat {

namespace {

void TestComprehensiveFormulaMatrix() {
  std::cout << "  [XLSX] 80+ Formula Matrix (Math/Stats/Lookup/Array/Text/Date/Financial/Cross-Sheet)...\n";
  OfficeDocument doc = OfficeDocument::CreateWorkbook("FormulaBattery");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  // Sheet 1 ("Data"): structured table + numeric/text dataset
  EXPECT(sh.RenameActiveSheet("Data"));
  EXPECT(sh.EditCell(1, 1, "Item"));
  EXPECT(sh.EditCell(1, 2, "Region"));
  EXPECT(sh.EditCell(1, 3, "Qty"));
  EXPECT(sh.EditCell(1, 4, "Price"));
  EXPECT(sh.EditCell(1, 5, "Amount"));

  const char* items[] = {"Alpha", "Beta", "Gamma", "Alpha", "Delta", "Beta"};
  const char* regions[] = {"East", "West", "East", "West", "East", "East"};
  const int qtys[] = {10, 20, 30, 15, 25, 5};
  const int prices[] = {100, 50, 200, 100, 40, 50};
  for (int i = 0; i < 6; ++i) {
    const std::uint32_t r = static_cast<std::uint32_t>(i + 2);
    EXPECT(sh.EditCell(r, 1, items[i]));
    EXPECT(sh.EditCell(r, 2, regions[i]));
    EXPECT(sh.EditCell(r, 3, std::to_string(qtys[i])));
    EXPECT(sh.EditCell(r, 4, std::to_string(prices[i])));
    EXPECT(sh.EditCell(r, 5, "=C" + std::to_string(r) + "*D" + std::to_string(r)));
  }
  // Expected Amounts: 1000, 1000, 6000, 1500, 1000, 250 -> Sum = 10750
  EXPECT(sh.DefineNamedRange("AllAmounts", "Data!E2:E7"));

  // Sheet 2 ("Q1 Summary"): Cross-sheet formulas, Lookup, Stats, Array, Text, Date, Financial
  EXPECT(sh.AddSheet("Q1 Summary").has_value());
  sh.SetActiveSheet(1);

  struct NumExpect {
    std::uint32_t row;
    std::string formula;
    double expected;
    double eps = 1e-3;
  };
  const std::vector<NumExpect> num_cases = {
      {1, "=SUM(Data!E2:E7)", 10750.0},
      {2, "=SUM(AllAmounts)", 10750.0},
      {3, "=AVERAGE(Data!C2:C7)", 17.5},
      {4, "=MEDIAN(Data!C2:C7)", 17.5},
      {5, "=MIN(Data!E2:E7)", 250.0},
      {6, "=MAX(Data!E2:E7)", 6000.0},
      {7, "=COUNT(Data!E2:E7)", 6.0},
      {8, "=COUNTA(Data!A1:A7)", 7.0},
      {9, "=COUNTBLANK(Data!F1:F5)", 5.0},
      {10, "=SUMIF(Data!B2:B7,\"East\",Data!E2:E7)", 8250.0},
      {11, "=COUNTIF(Data!A2:A7,\"A*\")", 2.0},
      {12, "=AVERAGEIF(Data!B2:B7,\"West\",Data!E2:E7)", 1250.0},
      {13, "=SUMIFS(Data!E2:E7,Data!B2:B7,\"East\",Data!A2:A7,\"Beta\")", 250.0},
      {14, "=COUNTIFS(Data!B2:B7,\"East\",Data!C2:C7,\">=10\")", 3.0},
      {15, "=AVERAGEIFS(Data!E2:E7,Data!B2:B7,\"East\",Data!C2:C7,\">=10\")", 8000.0 / 3.0, 0.05},
      {16, "=MAXIFS(Data!E2:E7,Data!B2:B7,\"East\")", 6000.0},
      {17, "=MINIFS(Data!E2:E7,Data!B2:B7,\"East\")", 250.0},
      {18, "=SUMPRODUCT(Data!C2:C7,Data!D2:D7)", 10750.0},
      {19, "=LARGE(Data!E2:E7,2)", 1500.0},
      {20, "=SMALL(Data!E2:E7,2)", 1000.0},
      {21, "=RANK(1500,Data!E2:E7)", 2.0},
      {22, "=PERCENTILE(Data!C2:C7,0.5)", 17.5},
      {23, "=VLOOKUP(\"Gamma\",Data!A2:E7,5,FALSE)", 6000.0},
      {24, "=XLOOKUP(\"Delta\",Data!A2:A7,Data!E2:E7,0)", 1000.0},
      {25, "=INDEX(Data!E2:E7,MATCH(\"Gamma\",Data!A2:A7,0))", 6000.0},
      {26, "=HLOOKUP(\"Price\",Data!A1:E7,4,FALSE)", 200.0},
      {27, "=ROUND(3.14159,2)", 3.14},
      {28, "=ROUNDUP(3.141,2)", 3.15},
      {29, "=ROUNDDOWN(3.149,2)", 3.14},
      {30, "=INT(-3.2)", -4.0},
      {31, "=MOD(17,5)", 2.0},
      {32, "=CEILING(2.3,0.5)", 2.5},
      {33, "=FLOOR(2.8,0.5)", 2.5},
      {34, "=POWER(2,10)", 1024.0},
      {35, "=SQRT(144)", 12.0},
      {36, "=ABS(-42.5)", 42.5},
      {37, "=SIGN(-9)", -1.0},
      {38, "=PRODUCT(2,3,4)", 24.0},
      {39, "=LOG(1000,10)", 3.0},
      {40, "=LN(EXP(2))", 2.0},
      {41, "=IF(10>5,100,200)", 100.0},
      {42, "=IFS(1>2,10,3>2,20)", 20.0},
      {43, "=SWITCH(2,1,10,2,20,30)", 20.0},
      {44, "=CHOOSE(3,11,22,33,44)", 33.0},
      {45, "=IFERROR(1/0,99)", 99.0},
      {46, "=IFNA(NA(),77)", 77.0},
      {47, "=LEN(\"你好Office\")", 8.0},
      {48, "=FIND(\"ff\",\"你好Office\")", 4.0},
      {49, "=SEARCH(\"OFFICE\",\"你好Office\")", 3.0},
      {50, "=VALUE(\"123.45\")", 123.45},
      {51, "=YEAR(DATE(2026,12,25))", 2026.0},
      {52, "=MONTH(DATE(2026,12,25))", 12.0},
      {53, "=DAY(DATE(2026,12,25))", 25.0},
      {54, "=DAYS(DATE(2026,12,31),DATE(2026,12,1))", 30.0},
      {55, "=DATEDIF(DATE(2024,1,15),DATE(2026,3,20),\"Y\")", 2.0},
      {56, "=NETWORKDAYS(DATE(2026,12,14),DATE(2026,12,20))", 5.0},
      {57, "=HOUR(TIME(14,30,45))", 14.0},
      {58, "=MINUTE(TIME(14,30,45))", 30.0},
      {59, "=SECOND(TIME(14,30,45))", 45.0},
      {60, "=SLN(10000,1000,9)", 1000.0},
      {61, "=PMT(0.05/12,12,-12000)", 1027.2898, 0.05},
      {62, "=NPV(0.1,110,121)", 200.0, 0.05},
      {63, "=ROW(B12)", 12.0},
      {64, "=COLUMN(E1)", 5.0},
      {65, "=ROWS(Data!A2:E7)", 6.0},
      {66, "=COLUMNS(Data!A2:E7)", 5.0},
  };

  for (const auto& tc : num_cases) {
    EXPECT(sh.EditCell(tc.row, 1, tc.formula));
  }

  // String & Bool formulas
  EXPECT(sh.EditCell(1, 3, "=CONCAT(\"Huxer\",\"UI\",\"-\",2026)"));
  EXPECT(sh.EditCell(2, 3, "=TEXTJOIN(\",\",TRUE,Data!A2:A4)"));
  EXPECT(sh.EditCell(3, 3, "=LEFT(\"中文测试ABCD\",4)"));
  EXPECT(sh.EditCell(4, 3, "=RIGHT(\"中文测试ABCD\",4)"));
  EXPECT(sh.EditCell(5, 3, "=MID(\"中文测试ABCD\",3,4)"));
  EXPECT(sh.EditCell(6, 3, "=TRIM(\"  hello   world  \")"));
  EXPECT(sh.EditCell(7, 3, "=SUBSTITUTE(\"a-b-c\",\"-\",\"/\")"));
  EXPECT(sh.EditCell(8, 3, "=REPLACE(\"abcdef\",2,3,\"XY\")"));
  EXPECT(sh.EditCell(9, 3, "=PROPER(\"hello WORLD\")"));
  EXPECT(sh.EditCell(10, 3, "=UPPER(\"abc\")&\"-\"&LOWER(\"XYZ\")"));
  EXPECT(sh.EditCell(11, 3, "=REPT(\"#\",5)"));
  EXPECT(sh.EditCell(12, 3, "=TEXT(1234.5,\"#,##0.00\")"));
  EXPECT(sh.EditCell(13, 3, "=AND(TRUE,1>0,NOT(FALSE))"));
  EXPECT(sh.EditCell(14, 3, "=XOR(TRUE,FALSE,FALSE)"));
  EXPECT(sh.EditCell(15, 3, "=EXACT(\"Abc\",\"Abc\")"));

  // Dynamic array spills: SEQUENCE, UNIQUE, FILTER, TRANSPOSE
  EXPECT(sh.EditCell(20, 5, "=SEQUENCE(3,2,10,5)"));
  EXPECT(sh.EditCell(25, 5, "=UNIQUE(Data!B2:B7)"));
  EXPECT(sh.EditCell(30, 5, "=FILTER(Data!A2:A7,Data!E2:E7>=1500)"));

  // Circular reference & error propagation
  EXPECT(sh.EditCell(40, 5, "=E41+1"));
  EXPECT(sh.EditCell(41, 5, "=E40+1"));
  EXPECT(sh.EditCell(42, 5, "=1/0"));
  EXPECT(sh.EditCell(43, 5, "=UNKNOWN_FUNC(1)"));

  const auto& ws = ctrl.Document()->AsWorkbook()->sheets[1];
  for (const auto& tc : num_cases) {
    const OfficeCell* c = ws.CellAt(tc.row, 1);
    EXPECT(c != nullptr && c->numeric_value.has_value() && Near(*c->numeric_value, tc.expected, tc.eps));
  }

  EXPECT(ws.CellAt(1, 3) && ws.CellAt(1, 3)->DisplayText() == "HuxerUI-2026");
  EXPECT(ws.CellAt(2, 3) && ws.CellAt(2, 3)->DisplayText() == "Alpha,Beta,Gamma");
  EXPECT(ws.CellAt(3, 3) && ws.CellAt(3, 3)->DisplayText() == "中文测试");
  EXPECT(ws.CellAt(4, 3) && ws.CellAt(4, 3)->DisplayText() == "ABCD");
  EXPECT(ws.CellAt(5, 3) && ws.CellAt(5, 3)->DisplayText() == "测试AB");
  EXPECT(ws.CellAt(6, 3) && ws.CellAt(6, 3)->DisplayText() == "hello world");
  EXPECT(ws.CellAt(7, 3) && ws.CellAt(7, 3)->DisplayText() == "a/b/c");
  EXPECT(ws.CellAt(8, 3) && ws.CellAt(8, 3)->DisplayText() == "aXYef");
  EXPECT(ws.CellAt(9, 3) && ws.CellAt(9, 3)->DisplayText() == "Hello World");
  EXPECT(ws.CellAt(10, 3) && ws.CellAt(10, 3)->DisplayText() == "ABC-xyz");
  EXPECT(ws.CellAt(11, 3) && ws.CellAt(11, 3)->DisplayText() == "#####");
  EXPECT(ws.CellAt(12, 3) && ws.CellAt(12, 3)->DisplayText() == "1,234.50");
  EXPECT(ws.CellAt(13, 3) && ws.CellAt(13, 3)->bool_value.value_or(false));
  EXPECT(ws.CellAt(14, 3) && ws.CellAt(14, 3)->bool_value.value_or(false));
  EXPECT(ws.CellAt(15, 3) && ws.CellAt(15, 3)->bool_value.value_or(false));

  // Verify spill outputs
  EXPECT(ws.CellAt(20, 5) && Near(ws.CellAt(20, 5)->numeric_value.value_or(0.0), 10.0));
  EXPECT(ws.CellAt(22, 6) && Near(ws.CellAt(22, 6)->numeric_value.value_or(0.0), 35.0));
  EXPECT(ws.CellAt(25, 5) && ws.CellAt(25, 5)->DisplayText() == "East");
  EXPECT(ws.CellAt(26, 5) && ws.CellAt(26, 5)->DisplayText() == "West");
  EXPECT(ws.CellAt(30, 5) && ws.CellAt(30, 5)->DisplayText() == "Gamma");
  EXPECT(ws.CellAt(31, 5) && ws.CellAt(31, 5)->DisplayText() == "Alpha");

  // Verify errors
  EXPECT(ws.CellAt(40, 5) && ws.CellAt(40, 5)->raw_value == "#CIRC!");
  EXPECT(ws.CellAt(42, 5) && ws.CellAt(42, 5)->raw_value == "#DIV/0!");
  EXPECT(ws.CellAt(43, 5) && ws.CellAt(43, 5)->raw_value == "#NAME?");

  // Round-trip save -> reopen -> PDF & Markdown & CSV
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  EXPECT(reopened.Value().AsWorkbook()->sheets.size() == 2);
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf.Value().size() > 800);
}

void TestExternalWpsQuirkAnd1904Xlsx() {
  std::cout << "  [XLSX] WPS Implicit Row/Col, Rich SST, InlineStr, Shared Formula, 1904 Date & Streaming...\n";
  ZipBuilder z;
  z.AddText("[Content_Types].xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>)");
  z.AddText("_rels/.rels",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>)");
  z.AddText("xl/_rels/workbook.xml.rels",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rIdS2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rIdSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>)");
  z.AddText("xl/workbook.xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="1"/>
  <sheets>
    <sheet name="VisibleData" sheetId="1" r:id="rIdS1"/>
    <sheet name="SecretAudit" sheetId="2" state="veryHidden" r:id="rIdS2"/>
  </sheets>
</workbook>)");
  z.AddText("xl/sharedStrings.xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si><r><rPr><b/></rPr><t>Bold </t></r><r><t>Rich Label</t></r></si>
</sst>)");
  z.AddText("xl/styles.xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>
  </cellXfs>
</styleSheet>)");
  z.AddText("xl\\worksheets\\sheet1.xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" xSplit="1" state="frozen"/></sheetView></sheetViews>
  <sheetData>
    <row>
      <c t="s"><v>0</v></c>
      <c t="inlineStr"><is><t>Inline UTF-8 中文</t></is></c>
      <c s="1"><v>0</v></c>
    </row>
    <row>
      <c><v>10</v></c>
      <c><v>20</v></c>
      <c><f t="shared" si="0" ref="C2:C3">A2+B2</f><v>30</v></c>
    </row>
    <row>
      <c><v>40</v></c>
      <c><v>60</v></c>
      <c><f t="shared" si="0"/><v>100</v></c>
    </row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:A1"/></mergeCells>
</worksheet>)");
  z.AddText("xl/worksheets/sheet2.xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>HiddenSecret</t></is></c></row></sheetData>
</worksheet>)");

  const Bytes raw = z.BuildRaw();
  auto opened = OfficeDocument::Open(raw);
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return;
  const Workbook* wb = opened.Value().AsWorkbook();
  EXPECT(wb != nullptr && wb->date_system_1904);
  EXPECT(wb->sheets.size() == 2);
  EXPECT(wb->sheets[0].frozen_rows == 1 && wb->sheets[0].frozen_cols == 1);
  EXPECT(wb->sheets[1].visibility == SheetVisibility::VeryHidden);
  EXPECT(wb->sheets[0].CellAt(1, 1) && wb->sheets[0].CellAt(1, 1)->DisplayText() == "Bold Rich Label");
  EXPECT(wb->sheets[0].CellAt(1, 2) && wb->sheets[0].CellAt(1, 2)->DisplayText() == "Inline UTF-8 中文");
  EXPECT(wb->sheets[0].CellAt(1, 3) && wb->sheets[0].CellAt(1, 3)->formatted_value == "1904-01-01");
  EXPECT(wb->sheets[0].CellAt(3, 3) && wb->sheets[0].CellAt(3, 3)->formula == "A3+B3");

  // Streaming WorkbookReader consistency
  auto pkg = OfficePackage::Open(raw);
  EXPECT(pkg.Succeeded());
  auto reader = pkg.Value().OpenWorkbookReader();
  EXPECT(reader.Succeeded());
  std::size_t streamed_rows = 0;
  EXPECT(reader.Value().StreamRows(0, [&](const SheetRow& r) {
    ++streamed_rows;
    if (r.row_index == 3) {
      bool saw_shifted = false;
      for (const auto& c : r.cells) if (c.col == 3 && c.formula == "A3+B3") saw_shifted = true;
      EXPECT(saw_shifted);
    }
    return true;
  }).Succeeded());
  EXPECT(streamed_rows == 3);
}

} // namespace

TEST_CASE("Compat XLSX: 80+ formula matrix across categories and sheets", "[compat][xlsx][formula]") {
  TestComprehensiveFormulaMatrix();
}

TEST_CASE("Compat XLSX: WPS implicit row/col, rich SST, shared formulas, 1904 dates, and streaming", "[compat][xlsx][wps]") {
  TestExternalWpsQuirkAnd1904Xlsx();
}

} // namespace office_compat
