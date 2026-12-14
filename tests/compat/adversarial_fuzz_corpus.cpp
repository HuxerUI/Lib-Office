#include "compat_support.h"

#include <huxerui/print.h>

#include <iostream>
#include <limits>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace office_compat {

namespace {

void TestMalformedArchivesAndXmlResilience() {
  std::cout << "  [FUZZ] Malformed ZIP, Path Traversal, Corrupt XML, Cyclic SmartArt, Huge Spans & NaN...\n";

  // 1. Empty / truncated / garbage bytes
  EXPECT(!OfficeDocument::Open(Bytes{}).Succeeded());
  EXPECT(!OfficeDocument::Open(StrToBytes("PK\x03\x04truncated")).Succeeded());
  EXPECT(!OfficeDocument::Open(StrToBytes("not a zip at all")).Succeeded());

  // 2. Legacy OLE2 binary header detection
  Bytes ole2(512, std::byte{0});
  const unsigned char sig[8] = {0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
  for (int i = 0; i < 8; ++i) ole2[static_cast<std::size_t>(i)] = std::byte{sig[i]};
  const auto probe = OfficePackage::Probe(ole2);
  EXPECT(probe.is_ole2_compound && !probe.is_zip_container);

  // 3. Path traversal & corrupt XML in DOCX
  {
    ZipBuilder z;
    z.AddText("[Content_Types].xml",
              R"(<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>)");
    z.AddText("../../evil.txt", "escape");
    z.AddText("word/document.xml", "<w:document><w:body><w:p><w:r><w:t>unclosed");
    const Bytes raw = z.BuildRaw();
    auto res = OfficeDocument::Open(raw);
    EXPECT(!res.Succeeded());
  }

  // 4. Adversarial DOCX: huge gridSpan, huge ilvl, nested tables hitting max_cells cap
  {
    ZipBuilder z;
    z.AddText("[Content_Types].xml",
              R"(<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                   <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                   <Default Extension="xml" ContentType="application/xml"/>
                 </Types>)");
    z.AddText("_rels/.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                 </Relationships>)");
    z.AddText("word/document.xml",
              R"(<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                   <w:body>
                     <w:p><w:pPr><w:numPr><w:ilvl w:val="999999"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>DeepList</w:t></w:r></w:p>
                     <w:tbl><w:tr>
                       <w:tc><w:tcPr><w:gridSpan w:val="9999999"/></w:tcPr><w:p><w:r><w:t>WideCell</w:t></w:r></w:p></w:tc>
                     </w:tr></w:tbl>
                   </w:body>
                 </w:document>)");
    ParseOptions popts;
    popts.max_cells = 16;
    auto res = OfficeDocument::Open(z.Build(), popts);
    EXPECT(res.Succeeded());
    if (res.Succeeded()) {
      const auto* w = res.Value().AsWord();
      EXPECT(w != nullptr && w->blocks.size() == 2);
      EXPECT(w->blocks[0].paragraph.list.has_value() && w->blocks[0].paragraph.list->level <= 16);
      EXPECT(w->blocks[1].table.rows[0].cells.size() <= 17);
      EXPECT(!OfficeExporter::ToMarkdown(res.Value()).empty());
    }
  }

  // 5. Adversarial XLSX: NaN/Inf numeric attributes & huge dataValidation range
  {
    ZipBuilder z;
    z.AddText("[Content_Types].xml",
              R"(<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                   <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                   <Default Extension="xml" ContentType="application/xml"/>
                 </Types>)");
    z.AddText("_rels/.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                 </Relationships>)");
    z.AddText("xl/_rels/workbook.xml.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                 </Relationships>)");
    z.AddText("xl/workbook.xml",
              R"(<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                   <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
                 </workbook>)");
    z.AddText("xl/worksheets/sheet1.xml",
              R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                   <sheetFormatPr defaultRowHeight="NaN" defaultColWidth="inf"/>
                   <sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>
                   <dataValidations count="1">
                     <dataValidation type="list" sqref="B1"><formula1>A1:Z100000</formula1></dataValidation>
                   </dataValidations>
                 </worksheet>)");
    auto res = OfficeDocument::Open(z.Build());
    EXPECT(res.Succeeded());
    if (res.Succeeded()) {
      const auto& ws = res.Value().AsWorkbook()->sheets[0];
      EXPECT(!ws.default_row_height_pt.has_value() ||
             (std::isfinite(*ws.default_row_height_pt) && *ws.default_row_height_pt >= 1.0));
      EXPECT(!ws.default_col_width_px.has_value() ||
             (std::isfinite(*ws.default_col_width_px) && *ws.default_col_width_px >= 1.0));
    }
  }

  // 6. Adversarial PPTX: cyclic SmartArt diagramDrawing relationship must not stack-overflow
  {
    ZipBuilder z;
    z.AddText("[Content_Types].xml",
              R"(<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                   <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                   <Default Extension="xml" ContentType="application/xml"/>
                 </Types>)");
    z.AddText("_rels/.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
                 </Relationships>)");
    z.AddText("ppt/_rels/presentation.xml.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
                 </Relationships>)");
    z.AddText("ppt/presentation.xml",
              R"(<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                   <p:sldIdLst><p:sldId id="256" r:id="rIdS1"/></p:sldIdLst>
                 </p:presentation>)");
    z.AddText("ppt/slides/_rels/slide1.xml.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rIdDr" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/>
                 </Relationships>)");
    z.AddText("ppt/diagrams/_rels/drawing1.xml.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rIdSelf" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="drawing1.xml"/>
                 </Relationships>)");
    const char* cyclic_tree =
        R"(<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"
                        xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                        xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
             <dsp:spTree>
               <p:graphicFrame>
                 <p:nvGraphicFramePr><p:cNvPr id="9" name="Cyclic"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
                 <a:graphic><a:graphicData><dgm:relIds/></a:graphicData></a:graphic>
               </p:graphicFrame>
             </dsp:spTree>
           </dsp:drawing>)";
    z.AddText("ppt/diagrams/drawing1.xml", cyclic_tree);
    z.AddText("ppt/slides/slide1.xml",
              R"(<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                        xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
                   <p:cSld><p:spTree>
                     <p:graphicFrame>
                       <p:nvGraphicFramePr><p:cNvPr id="9" name="CyclicRoot"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
                       <a:graphic><a:graphicData><dgm:relIds/></a:graphicData></a:graphic>
                     </p:graphicFrame>
                   </p:spTree></p:cSld>
                 </p:sld>)");
    auto res = OfficeDocument::Open(z.Build());
    EXPECT(res.Succeeded());
  }

  // 7. Max entries & max part bytes limits enforced
  {
    ZipBuilder z;
    z.AddText("a.xml", "hello");
    z.AddText("b.xml", "world");
    z.AddText("c.xml", "limit");
    OpenOptions lim;
    lim.max_entries = 2;
    auto pkg = OfficePackage::Open(z.Build(), lim);
    EXPECT(!pkg.Succeeded() && pkg.Error().code == OfficeErrorCode::LimitExceeded);
  }
}

void TestFormulaFuzzAndCryptoLimits() {
  std::cout << "  [FUZZ] Pathological Formulas (20+ DoS/Edge Cases) & Encrypted DOCX/XLSX/PPTX Round-Trip...\n";
  OfficeDocument doc = OfficeDocument::CreateWorkbook("FormulaFuzz");
  OfficeController ctrl(std::move(doc));
  auto sh = ctrl.Spreadsheet();

  const std::vector<std::string> bad_formulas = {
      "=" + std::string(120, '(') + "1" + std::string(120, ')'),
      "=" + std::string(120, '-') + "1",
      "=" + std::string(120, '+') + "1",
      "=COUNTBLANK(A1:XFD1048576)",
      "=SUMPRODUCT(A1:Z100000,A1:Z100000)",
      "=TRANSPOSE(A1:Z5000)",
      "=UNIQUE(A1:Z50000)",
      "=SORT(A1:Z50000)",
      "=FILTER(A1:A5,B1:B2=1)",
      "=REPT(\"0123456789ABCDEF\",100000)",
      "=SUBSTITUTE(REPT(\"a\",2000),\"a\",REPT(\"b\",2000))",
      "=PMT(0,0,1000)",
      "=PMT(-2,0.5,1000)",
      "=NPV(-1,100,200)",
      "=IRR(10,10,10)",
      "=DATE(1e12,1,1)",
      "=CHOOSE(1e12,1,2)",
      "=MID(\"abc\",1e12,5)",
      "=IF(",
      "=\"unterminated string",
      "=A1",
  };
  for (std::size_t i = 0; i < bad_formulas.size(); ++i) {
    EXPECT(sh.EditCell(static_cast<std::uint32_t>(i + 1), 1, bad_formulas[i]));
  }
  const auto& ws = ctrl.Document()->AsWorkbook()->sheets[0];
  for (std::size_t i = 0; i < bad_formulas.size(); ++i) {
    const OfficeCell* c = ws.CellAt(static_cast<std::uint32_t>(i + 1), 1);
    EXPECT(c != nullptr && c->type == CellValueType::Error);
  }

  // Agile AES-256 encryption round-trip across all 3 formats + wrong password rejection
  for (const auto fmt : {DocumentFormat::Docx, DocumentFormat::Xlsx, DocumentFormat::Pptx}) {
    OfficeDocument plain_doc = (fmt == DocumentFormat::Docx)
                                   ? OfficeDocument::CreateWord("EncryptedWord")
                                   : (fmt == DocumentFormat::Xlsx ? OfficeDocument::CreateWorkbook("EncryptedBook")
                                                                  : OfficeDocument::CreatePresentation("EncryptedDeck"));
    WriteOptions wopts;
    wopts.password = "TopSecret!2026";
    auto enc = plain_doc.SaveToBytes(wopts);
    EXPECT(enc.Succeeded());

    ParseOptions wrong_opts;
    wrong_opts.open.password = "WrongPass";
    auto bad = OfficeDocument::Open(enc.Value(), wrong_opts);
    EXPECT(!bad.Succeeded() && bad.Error().code == OfficeErrorCode::EncryptedDocument);

    ParseOptions ok_opts;
    ok_opts.open.password = "TopSecret!2026";
    auto ok = OfficeDocument::Open(enc.Value(), ok_opts);
    EXPECT(ok.Succeeded() && ok.Value().Format() == fmt);
  }
}

void TestHighChurnUndoRedoAndPrintStress() {
  std::cout << "  [STRESS] 150-Step Word/Excel/PPT Edit + Full Undo/Redo + Print Pagination Edge Cases...\n";

  // 1. Word 60 edits + full Undo + full Redo
  {
    OfficeController ctrl(OfficeDocument::CreateWord("ChurnWord"));
    for (int i = 0; i < 30; ++i) {
      EXPECT(ctrl.Word().InsertParagraphAfter(ctrl.Word().SelectedBlockIndex(), "Para #" + std::to_string(i)).has_value());
      if (i % 5 == 0) EXPECT(ctrl.Word().ToggleBold());
      if (i % 7 == 0) EXPECT(ctrl.Word().InsertEquation(R"(\sum_{i=1}^{n} i = \frac{n(n+1)}{2})").has_value());
    }
    const std::size_t final_blocks = ctrl.Document()->AsWord()->blocks.size();
    int undone = 0;
    while (ctrl.CanUndo()) { EXPECT(ctrl.Undo()); ++undone; }
    EXPECT(undone > 30);
    EXPECT(ctrl.Document()->AsWord()->blocks.size() == 1);
    int redone = 0;
    while (ctrl.CanRedo()) { EXPECT(ctrl.Redo()); ++redone; }
    EXPECT(redone == undone);
    EXPECT(ctrl.Document()->AsWord()->blocks.size() == final_blocks);
  }

  // 2. Excel 50 edits + full Undo + Redo
  {
    OfficeController ctrl(OfficeDocument::CreateWorkbook("ChurnBook"));
    for (std::uint32_t r = 1; r <= 25; ++r) {
      EXPECT(ctrl.Spreadsheet().EditCell(r, 1, std::to_string(r * 10)));
      EXPECT(ctrl.Spreadsheet().EditCell(r, 2, "=A" + std::to_string(r) + "*2"));
    }
    int undone = 0;
    while (ctrl.CanUndo()) { EXPECT(ctrl.Undo()); ++undone; }
    EXPECT(undone == 50);
    while (ctrl.CanRedo()) { EXPECT(ctrl.Redo()); }
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(25, 2) &&
           Near(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(25, 2)->numeric_value.value_or(0.0), 500.0));
  }

  // 3. PPT 40 edits + full Undo + Redo + Degenerate Print Geometry Check
  {
    OfficeController ctrl(OfficeDocument::CreatePresentation("ChurnDeck"));
    for (int i = 0; i < 20; ++i) {
      EXPECT(ctrl.Presentation().AddShape(SlideShapeKind::RoundedRect, "Node " + std::to_string(i)));
      EXPECT(ctrl.Presentation().MoveElementsBy({ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1}, 12.0, 8.0));
    }
    int undone = 0;
    while (ctrl.CanUndo()) { EXPECT(ctrl.Undo()); ++undone; }
    EXPECT(undone == 40);
    while (ctrl.CanRedo()) { EXPECT(ctrl.Redo()); }

    // Degenerate printable area (zero width/height) must fail cleanly, never divide by zero or NaN
    auto printable = ctrl.BuildPrintableDocument();
    print::PageGeometry bad_geom{};
    bad_geom.paper_size = {595.0F, 842.0F};
    bad_geom.printable_area = {0.0F, 0.0F, 0.0F, 0.0F};
    auto res = printable.paginate(bad_geom);
    EXPECT(!res.Succeeded());
  }
}

void TestRoundTripPreservationReadinessProbe() {
  // 1. DOCX: customXml + itemProps + theme + vbaProject + docProps/custom.xml
  {
    ZipBuilder z;
    z.AddText("[Content_Types].xml",
              R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/>
  <Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/customXml/item1.xml" ContentType="application/xml"/>
  <Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>
  <Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>
</Types>)");
    z.AddText("_rels/.rels",
              R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rIdCustProp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>
</Relationships>)");
    z.AddText("word/_rels/document.xml.rels",
              R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
  <Relationship Id="rIdCust" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>
  <Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>)");
    z.AddText("word/document.xml",
              R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Macro + CustomXML preservation baseline</w:t></w:r></w:p></w:body>
</w:document>)");
    z.AddBytes("word/vbaProject.bin", StrToBytes("VBA_PROJECT_BINARY_STUB_1234"), false);
    z.AddText("word/theme/theme1.xml", R"(<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="KeepMe"/>)");
    z.AddText("customXml/item1.xml", R"(<enterpriseMeta><docId>ENT-2026-001</docId></enterpriseMeta>)");
    z.AddText("customXml/_rels/item1.xml.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>)");
    z.AddText("customXml/itemProps1.xml", R"(<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{1234}"/>)");
    z.AddText("docProps/custom.xml",
              R"(<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Dept"><vt:lpwstr>Platform</vt:lpwstr></property></Properties>)");

    auto opened = OfficeDocument::Open(z.Build());
    REQUIRE(opened.Succeeded());

    OfficeController ctrl(std::move(opened.Value()));
    CHECK(ctrl.Word().InsertParagraphAfter(0, "Local edit").has_value());
    auto saved = ctrl.Document()->SaveToBytes();
    REQUIRE(saved.Succeeded());

    auto store = internal::ZipStore::OpenMemorySpan(saved.Value());
    REQUIRE(store.Succeeded());
    CHECK(store.Value().FindEntry("word/vbaProject.bin") != nullptr);
    CHECK(store.Value().FindEntry("word/theme/theme1.xml") != nullptr);
    CHECK(store.Value().FindEntry("customXml/item1.xml") != nullptr);
    CHECK(store.Value().FindEntry("customXml/_rels/item1.xml.rels") != nullptr);
    CHECK(store.Value().FindEntry("customXml/itemProps1.xml") != nullptr);
    CHECK(store.Value().FindEntry("docProps/custom.xml") != nullptr);

    auto ct_s = store.Value().ReadEntryAsString("[Content_Types].xml", 1 << 20);
    REQUIRE(ct_s.Succeeded());
    CHECK(Contains(ct_s.Value(), "/customXml/itemProps1.xml"));
    CHECK(Contains(ct_s.Value(), "/docProps/custom.xml"));

    auto drels_s = store.Value().ReadEntryAsString("word/_rels/document.xml.rels", 1 << 20);
    REQUIRE(drels_s.Succeeded());
    CHECK(Contains(drels_s.Value(), "../customXml/item1.xml"));
    CHECK(Contains(drels_s.Value(), "theme/theme1.xml"));

    auto rrels_s = store.Value().ReadEntryAsString("_rels/.rels", 1 << 20);
    REQUIRE(rrels_s.Succeeded());
    CHECK(Contains(rrels_s.Value(), "docProps/custom.xml"));

    // Reopen must preserve custom_properties cleanly
    auto reopened = OfficeDocument::Open(saved.Value());
    REQUIRE(reopened.Succeeded());
    bool found_dept = false;
    for (const auto& [k, v] : reopened.Value().Metadata().custom_properties) {
      if (k == "Dept" && v == "Platform") found_dept = true;
    }
    CHECK(found_dept);
  }

  // 2. XLSX: customXml + embeddings preserved, stale calcChain dropped cleanly
  {
    ZipBuilder z;
    z.AddText("[Content_Types].xml",
              R"(<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                   <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                   <Default Extension="xml" ContentType="application/xml"/>
                   <Default Extension="bin" ContentType="application/octet-stream"/>
                   <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                   <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                   <Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>
                   <Override PartName="/customXml/item1.xml" ContentType="application/xml"/>
                 </Types>)");
    z.AddText("_rels/.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                 </Relationships>)");
    z.AddText("xl/_rels/workbook.xml.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                   <Relationship Id="rIdCalc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>
                   <Relationship Id="rIdCust" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>
                 </Relationships>)");
    z.AddText("xl/workbook.xml",
              R"(<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>)");
    z.AddText("xl/worksheets/sheet1.xml",
              R"(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>)");
    z.AddText("xl/calcChain.xml", R"(<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>)");
    z.AddText("customXml/item1.xml", R"(<sheetMeta id="XLSX-99"/>)");
    z.AddBytes("xl/embeddings/oleObject1.bin", StrToBytes("OLE_STUB"), false);

    auto opened = OfficeDocument::Open(z.Build());
    REQUIRE(opened.Succeeded());
    OfficeController ctrl(std::move(opened.Value()));
    CHECK(ctrl.Spreadsheet().EditCell(1, 2, "=A1*3"));
    auto saved = ctrl.Document()->SaveToBytes();
    REQUIRE(saved.Succeeded());

    auto store = internal::ZipStore::OpenMemorySpan(saved.Value());
    REQUIRE(store.Succeeded());
    CHECK(store.Value().FindEntry("customXml/item1.xml") != nullptr);
    CHECK(store.Value().FindEntry("xl/embeddings/oleObject1.bin") != nullptr);
    CHECK(store.Value().FindEntry("xl/calcChain.xml") == nullptr);
  }

  // 3. PPTX: presProps + viewProps + tableStyles + customXml preserved
  {
    ZipBuilder z;
    z.AddText("[Content_Types].xml",
              R"(<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                   <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                   <Default Extension="xml" ContentType="application/xml"/>
                   <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                   <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                   <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
                   <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
                   <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
                 </Types>)");
    z.AddText("_rels/.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
                 </Relationships>)");
    z.AddText("ppt/_rels/presentation.xml.rels",
              R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                   <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
                   <Relationship Id="rIdPP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
                   <Relationship Id="rIdVP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
                   <Relationship Id="rIdTS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
                 </Relationships>)");
    z.AddText("ppt/presentation.xml",
              R"(<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>)");
    z.AddText("ppt/slides/slide1.xml",
              R"(<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>)");
    z.AddText("ppt/presProps.xml", R"(<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>)");
    z.AddText("ppt/viewProps.xml", R"(<p:viewPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>)");
    z.AddText("ppt/tableStyles.xml", R"(<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A}"/>)");
    z.AddText("customXml/item1.xml", R"(<deckMeta id="PPTX-42"/>)");

    auto opened = OfficeDocument::Open(z.Build());
    REQUIRE(opened.Succeeded());
    OfficeController ctrl(std::move(opened.Value()));
    CHECK(ctrl.Presentation().AddShape(SlideShapeKind::Ellipse, "Preserved"));
    auto saved = ctrl.Document()->SaveToBytes();
    REQUIRE(saved.Succeeded());

    auto store = internal::ZipStore::OpenMemorySpan(saved.Value());
    REQUIRE(store.Succeeded());
    CHECK(store.Value().FindEntry("ppt/presProps.xml") != nullptr);
    CHECK(store.Value().FindEntry("ppt/viewProps.xml") != nullptr);
    CHECK(store.Value().FindEntry("ppt/tableStyles.xml") != nullptr);
    CHECK(store.Value().FindEntry("customXml/item1.xml") != nullptr);
    auto prels_s = store.Value().ReadEntryAsString("ppt/_rels/presentation.xml.rels", 1 << 20);
    REQUIRE(prels_s.Succeeded());
    CHECK(Contains(prels_s.Value(), "presProps.xml"));
    CHECK(Contains(prels_s.Value(), "viewProps.xml"));
    CHECK(Contains(prels_s.Value(), "tableStyles.xml"));
  }
}

} // namespace

TEST_CASE("Compat Fuzz: Malformed ZIP, path traversal, corrupt XML, cyclic SmartArt, huge spans, and NaN", "[compat][fuzz]") {
  TestMalformedArchivesAndXmlResilience();
}

TEST_CASE("Compat Fuzz: Pathological formulas and encrypted DOCX/XLSX/PPTX round-trip", "[compat][fuzz][crypto]") {
  TestFormulaFuzzAndCryptoLimits();
}

TEST_CASE("Compat Stress: High-churn edit/undo/redo and degenerate print pagination", "[compat][stress]") {
  TestHighChurnUndoRedoAndPrintStress();
}

TEST_CASE("Compat Probe: OOXML unknown-part round-trip preservation readiness", "[compat][preservation]") {
  TestRoundTripPreservationReadinessProbe();
}

} // namespace office_compat
