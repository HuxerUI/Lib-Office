#include <huxerui/office.h>

#include "internal/number_format.h"
#include "internal/ooxml_crypto.h"
#include "internal/word_fields.h"
#include "internal/zip.h"
#include "test_support.h"

#include <chrono>
#include <cmath>
#include <cstring>
#include <filesystem>
#include <iostream>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace {

std::vector<std::byte> ToBytes(std::string_view s) {
  std::vector<std::byte> out(s.size());
  if (!s.empty()) std::memcpy(out.data(), s.data(), s.size());
  return out;
}

void TestDocumentAndSessionContracts() {
  auto doc = OfficeDocument::CreateWord("Session");
  EXPECT(!doc.AddWorksheet("Wrong format"));
  EXPECT(!doc.AddSlide("Wrong format"));
  EXPECT(doc.Format() == DocumentFormat::Docx);
  EXPECT(doc.AsWord() && !doc.AsWorkbook() && !doc.AsPresentation());

  OfficeController ctrl(std::move(doc));
  const auto word = ctrl.Word();
  const auto sheet = ctrl.Spreadsheet();
  const auto slides = ctrl.Presentation();
  EXPECT(!sheet.AddSheet("Wrong format"));
  EXPECT(!slides.AddSlide());
  EXPECT(!word.InsertFootnote(""));
  EXPECT(!word.SplitParagraphAt(42, 0));
  EXPECT(!ctrl.IsDirty() && !ctrl.CanUndo());
  EXPECT(word.InsertFootnote("Footnote") == 0);
  EXPECT(word.EditFootnote(0, "Updated"));
  EXPECT(ctrl.Document()->AsWord()->footnotes.front().PlainText() == "Updated");
  EXPECT(ctrl.Undo() && ctrl.Undo());
  EXPECT(ctrl.Document()->AsWord()->footnotes.empty());

  ctrl.Load(OfficeDocument::CreateWorkbook());
  EXPECT(!word.AddParagraph("Wrong format"));
  EXPECT(!sheet.EditCell(0, 1, "Invalid"));
  EXPECT(!sheet.EditCell(1, 0, "Invalid"));
  EXPECT(!sheet.AutoFill("A0", "C3"));
  EXPECT(!ctrl.IsDirty() && !ctrl.CanUndo());
  const auto range = CellAddress::ParseRange(" $b$4 : A1 ");
  EXPECT(range && range->start.row == 4 && range->start.col == 2);
  EXPECT(range && range->end.row == 1 && range->end.col == 1);
  EXPECT(!CellAddress::ParseRange("A1:"));
  EXPECT(sheet.EditCell(1, 1, "42"));
  EXPECT(sheet.AutoFill("A1", "A1:A3"));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets.front().CellAt(3, 1));
  EXPECT(ctrl.Undo());
  EXPECT(!sheet.EditCell(0, 1, "Invalid") && ctrl.CanRedo());
  EXPECT(ctrl.Redo());

  ctrl.Load(OfficeDocument::CreatePresentation());
  EXPECT(!sheet.AddSheet("Wrong format"));
  EXPECT(!word.InsertTable());
  EXPECT(slides.SetTheme(SlideTheme::Royal));
  EXPECT(slides.Theme() == SlideTheme::Royal);
  EXPECT(slides.SetTransition(SlideTransitionEffect::Fade));
  EXPECT(ctrl.Document()->AsPresentation()->slides.front().transition == SlideTransitionEffect::Fade);
}

void TestStreamingLoadFailurePreservesSession() {
  std::vector<internal::ZipWriteEntry> entries;
  entries.push_back({"[Content_Types].xml", ToBytes("<Types/>")});
  entries.push_back({"word/document.xml", ToBytes("<document/>")});
  auto bytes = internal::BuildZipArchive(entries);
  EXPECT(bytes.Succeeded());
  if (!bytes.Succeeded()) return;
  auto pkg = OfficePackage::Open(std::move(bytes.Value()));
  EXPECT(pkg.Succeeded());
  if (!pkg.Succeeded()) return;

  OfficeController ctrl(OfficeDocument::CreateWorkbook("Existing"));
  EXPECT(ctrl.Spreadsheet().EditCell(1, 1, "Keep"));
  auto loaded = ctrl.LoadStreamingPackage(std::make_shared<OfficePackage>(std::move(pkg.Value())));
  EXPECT(!loaded.Succeeded() && loaded.Error().code == OfficeErrorCode::InvalidXml);
  EXPECT(!ctrl.IsStreamingMode() && ctrl.IsDirty() && ctrl.CanUndo());
  EXPECT(ctrl.DisplayName() == "Existing");
  EXPECT(ctrl.Spreadsheet().ActiveFormulaBarText() == "Keep");
}

void TestOle2AndEncryptedProbe() {
  std::cout << "Running TestOle2AndEncryptedProbe...\n";
  std::vector<std::byte> enc = {
      std::byte{0xD0}, std::byte{0xCF}, std::byte{0x11}, std::byte{0xE0},
      std::byte{0xA1}, std::byte{0xB1}, std::byte{0x1A}, std::byte{0xE1},
  };
  for (char c : std::string_view("EncryptionInfo")) {
    enc.push_back(static_cast<std::byte>(c));
    enc.push_back(std::byte{0x00});
  }
  enc.resize(64, std::byte{0});

  const auto p = OfficePackage::Probe(enc);
  EXPECT(p.is_ole2_compound && p.is_encrypted);
  auto opened = OfficePackage::Open(enc);
  EXPECT(!opened.Succeeded() && opened.Error().code == OfficeErrorCode::EncryptedDocument);

  std::vector<std::byte> doc_bin = {
      std::byte{0xD0}, std::byte{0xCF}, std::byte{0x11}, std::byte{0xE0},
      std::byte{0xA1}, std::byte{0xB1}, std::byte{0x1A}, std::byte{0xE1},
  };
  for (char c : std::string_view("WordDocument")) {
    doc_bin.push_back(static_cast<std::byte>(c));
    doc_bin.push_back(std::byte{0x00});
  }
  doc_bin.resize(64, std::byte{0});
  auto opened_doc = OfficePackage::Open(doc_bin);
  EXPECT(!opened_doc.Succeeded() && opened_doc.Error().code == OfficeErrorCode::LegacyBinaryFormat);

  // Stage 7: Full ECMA-376 Agile Encryption (AES-256-CBC + SHA-512 + OLE2 CFBF) round-trip
  {
    const std::string secret_pw = "Huxer!2026中文";
    // 1. Encrypted Word (.docx)
    auto wdoc = OfficeDocument::CreateWord("Encrypted Contract");
    wdoc.AppendParagraph("Top secret clause 42.");
    auto w_enc = wdoc.SaveToBytes(WriteOptions{.password = secret_pw});
    EXPECT(w_enc.Succeeded());
    const auto wp = OfficePackage::Probe(w_enc.Value());
    EXPECT(wp.is_ole2_compound && wp.is_encrypted);
    // Without password -> EncryptedDocument
    auto w_no_pw = OfficeDocument::Open(w_enc.Value());
    EXPECT(!w_no_pw.Succeeded() && w_no_pw.Error().code == OfficeErrorCode::EncryptedDocument);
    // Wrong password -> EncryptedDocument
    auto w_bad_pw = OfficeDocument::Open(w_enc.Value(), ParseOptions{.open = {.password = "wrong_password"}});
    EXPECT(!w_bad_pw.Succeeded() && w_bad_pw.Error().code == OfficeErrorCode::EncryptedDocument);
    // Correct password -> full DOM restored!
    auto w_ok = OfficeDocument::Open(w_enc.Value(), ParseOptions{.open = {.password = secret_pw}});
    EXPECT(w_ok.Succeeded() && w_ok->AsWord() != nullptr);
    EXPECT(OfficeExporter::ToPlainText(w_ok.Value()).find("Top secret clause 42.") != std::string::npos);

    // 2. Encrypted Spreadsheet (.xlsx) saved to disk file & reopened via File path
    auto sdoc = OfficeDocument::CreateWorkbook("Encrypted Budget");
    sdoc.AsWorkbook()->sheets[0].SetCellInput(1, 1, "100");
    sdoc.AsWorkbook()->sheets[0].SetCellInput(2, 1, "=A1*3");
    const auto enc_path = std::filesystem::temp_directory_path() / "huxerui_office_stage7_enc.xlsx";
    File enc_file(enc_path.string());
    EXPECT(sdoc.Save(enc_file, WriteOptions{.password = secret_pw}).Succeeded());
    auto s_ok = OfficeDocument::Open(enc_file, ParseOptions{.open = {.password = secret_pw}});
    EXPECT(s_ok.Succeeded() && s_ok->AsWorkbook() != nullptr);
    EXPECT(s_ok->AsWorkbook()->sheets[0].CellAt(2, 1) &&
           std::fabs(*s_ok->AsWorkbook()->sheets[0].CellAt(2, 1)->numeric_value - 300.0) < 1e-6);
    std::error_code ec;
    std::filesystem::remove(enc_path, ec);

    // 3. Encrypted Presentation (.pptx)
    auto pdoc = OfficeDocument::CreatePresentation("Confidential Deck");
    pdoc.SetSlideBodyText(0, "Board Eyes Only");
    auto p_enc = pdoc.SaveToBytes(WriteOptions{.password = secret_pw});
    EXPECT(p_enc.Succeeded());
    auto p_ok = OfficeDocument::Open(p_enc.Value(), ParseOptions{.open = {.password = secret_pw}});
    EXPECT(p_ok.Succeeded() && p_ok->AsPresentation() != nullptr);
    EXPECT(OfficeExporter::ToPlainText(p_ok.Value()).find("Board Eyes Only") != std::string::npos);

    // 4. ECMA-376 Standard Encryption (version 4.2 AES-128/192/256-ECB + SHA-1) decryption
    auto raw_docx = wdoc.SaveToBytes();
    EXPECT(raw_docx.Succeeded());
    for (std::uint32_t bits : {128U, 192U, 256U}) {
      auto std_enc = internal::EncryptOoxmlPackageStandard(raw_docx.Value(), secret_pw, bits);
      EXPECT(std_enc.Succeeded());
      const auto sp = OfficePackage::Probe(std_enc.Value());
      EXPECT(sp.is_ole2_compound && sp.is_encrypted);
      auto no_pw = OfficeDocument::Open(std_enc.Value());
      EXPECT(!no_pw.Succeeded() && no_pw.Error().code == OfficeErrorCode::EncryptedDocument);
      auto bad_pw = OfficeDocument::Open(std_enc.Value(), ParseOptions{.open = {.password = "wrong"}});
      EXPECT(!bad_pw.Succeeded() && bad_pw.Error().code == OfficeErrorCode::EncryptedDocument);
      auto ok = OfficeDocument::Open(std_enc.Value(), ParseOptions{.open = {.password = secret_pw}});
      EXPECT(ok.Succeeded() && ok->AsWord() != nullptr);
      EXPECT(OfficeExporter::ToPlainText(ok.Value()).find("Top secret clause 42.") != std::string::npos);
    }

    // 5. Controller session password protection auto-encrypts on SaveToBytes
    OfficeController pctrl(OfficeDocument::CreateWord("Session Secret"));
    pctrl.Word().AddParagraph("Protected body line");
    EXPECT(!pctrl.IsPasswordProtected() && pctrl.DocumentPassword().empty());
    pctrl.SetDocumentPassword("Vault#2026");
    EXPECT(pctrl.IsPasswordProtected() && pctrl.DocumentPassword() == "Vault#2026");
    auto ctrl_enc = pctrl.SaveToBytes();
    EXPECT(ctrl_enc.Succeeded());
    EXPECT(OfficePackage::Probe(ctrl_enc.Value()).is_encrypted);
    auto ctrl_open = OfficeDocument::Open(ctrl_enc.Value(), ParseOptions{.open = {.password = "Vault#2026"}});
    EXPECT(ctrl_open.Succeeded() &&
           OfficeExporter::ToPlainText(ctrl_open.Value()).find("Protected body line") != std::string::npos);
    pctrl.SetDocumentPassword({});
    EXPECT(!pctrl.IsPasswordProtected());
    auto ctrl_plain = pctrl.SaveToBytes();
    EXPECT(ctrl_plain.Succeeded() && !OfficePackage::Probe(ctrl_plain.Value()).is_encrypted);
  }
}

void TestSlideLayoutInheritance() {
  const internal::ZipWriteEntry entries[] = {
      {"ppt/presentation.xml", ToBytes(R"(<presentation xmlns:r="r"><sldIdLst><sldId id="256" r:id="s"/></sldIdLst></presentation>)")},
      {"ppt/_rels/presentation.xml.rels", ToBytes(R"(<Relationships>
        <Relationship Id="s" Type="urn:rel/slide" Target="slides/slide1.xml"/>
        <Relationship Id="n" Type="urn:rel/notesMaster" Target="notesMasters/notesMaster1.xml"/>
        <Relationship Id="h" Type="urn:rel/handoutMaster" Target="handoutMasters/handoutMaster1.xml"/>
        <Relationship Id="m" Type="urn:rel/slideMaster" Target="slideMasters/slideMaster1.xml"/></Relationships>)")},
      {"ppt/notesMasters/notesMaster1.xml", ToBytes("<notesMaster/>")},
      {"ppt/handoutMasters/handoutMaster1.xml", ToBytes("<handoutMaster/>")},
      {"ppt/slides/slide1.xml", ToBytes(R"(<sld><cSld><spTree><sp><nvSpPr><nvPr><ph type="title"/></nvPr></nvSpPr>
        <spPr/><txBody><p><r><t>Hello</t></r></p></txBody></sp>
        <graphicFrame><graphic><graphicData><chart xmlns:r="r" r:id="chart"/></graphicData></graphic></graphicFrame>
        </spTree></cSld></sld>)")},
      {"ppt/charts/chart9.xml", ToBytes(R"(<chartSpace><AlternateContent><Choice><style val="107"/></Choice></AlternateContent><chart><plotArea><pie3DChart>
        <ser><val><numLit><pt idx="0"><v>4</v></pt></numLit></val></ser></pie3DChart></plotArea></chart></chartSpace>)")},
      {"ppt/charts/_rels/chart9.xml.rels", ToBytes(R"(<Relationships><Relationship Id="data"
        Type="urn:rel/package" Target="../embeddings/data.xlsx"/></Relationships>)")},
      {"ppt/embeddings/data.xlsx", ToBytes("workbook")},
      {"ppt/slides/_rels/slide1.xml.rels", ToBytes(R"(<Relationships>
        <Relationship Id="chart" Type="urn:rel/chart" Target="../charts/chart9.xml"/>
        <Relationship Id="l" Type="urn:rel/slideLayout" Target="../slideLayouts/slideLayout2.xml"/></Relationships>)")},
      {"ppt/slideLayouts/slideLayout2.xml", ToBytes(R"(<sldLayout><cSld name="Cover"><spTree>
        <sp><nvSpPr><nvPr><ph type="title"/></nvPr></nvSpPr><spPr><xfrm><off x="12700" y="25400"/>
        <ext cx="1270000" cy="254000"/></xfrm></spPr></sp>
        <sp><spPr><solidFill><schemeClr val="accent1"/></solidFill></spPr></sp></spTree></cSld></sldLayout>)")},
      {"ppt/slideLayouts/_rels/slideLayout2.xml.rels", ToBytes(R"(<Relationships>
        <Relationship Id="m" Type="urn:rel/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>)")},
      {"ppt/slideMasters/slideMaster1.xml", ToBytes(R"(<sldMaster><cSld><bg><bgRef><schemeClr val="bg2"/></bgRef></bg></cSld>
        <clrMap bg2="dk1"/><txStyles><titleStyle><lvl1pPr><defRPr sz="2300"><solidFill>
        <schemeClr val="accent1"/></solidFill></defRPr></lvl1pPr></titleStyle></txStyles></sldMaster>)")},
      {"ppt/slideMasters/_rels/slideMaster1.xml.rels", ToBytes(R"(<Relationships>
        <Relationship Id="l" Type="urn:rel/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
        <Relationship Id="t" Type="urn:rel/theme" Target="../theme/theme1.xml"/></Relationships>)")},
      {"ppt/theme/theme1.xml", ToBytes(R"(<theme><clrScheme><accent1><srgbClr val="2266AA"/></accent1></clrScheme></theme>)")},
  };
  auto bytes = internal::BuildZipArchive(entries);
  for (int i = 0; i < 2; ++i) {
    auto opened = OfficeDocument::Open(bytes.Value());
    EXPECT(opened.Succeeded());
    if (!opened.Succeeded()) return;
    const auto& slide = opened->AsPresentation()->slides.front();
    EXPECT(slide.layout_name == "Cover" && slide.inherited_background_rgb == "000000");
    EXPECT(slide.inherited_elements.size() == 1 && slide.inherited_elements.front().fill_rgb == "2266AA");
    EXPECT(slide.elements.size() == 2 && slide.elements.front().width_pt == 100);
    EXPECT(slide.elements.back().chart && slide.elements.back().chart->values == std::vector<double>{4});
    EXPECT(slide.elements.back().chart && slide.elements.back().chart->style_index == 7);
    auto package = OfficePackage::Open(bytes.Value());
    EXPECT(package->ReadPart("ppt/embeddings/data.xlsx").Succeeded());
    EXPECT(package->ReadPart("ppt/notesMasters/notesMaster1.xml").Succeeded());
    EXPECT(package->ReadPart("ppt/handoutMasters/handoutMaster1.xml").Succeeded());
    if (i == 1 && slide.elements.back().chart) {
      opened->AsPresentation()->slides.front().elements.back().chart->values = {7};
    }
    EXPECT(slide.elements.front().text_rgb == "2266AA" && slide.elements.front().font_size_pt == 23);
    bytes = opened->SaveToBytes();
    EXPECT(bytes.Succeeded());
  }
  const auto edited = OfficeDocument::Open(bytes.Value());
  EXPECT(edited.Succeeded() && edited->AsPresentation()->slides.front().elements.back().chart->values.front() == 7);
}

void TestSpreadsheetThemeAndStyles() {
  EXPECT(internal::FormatExcelNumber(25569, 176, R"(yyyy"年"m"月"d"日";@)", false) == "1970年1月1日");
  EXPECT(internal::FormatExcelNumber(25569, 176, R"(yyyy"年"mm"月"dd"日")", false) == "1970年01月01日");
  const internal::ZipWriteEntry entries[] = {
      {"xl/workbook.xml", ToBytes(R"(<workbook xmlns:r="rel"><sheets><sheet name="Data" sheetId="1" r:id="s"/></sheets></workbook>)")},
      {"xl/_rels/workbook.xml.rels", ToBytes(R"(<Relationships>
        <Relationship Id="s" Type="urn:rel/worksheet" Target="worksheets/sheet1.xml"/>
        <Relationship Id="t" Type="urn:rel/theme" Target="theme/theme1.xml"/></Relationships>)")},
      {"xl/theme/theme1.xml", ToBytes(R"(<theme><clrScheme><accent1><srgbClr val="2266AA"/></accent1></clrScheme></theme>)")},
      {"xl/styles.xml", ToBytes(R"(<styleSheet>
        <fonts><font/><font><b/><color theme="4"/></font></fonts>
        <cellStyleXfs><xf/><xf fontId="1"/></cellStyleXfs>
        <cellXfs><xf/><xf xfId="1" applyFont="0" fontId="0"/></cellXfs>
        <dxfs><dxf><font><b/><color indexed="10"/></font></dxf></dxfs></styleSheet>)")},
      {"xl/worksheets/sheet1.xml", ToBytes(R"(<worksheet><cols><col min="2" max="2" style="1"/></cols>
        <sheetData><row r="1"><c r="B1"><v>123</v></c></row></sheetData>
        <conditionalFormatting sqref="B1:B5"><cfRule type="cellIs" operator="greaterThan" dxfId="0">
        <formula>90</formula></cfRule></conditionalFormatting></worksheet>)")},
  };
  auto bytes = internal::BuildZipArchive(entries);
  auto package = OfficePackage::Open(bytes.Value());
  auto reader = package->OpenWorkbookReader();
  auto slice = reader->ReadSheet(0, {.max_rows = 2});
  EXPECT(slice.Succeeded() && slice->CellAt(1, 2) && slice->CellAt(1, 2)->text_rgb == "2266AA");
  EXPECT(slice.Succeeded() && slice->conditional_rules.size() == 1);
  for (int i = 0; i < 3; ++i) {
    auto opened = OfficeDocument::Open(bytes.Value());
    EXPECT(opened.Succeeded());
    if (!opened.Succeeded()) return;
    const auto& sheet = opened->AsWorkbook()->sheets.front();
    const auto* c = sheet.CellAt(1, 2);
    EXPECT(c && c->bold && c->text_rgb == "2266AA");
    EXPECT(sheet.conditional_rules.size() == 1 && sheet.conditional_rules.front().bold &&
           sheet.conditional_rules.front().text_rgb == "FF0000");
    bytes = opened->SaveToBytes();
    EXPECT(bytes.Succeeded());
  }
}

void TestSharedFormulas() {
  const internal::ZipWriteEntry entries[] = {
      {"xl/workbook.xml", ToBytes(R"(<workbook xmlns:r="rel"><sheets><sheet name="Data" sheetId="1" r:id="s"/></sheets></workbook>)")},
      {"xl/_rels/workbook.xml.rels", ToBytes(R"(<Relationships><Relationship Id="s" Type="urn:rel/worksheet" Target="worksheets/sheet1.xml"/></Relationships>)")},
      {"xl/worksheets/sheet1.xml", ToBytes(R"(<worksheet><sheetViews><sheetView showGridLines="0"/></sheetViews>
        <cols><col min="1" max="1" hidden="1"/></cols><sheetData>
        <row r="1"><c r="B1"><f t="shared" ref="B1:C2" si="1">SUM(A1:$A1,A$1,$A$1,'AB1'!A1,"A1",Table1[A1])</f><v>4</v></c></row>
        <row r="2"><c r="C2"><f t="shared" si="1"/><v>6</v></c></row>
        <row r="3"><c r="A3"><v>3</v></c></row>
        </sheetData></worksheet>)")},
  };
  auto zip = internal::BuildZipArchive(entries);
  EXPECT(zip.Succeeded());
  if (!zip.Succeeded()) return;
  const std::string expected = R"(SUM(B2:$A2,B$1,$A$1,'AB1'!B2,"A1",Table1[A1]))";
  auto package = OfficePackage::Open(zip.Value());
  EXPECT(package.Succeeded());
  if (!package.Succeeded()) return;
  auto reader = package->OpenWorkbookReader();
  EXPECT(reader.Succeeded());
  if (!reader.Succeeded()) return;
  auto slice = reader->ReadSheet(0, {.start_row = 2, .max_rows = 1});
  EXPECT(slice.Succeeded() && !slice->show_grid_lines && slice->hidden_cols.size() == 1);
  EXPECT(slice.Succeeded() && slice->CellAt(2, 3) && slice->CellAt(2, 3)->formula == expected);
  for (int pass = 0; pass < 2; ++pass) {
    auto doc = OfficeDocument::Open(zip.Value());
    EXPECT(doc.Succeeded() && !doc->AsWorkbook()->sheets.empty());
    if (!doc.Succeeded() || doc->AsWorkbook()->sheets.empty()) return;
    const auto* c = doc->AsWorkbook()->sheets[0].CellAt(2, 3);
    EXPECT(c && c->formula == expected && c->numeric_value == 6);
    if (pass) break;
    zip = doc->SaveToBytes();
    EXPECT(zip.Succeeded());
    if (!zip.Succeeded()) return;
  }
}

void TestWordRunningFields() {
  const internal::ZipWriteEntry entries[] = {
      {"word/document.xml", ToBytes(R"(<w:document xmlns:w="urn:word" xmlns:r="urn:rel"><w:body>
        <w:p/><w:sectPr><w:footerReference w:type="default" r:id="rf"/>
        <w:pgMar w:header="520" w:footer="403"/></w:sectPr></w:body></w:document>)")},
      {"word/_rels/document.xml.rels", ToBytes(R"(<Relationships>
        <Relationship Id="rf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
        </Relationships>)")},
      {"word/footer1.xml", ToBytes(R"(<w:ftr xmlns:w="urn:word"><w:p>
        <w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/></w:tabs></w:pPr>
        <w:r><w:t>Report</w:t><w:tab/></w:r><w:fldSimple w:instr=" PAGE "/><w:r><w:t>/</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>NUM</w:instrText></w:r>
        <w:r><w:instrText>PAGES</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>999</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p></w:ftr>)")},
  };
  auto bytes = internal::BuildZipArchive(entries);
  EXPECT(bytes.Succeeded());
  if (!bytes.Succeeded()) return;
  for (int pass = 0; pass < 2; ++pass) {
    auto doc = OfficeDocument::Open(bytes.Value());
    EXPECT(doc.Succeeded());
    if (!doc.Succeeded()) return;
    auto& word = *doc->AsWord();
    EXPECT(word.show_page_numbers && word.footer_text == "Report\t/");
    EXPECT(!word.sections.empty() && word.sections[0].header_distance_pt == 26 &&
           word.sections[0].footer_distance_pt == 20.15);
    const auto paragraphs = internal::RunningParagraphs(word, true, HeaderFooterVariant::Default);
    EXPECT(paragraphs.size() == 1 && paragraphs.front().runs.size() == 4);
    if (paragraphs.size() != 1 || paragraphs.front().runs.size() != 4) return;
    const auto& p = paragraphs.front();
    EXPECT(p.tab_stops.size() == 1 && p.tab_stops[0].align == TabAlign::Center);
    EXPECT(p.runs[1].page_field == PageField::Current && p.runs[3].page_field == PageField::Total);
    EXPECT(p.runs[3].font_size_pt == 9 && p.runs[3].text.empty());
    EXPECT(internal::PageFieldText(PageField::Total, 3, 14, word.page_number_format) == "14");
    EXPECT(internal::PageFieldText(PageField::Current, 9, 14, PageNumberFormat::RomanLower) == "ix");
    if (pass) {
      EXPECT(word.different_odd_even && word.even_page_header_text == "Even");
      break;
    }
    word.different_odd_even = true;
    word.even_page_header_text = "Even";
    bytes = doc->SaveToBytes();
    EXPECT(bytes.Succeeded());
    if (!bytes.Succeeded()) return;
  }
}

void TestWordParagraphAndTableGeometry() {
  const internal::ZipWriteEntry entries[] = {
      {"word/styles.xml", ToBytes(R"(<w:styles xmlns:w="urn:word"><w:docDefaults>
        <w:pPrDefault><w:pPr><w:spacing w:line="340" w:lineRule="exact"/></w:pPr></w:pPrDefault>
        </w:docDefaults></w:styles>)")},
      {"word/document.xml", ToBytes(R"(<w:document xmlns:w="urn:word"><w:body>
        <w:p><w:pPr><w:spacing w:after="80"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>
        <w:p><w:pPr><w:spacing w:line="400" w:lineRule="atLeast"/></w:pPr></w:p>
        <w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:p>
        <w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="6400"/><w:tblCellMar>
          <w:start w:w="95"/><w:end w:w="100"/><w:top w:w="80"/></w:tblCellMar></w:tblPr>
          <w:tr><w:trPr><w:trHeight w:hRule="exact" w:val="480"/></w:trPr>
            <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcMar><w:bottom w:w="60"/></w:tcMar></w:tcPr>
              <w:p><w:pPr><w:spacing w:lineRule="exact" w:line="270"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
              <w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:trPr><w:trHeight w:val="360"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
        </w:tbl>
        </w:body></w:document>)")},
  };
  auto bytes = internal::BuildZipArchive(entries);
  EXPECT(bytes.Succeeded());
  if (!bytes.Succeeded()) return;
  for (int pass = 0; pass < 2; ++pass) {
    auto doc = OfficeDocument::Open(bytes.Value());
    EXPECT(doc.Succeeded());
    if (!doc.Succeeded()) return;
    const auto& blocks = doc->AsWord()->blocks;
    EXPECT(!doc->AsWord()->show_page_numbers);
    EXPECT(blocks.size() == 4);
    if (blocks.size() != 4) return;
    const auto exact = blocks[0].paragraph.line_height;
    EXPECT(exact.rule == LineHeightRule::Exact && exact.points == 17);
    const auto minimum = blocks[1].paragraph.line_height;
    EXPECT(minimum.rule == LineHeightRule::AtLeast && minimum.points == 20);
    EXPECT(blocks[2].paragraph.line_height.rule == LineHeightRule::Multiple);
    EXPECT(blocks[2].paragraph.line_spacing == 1.5);
    const auto& table = blocks[3].table;
    EXPECT(table.width_pt == 320 && table.ColCount() == 3);
    EXPECT(table.rows.size() == 2 && table.rows.front().cells.size() == 3);
    if (table.rows.size() != 2 || table.rows.front().cells.size() != 3) return;
    EXPECT(table.rows[0].exact_height && table.rows[0].min_height_pt == 24);
    EXPECT(!table.rows[1].exact_height && table.rows[1].min_height_pt == 18);
    const auto& cells = table.rows[0].cells;
    EXPECT(cells[0].col_span == 2 && cells[1].is_merged_continuation && cells[2].PlainText() == "C");
    EXPECT(cells[0].margins && cells[0].margins->bottom == 3 && cells[0].margins->top == 4);
    EXPECT(cells[0].margins && cells[0].margins->left == 4.75 && cells[0].margins->right == 5);
    EXPECT(cells[0].PlainText() == "A\nB" && cells[0].paragraphs[0].line_height.points == 13.5);
    if (pass) break;
    bytes = doc->SaveToBytes();
    EXPECT(bytes.Succeeded());
    if (!bytes.Succeeded()) return;
  }
}

void TestWordStyleInheritance() {
  const internal::ZipWriteEntry entries[] = {
      {"word/styles.xml", ToBytes(R"(<w:styles xmlns:w="urn:word">
        <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w:rFonts w:eastAsia="Microsoft YaHei"/></w:rPr></w:rPrDefault>
          <w:pPrDefault><w:pPr><w:spacing w:after="120"/></w:pPr></w:pPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/>
          <w:pPr><w:keepNext/><w:spacing w:before="180"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>
        <w:style w:type="paragraph" w:default="1" w:styleId="Base"><w:pPr><w:jc w:val="center"/></w:pPr>
          <w:rPr><w:rFonts w:ascii="Arial"/></w:rPr></w:style>
        <w:style w:type="character" w:styleId="Highlight"><w:basedOn w:val="Highlight"/>
          <w:rPr><w:color w:val="112233"/><w:i/></w:rPr></w:style>
      </w:styles>)")},
      {"word/document.xml", ToBytes(R"(<w:document xmlns:w="urn:word"><w:body>
        <w:p><w:r><w:t>Body</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Child"/><w:spacing w:after="0"/></w:pPr>
          <w:r><w:t>Heading</w:t></w:r>
          <w:r><w:rPr><w:rStyle w:val="Highlight"/><w:b w:val="0"/><w:sz w:val="28"/></w:rPr><w:t>Text</w:t></w:r>
        </w:p></w:body></w:document>)")},
  };
  auto bytes = internal::BuildZipArchive(entries);
  EXPECT(bytes.Succeeded());
  if (!bytes.Succeeded()) return;
  auto doc = OfficeDocument::Open(bytes.Value());
  EXPECT(doc.Succeeded());
  if (!doc.Succeeded()) return;
  const auto& blocks = doc->AsWord()->blocks;
  EXPECT(blocks.size() == 2);
  if (blocks.size() != 2) return;
  const auto& body = blocks.front().paragraph;
  EXPECT(body.align == ParagraphAlign::Center && body.space_after_pt == 6);
  EXPECT(body.runs.front().font_size_pt == 11 && body.runs.front().font_family == "Arial");
  const auto& child = blocks.back().paragraph;
  EXPECT(child.keep_with_next && child.space_before_pt == 9 && child.space_after_pt == 0);
  EXPECT(child.align == ParagraphAlign::Center && child.runs.size() == 2);
  EXPECT(child.runs.front().bold && !child.runs.back().bold && child.runs.back().italic);
  EXPECT(child.runs.back().east_asia_font == "Microsoft YaHei" && child.runs.back().font_family == "Arial");
  EXPECT(child.runs.back().font_size_pt == 14 && child.runs.back().color_rgb == "112233");
}

void TestDocxRoundTripStreamingAndWpsQuirks() {
  std::cout << "Running TestDocxRoundTripStreamingAndWpsQuirks...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("架构设计规范");
  doc.Metadata().creator = "Alice";
  doc.AppendParagraph("核心能力", 2);
  doc.AppendParagraph("支持 DOCX / XLSX / PPTX 解析、流式读取与 WPS 视图复刻。", 0);

  OfficeTable tbl;
  OfficeTableRow r0{.is_header_row = true};
  r0.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "模块"}}}}, .is_header = true});
  r0.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "状态"}}}}, .is_header = true});
  tbl.rows.push_back(r0);
  OfficeTableRow r1;
  r1.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Engine"}}}}, .row_span = 2});
  r1.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "OK"}}}}});
  tbl.rows.push_back(r1);
  OfficeTableRow r2;
  r2.cells.push_back(OfficeTableCell{.is_merged_continuation = true});
  r2.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Verified"}}}}});
  tbl.rows.push_back(r2);
  doc.AsWord()->blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = tbl});

  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());

  auto pkg_res = OfficePackage::Open(bytes.Value());
  EXPECT(pkg_res.Succeeded());
  EXPECT(pkg_res->Format() == DocumentFormat::Docx);

  // Streaming WordReader
  auto wr = pkg_res->OpenWordReader();
  EXPECT(wr.Succeeded());
  std::size_t streamed_blocks = 0;
  auto sres = wr->StreamBlocks([&](const DocumentBlock&) {
    ++streamed_blocks;
    return true;
  });
  EXPECT(sres.Succeeded() && streamed_blocks == 4);

  auto parsed = pkg_res->ReadDocument();
  EXPECT(parsed.Succeeded());
  EXPECT(parsed->AsWord()->blocks.size() == 4);
  EXPECT(parsed->AsWord()->blocks[3].table.rows[1].cells[0].row_span == 2);

  // Exporter & Chunker
  const std::string md = OfficeExporter::ToMarkdown(parsed.Value(), {.include_frontmatter = true});
  EXPECT(md.find("# 架构设计规范") != std::string::npos);
  EXPECT(md.find("| 模块 | 状态 |") != std::string::npos);
  const std::string js = OfficeExporter::ToJson(parsed.Value());
  EXPECT(js.find("\"format\": \"docx\"") != std::string::npos);

  DocumentChunker chunker({.max_chars = 400});
  const auto chunks = chunker.Chunk(parsed.Value());
  EXPECT(!chunks.empty());
  EXPECT(!DocumentChunker::ToJson(chunks).empty());

  // WPS Quirks package: backslash ZIP entry + mc:AlternateContent deduplication + Chinese heading
  std::vector<internal::ZipWriteEntry> entries;
  entries.push_back({"[Content_Types].xml", ToBytes(
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
      "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
      "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
      "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
      "</Types>"), true});
  entries.push_back({"_rels/.rels", ToBytes(
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
      "<Relationship Id=\"r1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word\\document.xml\"/>"
      "<Relationship Id=\"r2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>"
      "</Relationships>"), true});
  entries.push_back({"docProps/app.xml", ToBytes(
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">"
      "<Application>WPS 文字</Application></Properties>"), true});
  entries.push_back({"word/document.xml", ToBytes(
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
      "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
      "xmlns:wps=\"http://schemas.wps.cn/wordprocessingShape\" "
      "xmlns:v=\"urn:schemas-microsoft-com:vml\">"
      "<w:body>"
      "<w:p><w:pPr><w:pStyle w:val=\"标题 1\"/></w:pPr><w:r><w:t>WPS 标题</w:t></w:r></w:p>"
      "<w:p><w:r><mc:AlternateContent>"
      "<mc:Choice Requires=\"wps\"><w:drawing><wps:txbx><w:txbxContent><w:p><w:r><w:t>去重文本框</w:t></w:r></w:p></w:txbxContent></wps:txbx></w:drawing></mc:Choice>"
      "<mc:Fallback><w:pict><v:textbox><w:txbxContent><w:p><w:r><w:t>去重文本框</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict></mc:Fallback>"
      "</mc:AlternateContent></w:r></w:p>"
      "</w:body></w:document>"), true});
  auto wps_zip = internal::BuildZipArchive(entries);
  EXPECT(wps_zip.Succeeded());
  // Simulate legacy WPS ZIP entry name using Windows backslash ("word\\document.xml") in headers
  {
    auto& z = wps_zip.Value();
    const std::string_view needle = "word/document.xml";
    for (std::size_t i = 0; i + needle.size() <= z.size(); ++i) {
      if (std::memcmp(z.data() + i, needle.data(), needle.size()) == 0) {
        z[i + 4] = std::byte{'\\'};
      }
    }
  }
  auto wps_doc = OfficeDocument::Open(wps_zip.Value());
  EXPECT(wps_doc.Succeeded());
  EXPECT(wps_doc->Producer().producer == DocumentProducer::WpsOffice);
  EXPECT(wps_doc->AsWord()->blocks[0].paragraph.heading_level == 1);
  const std::string plain = OfficeExporter::ToPlainText(wps_doc.Value());
  const std::size_t p1 = plain.find("去重文本框");
  EXPECT(p1 != std::string::npos && plain.find("去重文本框", p1 + 1) == std::string::npos);
}

void TestDocumentPartFallbackWithProperties() {
  // The officeDocument namespace also appears in property relationships.
  const internal::ZipWriteEntry entries[] = {
      {"_rels/.rels", ToBytes(
          R"(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">)"
          R"(<Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>)"
          R"(</Relationships>)")},
      {"docProps/app.xml", ToBytes("<Properties/>")},
      {"word/document.xml", ToBytes(
          R"(<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>)")},
  };
  auto bytes = internal::BuildZipArchive(entries);
  EXPECT(bytes.Succeeded());
  if (bytes.Succeeded()) EXPECT(OfficeDocument::Open(bytes.Value()).Succeeded());
}

void TestHugeXlsxStreamingAndFormulaEval() {
  std::cout << "Running TestHugeXlsxStreamingAndFormulaEval...\n";
  // Build a 5,000-row XLSX workbook and test streaming row reader, streaming CSV, and streaming LLM chunks!
  OfficeDocument doc = OfficeDocument::CreateWorkbook("HugeTest");
  auto& ws = doc.AsWorkbook()->sheets[0];
  ws.name = "BigData";
  ws.rows.reserve(5001);
  ws.rows.push_back(SheetRow{
      .row_index = 1,
      .cells = {
          OfficeCell{.row = 1, .col = 1, .ref = "A1", .type = CellValueType::String, .raw_value = "ID", .formatted_value = "ID"},
          OfficeCell{.row = 1, .col = 2, .ref = "B1", .type = CellValueType::String, .raw_value = "Amount", .formatted_value = "Amount"},
      }});
  for (std::uint32_t r = 2; r <= 5001; ++r) {
    ws.rows.push_back(SheetRow{
        .row_index = r,
        .cells = {
            OfficeCell{.row = r, .col = 1, .ref = CellAddress::Format(r, 1), .type = CellValueType::String,
                       .raw_value = "ROW-" + std::to_string(r), .formatted_value = "ROW-" + std::to_string(r)},
            OfficeCell{.row = r, .col = 2, .ref = CellAddress::Format(r, 2), .type = CellValueType::Number,
                       .raw_value = std::to_string(r), .formatted_value = std::to_string(r),
                       .numeric_value = static_cast<double>(r)},
        }});
  }
  ws.max_row = 5001;
  ws.max_col = 2;

  const auto tmp = std::filesystem::temp_directory_path() / "lib_office_huge_5000.xlsx";
  const auto tmp_u8 = tmp.u8string();
  const File file(std::string_view(reinterpret_cast<const char*>(tmp_u8.data()), tmp_u8.size()));
  EXPECT(doc.Save(file).Succeeded());

  // Open via file-backed OfficePackage (zero full-file RAM copy!)
  auto pkg_res = OfficePackage::Open(file);
  EXPECT(pkg_res.Succeeded());
  auto wb_reader = pkg_res->OpenWorkbookReader();
  EXPECT(wb_reader.Succeeded());
  EXPECT(wb_reader->Sheets().size() == 1);

  // Constant-memory streaming over all 5,001 rows
  std::size_t count = 0;
  double sum_col_b = 0.0;
  auto sres = wb_reader->StreamRows(0, [&](const SheetRow& row) {
    ++count;
    if (row.row_index >= 2 && row.cells.size() >= 2 && row.cells[1].numeric_value) {
      sum_col_b += *row.cells[1].numeric_value;
    }
    return true;
  });
  EXPECT(sres.Succeeded());
  EXPECT(count == 5001);
  // Sum of integers 2..5001 = 5000 * (2 + 5001) / 2 = 12,507,500
  EXPECT(std::fabs(sum_col_b - 12507500.0) < 1e-6);

  // Bounded slice read (rows 100..119)
  auto slice = wb_reader->ReadSheet(0, SheetReadOptions{.start_row = 100, .max_rows = 20});
  EXPECT(slice.Succeeded());
  EXPECT(slice->rows.size() == 20);
  EXPECT(slice->rows.front().row_index == 100);
  EXPECT(slice->rows.back().row_index == 119);

  // Streaming LLM chunks from OfficePackage (with early stop!)
  DocumentChunker chunker({.max_chars = 1500, .repeat_table_headers = true});
  std::size_t streamed_chunks = 0;
  auto cres = chunker.StreamChunks(pkg_res.Value(), [&](DocumentChunk ch) {
    ++streamed_chunks;
    EXPECT(ch.markdown.find("| ID | Amount |") != std::string::npos);
    return streamed_chunks < 5; // Stop early after 5 chunks!
  });
  EXPECT(cres.Succeeded() && streamed_chunks == 5);

  // Cleanup temp file
  pkg_res = OfficeResult<OfficePackage>::Failure({OfficeErrorCode::InvalidArgument, "", {}, std::nullopt});
  std::error_code ec;
  std::filesystem::remove(tmp, ec);

  // Interactive formula evaluator + Controller Undo/Redo
  OfficeDocument calc = OfficeDocument::CreateWorkbook("Calc");
  OfficeController ctrl(std::move(calc));
  ctrl.Spreadsheet().EditCell(1, 1, "Item");
  ctrl.Spreadsheet().EditCell(1, 2, "Price");
  ctrl.Spreadsheet().EditCell(2, 1, "A");
  ctrl.Spreadsheet().EditCell(2, 2, "100");
  ctrl.Spreadsheet().EditCell(3, 1, "B");
  ctrl.Spreadsheet().EditCell(3, 2, "250");
  ctrl.Spreadsheet().EditCell(4, 1, "Total");
  ctrl.Spreadsheet().SelectCell(4, 2);
  ctrl.Spreadsheet().CommitFormulaBar("=SUM(B2:B3)*1.1");
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellByRef("B4")->numeric_value.has_value());
  EXPECT(std::fabs(*ctrl.Document()->AsWorkbook()->sheets[0].CellByRef("B4")->numeric_value - 385.0) < 1e-6);

  // Live edit B2 -> B4 auto-recalculates!
  ctrl.Spreadsheet().EditCell(2, 2, "200");
  EXPECT(std::fabs(*ctrl.Document()->AsWorkbook()->sheets[0].CellByRef("B4")->numeric_value - 495.0) < 1e-6);

  // Undo restores 385.0, Redo restores 495.0!
  EXPECT(ctrl.CanUndo() && ctrl.Undo());
  EXPECT(std::fabs(*ctrl.Document()->AsWorkbook()->sheets[0].CellByRef("B4")->numeric_value - 385.0) < 1e-6);
  EXPECT(ctrl.CanRedo() && ctrl.Redo());
  EXPECT(std::fabs(*ctrl.Document()->AsWorkbook()->sheets[0].CellByRef("B4")->numeric_value - 495.0) < 1e-6);
}

void TestPptxLazyReaderAndController() {
  std::cout << "Running TestPptxLazyReaderAndController...\n";
  OfficeDocument deck = OfficeDocument::CreatePresentation("Intro");
  deck.SetSlideNotes(0, "Speaker note 1");
  deck.AddSlide("Agenda", "Point A\nPoint B");
  deck.AddSlide("Summary", "Thank you");

  auto bytes = deck.SaveToBytes();
  EXPECT(bytes.Succeeded());

  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  auto reader = pkg->OpenPresentationReader();
  EXPECT(reader.Succeeded());
  EXPECT(reader->SlideCount() == 3);

  auto s2 = reader->ReadSlide(1);
  EXPECT(s2.Succeeded() && s2->title == "Agenda");

  // Controller slide operations + Search
  OfficeController ctrl(pkg->ReadDocument().Value());
  ctrl.SetSearchQuery("Agenda");
  EXPECT(ctrl.SearchMatches().size() == 1);
  EXPECT(ctrl.Presentation().ActiveSlideIndex() == 1);

  ctrl.Presentation().EditActiveSlideTitle("Updated Agenda");
  EXPECT(ctrl.Document()->AsPresentation()->slides[1].title == "Updated Agenda");
  EXPECT(ctrl.Presentation().MoveActiveSlide(-1));
  EXPECT(ctrl.Presentation().ActiveSlideIndex() == 0);
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].title == "Updated Agenda");
}

} // namespace

void TestInteractiveEditingAndFormatting() {
  std::cout << "Running TestInteractiveEditingAndFormatting...\n";
  // Word editing, formatting, table editing, track changes recording, replace
  {
    OfficeController ctrl(OfficeDocument::CreateWord("Spec Title"));
    ctrl.Word().InsertParagraphAfter(0, "Alpha beta alpha");
    EXPECT(ctrl.Word().SelectedBlockIndex() == 1);
    ctrl.Word().SetFontFamily("Georgia");
    ctrl.Word().SetHighlight("FFF59D");
    ctrl.Word().ToggleSuperscript();
    ctrl.Word().AdjustIndent(24.0);
    ctrl.Word().SetLineSpacing(1.5);
    const auto& p = ctrl.Document()->AsWord()->blocks[1].paragraph;
    EXPECT(p.runs.front().font_family == "Georgia");
    EXPECT(p.runs.front().highlight == "FFF59D");
    EXPECT(p.runs.front().superscript);
    EXPECT(p.indent_left_pt > 0.0);
    EXPECT(p.line_spacing >= 1.49);

    const std::size_t replaced = ctrl.ReplaceAll("alpha", "gamma");
    EXPECT(replaced == 2);
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.PlainText() == "gamma beta gamma");

    ctrl.Word().SetTrackChangesRecording(true);
    ctrl.Word().EditParagraphText(1, "gamma updated");
    EXPECT(!ctrl.Document()->AsWord()->tracked_changes.empty());
    ctrl.Word().SetTrackChangesRecording(false);

    const std::size_t tbl_idx = ctrl.Word().InsertTable(2, 2).value();
    ctrl.Word().EditTableCellText(tbl_idx, 1, 1, "Cell-2-2");
    EXPECT(ctrl.Document()->AsWord()->blocks[tbl_idx].table.rows[1].cells[1].PlainText() == "Cell-2-2");

    ctrl.Word().SetPageMargins(36.0, 36.0);
    ctrl.Word().SetPageSize(612.0, 792.0);
    ctrl.Word().TogglePageOrientation();
    EXPECT(ctrl.Document()->AsWord()->sections.front().landscape);
    ctrl.Word().SetWatermark("CONFIDENTIAL");
    ctrl.Word().SetPageColor("FFFDF5");
    ctrl.Word().SetHeaderFooter("Spec Header", "Internal Footer", true);
    EXPECT(ctrl.Document()->AsWord()->watermark_text == "CONFIDENTIAL");
    EXPECT(ctrl.Document()->AsWord()->page_color_rgb == "FFFDF5");
    EXPECT(ctrl.Document()->AsWord()->header_text == "Spec Header");

    ctrl.Word().SelectBlock(1);
    ctrl.Word().SetFontSize(18.0);
    ctrl.Word().SetShading("E0F0FF");
    EXPECT(ctrl.CopyFormatFromSelection());
    EXPECT(ctrl.HasCopiedFormat());
    ctrl.Word().SelectBlock(0);
    EXPECT(ctrl.ApplyCopiedFormatToSelection());
    EXPECT(ctrl.Document()->AsWord()->blocks[0].paragraph.shading_rgb == "E0F0FF");
    ctrl.Word().SetQuoteStyle();
    EXPECT(ctrl.Document()->AsWord()->blocks[0].paragraph.style_id == "Quote");
    ctrl.Word().SetCodeStyle();
    EXPECT(ctrl.Document()->AsWord()->blocks[0].paragraph.style_id == "Code");
    ctrl.Word().ToggleChecklist();
    EXPECT(ctrl.Document()->AsWord()->blocks[0].paragraph.list.has_value());

    ctrl.Word().SelectBlock(1);
    ctrl.Word().EditParagraphText(1, "hello office world");
    EXPECT(ctrl.Word().TransformCase(TextCase::Upper));
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.PlainText() == "HELLO OFFICE WORLD");
    EXPECT(ctrl.Word().TransformCase(TextCase::Lower));
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.PlainText() == "hello office world");
    EXPECT(ctrl.Word().TransformCase(TextCase::Title));
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.PlainText() == "Hello Office World");

    // True run-level UTF-16 selection formatting, split, merge, and formatting-preserving delta edits
    ctrl.Word().SetSelection(1, 6, 12); // "Office"
    EXPECT(ctrl.Word().ToggleBold());
    EXPECT(ctrl.Word().SetColor("D32F2F"));
    EXPECT(ctrl.Word().ActiveRunStyle().bold);
    EXPECT(ctrl.Word().ActiveRunStyle().color_rgb == "D32F2F");
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.runs.size() >= 3);
    EXPECT(ctrl.CopySelectionText() == "Office");
    // Delta edit outside the bold run keeps the bold red run intact
    EXPECT(ctrl.Word().EditParagraphText(1, "Hello Office World!"));
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.runs.size() >= 3);
    const std::size_t split_idx = ctrl.Word().SplitParagraphAt(1, 6).value();
    EXPECT(split_idx == 2);
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.PlainText() == "Hello ");
    EXPECT(ctrl.Document()->AsWord()->blocks[2].paragraph.PlainText() == "Office World!");
    auto merged = ctrl.Word().MergeParagraphWithPrevious(2);
    EXPECT(merged.has_value() && *merged == 6);
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.PlainText() == "Hello Office World!");

    // Cross-paragraph range selection, formatting, copy, and replacement
    const std::size_t p2 = ctrl.Word().InsertParagraphAfter(1, "Second line text").value();
    EXPECT(p2 == 2);
    ctrl.Word().SetRangeSelection({1, 6}, {2, 6}); // "Office World!\nSecond"
    EXPECT(ctrl.Word().Selection().HasRange());
    EXPECT(ctrl.CopySelectionText() == "Office World!\nSecond");
    EXPECT(ctrl.Word().ToggleItalic());
    EXPECT(ctrl.Word().ReplaceSelection("Unified"));
    EXPECT(ctrl.Document()->AsWord()->blocks[1].paragraph.PlainText() == "Hello Unified line text");
    EXPECT(ctrl.Word().PageCount() >= 1 && ctrl.Word().ActivePage() >= 1);

    // Lib-Print PrintableDocument pagination smoke test
    auto printable = ctrl.BuildPrintableDocument();
    EXPECT(static_cast<bool>(printable.paginate));
    auto pages = printable.paginate(huxerui::print::PageGeometry{
        .paper_size = {595.3F, 841.9F},
        .printable_area = {54.0F, 54.0F, 487.3F, 733.9F},
        .orientation = huxerui::print::Orientation::Portrait,
    });
    EXPECT(pages.Succeeded() && !pages->empty());
    auto popts = ctrl.DefaultPrintOptions();
    EXPECT(!popts.title.empty());

    // Linked multi-tab session isolation
    OfficeController sibling = ctrl.CreateSession();
    sibling.Load(OfficeDocument::CreateWord("Tab 2"), "Tab2.docx");
    EXPECT(sibling.DisplayName() == "Tab2.docx");
    EXPECT(ctrl.DisplayName() != "Tab2.docx");

    ctrl.Word().SelectTableCell(tbl_idx, 1, 1);
    EXPECT(ctrl.Word().SelectedBlockIndex() == tbl_idx);
    EXPECT(ctrl.Word().SelectedTableCell().first == 1 && ctrl.Word().SelectedTableCell().second == 1);
    EXPECT(ctrl.Word().ToggleTableBorders(tbl_idx));
    EXPECT(!ctrl.Document()->AsWord()->blocks[tbl_idx].table.show_borders);
    EXPECT(ctrl.Word().ToggleTableBorders(tbl_idx));
    EXPECT(ctrl.Document()->AsWord()->blocks[tbl_idx].table.show_borders);

    EXPECT(ctrl.Word().InsertTableRow(tbl_idx, 0, true));
    EXPECT(ctrl.Document()->AsWord()->blocks[tbl_idx].table.RowCount() == 3);
    EXPECT(ctrl.Word().InsertTableColumn(tbl_idx, 0, true));
    EXPECT(ctrl.Document()->AsWord()->blocks[tbl_idx].table.ColCount() == 3);
    EXPECT(ctrl.Word().SetTableCellFill(tbl_idx, 1, 1, "DCF4E5"));
    EXPECT(ctrl.Word().ToggleTableHeaderRow(tbl_idx));
    EXPECT(ctrl.Word().ToggleTableBandedRows(tbl_idx));
    EXPECT(ctrl.Word().DeleteTableColumn(tbl_idx, 2));
    EXPECT(ctrl.Word().DeleteTableRow(tbl_idx, 2));

    const std::size_t img_blk = ctrl.Word().InsertImage({std::byte{0x89}, std::byte{0x50}}, "chart.png", "Figure 1").value();
    EXPECT(ctrl.Document()->AsWord()->blocks[img_blk].kind == BlockKind::Image);
    EXPECT(ctrl.Word().ResizeImageBlock(img_blk, 65.0));
    const std::size_t vid_blk = ctrl.Word().InsertVideo("Demo.mp4", "media/demo.mp4", "01:45").value();
    EXPECT(ctrl.Document()->AsWord()->blocks[vid_blk].kind == BlockKind::Video);
    const std::size_t ch_blk = ctrl.Word().InsertChart(ChartKind::Bar, "Sales", {"Q1", "Q2"}, {10.0, 20.0}).value();
    EXPECT(ctrl.Document()->AsWord()->blocks[ch_blk].kind == BlockKind::Chart);
    EXPECT(ctrl.Word().SetChartKind(ch_blk, ChartKind::Pie));
    EXPECT(ctrl.Document()->AsWord()->blocks[ch_blk].chart.kind == ChartKind::Pie);
    const std::size_t lnk_blk = ctrl.Word().InsertHyperlink("Docs", "https://huxerui.org").value();
    EXPECT(ctrl.Document()->AsWord()->blocks[lnk_blk].kind == BlockKind::Paragraph);
    const std::size_t hr_blk = ctrl.Word().InsertHorizontalRule().value();
    EXPECT(ctrl.Document()->AsWord()->blocks[hr_blk].kind == BlockKind::HorizontalRule);

    ctrl.Word().AddComment("Reviewer", "Looks good!");
    EXPECT(ctrl.Document()->AsWord()->comments.size() == 1);
  }

  // Excel formatting, sorting, row/col editing, number format, freeze, charts, dedup
  {
    OfficeController ctrl(OfficeDocument::CreateWorkbook("Budget"));
    ctrl.Spreadsheet().SelectCell(1, 1);
    ctrl.Spreadsheet().CommitFormulaBar("Item");
    ctrl.Spreadsheet().SelectCell(1, 2);
    ctrl.Spreadsheet().CommitFormulaBar("Cost");
    ctrl.Spreadsheet().SelectCell(2, 1);
    ctrl.Spreadsheet().CommitFormulaBar("Zebra");
    ctrl.Spreadsheet().SelectCell(2, 2);
    ctrl.Spreadsheet().CommitFormulaBar("250");
    ctrl.Spreadsheet().SelectCell(3, 1);
    ctrl.Spreadsheet().CommitFormulaBar("Apple");
    ctrl.Spreadsheet().SelectCell(3, 2);
    ctrl.Spreadsheet().CommitFormulaBar("100");

    ctrl.Spreadsheet().SelectCell(2, 2);
    ctrl.Spreadsheet().ToggleActiveCellBold();
    ctrl.Spreadsheet().ToggleActiveCellUnderline();
    ctrl.Spreadsheet().SetActiveCellFontFamily("Consolas");
    ctrl.Spreadsheet().SetActiveCellFontSize(14.0);
    ctrl.Spreadsheet().SetActiveCellFillColor("DCF4E5");
    ctrl.Spreadsheet().FormatNumber(NumberFormatPreset::Cny);
    const auto* c22 = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 2);
    EXPECT(c22 != nullptr);
    if (c22) {
      EXPECT(c22->bold);
      EXPECT(c22->underline);
      EXPECT(c22->font_family == "Consolas");
      EXPECT(c22->fill_rgb == "DCF4E5");
      EXPECT(c22->formatted_value.find("250.00") != std::string::npos);
    }

    ctrl.Spreadsheet().SelectCell(2, 2);
    ctrl.Spreadsheet().ToggleActiveCellWrapText();
    ctrl.Spreadsheet().ApplyStyle(CellStylePreset::Good);
    const auto* styled = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 2);
    EXPECT(styled != nullptr && styled->wrap_text && styled->fill_rgb == "C6EFCE");
    ctrl.Spreadsheet().ApplyStyle(CellStylePreset::Normal);
    const auto* reset_cell = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 2);
    EXPECT(reset_cell != nullptr && reset_cell->fill_rgb.empty());

    ctrl.Spreadsheet().SetShowFormulas(true);
    EXPECT(ctrl.Spreadsheet().ShowFormulas());
    ctrl.Spreadsheet().SetShowFormulas(false);

    EXPECT(ctrl.Spreadsheet().InsertChartFromSelection(ChartKind::Bar));
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].charts.size() == 1);
    EXPECT(ctrl.Spreadsheet().SetSheetChartKind(0, ChartKind::Line));
    EXPECT(ctrl.Spreadsheet().RemoveSheetChart(0));

    ctrl.Spreadsheet().SelectCell(2, 1);
    ctrl.Spreadsheet().SortActiveSheetByColumn(true);
    const auto* sorted_first = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1);
    EXPECT(sorted_first != nullptr && sorted_first->DisplayText() == "Apple");

    ctrl.Spreadsheet().SelectCell(4, 2);
    ctrl.Spreadsheet().InsertFunctionAtActiveCell("SUM");
    const auto* sum_cell = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(4, 2);
    EXPECT(sum_cell != nullptr);
    if (sum_cell) {
      EXPECT(sum_cell->DisplayText() == "350");
    }

    ctrl.Spreadsheet().ToggleFreezeTopRow();
    EXPECT(ctrl.Spreadsheet().IsTopRowFrozen());
    ctrl.Spreadsheet().SelectCell(2, 1);
    ctrl.Spreadsheet().InsertColumnAtSelection();
    const auto* shifted = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 2);
    EXPECT(shifted != nullptr && shifted->DisplayText() == "Apple");
    EXPECT(ctrl.Spreadsheet().DeleteColumnAtSelection());
    ctrl.Spreadsheet().DeleteRowAtSelection();
    const auto* after_del = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1);
    EXPECT(after_del != nullptr && after_del->DisplayText() == "Zebra");

    ctrl.Spreadsheet().DuplicateActiveSheet();
    EXPECT(ctrl.Document()->AsWorkbook()->sheets.size() == 2);
    EXPECT(ctrl.Spreadsheet().DeleteActiveSheet());
    EXPECT(ctrl.Document()->AsWorkbook()->sheets.size() == 1);
  }

  // Presentation editing, duplicate, layout, objects, media, charts, transitions, sorter, slideshow
  {
    OfficeController ctrl(OfficeDocument::CreatePresentation("Launch"));
    ctrl.Presentation().DuplicateActiveSlide();
    EXPECT(ctrl.Document()->AsPresentation()->slides.size() == 2);
    ctrl.Presentation().SetLayout(SlideLayout::TwoColumn);
    EXPECT(ctrl.Document()->AsPresentation()->slides[1].layout_name == "Two Column");
    ctrl.Presentation().AddTextBox("Callout note");
    ctrl.Presentation().AddTable(2, 2);
    const std::size_t tbl_el = ctrl.Document()->AsPresentation()->slides[1].elements.size() - 1;
    ctrl.Presentation().EditActiveTableCell(tbl_el, 0, 1, "Q4");
    EXPECT(ctrl.Document()->AsPresentation()->slides[1].elements[tbl_el].table->rows[0].cells[1].PlainText() ==
           "Q4");
    EXPECT(ctrl.Presentation().InsertTableRow(tbl_el, 0, true));
    EXPECT(ctrl.Presentation().InsertTableColumn(tbl_el, 0, true));
    EXPECT(ctrl.Presentation().DeleteTableRow(tbl_el, 2));
    EXPECT(ctrl.Presentation().DeleteTableColumn(tbl_el, 2));
    EXPECT(ctrl.Presentation().AddImage({std::byte{0x89}, std::byte{0x50}}, "slide.png", "Diagram"));
    EXPECT(ctrl.Presentation().AddVideo("Promo.mp4", "promo.mp4", "02:00"));
    EXPECT(ctrl.Presentation().AddChart(ChartKind::Bar, "Growth"));
    const std::size_t ch_el = ctrl.Document()->AsPresentation()->slides[1].elements.size() - 1;
    EXPECT(ctrl.Presentation().SetChartKind(ch_el, ChartKind::Pie));
    EXPECT(ctrl.Presentation().RemoveElement(ch_el));
    EXPECT(ctrl.Presentation().SetTransition(SlideTransitionEffect::Fade));
    EXPECT(ctrl.Presentation().SetActiveSlideBackground("F8FAFC"));
    EXPECT(ctrl.Presentation().SetAspectRatio(false));
    EXPECT(ctrl.Document()->AsPresentation()->slide_width_pt < 800.0);
    ctrl.Presentation().SetSlideSorterMode(true);
    EXPECT(ctrl.Presentation().SlideSorterMode());
    ctrl.Presentation().SetSlideSorterMode(false);
    ctrl.Presentation().SetTheme(SlideTheme::Midnight);
    EXPECT(ctrl.Presentation().Theme() == SlideTheme::Midnight);
    ctrl.Presentation().SetPresenting(true);
    EXPECT(ctrl.Presentation().IsPresenting());
    ctrl.Presentation().SetPresenting(false);
    EXPECT(!ctrl.Presentation().IsPresenting());
  }

  // Word cross-table continuous range selection: copy + formatting across paragraph -> table -> paragraph
  {
    OfficeController ctrl(OfficeDocument::CreateWord("Cross Table"));
    const std::size_t p_top = ctrl.Word().AddParagraph("Top intro").value();
    const std::size_t tbl_idx = ctrl.Word().InsertTable(2, 2).value();
    ctrl.Word().EditTableCellText(tbl_idx, 0, 0, "ColA");
    ctrl.Word().EditTableCellText(tbl_idx, 0, 1, "ColB");
    ctrl.Word().EditTableCellText(tbl_idx, 1, 0, "Val1");
    ctrl.Word().EditTableCellText(tbl_idx, 1, 1, "Val2");
    const std::size_t p_bot = ctrl.Word().AddParagraph("Bottom outro").value();

    ctrl.Word().SetRangeSelection({p_top, 4}, {p_bot, 6});
    const std::string copied = ctrl.CopySelectionText();
    EXPECT(copied.find("intro") != std::string::npos);
    EXPECT(copied.find("ColA\tColB") != std::string::npos);
    EXPECT(copied.find("Val1\tVal2") != std::string::npos);
    EXPECT(copied.find("Bottom") != std::string::npos);

    EXPECT(ctrl.Word().ToggleBold());
    const auto& tbl = ctrl.Document()->AsWord()->blocks[tbl_idx].table;
    EXPECT(!tbl.rows[1].cells[0].paragraphs.empty());
    EXPECT(!tbl.rows[1].cells[0].paragraphs[0].runs.empty());
    EXPECT(tbl.rows[1].cells[0].paragraphs[0].runs[0].bold);
  }

  // Word table cell sub-range rich formatting, style-preserving edit, and multi-paragraph cells
  {
    OfficeController ctrl(OfficeDocument::CreateWord("Rich Table Cell"));
    const std::size_t tbl_idx = ctrl.Word().InsertTable(2, 2).value();
    ctrl.Word().EditTableCellText(tbl_idx, 1, 0, "Hello Rich Table");
    ctrl.Word().EditTableCellText(tbl_idx, 1, 1, "Other Cell");

    // Select only "Rich" [6, 10) inside cell (1, 0) and apply bold + yellow highlight
    ctrl.Word().SetTableCellSelection(tbl_idx, {1, 0, 6}, {1, 0, 10});
    EXPECT(ctrl.CopySelectionText() == "Rich");
    EXPECT(ctrl.Word().ToggleBold());
    EXPECT(ctrl.Word().SetHighlight("FFF59D"));

    const auto& c10 = ctrl.Document()->AsWord()->blocks[tbl_idx].table.rows[1].cells[0];
    EXPECT(c10.paragraphs.size() == 1);
    EXPECT(c10.paragraphs[0].runs.size() == 3);
    EXPECT(c10.paragraphs[0].runs[0].text == "Hello ");
    EXPECT(!c10.paragraphs[0].runs[0].bold);
    EXPECT(c10.paragraphs[0].runs[1].text == "Rich");
    EXPECT(c10.paragraphs[0].runs[1].bold);
    EXPECT(c10.paragraphs[0].runs[1].highlight == "FFF59D");
    EXPECT(c10.paragraphs[0].runs[2].text == " Table");
    EXPECT(!c10.paragraphs[0].runs[2].bold);

    // Adjacent cell (1, 1) must remain untouched!
    const auto& c11 = ctrl.Document()->AsWord()->blocks[tbl_idx].table.rows[1].cells[1];
    EXPECT(!c11.paragraphs[0].runs[0].bold);
    EXPECT(c11.paragraphs[0].runs[0].highlight.empty());

    // ActiveWordRunStyle inside cell (1, 0) at offset 7 must report bold + highlight!
    ctrl.Word().SetTableCellSelection(tbl_idx, {1, 0, 7}, {1, 0, 7});
    const OfficeRun sampled = ctrl.Word().ActiveRunStyle();
    EXPECT(sampled.bold);
    EXPECT(sampled.highlight == "FFF59D");

    // Style-preserving edit + multi-paragraph split inside table cell
    EXPECT(ctrl.Word().ReplaceTableCellRange(tbl_idx, 1, 0, 10, 10, "\nSecond"));
    const auto& c10_after = ctrl.Document()->AsWord()->blocks[tbl_idx].table.rows[1].cells[0];
    EXPECT(c10_after.paragraphs.size() == 2);
    EXPECT(c10_after.paragraphs[0].PlainText() == "Hello Rich");
    EXPECT(c10_after.paragraphs[1].PlainText() == "Second Table");
    EXPECT(c10_after.paragraphs[0].runs[1].bold);
    EXPECT(c10_after.paragraphs[0].runs[1].highlight == "FFF59D");

    // Table merge, split, column/row resize, vertical align, and border presets
    const std::size_t m_tbl = ctrl.Word().InsertTable(3, 3).value();
    ctrl.Word().EditTableCellText(m_tbl, 1, 0, "A1");
    ctrl.Word().EditTableCellText(m_tbl, 1, 1, "B1");
    ctrl.Word().EditTableCellText(m_tbl, 2, 0, "A2");
    ctrl.Word().SetTableCellSelection(m_tbl, {1, 0, 0}, {2, 1, 0});
    EXPECT(ctrl.Word().MergeSelectedTableCells(m_tbl));
    const auto& mt = ctrl.Document()->AsWord()->blocks[m_tbl].table;
    EXPECT(mt.rows[1].cells[0].row_span == 2);
    EXPECT(mt.rows[1].cells[0].col_span == 2);
    EXPECT(mt.rows[1].cells[1].is_merged_continuation);
    EXPECT(mt.rows[2].cells[0].is_merged_continuation);
    EXPECT(mt.rows[1].cells[0].PlainText().find("A1") != std::string::npos);
    EXPECT(mt.rows[1].cells[0].PlainText().find("B1") != std::string::npos);
    EXPECT(mt.rows[1].cells[0].PlainText().find("A2") != std::string::npos);

    EXPECT(ctrl.Word().SplitTableCell(m_tbl, 1, 0));
    const auto& mt_split = ctrl.Document()->AsWord()->blocks[m_tbl].table;
    EXPECT(mt_split.rows[1].cells[0].row_span == 1);
    EXPECT(mt_split.rows[1].cells[0].col_span == 1);
    EXPECT(!mt_split.rows[1].cells[1].is_merged_continuation);

    EXPECT(ctrl.Word().ResizeTableColumn(m_tbl, 0, 200.0));
    EXPECT(ctrl.Document()->AsWord()->blocks[m_tbl].table.col_widths_pt.size() == 3);
    EXPECT(std::fabs(ctrl.Document()->AsWord()->blocks[m_tbl].table.col_widths_pt[0] - 200.0) < 0.1);
    EXPECT(ctrl.Word().ResizeTableRow(m_tbl, 1, 64.0));
    EXPECT(std::fabs(ctrl.Document()->AsWord()->blocks[m_tbl].table.rows[1].min_height_pt - 64.0) < 0.1);
    EXPECT(ctrl.Word().SetTableCellVerticalAlign(m_tbl, 1, 0, TableVerticalAlign::Center));
    EXPECT(ctrl.Document()->AsWord()->blocks[m_tbl].table.rows[1].cells[0].vertical_align == TableVerticalAlign::Center);
    EXPECT(ctrl.Word().SetTableBorderPreset(m_tbl, TableBorderPreset::ThreeLine));
    EXPECT(ctrl.Document()->AsWord()->blocks[m_tbl].table.border_preset == TableBorderPreset::ThreeLine);

    // Pending typing style at collapsed caret + rich-text clipboard copy/paste
    const std::size_t p_pending = ctrl.Word().AddParagraph("Hello ").value();
    ctrl.Word().SetTypingCaretMode(true);
    ctrl.Word().SetSelection(p_pending, 6, 6);
    EXPECT(ctrl.Word().ToggleBold());
    EXPECT(ctrl.Word().SetHighlight("FFF59D"));
    EXPECT(ctrl.Word().PendingTypingStyle().has_value());
    EXPECT(ctrl.Word().ActiveRunStyle().bold);
    EXPECT(!ctrl.Document()->AsWord()->blocks[p_pending].paragraph.runs[0].bold); // Existing text untouched!
    EXPECT(ctrl.Word().ReplaceSelection("Bolded"));
    const auto& pp = ctrl.Document()->AsWord()->blocks[p_pending].paragraph;
    EXPECT(pp.PlainText() == "Hello Bolded");
    EXPECT(pp.runs.size() == 2);
    EXPECT(!pp.runs[0].bold);
    EXPECT(pp.runs[1].bold);
    EXPECT(pp.runs[1].highlight == "FFF59D");

    // Rich copy & paste preserves bold + highlight into another paragraph
    ctrl.Word().SetSelection(p_pending, 6, 12);
    const std::string rich_plain = ctrl.CopySelectionText();
    EXPECT(rich_plain == "Bolded");
    EXPECT(ctrl.HasRichClipboard());
    const std::size_t p_dest = ctrl.Word().AddParagraph("Target: ").value();
    ctrl.Word().SetSelection(p_dest, 8, 8);
    EXPECT(ctrl.PasteRichAtSelection(rich_plain, false));
    const auto& pd = ctrl.Document()->AsWord()->blocks[p_dest].paragraph;
    EXPECT(pd.PlainText() == "Target: Bolded");
    EXPECT(pd.runs.size() == 2);
    EXPECT(pd.runs[1].bold);
    EXPECT(pd.runs[1].highlight == "FFF59D");
    ctrl.Word().SetTypingCaretMode(false);

    // Interactive ruler indent, spacing, multi-level lists, checklist toggle, selection hyperlink & replace-current
    const std::size_t p_adv = ctrl.Word().AddParagraph("alpha beta alpha").value();
    ctrl.Word().SelectBlock(p_adv);
    EXPECT(ctrl.Word().SetIndent(36.0, 24.0));
    EXPECT(ctrl.Word().SetSpacing(6.0, 12.0));
    EXPECT(std::fabs(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.indent_left_pt - 36.0) < 0.1);
    EXPECT(std::fabs(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.first_line_indent_pt - 24.0) < 0.1);
    EXPECT(std::fabs(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.space_after_pt - 12.0) < 0.1);

    EXPECT(ctrl.Word().ToggleList(true));
    EXPECT(ctrl.Word().AdjustListLevel(1));
    EXPECT(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.list->level == 1);
    EXPECT(ctrl.Word().ToggleChecklist());
    EXPECT(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.list->marker == "[ ]");
    EXPECT(ctrl.Word().ToggleParagraphChecklistChecked(p_adv));
    EXPECT(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.list->marker == "[x]");

    ctrl.Word().SetSelection(p_adv, 6, 10);
    EXPECT(ctrl.Word().SetSelectionHyperlink("https://huxerui.org"));
    EXPECT(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.runs[1].hyperlink == "https://huxerui.org");

    ctrl.SetSearchQuery("alpha");
    EXPECT(!ctrl.SearchMatches().empty());
    EXPECT(ctrl.ReplaceCurrentSearchMatch("ALPHA"));
    EXPECT(ctrl.Document()->AsWord()->blocks[p_adv].paragraph.PlainText() == "ALPHA beta alpha");

    // In-place TextBox rich editing and Chart height resize
    const std::size_t tb_idx = ctrl.Word().InsertTextBox("Callout Text").value();
    EXPECT(ctrl.Word().ReplaceTextBoxRange(tb_idx, 8, 12, "Rich\nLine2"));
    const auto& tb_paras = ctrl.Document()->AsWord()->blocks[tb_idx].textbox_paragraphs;
    EXPECT(tb_paras.size() == 2);
    EXPECT(tb_paras[0].PlainText() == "Callout Rich");
    EXPECT(tb_paras[1].PlainText() == "Line2");
    ctrl.Word().SetSelection(tb_idx, 8, 12);
    EXPECT(ctrl.Word().ToggleBold());
    EXPECT(ctrl.Document()->AsWord()->blocks[tb_idx].textbox_paragraphs[0].runs.size() == 2);
    EXPECT(ctrl.Document()->AsWord()->blocks[tb_idx].textbox_paragraphs[0].runs[1].bold);

    const std::size_t ch_idx = ctrl.Word().InsertChart(ChartKind::Bar, "Metrics", {"Q1", "Q2"}, {10.0, 20.0}).value();
    EXPECT(ctrl.Word().ResizeChartBlock(ch_idx, 260.0));
    EXPECT(std::fabs(ctrl.Document()->AsWord()->blocks[ch_idx].chart.height_pt - 260.0) < 0.1);

    // P3: Character-level Track Changes, per-change Accept/Reject, Comment replies/resolve, Footnotes, TOC, 3-Columns
    const std::size_t p_tc = ctrl.Word().AddParagraph("Budget is 50k").value();
    ctrl.Word().SetTrackChangesRecording(true);
    ctrl.Word().SetSelection(p_tc, 10, 13);
    EXPECT(ctrl.Word().ReplaceSelection("65k"));
    ctrl.Word().SetTrackChangesRecording(false);
    const auto& tcs = ctrl.Document()->AsWord()->tracked_changes;
    EXPECT(tcs.size() >= 2);
    const std::size_t tc_count_before = tcs.size();
    EXPECT(ctrl.Word().AcceptTrackedChange(tc_count_before - 1));
    EXPECT(ctrl.Document()->AsWord()->tracked_changes.size() == tc_count_before - 1);
    EXPECT(ctrl.Word().RejectTrackedChange(tc_count_before - 2));
    EXPECT(ctrl.Document()->AsWord()->blocks[p_tc].paragraph.PlainText().find("50k") != std::string::npos);

    EXPECT(ctrl.Word().AddComment("Alice", "Check numbers"));
    const std::size_t ci = ctrl.Document()->AsWord()->comments.size() - 1;
    EXPECT(ctrl.Word().ReplyToComment(ci, "Bob", "Verified"));
    EXPECT(ctrl.Document()->AsWord()->comments[ci].replies.size() == 1);
    EXPECT(ctrl.Word().ToggleCommentResolved(ci));
    EXPECT(ctrl.Document()->AsWord()->comments[ci].resolved);
    EXPECT(ctrl.Word().DeleteComment(ci));

    EXPECT(ctrl.Word().InsertFootnote("Q4 audited figure.") == 0);
    EXPECT(ctrl.Document()->AsWord()->footnotes.size() == 1);
    EXPECT(ctrl.Word().SetColumns(3));
    EXPECT(ctrl.Document()->AsWord()->columns == 3);
    const auto toc = ctrl.Word().InsertTableOfContents();
    EXPECT(toc && *toc <= 1);
  }

  // B1-1: Spreadsheet rectangular TSV paste, multi-cell range clear, and first-column freeze
  {
    OfficeController ctrl(OfficeDocument::CreateWorkbook("GridTest"));
    ctrl.Spreadsheet().SelectCell(2, 2);
    EXPECT(ctrl.PasteTextAtSelection("10\t20\n30\t=B2+C2"));
    const auto& ws0 = ctrl.Document()->AsWorkbook()->sheets[0];
    EXPECT(ws0.CellAt(2, 2) && ws0.CellAt(2, 2)->DisplayText() == "10");
    EXPECT(ws0.CellAt(2, 3) && ws0.CellAt(2, 3)->DisplayText() == "20");
    EXPECT(ws0.CellAt(3, 2) && ws0.CellAt(3, 2)->DisplayText() == "30");
    EXPECT(ws0.CellAt(3, 3) && ws0.CellAt(3, 3)->numeric_value &&
           std::fabs(*ws0.CellAt(3, 3)->numeric_value - 30.0) < 0.01);

    ctrl.Spreadsheet().SelectRange({{2, 2}, {3, 3}});
    EXPECT(ctrl.Spreadsheet().ClearActiveCell());
    const auto& ws1 = ctrl.Document()->AsWorkbook()->sheets[0];
    EXPECT(!ws1.CellAt(2, 2) || ws1.CellAt(2, 2)->DisplayText().empty());
    EXPECT(!ws1.CellAt(3, 3) || ws1.CellAt(3, 3)->DisplayText().empty());

    EXPECT(!ctrl.Spreadsheet().IsFirstColumnFrozen());
    EXPECT(ctrl.Spreadsheet().ToggleFreezeFirstColumn());
    EXPECT(ctrl.Spreadsheet().IsFirstColumnFrozen());
    EXPECT(ctrl.Spreadsheet().ToggleFreezeFirstColumn());
    EXPECT(!ctrl.Spreadsheet().IsFirstColumnFrozen());

    // B1-2: Fill Handle AutoFill (arithmetic progression, suffix increment, relative formula shift),
    // column/row resize + auto-fit, Merge & Center, borders, vertical alignment, and decimal places
    ctrl.Spreadsheet().EditCell(1, 1, "Q1");
    EXPECT(ctrl.Spreadsheet().AutoFill({{1, 1}, {1, 1}}, {{1, 1}, {1, 4}}));
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 4)->DisplayText() == "Q4");

    ctrl.Spreadsheet().EditCell(2, 1, "10");
    ctrl.Spreadsheet().EditCell(3, 1, "20");
    EXPECT(ctrl.Spreadsheet().AutoFill({{2, 1}, {3, 1}}, {{2, 1}, {5, 1}}));
    EXPECT(std::fabs(*ctrl.Document()->AsWorkbook()->sheets[0].CellAt(5, 1)->numeric_value - 40.0) < 0.01);

    ctrl.Spreadsheet().EditCell(2, 2, "=A2*2+$A$2");
    EXPECT(ctrl.Spreadsheet().AutoFill({{2, 2}, {2, 2}}, {{2, 2}, {4, 2}}));
    const auto* f4 = ctrl.Document()->AsWorkbook()->sheets[0].CellAt(4, 2);
    EXPECT(f4 && f4->formula == "A4*2+$A$2");
    EXPECT(f4 && f4->numeric_value && std::fabs(*f4->numeric_value - 70.0) < 0.01);

    EXPECT(ctrl.Spreadsheet().ResizeSheetColumn(1, 160.0));
    EXPECT(std::fabs(ctrl.Document()->AsWorkbook()->sheets[0].col_widths_pt.at(1) - 160.0) < 0.1);
    EXPECT(ctrl.Spreadsheet().AutoFitSheetColumn(1));
    EXPECT(ctrl.Spreadsheet().ResizeSheetRow(2, 42.0));

    ctrl.Spreadsheet().SelectRange({{7, 1}, {8, 3}});
    ctrl.Spreadsheet().EditCell(7, 1, "Merged Header");
    ctrl.Spreadsheet().SelectRange({{7, 1}, {8, 3}});
    EXPECT(!ctrl.Spreadsheet().IsActiveSelectionMerged());
    EXPECT(ctrl.Spreadsheet().ToggleMergeAndCenterSelection());
    EXPECT(ctrl.Spreadsheet().IsActiveSelectionMerged());
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].merged_ranges.size() == 1);
    EXPECT(ctrl.Spreadsheet().ToggleMergeAndCenterSelection());
    EXPECT(!ctrl.Spreadsheet().IsActiveSelectionMerged());

    ctrl.Spreadsheet().SelectRange({{2, 1}, {3, 2}});
    EXPECT(ctrl.Spreadsheet().SetBorders(CellBorderPreset::Outer, "1F2937"));
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->border_top);
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->border_left);
    EXPECT(ctrl.Spreadsheet().SetActiveCellVerticalAlign(TableVerticalAlign::Top));
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->vertical_align == TableVerticalAlign::Top);

    ctrl.Spreadsheet().SelectCell(2, 1);
    EXPECT(ctrl.Spreadsheet().FormatNumber(NumberFormatPreset::Fixed2));
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->DisplayText() == "10.00");
    EXPECT(ctrl.Spreadsheet().AdjustActiveCellDecimals(1));
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->DisplayText() == "10.000");
    EXPECT(ctrl.Spreadsheet().AdjustActiveCellDecimals(-2));
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->DisplayText() == "10.0");

    // B1-3: Extended formula engine (IF, SUMIF, COUNTIF, VLOOKUP, MEDIAN, CONCAT/LEFT/RIGHT/LEN, cross-sheet refs),
    // AutoFilter row hiding, Conditional Formatting, and Sheet Tab Color
    OfficeController fctrl(OfficeDocument::CreateWorkbook("FormulaLab"));
    fctrl.Spreadsheet().RenameActiveSheet("Summary");
    fctrl.Spreadsheet().EditCell(1, 1, "Region");
    fctrl.Spreadsheet().EditCell(1, 2, "Revenue");
    fctrl.Spreadsheet().EditCell(2, 1, "APAC");
    fctrl.Spreadsheet().EditCell(2, 2, "120");
    fctrl.Spreadsheet().EditCell(3, 1, "EMEA");
    fctrl.Spreadsheet().EditCell(3, 2, "80");
    fctrl.Spreadsheet().EditCell(4, 1, "APAC");
    fctrl.Spreadsheet().EditCell(4, 2, "200");

    fctrl.Spreadsheet().EditCell(2, 3, "=IF(B2>100,\"High\",\"Low\")");
    fctrl.Spreadsheet().EditCell(3, 3, "=IF(B3>100,\"High\",\"Low\")");
    fctrl.Spreadsheet().EditCell(5, 1, "=SUMIF(A2:A4,\"APAC\",B2:B4)");
    fctrl.Spreadsheet().EditCell(5, 2, "=COUNTIF(B2:B4,\">100\")");
    fctrl.Spreadsheet().EditCell(5, 3, "=VLOOKUP(\"EMEA\",A2:B4,2,FALSE)");
    fctrl.Spreadsheet().EditCell(6, 1, "=MEDIAN(B2:B4)");
    fctrl.Spreadsheet().EditCell(6, 2, "=CONCAT(LEFT(A2,2),\"-\",LEN(A2))");
    fctrl.Spreadsheet().EditCell(6, 3, "=POWER(3,2)+SQRT(16)");

    const auto& s0 = fctrl.Document()->AsWorkbook()->sheets[0];
    EXPECT(s0.CellAt(2, 3)->DisplayText() == "High");
    EXPECT(s0.CellAt(3, 3)->DisplayText() == "Low");
    EXPECT(std::fabs(*s0.CellAt(5, 1)->numeric_value - 320.0) < 0.01);
    EXPECT(std::fabs(*s0.CellAt(5, 2)->numeric_value - 2.0) < 0.01);
    EXPECT(std::fabs(*s0.CellAt(5, 3)->numeric_value - 80.0) < 0.01);
    EXPECT(std::fabs(*s0.CellAt(6, 1)->numeric_value - 120.0) < 0.01);
    EXPECT(s0.CellAt(6, 2)->DisplayText() == "AP-4");
    EXPECT(std::fabs(*s0.CellAt(6, 3)->numeric_value - 13.0) < 0.01);

    // Cross-sheet formula reference
    fctrl.Spreadsheet().AddSheet("Q2 Data");
    fctrl.Spreadsheet().EditCell(1, 1, "500");
    fctrl.Spreadsheet().EditCell(1, 2, "=Summary!B4+'Q2 Data'!A1");
    EXPECT(std::fabs(*fctrl.Document()->AsWorkbook()->sheets[1].CellAt(1, 2)->numeric_value - 700.0) < 0.01);
    fctrl.Spreadsheet().SetActiveSheet(0);
    fctrl.Spreadsheet().EditCell(4, 2, "250");
    EXPECT(std::fabs(*fctrl.Document()->AsWorkbook()->sheets[1].CellAt(1, 2)->numeric_value - 750.0) < 0.01);

    // AutoFilter + Conditional Formatting + Tab Color
    EXPECT(!fctrl.Spreadsheet().IsAutoFilterEnabled());
    EXPECT(fctrl.Spreadsheet().ToggleAutoFilter());
    EXPECT(fctrl.Spreadsheet().IsAutoFilterEnabled());
    const auto vals = fctrl.Spreadsheet().DistinctColumnValues(1);
    EXPECT(vals.size() >= 2);
    EXPECT(fctrl.Spreadsheet().ApplyColumnFilter(1, {"EMEA"}));
    bool row2_hidden = false;
    bool row3_hidden = false;
    for (const auto& sr : fctrl.Document()->AsWorkbook()->sheets[0].rows) {
      if (sr.row_index == 2) row2_hidden = sr.hidden;
      if (sr.row_index == 3) row3_hidden = sr.hidden;
    }
    EXPECT(row2_hidden && !row3_hidden);
    EXPECT(fctrl.Spreadsheet().ApplyColumnFilter(1, {}));

    fctrl.Spreadsheet().SelectRange({{2, 2}, {4, 2}});
    EXPECT(fctrl.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::DataBar));
    EXPECT(fctrl.Document()->AsWorkbook()->sheets[0].conditional_rules.size() == 1);
    EXPECT(fctrl.Spreadsheet().ClearConditionalFormatRules());
    EXPECT(fctrl.Document()->AsWorkbook()->sheets[0].conditional_rules.empty());

    EXPECT(fctrl.Spreadsheet().SetActiveSheetTabColor("2B579A"));
    EXPECT(fctrl.Document()->AsWorkbook()->sheets[0].tab_color_rgb == "2B579A");
  }

  // B2-1: Freeform slide canvas selection, move/resize, z-order, and duplicate element
  {
    OfficeController pctrl(OfficeDocument::CreatePresentation("Freeform Deck"));
    pctrl.Presentation().AddSlide("Roadmap", "Q1-Q4 Milestones");
    EXPECT(pctrl.Presentation().AddTextBox("Callout A"));
    const auto sel0 = pctrl.Presentation().SelectedElementIndex();
    EXPECT(sel0.has_value());
    EXPECT(pctrl.Presentation().SetElementBounds(*sel0, {120.0, 260.0, 360.0, 88.0}));
    const auto& el = pctrl.Document()->AsPresentation()->slides[1].elements[*sel0];
    EXPECT(std::fabs(el.x_pt - 120.0) < 0.1 && std::fabs(el.width_pt - 360.0) < 0.1);
    EXPECT(pctrl.Presentation().DuplicateElement(*sel0));
    const std::size_t n_els = pctrl.Document()->AsPresentation()->slides[1].elements.size();
    EXPECT(pctrl.Presentation().SelectedElementIndex() == n_els - 1);
    EXPECT(pctrl.Presentation().ReorderElementZ(n_els - 1, false));
    EXPECT(pctrl.Presentation().SelectedElementIndex() == 0);
    EXPECT(pctrl.Presentation().ReorderElementZ(0, true));
    EXPECT(pctrl.Presentation().SelectedElementIndex() == n_els - 1);

    // B2-2: Geometric shapes library, in-place element text & style editing, and slide drag reorder
    EXPECT(pctrl.Presentation().AddShape(SlideShapeKind::ArrowRight, "Launch", "2B579A", "1E3A5F"));
    const auto sh_i = pctrl.Presentation().SelectedElementIndex();
    EXPECT(sh_i.has_value());
    EXPECT(pctrl.Document()->AsPresentation()->slides[1].elements[*sh_i].shape_kind == SlideShapeKind::ArrowRight);
    EXPECT(pctrl.Presentation().EditElementText(*sh_i, "Ship v1.0"));
    EXPECT(pctrl.Document()->AsPresentation()->slides[1].elements[*sh_i].PlainText() == "Ship v1.0");
    EXPECT(pctrl.Presentation().StyleElement(*sh_i, {.fill_rgb = std::string("217346"), .text_rgb = std::string("FFFFFF"), .font_size_pt = 18.0, .align = ParagraphAlign::Center}));
    const auto& styled = pctrl.Document()->AsPresentation()->slides[1].elements[*sh_i];
    EXPECT(styled.fill_rgb == "217346" && styled.text_rgb == "FFFFFF" &&
           styled.font_size_pt.has_value() && std::fabs(*styled.font_size_pt - 18.0) < 0.1);
    EXPECT(pctrl.Presentation().MoveSlideTo(1, 0));
    EXPECT(pctrl.Presentation().ActiveSlideIndex() == 0);
    EXPECT(pctrl.Document()->AsPresentation()->slides[0].title == "Roadmap");
  }
}

void TestXlsxHighFidelityRoundTrip() {
  std::cout << "[TEST] C1: XLSX High-Fidelity OOXML Round-Trip...\n";
  OfficeController ctrl(OfficeDocument::CreateWorkbook("StyledBook"));
  ctrl.Spreadsheet().RenameActiveSheet("Finance");
  ctrl.Spreadsheet().EditCell(1, 1, "Region");
  ctrl.Spreadsheet().EditCell(1, 2, "Revenue");
  ctrl.Spreadsheet().EditCell(2, 1, "APAC");
  ctrl.Spreadsheet().EditCell(2, 2, "12500.5");
  ctrl.Spreadsheet().EditCell(3, 1, "EMEA");
  ctrl.Spreadsheet().EditCell(3, 2, "=B2*2");

  // Cell formatting: bold/italic/underline, font, size, text color, fill, borders, alignments, wrap, numFmt
  ctrl.Spreadsheet().SelectCell(1, 1);
  ctrl.Spreadsheet().ToggleActiveCellBold();
  ctrl.Spreadsheet().ToggleActiveCellItalic();
  ctrl.Spreadsheet().ToggleActiveCellUnderline();
  ctrl.Spreadsheet().SetActiveCellFontFamily("Microsoft YaHei");
  ctrl.Spreadsheet().SetActiveCellFontSize(13.0);
  ctrl.Spreadsheet().SetActiveCellTextColor("FFFFFF");
  ctrl.Spreadsheet().SetActiveCellFillColor("217346");
  ctrl.Spreadsheet().SetActiveCellAlign(ParagraphAlign::Center);
  ctrl.Spreadsheet().SetActiveCellVerticalAlign(TableVerticalAlign::Top);
  ctrl.Spreadsheet().ToggleActiveCellWrapText();
  ctrl.Spreadsheet().SetBorders(CellBorderPreset::All, "1F2937");

  ctrl.Spreadsheet().SelectCell(2, 2);
  ctrl.Spreadsheet().FormatNumber(NumberFormatPreset::Currency);

  // Sheet properties: col width, row height, freeze panes, tab color, autoFilter, merge, conditional rules, comment, link
  ctrl.Spreadsheet().ResizeSheetColumn(1, 180.0);
  ctrl.Spreadsheet().ResizeSheetRow(1, 34.0);
  ctrl.Spreadsheet().ToggleFreezeTopRow();
  ctrl.Spreadsheet().ToggleFreezeFirstColumn();
  ctrl.Spreadsheet().SetActiveSheetTabColor("2B579A");
  ctrl.Spreadsheet().ToggleAutoFilter();

  ctrl.Spreadsheet().SelectRange({{5, 1}, {5, 2}});
  ctrl.Spreadsheet().EditCell(5, 1, "Merged Footer");
  ctrl.Spreadsheet().SelectRange({{5, 1}, {5, 2}});
  ctrl.Spreadsheet().ToggleMergeAndCenterSelection();

  ctrl.Spreadsheet().SelectRange({{2, 2}, {3, 2}});
  ctrl.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::DataBar, 0.0, "3B82F6");
  ctrl.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::GreaterThan, 15000.0, "DCFCE7", "166534");

  // Attach comment & hyperlink directly onto model before saving
  OfficeDocument doc = *ctrl.Document();
  bool found_b2 = false;
  for (auto& sr : doc.AsWorkbook()->sheets[0].rows) {
    if (sr.row_index != 2) continue;
    for (auto& c : sr.cells) {
      if (c.col == 2) {
        c.comment = "Audited Q4 figure";
        c.hyperlink = "https://example.com/q4";
        found_b2 = true;
      }
    }
  }
  EXPECT(found_b2);

  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto loaded = OfficeDocument::Open(saved.Value());
  EXPECT(loaded.Succeeded());
  const auto* wb = loaded->AsWorkbook();
  EXPECT(wb != nullptr && wb->sheets.size() == 1);
  const auto& ws = wb->sheets[0];

  EXPECT(ws.name == "Finance");
  EXPECT(ws.frozen_rows == 1 && ws.frozen_cols == 1);
  EXPECT(ws.tab_color_rgb == "2B579A");
  EXPECT(!ws.auto_filter_ref.empty());
  EXPECT(ws.col_widths_pt.count(1) == 1 && std::fabs(ws.col_widths_pt.at(1) - 180.0) < 2.0);
  EXPECT(!ws.rows.empty() && ws.rows[0].height_pt.has_value() &&
         std::fabs(*ws.rows[0].height_pt - 34.0) < 0.5);
  EXPECT(ws.merged_ranges.size() == 1 && ws.merged_ranges[0].start_row == 5 &&
         ws.merged_ranges[0].end_col == 2);
  EXPECT(ws.conditional_rules.size() == 2);
  if (ws.conditional_rules.size() == 2) {
    EXPECT(ws.conditional_rules[0].kind == ConditionalRuleKind::DataBar);
    EXPECT(ws.conditional_rules[0].fill_rgb == "3B82F6");
    EXPECT(ws.conditional_rules[1].kind == ConditionalRuleKind::GreaterThan);
    EXPECT(std::fabs(ws.conditional_rules[1].threshold - 15000.0) < 0.01);
    EXPECT(ws.conditional_rules[1].fill_rgb == "DCFCE7");
    EXPECT(ws.conditional_rules[1].text_rgb == "166534");
  }

  const auto* a1 = ws.CellAt(1, 1);
  EXPECT(a1 != nullptr);
  if (a1) {
    EXPECT(a1->bold && a1->italic && a1->underline);
    EXPECT(a1->font_family == "Microsoft YaHei");
    EXPECT(a1->font_size_pt.has_value() && std::fabs(*a1->font_size_pt - 13.0) < 0.1);
    EXPECT(a1->text_rgb == "FFFFFF");
    EXPECT(a1->fill_rgb == "217346");
    EXPECT(a1->align == ParagraphAlign::Center);
    EXPECT(a1->vertical_align == TableVerticalAlign::Top);
    EXPECT(a1->wrap_text);
    EXPECT(a1->border_top && a1->border_bottom && a1->border_left && a1->border_right);
    EXPECT(a1->border_rgb == "1F2937");
  }

  const auto* b2_rt = ws.CellAt(2, 2);
  EXPECT(b2_rt != nullptr);
  if (b2_rt) {
    EXPECT(b2_rt->number_format.find('$') != std::string::npos);
    EXPECT(b2_rt->comment == "Audited Q4 figure");
    EXPECT(b2_rt->hyperlink == "https://example.com/q4");
  }
}

void TestPptxHighFidelityRoundTrip() {
  std::cout << "[TEST] C2: PPTX High-Fidelity OOXML Round-Trip...\n";
  OfficeController ctrl(OfficeDocument::CreatePresentation("Launch Deck"));
  ctrl.Presentation().AddSlide("Architecture", "Modular C++20 Engine");
  ctrl.Presentation().SetActiveSlideBackground("F8FAFC");
  ctrl.Presentation().SetTransition(SlideTransitionEffect::Wipe);
  EXPECT(ctrl.Presentation().AddShape(SlideShapeKind::ArrowRight, "Phase 1", "2B579A", "1E3A5F"));
  auto sh_idx = ctrl.Presentation().SelectedElementIndex();
  EXPECT(sh_idx.has_value());
  EXPECT(ctrl.Presentation().SetElementBounds(*sh_idx, {140.0, 250.0, 310.0, 92.0}));
  EXPECT(ctrl.Presentation().StyleElement(*sh_idx, {.fill_rgb = std::string("217346"), .stroke_rgb = std::string("14532D"), .text_rgb = std::string("FFFFFF"), .font_size_pt = 20.0, .align = ParagraphAlign::Center}));

  // Add an embedded PNG image + rotation + comment to slide 2
  OfficeDocument doc = *ctrl.Document();
  doc.AsPresentation()->slides[1].elements[*sh_idx].rotation_deg = 15.0;
  doc.AsPresentation()->slides[1].comments.push_back(OfficeComment{
      .author = "Reviewer", .date = "2026-12-13T00:00:00Z", .text = "Great visual flow",
  });
  MediaAsset png;
  png.id = "img_logo";
  png.part_path = "ppt/media/logo.png";
  png.content_type = "image/png";
  // Minimal 1x1 valid PNG signature bytes
  const unsigned char kTinyPng[] = {0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D};
  png.bytes.resize(sizeof(kTinyPng));
  for (std::size_t i = 0; i < sizeof(kTinyPng); ++i) png.bytes[i] = static_cast<std::byte>(kTinyPng[i]);
  doc.Media().push_back(std::move(png));

  SlideElement pic;
  pic.kind = SlideElementKind::Picture;
  pic.name = "HeroLogo";
  pic.alt_text = "HuxerUI Logo";
  pic.image_id = "img_logo";
  pic.x_pt = 520.0;
  pic.y_pt = 210.0;
  pic.width_pt = 240.0;
  pic.height_pt = 160.0;
  doc.AsPresentation()->slides[1].elements.push_back(std::move(pic));

  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());

  // Verify valid slideMaster, slideLayout, theme, and embedded media exist in package
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  EXPECT(pkg->ReadPart("ppt/slideMasters/slideMaster1.xml").Succeeded());
  EXPECT(pkg->ReadPart("ppt/slideLayouts/slideLayout1.xml").Succeeded());
  EXPECT(pkg->ReadPart("ppt/theme/theme1.xml").Succeeded());
  EXPECT(pkg->ReadPart("ppt/media/image1.png").Succeeded());

  auto lazy = OfficeDocument::Open(saved.Value());
  EXPECT(lazy.Succeeded() && lazy->Media().size() == 1);
  EXPECT(lazy->Media().front().bytes.empty());
  auto resaved = lazy->SaveToBytes();
  EXPECT(resaved.Succeeded());
  auto extracted = OfficeDocument::Open(resaved.Value(), {.extract_media_bytes = true});
  EXPECT(extracted.Succeeded() && extracted->Media().size() == 1);
  EXPECT(extracted->Media().front().bytes == doc.Media().back().bytes);
  lazy->Media().clear();
  EXPECT(!lazy->SaveToBytes().Succeeded());

  ParseOptions popts;
  popts.extract_media_bytes = true;
  auto loaded = OfficeDocument::Open(saved.Value(), popts);
  EXPECT(loaded.Succeeded());
  const auto* pres = loaded->AsPresentation();
  EXPECT(pres != nullptr && pres->slides.size() == 2);
  const auto& s2 = pres->slides[1];
  EXPECT(s2.background_rgb == "F8FAFC");
  EXPECT(s2.transition == SlideTransitionEffect::Wipe);
  EXPECT(s2.comments.size() == 1 && s2.comments[0].text == "Great visual flow");

  bool found_arrow = false;
  bool found_pic = false;
  for (const auto& el : s2.elements) {
    if (el.kind == SlideElementKind::Shape && el.shape_kind == SlideShapeKind::ArrowRight) {
      found_arrow = true;
      EXPECT(std::fabs(el.x_pt - 140.0) < 0.5 && std::fabs(el.y_pt - 250.0) < 0.5);
      EXPECT(std::fabs(el.width_pt - 310.0) < 0.5 && std::fabs(el.height_pt - 92.0) < 0.5);
      EXPECT(std::fabs(el.rotation_deg - 15.0) < 0.1);
      EXPECT(el.fill_rgb == "217346" && el.stroke_rgb == "14532D" && el.text_rgb == "FFFFFF");
      EXPECT(el.font_size_pt.has_value() && std::fabs(*el.font_size_pt - 20.0) < 0.1);
      EXPECT(el.align == ParagraphAlign::Center);
    }
    if (el.kind == SlideElementKind::Picture) {
      found_pic = true;
      EXPECT(el.alt_text == "HuxerUI Logo");
      EXPECT(std::fabs(el.x_pt - 520.0) < 0.5 && std::fabs(el.width_pt - 240.0) < 0.5);
      const MediaAsset* loaded_media = loaded->FindMedia(el.image_id);
      EXPECT(loaded_media != nullptr && loaded_media->bytes.size() == sizeof(kTinyPng));
    }
  }
  EXPECT(found_arrow && found_pic);
}

void TestDocxHighFidelityRoundTrip() {
  std::cout << "[TEST] C3: DOCX High-Fidelity OOXML Round-Trip...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("Spec v2");
  auto* wd = doc.AsWord();
  EXPECT(wd != nullptr);
  wd->page_color_rgb = "F8FAFC";
  wd->header_text = "Confidential Engineering Spec";
  wd->footer_text = "HuxerUI Office Suite";
  wd->columns = 2;
  wd->sections = {PageSetup{
      .width_pt = 612.0, .height_pt = 792.0, .landscape = true,
      .margin_top_pt = 54.0, .margin_bottom_pt = 54.0, .margin_left_pt = 60.0, .margin_right_pt = 60.0,
  }};

  // Styled paragraph with spacing, indentation, shading, highlight, superscript, hyperlink
  OfficeParagraph p;
  p.align = ParagraphAlign::Justify;
  p.space_before_pt = 12.0;
  p.space_after_pt = 8.0;
  p.line_spacing = 1.5;
  p.indent_left_pt = 24.0;
  p.first_line_indent_pt = 18.0;
  p.shading_rgb = "EFF6FF";
  p.runs.push_back(OfficeRun{.text = "E = mc", .bold = true, .highlight = "FEF08A"});
  p.runs.push_back(OfficeRun{.text = "2", .superscript = true});
  p.runs.push_back(OfficeRun{.text = " Docs", .hyperlink = "https://huxerui.dev/office"});
  wd->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});

  // Styled table with col_widths, row min_height, shading, vAlign, borders, col_span
  OfficeTable tbl;
  tbl.caption = "Metrics";
  tbl.col_widths_pt = {160.0, 240.0};
  tbl.border_preset = TableBorderPreset::All;
  tbl.border_color_rgb = "2B579A";
  OfficeTableRow r0;
  r0.is_header_row = true;
  r0.min_height_pt = 30.0;
  OfficeTableCell c0;
  c0.background_rgb = "DBEAFE";
  c0.vertical_align = TableVerticalAlign::Center;
  c0.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Metric"}}});
  OfficeTableCell c1;
  c1.vertical_align = TableVerticalAlign::Bottom;
  c1.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Target"}}});
  r0.cells = {std::move(c0), std::move(c1)};
  tbl.rows.push_back(std::move(r0));
  wd->blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});

  // Embedded image
  MediaAsset img;
  img.id = "w_img1";
  img.part_path = "word/media/diagram.png";
  img.content_type = "image/png";
  const unsigned char kTinyPng[] = {0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D};
  img.bytes.resize(sizeof(kTinyPng));
  for (std::size_t i = 0; i < sizeof(kTinyPng); ++i) img.bytes[i] = static_cast<std::byte>(kTinyPng[i]);
  img.width_pt = 300.0;
  img.height_pt = 180.0;
  doc.Media().push_back(std::move(img));
  wd->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Image, .paragraph = {.space_before_pt = 2, .space_after_pt = 6},
      .image_id = "w_img1", .image_caption = "Architecture Diagram",
      .image_width_percent = 57, .image_wrap = ImageWrapMode::SquareRight,
  });

  // Footnote & Endnote
  wd->footnotes.push_back(Footnote{
      .id = "1", .is_endnote = false,
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Footnote detail"}}}},
  });
  wd->endnotes.push_back(Footnote{
      .id = "1", .is_endnote = true,
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = "Endnote reference"}}}},
  });

  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  EXPECT(pkg->ReadPart("word/media/image1.png").Succeeded());
  auto lazy = OfficeDocument::Open(saved.Value());
  EXPECT(lazy.Succeeded());
  if (lazy.Succeeded()) {
    EXPECT(!lazy->Media().empty() && lazy->Media().front().bytes.empty());
    auto resaved = lazy->SaveToBytes();
    EXPECT(resaved.Succeeded());
    if (resaved.Succeeded()) {
      auto reopened = OfficeDocument::Open(resaved.Value(), {.extract_media_bytes = true});
      EXPECT(reopened.Succeeded());
      if (reopened.Succeeded()) {
        const auto& media = reopened->Media();
        EXPECT(!media.empty() && media.front().bytes == doc.Media().front().bytes);
      }
    }
  }
  EXPECT(pkg->ReadPart("word/header1.xml").Succeeded());
  EXPECT(pkg->ReadPart("word/footer1.xml").Succeeded());
  EXPECT(pkg->ReadPart("word/footnotes.xml").Succeeded());
  EXPECT(pkg->ReadPart("word/endnotes.xml").Succeeded());

  ParseOptions popts;
  popts.extract_media_bytes = true;
  auto loaded = OfficeDocument::Open(saved.Value(), popts);
  EXPECT(loaded.Succeeded());
  const auto* lw = loaded->AsWord();
  EXPECT(lw != nullptr);
  EXPECT(lw->page_color_rgb == "F8FAFC");
  EXPECT(lw->header_text == "Confidential Engineering Spec");
  EXPECT(lw->footer_text == "HuxerUI Office Suite");
  EXPECT(lw->columns == 2);
  EXPECT(!lw->sections.empty() && lw->sections[0].landscape &&
         std::fabs(lw->sections[0].margin_left_pt - 60.0) < 0.5);
  EXPECT(lw->footnotes.size() == 1 && lw->footnotes[0].PlainText() == "Footnote detail");
  EXPECT(lw->endnotes.size() == 1 && lw->endnotes[0].PlainText() == "Endnote reference");

  bool found_para = false, found_tbl = false, found_img = false;
  for (const auto& blk : lw->blocks) {
    if (blk.kind == BlockKind::Paragraph && blk.paragraph.shading_rgb == "EFF6FF") {
      found_para = true;
      EXPECT(blk.paragraph.align == ParagraphAlign::Justify);
      EXPECT(std::fabs(blk.paragraph.space_before_pt - 12.0) < 0.5);
      EXPECT(std::fabs(blk.paragraph.line_spacing - 1.5) < 0.05);
      EXPECT(std::fabs(blk.paragraph.indent_left_pt - 24.0) < 0.5);
      EXPECT(std::fabs(blk.paragraph.first_line_indent_pt - 18.0) < 0.5);
      EXPECT(blk.paragraph.runs.size() == 3);
      if (blk.paragraph.runs.size() == 3) {
        EXPECT(blk.paragraph.runs[0].highlight == "FEF08A");
        EXPECT(blk.paragraph.runs[1].superscript);
        EXPECT(blk.paragraph.runs[2].hyperlink == "https://huxerui.dev/office");
      }
    } else if (blk.kind == BlockKind::Table) {
      found_tbl = true;
      EXPECT(blk.table.border_color_rgb == "2B579A");
      EXPECT(blk.table.col_widths_pt.size() == 2 && std::fabs(blk.table.col_widths_pt[0] - 160.0) < 0.5);
      EXPECT(!blk.table.rows.empty() && std::fabs(blk.table.rows[0].min_height_pt - 30.0) < 0.5);
      EXPECT(blk.table.rows[0].cells[0].background_rgb == "DBEAFE");
      EXPECT(blk.table.rows[0].cells[0].vertical_align == TableVerticalAlign::Center);
      EXPECT(blk.table.rows[0].cells[1].vertical_align == TableVerticalAlign::Bottom);
    } else if (blk.kind == BlockKind::Image) {
      found_img = true;
      EXPECT(blk.image_caption == "Architecture Diagram");
      EXPECT(blk.paragraph.space_before_pt == 2 && blk.paragraph.space_after_pt == 6);
      EXPECT(blk.image_wrap == ImageWrapMode::SquareRight);
      EXPECT(std::fabs(blk.image_width_percent - 57.0) < 0.01);
      const MediaAsset* lm = loaded->FindMedia(blk.image_id);
      EXPECT(lm != nullptr && lm->bytes.size() == sizeof(kTinyPng));
    }
  }
  EXPECT(found_para && found_tbl && found_img);
}

void TestExcelChartsHideSortAndFormulaPick() {
  std::cout << "[TEST] C4: Excel Live Charts, Hide Rows/Cols, Multi-Sort, Wrap Height & Formula Pick...\n";
  OfficeController ctrl(OfficeDocument::CreateWorkbook("ChartBook"));
  ctrl.Spreadsheet().EditCell(1, 1, "Region");
  ctrl.Spreadsheet().EditCell(1, 2, "Quarter");
  ctrl.Spreadsheet().EditCell(1, 3, "Sales");
  ctrl.Spreadsheet().EditCell(2, 1, "APAC");
  ctrl.Spreadsheet().EditCell(2, 2, "Q2");
  ctrl.Spreadsheet().EditCell(2, 3, "200");
  ctrl.Spreadsheet().EditCell(3, 1, "APAC");
  ctrl.Spreadsheet().EditCell(3, 2, "Q1");
  ctrl.Spreadsheet().EditCell(3, 3, "150");
  ctrl.Spreadsheet().EditCell(4, 1, "EMEA");
  ctrl.Spreadsheet().EditCell(4, 2, "Q1");
  ctrl.Spreadsheet().EditCell(4, 3, "300");

  // Multi-column sort: Region asc, then Quarter asc
  EXPECT(ctrl.Spreadsheet().SortActiveSheetMultiColumn(1, true, 2, true));
  const auto& ws_sorted = ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws_sorted.CellAt(2, 1)->DisplayText() == "APAC" && ws_sorted.CellAt(2, 2)->DisplayText() == "Q1");
  EXPECT(ws_sorted.CellAt(3, 1)->DisplayText() == "APAC" && ws_sorted.CellAt(3, 2)->DisplayText() == "Q2");
  EXPECT(ws_sorted.CellAt(4, 1)->DisplayText() == "EMEA");

  // Range-bound live chart updates automatically when underlying cell changes
  ctrl.Spreadsheet().SelectRange({{2, 1}, {4, 3}});
  EXPECT(ctrl.Spreadsheet().InsertChartFromSelection(ChartKind::Bar));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].charts.size() == 1);
  EXPECT(std::fabs(ctrl.Document()->AsWorkbook()->sheets[0].charts[0].values[0] - 150.0) < 0.01);
  ctrl.Spreadsheet().EditCell(2, 3, "420");
  EXPECT(std::fabs(ctrl.Document()->AsWorkbook()->sheets[0].charts[0].values[0] - 420.0) < 0.01);
  EXPECT(ctrl.Spreadsheet().MoveSheetChart(0, 500.0, 120.0));
  EXPECT(std::fabs(ctrl.Document()->AsWorkbook()->sheets[0].charts[0].anchor_x_pt - 500.0) < 0.1);

  // Hide / Unhide rows & columns
  ctrl.Spreadsheet().SelectCell(3, 2);
  EXPECT(ctrl.Spreadsheet().HideActiveRow());
  EXPECT(ctrl.Spreadsheet().HideActiveColumn());
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].hidden_cols.size() == 1);
  EXPECT(ctrl.Spreadsheet().UnhideAllRows());
  EXPECT(ctrl.Spreadsheet().UnhideAllColumns());
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].hidden_cols.empty());

  // WrapText auto-expands row height for long text
  ctrl.Spreadsheet().SelectCell(4, 1);
  ctrl.Spreadsheet().EditCell(4, 1, "This is a deliberately long wrapped cell paragraph that spans multiple lines");
  EXPECT(ctrl.Spreadsheet().ToggleActiveCellWrapText());
  bool row4_tall = false;
  for (const auto& sr : ctrl.Document()->AsWorkbook()->sheets[0].rows) {
    if (sr.row_index == 4 && sr.height_pt.has_value() && *sr.height_pt > 30.0) row4_tall = true;
  }
  EXPECT(row4_tall);

  // Formula click-to-insert reference mode
  ctrl.Spreadsheet().SetFormulaEditingDraft(true, "=SUM(");
  EXPECT(ctrl.Spreadsheet().IsFormulaReferencePickActive());
  EXPECT(ctrl.Spreadsheet().AppendFormulaReference("C2:C4"));
  EXPECT(ctrl.Spreadsheet().ActiveFormulaDraft() == "=SUM(C2:C4");
  EXPECT(!ctrl.Spreadsheet().IsFormulaReferencePickActive());
  ctrl.Spreadsheet().SetFormulaEditingDraft(false, {});

  // Name Box address jump, cell comment, and Paste Values Only
  EXPECT(ctrl.Spreadsheet().SelectCellByAddress("C12"));
  EXPECT(ctrl.Spreadsheet().ActiveCellSelection().anchor_row == 12 && ctrl.Spreadsheet().ActiveCellSelection().anchor_col == 3);
  EXPECT(ctrl.Spreadsheet().SelectCellByAddress("b2:d5"));
  EXPECT(ctrl.Spreadsheet().ActiveCellSelection().anchor_row == 2 && ctrl.Spreadsheet().ActiveCellSelection().end_row == 5 &&
         ctrl.Spreadsheet().ActiveCellSelection().anchor_col == 2 && ctrl.Spreadsheet().ActiveCellSelection().end_col == 4);
  ctrl.Spreadsheet().SelectCell(2, 3);
  EXPECT(ctrl.Spreadsheet().SetActiveCellComment("Reviewer", "Check Q2 target"));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 3)->comment == "Check Q2 target");
  EXPECT(!ctrl.Document()->AsWorkbook()->sheets[0].comments.empty());
  ctrl.Spreadsheet().SelectCell(6, 1);
  EXPECT(ctrl.Spreadsheet().PasteSpecial("=SUM(A1:A2)\t123", PasteMode::Values));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(6, 1)->formula.empty());
}

void TestWordRulerMarginsImageWrapAndChartEdit() {
  std::cout << "[TEST] C5: Word Independent Margins, Image Wrap Modes & Chart Data Editing...\n";
  OfficeController ctrl(OfficeDocument::CreateWord("LayoutSpec"));
  EXPECT(ctrl.Word().SetHorizontalMargins(52.0, 96.0));
  const auto& sec = ctrl.Document()->AsWord()->sections[0];
  EXPECT(std::fabs(sec.margin_left_pt - 52.0) < 0.1 && std::fabs(sec.margin_right_pt - 96.0) < 0.1);

  huxerui::Bytes dummy_png = {std::byte{0x89}, std::byte{0x50}, std::byte{0x4E}, std::byte{0x47}};
  const std::size_t img_blk = ctrl.Word().InsertImage(dummy_png, "fig1.png", "Figure 1").value();
  EXPECT(ctrl.Word().SetImageBlockWrapMode(img_blk, ImageWrapMode::SquareRight));
  EXPECT(ctrl.Document()->AsWord()->blocks[img_blk].image_wrap == ImageWrapMode::SquareRight);

  const std::size_t ch_blk = ctrl.Word().InsertChart(ChartKind::Bar, "Old Title", {"A", "B"}, {10.0, 20.0}).value();
  EXPECT(ctrl.Word().EditChartBlockData(ch_blk, "Revenue 2026", ChartKind::Line, {"Q1", "Q2", "Q3"}, {100.0, 180.0, 260.0}));
  const auto& ch = ctrl.Document()->AsWord()->blocks[ch_blk].chart;
  EXPECT(ch.title == "Revenue 2026" && ch.kind == ChartKind::Line && ch.values.size() == 3 &&
         std::fabs(ch.values[2] - 260.0) < 0.01);

  // Paragraph pagination flags round-trip + evenly distributed table columns
  const std::size_t p_blk = ctrl.Word().AddParagraph("Chapter 2 Start", 1).value();
  ctrl.Word().SelectBlock(p_blk);
  EXPECT(ctrl.Word().SetPagination(true, true));
  const std::size_t t_blk = ctrl.Word().InsertTable(2, 3).value();
  EXPECT(ctrl.Word().DistributeTableColumnsEvenly(t_blk));
  const auto& tbl = ctrl.Document()->AsWord()->blocks[t_blk].table;
  EXPECT(tbl.col_widths_pt.size() == 3 && std::fabs(tbl.col_widths_pt[0] - tbl.col_widths_pt[2]) < 0.01);

  auto saved = ctrl.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded() && reopened->AsWord() != nullptr);
  bool found_pbb = false;
  for (const auto& b : reopened->AsWord()->blocks) {
    if (b.kind == BlockKind::Paragraph && b.paragraph.PlainText() == "Chapter 2 Start") {
      found_pbb = (b.paragraph.page_break_before && b.paragraph.keep_with_next);
    }
  }
  EXPECT(found_pbb);

  // Structured Table of Contents: insert, no-duplicate update, configure depth, and DOCX <w:sdt> round-trip
  ctrl.Word().AddParagraph("Subtopic A", 2);
  ctrl.Word().AddParagraph("Deep Detail", 3);
  const std::size_t toc_idx = ctrl.Word().InsertTableOfContents("Contents", 2, true).value();
  EXPECT(ctrl.Document()->AsWord()->blocks[toc_idx].kind == BlockKind::Toc);
  EXPECT(ctrl.Document()->AsWord()->blocks[toc_idx].toc.title == "Contents");
  EXPECT(ctrl.Document()->AsWord()->blocks[toc_idx].toc.max_level == 2);
  const std::size_t cnt_lvl2 = ctrl.Document()->AsWord()->blocks[toc_idx].toc.entries.size();
  EXPECT(ctrl.Word().ConfigureTableOfContents(toc_idx, "Document TOC", 3, true));
  EXPECT(ctrl.Document()->AsWord()->blocks[toc_idx].toc.entries.size() > cnt_lvl2);
  // Calling InsertTableOfContents again updates in place instead of inserting a second TOC block
  EXPECT(ctrl.Word().InsertTableOfContents() == toc_idx);
  auto toc_saved = ctrl.SaveToBytes();
  EXPECT(toc_saved.Succeeded());
  auto toc_reopened = OfficeDocument::Open(toc_saved.Value());
  EXPECT(toc_reopened.Succeeded() && toc_reopened->AsWord() != nullptr);
  bool found_toc = false;
  for (const auto& b : toc_reopened->AsWord()->blocks) {
    if (b.kind == BlockKind::Toc && b.toc.title == "Document TOC" && b.toc.max_level == 3 && !b.toc.entries.empty()) {
      found_toc = true;
    }
  }
  EXPECT(found_toc);

  // Header/Footer editing mode, different first page, variant headers, and DOCX <w:titlePg/> round-trip
  ctrl.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Header);
  EXPECT(ctrl.Word().HeaderFooterEditMode() == HeaderFooterEditTarget::Header);
  EXPECT(ctrl.Word().SetHeaderFooterOptions({true, true, PageNumberFormat::ChinesePageOf, ParagraphAlign::Center, ParagraphAlign::Left, ParagraphAlign::Right}));
  EXPECT(ctrl.Word().SetVariantHeaderFooter(HeaderFooterVariant::First, "Cover Page Header", "Cover Footer"));
  EXPECT(ctrl.Word().SetVariantHeaderFooter(HeaderFooterVariant::Even, "Even Running Header", "Even Footer"));
  ctrl.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::None);
  EXPECT(ctrl.Word().HeaderFooterEditMode() == HeaderFooterEditTarget::None);
  auto hf_saved = ctrl.SaveToBytes();
  EXPECT(hf_saved.Succeeded());
  auto hf_reopened = OfficeDocument::Open(hf_saved.Value());
  EXPECT(hf_reopened.Succeeded() && hf_reopened->AsWord() != nullptr);
  EXPECT(hf_reopened->AsWord()->different_first_page);
  EXPECT(hf_reopened->AsWord()->page_number_format == PageNumberFormat::ChinesePageOf);
  EXPECT(hf_reopened->AsWord()->first_page_header_text == "Cover Page Header");

  // SectionBreak (landscape 2-col section) + Formatting Marks toggle + Footnote edit/delete + DOCX round-trip
  ctrl.Word().SetShowFormattingMarks(true);
  EXPECT(ctrl.Word().ShowFormattingMarks());
  const std::size_t sb_idx = ctrl.Word().InsertSectionBreak(true, true, 2).value();
  EXPECT(ctrl.Document()->AsWord()->blocks[sb_idx].kind == BlockKind::SectionBreak);
  EXPECT(ctrl.Document()->AsWord()->sections.size() >= 2);
  EXPECT(ctrl.Document()->AsWord()->sections.back().landscape && ctrl.Document()->AsWord()->sections.back().columns == 2);
  const std::size_t fn_index = ctrl.Word().InsertFootnote("Initial footnote").value();
  EXPECT(fn_index == 0);
  EXPECT(ctrl.Word().EditFootnote(fn_index, "Updated footnote text"));
  EXPECT(ctrl.Document()->AsWord()->footnotes[fn_index].PlainText() == "Updated footnote text");
  auto sb_saved = ctrl.SaveToBytes();
  EXPECT(sb_saved.Succeeded());
  auto sb_reopened = OfficeDocument::Open(sb_saved.Value());
  EXPECT(sb_reopened.Succeeded() && sb_reopened->AsWord() != nullptr);
  bool found_sb = false;
  for (const auto& b : sb_reopened->AsWord()->blocks) {
    if (b.kind == BlockKind::SectionBreak) found_sb = true;
  }
  EXPECT(found_sb);
  EXPECT(ctrl.Word().DeleteFootnote(fn_index));
}

void TestPptMultiSelectAlignRotateAndTableEdit() {
  std::cout << "[TEST] C6: PPT Multi-Select, Align/Distribute, Rotation & Table Cell Edit...\n";
  OfficeController ctrl(OfficeDocument::CreatePresentation("Design Deck"));
  ctrl.Presentation().AddShape(SlideShapeKind::Rectangle, "Box A");
  const auto a = *ctrl.Presentation().SelectedElementIndex();
  ctrl.Presentation().SetElementBounds(a, {60.0, 120.0, 120.0, 60.0});
  ctrl.Presentation().AddShape(SlideShapeKind::RoundedRect, "Box B");
  const auto b = *ctrl.Presentation().SelectedElementIndex();
  ctrl.Presentation().SetElementBounds(b, {280.0, 200.0, 120.0, 60.0});
  ctrl.Presentation().AddShape(SlideShapeKind::Ellipse, "Box C");
  const auto c = *ctrl.Presentation().SelectedElementIndex();
  ctrl.Presentation().SetElementBounds(c, {600.0, 310.0, 120.0, 60.0});

  // Multi-select + Distribute Horizontally + Align Top + Batch Move + Rotation
  ctrl.Presentation().SetSelectedElements({a, b, c});
  EXPECT(ctrl.Presentation().SelectedElements().size() == 3);
  EXPECT(ctrl.Presentation().AlignElements(SlideAlignment::DistributeHorizontal));
  const auto& els1 = ctrl.Document()->AsPresentation()->slides[0].elements;
  EXPECT(std::fabs(els1[b].x_pt - 330.0) < 0.5);
  EXPECT(ctrl.Presentation().AlignElements(SlideAlignment::Top));
  EXPECT(std::fabs(ctrl.Document()->AsPresentation()->slides[0].elements[c].y_pt - 120.0) < 0.5);
  EXPECT(ctrl.Presentation().MoveElementsBy({a, b}, 20.0, 10.0));
  EXPECT(std::fabs(ctrl.Document()->AsPresentation()->slides[0].elements[a].x_pt - 80.0) < 0.5);
  EXPECT(ctrl.Presentation().RotateElement(a, 45.0));
  EXPECT(std::fabs(ctrl.Document()->AsPresentation()->slides[0].elements[a].rotation_deg - 45.0) < 0.1);

  // In-place table cell editing + batch remove
  EXPECT(ctrl.Presentation().AddTable(2, 2));
  const auto tbl_idx = *ctrl.Presentation().SelectedElementIndex();
  EXPECT(ctrl.Presentation().EditActiveTableCell(tbl_idx, 1, 1, "Q4 Target"));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[tbl_idx].table->rows[1].cells[1].PlainText() == "Q4 Target");

  const std::size_t before_del = ctrl.Document()->AsPresentation()->slides[0].elements.size();
  ctrl.Presentation().SetSelectedElements({a, b});
  EXPECT(ctrl.Presentation().RemoveSelectedElements());
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements.size() == before_del - 2);

  // Step Z-order, RotateSelectedSlideElementsBy +90, and Hide Slide toggle
  ctrl.Presentation().AddShape(SlideShapeKind::Rectangle, "Front");
  const auto front_idx = *ctrl.Presentation().SelectedElementIndex();
  EXPECT(ctrl.Presentation().StepElementZ(front_idx, false));
  EXPECT(*ctrl.Presentation().SelectedElementIndex() == front_idx - 1);
  EXPECT(ctrl.Presentation().RotateSelectedElementsBy(90.0));
  EXPECT(std::fabs(ctrl.Document()->AsPresentation()->slides[0].elements[*ctrl.Presentation().SelectedElementIndex()].rotation_deg - 90.0) < 0.01);
  EXPECT(ctrl.Presentation().ToggleActiveSlideHidden());
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].hidden);
  EXPECT(ctrl.Presentation().ToggleActiveSlideHidden());
  EXPECT(!ctrl.Document()->AsPresentation()->slides[0].hidden);
}

void TestStressLargeXlsxAndResilience() {
  std::cout << "[TEST] C7: 100,000-Row Streaming XLSX Benchmark, CJK Round-Trip & Resilience...\n";

  // 1. 100,000-row x 4-col streaming XLSX benchmark (400,000 cells!)
  std::string sheet_xml;
  sheet_xml.reserve(16u * 1024u * 1024u);
  sheet_xml.append(
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
      "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>ID</t></is></c>"
      "<c r=\"B1\" t=\"inlineStr\"><is><t>Dept</t></is></c>"
      "<c r=\"C1\" t=\"inlineStr\"><is><t>Amount</t></is></c>"
      "<c r=\"D1\" t=\"inlineStr\"><is><t>Tax</t></is></c></row>");
  for (std::uint32_t r = 2; r <= 100001; ++r) {
    const std::string rs = std::to_string(r);
    sheet_xml.append("<row r=\"").append(rs).append("\">");
    sheet_xml.append("<c r=\"A").append(rs).append("\"><v>").append(std::to_string(r - 1)).append("</v></c>");
    sheet_xml.append("<c r=\"B").append(rs).append("\" t=\"inlineStr\"><is><t>R&amp;D</t></is></c>");
    sheet_xml.append("<c r=\"C").append(rs).append("\"><v>").append(std::to_string((r % 97) * 125)).append("</v></c>");
    sheet_xml.append("<c r=\"D").append(rs).append("\"><v>").append(std::to_string((r % 13) * 10)).append("</v></c>");
    sheet_xml.append("</row>");
  }
  sheet_xml.append("</sheetData></worksheet>");

  const std::vector<internal::ZipWriteEntry> entries = {
      {"[Content_Types].xml",
       ToBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
               "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
               "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
               "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
               "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
               "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
               "</Types>"),
       true},
      {"_rels/.rels",
       ToBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
               "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
               "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
               "</Relationships>"),
       true},
      {"xl/workbook.xml",
       ToBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
               "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
               "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
               "<sheets><sheet name=\"Big100K\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"),
       true},
      {"xl/_rels/workbook.xml.rels",
       ToBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
               "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
               "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
               "</Relationships>"),
       true},
      {"xl/worksheets/sheet1.xml", ToBytes(sheet_xml), true},
  };
  auto big_zip = internal::BuildZipArchive(entries);
  EXPECT(big_zip.Succeeded());

  const auto t0 = std::chrono::steady_clock::now();
  auto pkg = OfficePackage::Open(big_zip.Value());
  EXPECT(pkg.Succeeded());
  auto reader = pkg->OpenWorkbookReader();
  EXPECT(reader.Succeeded());
  std::size_t row_count = 0;
  std::uint32_t last_row_idx = 0;
  auto sres = reader->StreamRows(0, [&](const SheetRow& row) -> bool {
    ++row_count;
    last_row_idx = row.row_index;
    return true;
  });
  const double ms = std::chrono::duration<double, std::milli>(std::chrono::steady_clock::now() - t0).count();
  std::cout << "  -> Streamed " << row_count << " rows (400k cells) in " << ms << " ms\n";
  EXPECT(sres.Succeeded() && row_count == 100001 && last_row_idx == 100001);

  // 2. Complex CJK cross-sheet formula + Markdown/JSON/Chunk export + PrintableDocument
  OfficeController cjk(OfficeDocument::CreateWorkbook("财务总表2026"));
  cjk.Spreadsheet().RenameActiveSheet("华东区");
  cjk.Spreadsheet().EditCell(1, 1, "项目");
  cjk.Spreadsheet().EditCell(1, 2, "预算");
  cjk.Spreadsheet().EditCell(2, 1, "研发中心");
  cjk.Spreadsheet().EditCell(2, 2, "88000");
  cjk.Spreadsheet().AddSheet("汇总");
  cjk.Spreadsheet().EditCell(1, 1, "='华东区'!B2*1.2");
  EXPECT(std::fabs(*cjk.Document()->AsWorkbook()->sheets[1].CellAt(1, 1)->numeric_value - 105600.0) < 0.01);
  // Circular / div-by-zero formula resilience (must not hang or crash!)
  cjk.Spreadsheet().EditCell(2, 1, "=10/0");
  EXPECT(cjk.Document()->AsWorkbook()->sheets[1].CellAt(2, 1)->type == CellValueType::Error);
  cjk.Spreadsheet().EditCell(3, 1, "=A4+1");
  cjk.Spreadsheet().EditCell(4, 1, "=A3+1");
  EXPECT(cjk.Document()->AsWorkbook()->sheets[1].CellAt(3, 1) != nullptr);

  auto cjk_saved = cjk.Document()->SaveToBytes();
  EXPECT(cjk_saved.Succeeded());
  auto cjk_reloaded = OfficeDocument::Open(cjk_saved.Value());
  EXPECT(cjk_reloaded.Succeeded());
  EXPECT(cjk_reloaded->AsWorkbook()->sheets[0].name == "华东区");
  EXPECT(cjk_reloaded->AsWorkbook()->sheets[0].CellAt(2, 1)->DisplayText() == "研发中心");

  EXPECT(OfficeExporter::ToMarkdown(cjk_reloaded.Value()).find("研发中心") != std::string::npos);
  EXPECT(OfficeExporter::ToJson(cjk_reloaded.Value()).find("华东区") != std::string::npos);

  // 3. Adversarial / malformed archive resilience
  const huxerui::Bytes garbage = {std::byte{0x50}, std::byte{0x4B}, std::byte{0x03}, std::byte{0x04}, std::byte{0xFF}};
  EXPECT(!OfficeDocument::Open(garbage).Succeeded());
  const std::vector<internal::ZipWriteEntry> broken_entries = {
      {"[Content_Types].xml", ToBytes("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>"), true},
      {"word/document.xml", ToBytes("<w:document><w:body><w:p>UNCLOSED"), true},
  };
  auto broken_zip = internal::BuildZipArchive(broken_entries);
  EXPECT(broken_zip.Succeeded());
  EXPECT(!OfficeDocument::Open(broken_zip.Value()).Succeeded());

  // 4. Large >7.2 MB encrypted OOXML round-trip exercising chained multi-sector OLE2 DIFAT (>109 FAT sectors)
  OfficeDocument big_doc = OfficeDocument::CreateWord("Large Encrypted DIFAT");
  big_doc.AppendParagraph("Verified multi-sector DIFAT encrypted payload");
  OfficeController big_enc(std::move(big_doc));
  huxerui::Bytes big_blob(7U * 1024U * 1024U + 300U * 1024U);
  std::uint32_t rng = 0x12345678U;
  for (std::size_t i = 0; i < big_blob.size(); ++i) {
    rng ^= rng << 13;
    rng ^= rng >> 17;
    rng ^= rng << 5;
    big_blob[i] = static_cast<std::byte>(rng & 0xFFU);
  }
  EXPECT(big_enc.Word().InsertImage(big_blob, "big.png", "Large Binary Asset").has_value());
  WriteOptions big_wopts;
  big_wopts.compress = false; // keep payload >7.2 MB so CFBF requires >115 FAT sectors -> chained DIFAT sector(s)
  big_wopts.password = "BigDifat#2026";
  auto big_enc_bytes = big_enc.Document()->SaveToBytes(big_wopts);
  EXPECT(big_enc_bytes.Succeeded());
  EXPECT(big_enc_bytes->size() > 7U * 1024U * 1024U);
  // Header num_difat (offset 72) must be >= 1
  const auto* hdr = reinterpret_cast<const std::uint8_t*>(big_enc_bytes->data());
  const std::uint32_t num_difat = static_cast<std::uint32_t>(hdr[72]) |
                                  (static_cast<std::uint32_t>(hdr[73]) << 8) |
                                  (static_cast<std::uint32_t>(hdr[74]) << 16) |
                                  (static_cast<std::uint32_t>(hdr[75]) << 24);
  EXPECT(num_difat >= 1);
  ParseOptions big_popts;
  big_popts.open.password = "BigDifat#2026";
  auto big_reopened = OfficeDocument::Open(big_enc_bytes.Value(), big_popts);
  EXPECT(big_reopened.Succeeded());
  EXPECT(OfficeExporter::ToPlainText(big_reopened.Value()).find("Verified multi-sector DIFAT encrypted payload") != std::string::npos);
}

TEST_CASE("Running text edits preserve paragraph formatting, page fields and variants", "[word][running_text]") {
  auto doc = OfficeDocument::CreateWord();
  auto& w = *doc.AsWord();
  w.different_first_page = w.different_odd_even = w.show_page_numbers = true;
  const OfficeParagraph original{.runs = {{.text = "abc", .bold = true}, {.text = "DEF", .italic = true},
                                          {.page_field = PageField::Current}}};
  w.header_text = w.first_page_footer_text = w.even_page_header_text = "abcDEF";
  w.headers_footers = {{.paragraphs = {original}},
                       {.is_footer = true, .kind = HeaderFooterVariant::First, .paragraphs = {original}},
                       {.kind = HeaderFooterVariant::Even, .paragraphs = {original}}};
  OfficeController ctrl(std::move(doc));
  const auto word = ctrl.Word();
  REQUIRE(word.SetHeaderFooter("abcDEF", "", true));
  REQUIRE(word.SetVariantHeaderFooter(HeaderFooterVariant::First, "", "abcDEF"));
  CHECK_FALSE(ctrl.IsDirty());
  CHECK_FALSE(ctrl.CanUndo());
  REQUIRE(word.SetHeaderFooter("aXF", "", true));
  REQUIRE(word.SetVariantHeaderFooter(HeaderFooterVariant::First, "", "abcYF"));
  REQUIRE(word.SetVariantHeaderFooter(HeaderFooterVariant::Even, "aXF", ""));
  CHECK(ctrl.UndoCount() == 3);
  auto verify = [](const WordDocument& current) {
    CHECK(current.header_text == "aXF");
    CHECK(current.first_page_footer_text == "abcYF");
    CHECK(current.even_page_header_text == "aXF");
    for (const auto& part : current.headers_footers) {
      if (part.PlainText().empty()) continue;
      REQUIRE(part.paragraphs.size() == 1);
      const auto& runs = part.paragraphs[0].runs;
      REQUIRE(runs.size() == 3);
      CHECK(runs[0].text == (part.is_footer ? "abc" : "aX"));
      CHECK(runs[0].bold);
      CHECK(runs[1].text == (part.is_footer ? "YF" : "F"));
      CHECK(runs[1].italic);
      CHECK(runs[2].page_field == PageField::Current);
    }
  };
  verify(*ctrl.Document()->AsWord());
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWord()->headers_footers.back().paragraphs[0] == original);
  REQUIRE(ctrl.Redo());
  auto bytes = ctrl.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  verify(*reopened->AsWord());
  REQUIRE(word.SetHeaderFooter("aXF", "", false));
  CHECK_FALSE(ctrl.Document()->AsWord()->show_page_numbers);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWord()->show_page_numbers);
}

TEST_CASE("Speaker notes retain styled ranges, hyperlinks and blank lines through PPTX", "[presentation][running_text]") {
  auto deck = OfficeDocument::CreatePresentation();
  auto& notes = deck.AsPresentation()->slides[0].notes;
  notes = {OfficeParagraph{.runs = {{.text = "abc", .bold = true}, {.text = "DEF", .italic = true}}},
           OfficeParagraph{.runs = {{.text = "link", .underline = true, .hyperlink = "https://example.com/"}}}};
  notes[0].align = ParagraphAlign::Center;
  REQUIRE(deck.SetSlideNotes(0, "aXF\nlink"));
  REQUIRE(notes[0].runs.size() == 2);
  CHECK(notes[0].runs[0].bold);
  CHECK(notes[0].runs[1].italic);
  OfficeController ctrl(std::move(deck));
  const auto ppt = ctrl.Presentation();
  REQUIRE(ppt.EditActiveSlideNotes("aXF\nlink"));
  CHECK_FALSE(ctrl.IsDirty());
  CHECK_FALSE(ctrl.CanUndo());
  REQUIRE(ppt.EditActiveSlideNotes("aXF\n\nlink"));
  CHECK(ctrl.UndoCount() == 1);
  auto verify = [](const Slide& slide) {
    REQUIRE(slide.NotesText() == "aXF\n\nlink");
    REQUIRE(slide.notes.size() == 3);
    CHECK(slide.notes[0].align == ParagraphAlign::Center);
    const auto& runs = slide.notes[0].runs;
    REQUIRE(runs.size() == 2);
    CHECK(runs[0].text == "aX");
    CHECK(runs[0].bold);
    CHECK(runs[1].text == "F");
    CHECK(runs[1].italic);
    REQUIRE(slide.notes[2].runs.size() == 1);
    CHECK(slide.notes[2].runs[0].underline);
    CHECK(slide.notes[2].runs[0].hyperlink == "https://example.com/");
  };
  verify(ctrl.Document()->AsPresentation()->slides[0]);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsPresentation()->slides[0].NotesText() == "aXF\nlink");
  REQUIRE(ctrl.Redo());
  auto bytes = ctrl.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  verify(reopened->AsPresentation()->slides[0]);
  REQUIRE(ppt.EditActiveSlideNotes(""));
  CHECK(ctrl.Document()->AsPresentation()->slides[0].notes.empty());
  REQUIRE(ctrl.Undo());
  verify(ctrl.Document()->AsPresentation()->slides[0]);
}

TEST_CASE("Core: Document and session contracts", "[core]") { TestDocumentAndSessionContracts(); }
TEST_CASE("Core: Streaming load failure preserves session", "[core]") { TestStreamingLoadFailurePreservesSession(); }
TEST_CASE("Core: OLE2 and encrypted container probe", "[core][crypto]") { TestOle2AndEncryptedProbe(); }
TEST_CASE("Word: Style inheritance", "[word]") { TestWordStyleInheritance(); }
TEST_CASE("Word: Paragraph and table geometry", "[word]") { TestWordParagraphAndTableGeometry(); }
TEST_CASE("Presentation: Slide layout inheritance", "[presentation]") { TestSlideLayoutInheritance(); }
TEST_CASE("Spreadsheet: Theme and styles", "[spreadsheet]") { TestSpreadsheetThemeAndStyles(); }
TEST_CASE("Spreadsheet: Shared formulas", "[spreadsheet]") { TestSharedFormulas(); }
TEST_CASE("Word: Running fields", "[word]") { TestWordRunningFields(); }
TEST_CASE("Word: Round-trip streaming and WPS quirks", "[word][wps]") { TestDocxRoundTripStreamingAndWpsQuirks(); }
TEST_CASE("Core: Document part fallback with properties", "[core]") { TestDocumentPartFallbackWithProperties(); }
TEST_CASE("Spreadsheet: Huge XLSX streaming and formula eval", "[spreadsheet]") { TestHugeXlsxStreamingAndFormulaEval(); }
TEST_CASE("Presentation: Lazy reader and controller", "[presentation]") { TestPptxLazyReaderAndController(); }
TEST_CASE("Core: Interactive editing and formatting", "[core]") { TestInteractiveEditingAndFormatting(); }
TEST_CASE("Spreadsheet: High-fidelity OOXML round-trip", "[spreadsheet]") { TestXlsxHighFidelityRoundTrip(); }
TEST_CASE("Presentation: High-fidelity OOXML round-trip", "[presentation]") { TestPptxHighFidelityRoundTrip(); }
TEST_CASE("Word: High-fidelity OOXML round-trip", "[word]") { TestDocxHighFidelityRoundTrip(); }
TEST_CASE("Spreadsheet: Charts, hide, sort, and formula pick", "[spreadsheet]") { TestExcelChartsHideSortAndFormulaPick(); }
TEST_CASE("Word: Ruler margins, image wrap, and chart edit", "[word]") { TestWordRulerMarginsImageWrapAndChartEdit(); }
TEST_CASE("Presentation: Multi-select, align, rotate, and table edit", "[presentation]") { TestPptMultiSelectAlignRotateAndTableEdit(); }
TEST_CASE("Stress: Large XLSX streaming and DIFAT encryption resilience", "[stress][crypto]") { TestStressLargeXlsxAndResilience(); }
