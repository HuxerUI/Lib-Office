#include <huxerui/office.h>

#include "internal/zip.h"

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

int g_failures = 0;

void Check(bool cond, const char* expr, int line) {
  if (!cond) {
    std::cerr << "[FAIL] Line " << line << ": " << expr << "\n";
    ++g_failures;
  }
}

#define EXPECT(expr) Check(static_cast<bool>(expr), #expr, __LINE__)

std::vector<std::byte> ToBytes(std::string_view s) {
  std::vector<std::byte> out(s.size());
  if (!s.empty()) std::memcpy(out.data(), s.data(), s.size());
  return out;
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
  doc.Word()->blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = tbl});

  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());

  auto pkg_res = OfficePackage::Open(bytes.Value());
  EXPECT(pkg_res.Succeeded());
  EXPECT(pkg_res.Value().Format() == DocumentFormat::Docx);

  // Streaming WordReader
  auto wr = pkg_res.Value().OpenWordReader();
  EXPECT(wr.Succeeded());
  std::size_t streamed_blocks = 0;
  auto sres = wr.Value().StreamBlocks([&](const DocumentBlock&) {
    ++streamed_blocks;
    return true;
  });
  EXPECT(sres.Succeeded() && streamed_blocks == 4);

  auto parsed = pkg_res.Value().ReadDocument();
  EXPECT(parsed.Succeeded());
  EXPECT(parsed.Value().Word()->blocks.size() == 4);
  EXPECT(parsed.Value().Word()->blocks[3].table.rows[1].cells[0].row_span == 2);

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
  EXPECT(wps_doc.Value().Producer().producer == DocumentProducer::WpsOffice);
  EXPECT(wps_doc.Value().Word()->blocks[0].paragraph.heading_level == 1);
  const std::string plain = OfficeExporter::ToPlainText(wps_doc.Value());
  const std::size_t p1 = plain.find("去重文本框");
  EXPECT(p1 != std::string::npos && plain.find("去重文本框", p1 + 1) == std::string::npos);
}

void TestHugeXlsxStreamingAndFormulaEval() {
  std::cout << "Running TestHugeXlsxStreamingAndFormulaEval...\n";
  // Build a 5,000-row XLSX workbook and test streaming row reader, streaming CSV, and streaming LLM chunks!
  OfficeDocument doc = OfficeDocument::CreateWorkbook("HugeTest");
  auto& ws = doc.WorkbookData()->sheets[0];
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
  auto wb_reader = pkg_res.Value().OpenWorkbookReader();
  EXPECT(wb_reader.Succeeded());
  EXPECT(wb_reader.Value().Sheets().size() == 1);

  // Constant-memory streaming over all 5,001 rows
  std::size_t count = 0;
  double sum_col_b = 0.0;
  auto sres = wb_reader.Value().StreamRows(0, [&](const SheetRow& row) {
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
  auto slice = wb_reader.Value().ReadSheet(0, SheetReadOptions{.start_row = 100, .max_rows = 20});
  EXPECT(slice.Succeeded());
  EXPECT(slice.Value().rows.size() == 20);
  EXPECT(slice.Value().rows.front().row_index == 100);
  EXPECT(slice.Value().rows.back().row_index == 119);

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
  ctrl.EditCell(1, 1, "Item");
  ctrl.EditCell(1, 2, "Price");
  ctrl.EditCell(2, 1, "A");
  ctrl.EditCell(2, 2, "100");
  ctrl.EditCell(3, 1, "B");
  ctrl.EditCell(3, 2, "250");
  ctrl.EditCell(4, 1, "Total");
  ctrl.SelectCell(4, 2);
  ctrl.CommitFormulaBar("=SUM(B2:B3)*1.1");
  EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellByRef("B4")->numeric_value.has_value());
  EXPECT(std::fabs(*ctrl.Document()->WorkbookData()->sheets[0].CellByRef("B4")->numeric_value - 385.0) < 1e-6);

  // Live edit B2 -> B4 auto-recalculates!
  ctrl.EditCell(2, 2, "200");
  EXPECT(std::fabs(*ctrl.Document()->WorkbookData()->sheets[0].CellByRef("B4")->numeric_value - 495.0) < 1e-6);

  // Undo restores 385.0, Redo restores 495.0!
  EXPECT(ctrl.CanUndo() && ctrl.Undo());
  EXPECT(std::fabs(*ctrl.Document()->WorkbookData()->sheets[0].CellByRef("B4")->numeric_value - 385.0) < 1e-6);
  EXPECT(ctrl.CanRedo() && ctrl.Redo());
  EXPECT(std::fabs(*ctrl.Document()->WorkbookData()->sheets[0].CellByRef("B4")->numeric_value - 495.0) < 1e-6);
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
  auto reader = pkg.Value().OpenPresentationReader();
  EXPECT(reader.Succeeded());
  EXPECT(reader.Value().SlideCount() == 3);

  auto s2 = reader.Value().ReadSlide(1);
  EXPECT(s2.Succeeded() && s2.Value().title == "Agenda");

  // Controller slide operations + Search
  OfficeController ctrl(pkg.Value().ReadDocument().Value());
  ctrl.SetSearchQuery("Agenda");
  EXPECT(ctrl.SearchMatches().size() == 1);
  EXPECT(ctrl.ActiveSlideIndex() == 1);

  ctrl.EditActiveSlideTitle("Updated Agenda");
  EXPECT(ctrl.Document()->PresentationData()->slides[1].title == "Updated Agenda");
  EXPECT(ctrl.MoveActiveSlide(-1));
  EXPECT(ctrl.ActiveSlideIndex() == 0);
  EXPECT(ctrl.Document()->PresentationData()->slides[0].title == "Updated Agenda");
}

} // namespace

void TestInteractiveEditingAndFormatting() {
  std::cout << "Running TestInteractiveEditingAndFormatting...\n";
  // Word editing, formatting, table editing, track changes recording, replace
  {
    OfficeController ctrl(OfficeDocument::CreateWord("Spec Title"));
    ctrl.InsertParagraphAfter(0, "Alpha beta alpha");
    EXPECT(ctrl.SelectedBlockIndex() == 1);
    ctrl.SetSelectedParagraphFontFamily("Georgia");
    ctrl.SetSelectedParagraphHighlight("FFF59D");
    ctrl.ToggleSelectedParagraphSuperscript();
    ctrl.AdjustSelectedParagraphIndent(24.0);
    ctrl.SetSelectedParagraphLineSpacing(1.5);
    const auto& p = ctrl.Document()->Word()->blocks[1].paragraph;
    EXPECT(p.runs.front().font_family == "Georgia");
    EXPECT(p.runs.front().highlight == "FFF59D");
    EXPECT(p.runs.front().superscript);
    EXPECT(p.indent_left_pt > 0.0);
    EXPECT(p.line_spacing >= 1.49);

    const std::size_t replaced = ctrl.ReplaceAll("alpha", "gamma");
    EXPECT(replaced == 2);
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.PlainText() == "gamma beta gamma");

    ctrl.SetTrackChangesRecording(true);
    ctrl.EditParagraphText(1, "gamma updated");
    EXPECT(!ctrl.Document()->Word()->tracked_changes.empty());
    ctrl.SetTrackChangesRecording(false);

    const std::size_t tbl_idx = ctrl.InsertTable(2, 2);
    ctrl.EditTableCellText(tbl_idx, 1, 1, "Cell-2-2");
    EXPECT(ctrl.Document()->Word()->blocks[tbl_idx].table.rows[1].cells[1].PlainText() == "Cell-2-2");

    ctrl.SetWordPageMargins(36.0, 36.0);
    ctrl.SetWordPageSize(612.0, 792.0);
    ctrl.ToggleWordPageOrientation();
    EXPECT(ctrl.Document()->Word()->sections.front().landscape);
    ctrl.SetWordWatermark("CONFIDENTIAL");
    ctrl.SetWordPageColor("FFFDF5");
    ctrl.SetWordHeaderFooter("Spec Header", "Internal Footer", true);
    EXPECT(ctrl.Document()->Word()->watermark_text == "CONFIDENTIAL");
    EXPECT(ctrl.Document()->Word()->page_color_rgb == "FFFDF5");
    EXPECT(ctrl.Document()->Word()->header_text == "Spec Header");

    ctrl.SelectBlock(1);
    ctrl.SetSelectedParagraphFontSize(18.0);
    ctrl.SetSelectedParagraphShading("E0F0FF");
    EXPECT(ctrl.CopyFormatFromSelection());
    EXPECT(ctrl.HasCopiedFormat());
    ctrl.SelectBlock(0);
    EXPECT(ctrl.ApplyCopiedFormatToSelection());
    EXPECT(ctrl.Document()->Word()->blocks[0].paragraph.shading_rgb == "E0F0FF");
    ctrl.SetSelectedParagraphQuoteStyle();
    EXPECT(ctrl.Document()->Word()->blocks[0].paragraph.style_id == "Quote");
    ctrl.SetSelectedParagraphCodeStyle();
    EXPECT(ctrl.Document()->Word()->blocks[0].paragraph.style_id == "Code");
    ctrl.ToggleSelectedParagraphChecklist();
    EXPECT(ctrl.Document()->Word()->blocks[0].paragraph.list.has_value());

    ctrl.SelectBlock(1);
    ctrl.EditParagraphText(1, "hello office world");
    EXPECT(ctrl.TransformSelectedParagraphCase("upper"));
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.PlainText() == "HELLO OFFICE WORLD");
    EXPECT(ctrl.TransformSelectedParagraphCase("lower"));
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.PlainText() == "hello office world");
    EXPECT(ctrl.TransformSelectedParagraphCase("title"));
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.PlainText() == "Hello Office World");

    // True run-level UTF-16 selection formatting, split, merge, and formatting-preserving delta edits
    ctrl.SetWordSelection(1, 6, 12); // "Office"
    EXPECT(ctrl.ToggleSelectedParagraphBold());
    EXPECT(ctrl.SetSelectedParagraphColor("D32F2F"));
    EXPECT(ctrl.ActiveWordRunStyle().bold);
    EXPECT(ctrl.ActiveWordRunStyle().color_rgb == "D32F2F");
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.runs.size() >= 3);
    EXPECT(ctrl.CopySelectionText() == "Office");
    // Delta edit outside the bold run keeps the bold red run intact
    EXPECT(ctrl.EditParagraphText(1, "Hello Office World!"));
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.runs.size() >= 3);
    const std::size_t split_idx = ctrl.SplitParagraphAt(1, 6);
    EXPECT(split_idx == 2);
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.PlainText() == "Hello ");
    EXPECT(ctrl.Document()->Word()->blocks[2].paragraph.PlainText() == "Office World!");
    auto merged = ctrl.MergeParagraphWithPrevious(2);
    EXPECT(merged.has_value() && *merged == 6);
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.PlainText() == "Hello Office World!");

    // Cross-paragraph range selection, formatting, copy, and replacement
    const std::size_t p2 = ctrl.InsertParagraphAfter(1, "Second line text");
    EXPECT(p2 == 2);
    ctrl.SetWordRangeSelection(1, 6, 2, 6); // "Office World!\nSecond"
    EXPECT(ctrl.ActiveWordSelection().HasRange());
    EXPECT(ctrl.CopySelectionText() == "Office World!\nSecond");
    EXPECT(ctrl.ToggleSelectedParagraphItalic());
    EXPECT(ctrl.ReplaceWordSelection("Unified"));
    EXPECT(ctrl.Document()->Word()->blocks[1].paragraph.PlainText() == "Hello Unified line text");
    EXPECT(ctrl.WordPageCount() >= 1 && ctrl.ActiveWordPage() >= 1);

    // Lib-Print PrintableDocument pagination smoke test
    auto printable = ctrl.BuildPrintableDocument();
    EXPECT(static_cast<bool>(printable.paginate));
    auto pages = printable.paginate(huxerui::print::PageGeometry{
        .paper_size = {595.3F, 841.9F},
        .printable_area = {54.0F, 54.0F, 487.3F, 733.9F},
        .orientation = huxerui::print::Orientation::Portrait,
    });
    EXPECT(pages.Succeeded() && !pages.Value().empty());
    auto popts = ctrl.DefaultPrintOptions();
    EXPECT(!popts.title.empty());

    // Linked multi-tab session isolation
    OfficeController sibling = ctrl.CreateSession();
    sibling.Load(OfficeDocument::CreateWord("Tab 2"), "Tab2.docx");
    EXPECT(sibling.DisplayName() == "Tab2.docx");
    EXPECT(ctrl.DisplayName() != "Tab2.docx");

    ctrl.SelectTableCell(tbl_idx, 1, 1);
    EXPECT(ctrl.SelectedBlockIndex() == tbl_idx);
    EXPECT(ctrl.SelectedTableCell().first == 1 && ctrl.SelectedTableCell().second == 1);
    EXPECT(ctrl.ToggleTableBorders(tbl_idx));
    EXPECT(!ctrl.Document()->Word()->blocks[tbl_idx].table.show_borders);
    EXPECT(ctrl.ToggleTableBorders(tbl_idx));
    EXPECT(ctrl.Document()->Word()->blocks[tbl_idx].table.show_borders);

    EXPECT(ctrl.InsertTableRow(tbl_idx, 0, true));
    EXPECT(ctrl.Document()->Word()->blocks[tbl_idx].table.RowCount() == 3);
    EXPECT(ctrl.InsertTableColumn(tbl_idx, 0, true));
    EXPECT(ctrl.Document()->Word()->blocks[tbl_idx].table.ColCount() == 3);
    EXPECT(ctrl.SetTableCellFill(tbl_idx, 1, 1, "DCF4E5"));
    EXPECT(ctrl.ToggleTableHeaderRow(tbl_idx));
    EXPECT(ctrl.ToggleTableBandedRows(tbl_idx));
    EXPECT(ctrl.DeleteTableColumn(tbl_idx, 2));
    EXPECT(ctrl.DeleteTableRow(tbl_idx, 2));

    const std::size_t img_blk = ctrl.InsertImage({std::byte{0x89}, std::byte{0x50}}, "chart.png", "Figure 1");
    EXPECT(ctrl.Document()->Word()->blocks[img_blk].kind == BlockKind::Image);
    EXPECT(ctrl.ResizeImageBlock(img_blk, 65.0));
    const std::size_t vid_blk = ctrl.InsertVideo("Demo.mp4", "media/demo.mp4", "01:45");
    EXPECT(ctrl.Document()->Word()->blocks[vid_blk].kind == BlockKind::Video);
    const std::size_t ch_blk = ctrl.InsertChart(ChartKind::Bar, "Sales", {"Q1", "Q2"}, {10.0, 20.0});
    EXPECT(ctrl.Document()->Word()->blocks[ch_blk].kind == BlockKind::Chart);
    EXPECT(ctrl.SetWordChartKind(ch_blk, ChartKind::Pie));
    EXPECT(ctrl.Document()->Word()->blocks[ch_blk].chart.kind == ChartKind::Pie);
    const std::size_t lnk_blk = ctrl.InsertHyperlink("Docs", "https://huxerui.org");
    EXPECT(ctrl.Document()->Word()->blocks[lnk_blk].kind == BlockKind::Paragraph);
    const std::size_t hr_blk = ctrl.InsertHorizontalRule();
    EXPECT(ctrl.Document()->Word()->blocks[hr_blk].kind == BlockKind::HorizontalRule);

    ctrl.AddWordComment("Reviewer", "Looks good!");
    EXPECT(ctrl.Document()->Word()->comments.size() == 1);
  }

  // Excel formatting, sorting, row/col editing, number format, freeze, charts, dedup
  {
    OfficeController ctrl(OfficeDocument::CreateWorkbook("Budget"));
    ctrl.SelectCell(1, 1);
    ctrl.CommitFormulaBar("Item");
    ctrl.SelectCell(1, 2);
    ctrl.CommitFormulaBar("Cost");
    ctrl.SelectCell(2, 1);
    ctrl.CommitFormulaBar("Zebra");
    ctrl.SelectCell(2, 2);
    ctrl.CommitFormulaBar("250");
    ctrl.SelectCell(3, 1);
    ctrl.CommitFormulaBar("Apple");
    ctrl.SelectCell(3, 2);
    ctrl.CommitFormulaBar("100");

    ctrl.SelectCell(2, 2);
    ctrl.ToggleActiveCellBold();
    ctrl.ToggleActiveCellUnderline();
    ctrl.SetActiveCellFontFamily("Consolas");
    ctrl.SetActiveCellFontSize(14.0);
    ctrl.SetActiveCellFillColor("DCF4E5");
    ctrl.FormatActiveCellNumber("cny");
    const auto* c22 = ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 2);
    EXPECT(c22 != nullptr);
    if (c22) {
      EXPECT(c22->bold);
      EXPECT(c22->underline);
      EXPECT(c22->font_family == "Consolas");
      EXPECT(c22->fill_rgb == "DCF4E5");
      EXPECT(c22->formatted_value.find("250.00") != std::string::npos);
    }

    ctrl.SelectCell(2, 2);
    ctrl.ToggleActiveCellWrapText();
    ctrl.ApplyActiveCellStylePreset("good");
    const auto* styled = ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 2);
    EXPECT(styled != nullptr && styled->wrap_text && styled->fill_rgb == "C6EFCE");
    ctrl.ApplyActiveCellStylePreset("normal");
    const auto* reset_cell = ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 2);
    EXPECT(reset_cell != nullptr && reset_cell->fill_rgb.empty());

    ctrl.SetShowFormulas(true);
    EXPECT(ctrl.ShowFormulas());
    ctrl.SetShowFormulas(false);

    EXPECT(ctrl.InsertChartFromSelection(ChartKind::Bar));
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].charts.size() == 1);
    EXPECT(ctrl.SetSheetChartKind(0, ChartKind::Line));
    EXPECT(ctrl.RemoveSheetChart(0));

    ctrl.SelectCell(2, 1);
    ctrl.SortActiveSheetByColumn(true);
    const auto* sorted_first = ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1);
    EXPECT(sorted_first != nullptr && sorted_first->DisplayText() == "Apple");

    ctrl.SelectCell(4, 2);
    ctrl.InsertFunctionAtActiveCell("SUM");
    const auto* sum_cell = ctrl.Document()->WorkbookData()->sheets[0].CellAt(4, 2);
    EXPECT(sum_cell != nullptr);
    if (sum_cell) {
      EXPECT(sum_cell->DisplayText() == "350");
    }

    ctrl.ToggleFreezeTopRow();
    EXPECT(ctrl.IsTopRowFrozen());
    ctrl.SelectCell(2, 1);
    ctrl.InsertColumnAtSelection();
    const auto* shifted = ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 2);
    EXPECT(shifted != nullptr && shifted->DisplayText() == "Apple");
    EXPECT(ctrl.DeleteColumnAtSelection());
    ctrl.DeleteRowAtSelection();
    const auto* after_del = ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1);
    EXPECT(after_del != nullptr && after_del->DisplayText() == "Zebra");

    ctrl.DuplicateActiveSheet();
    EXPECT(ctrl.Document()->WorkbookData()->sheets.size() == 2);
    EXPECT(ctrl.DeleteActiveSheet());
    EXPECT(ctrl.Document()->WorkbookData()->sheets.size() == 1);
  }

  // Presentation editing, duplicate, layout, objects, media, charts, transitions, sorter, slideshow
  {
    OfficeController ctrl(OfficeDocument::CreatePresentation("Launch"));
    ctrl.DuplicateActiveSlide();
    EXPECT(ctrl.Document()->PresentationData()->slides.size() == 2);
    ctrl.SetActiveSlideLayout("Two Column");
    EXPECT(ctrl.Document()->PresentationData()->slides[1].layout_name == "Two Column");
    ctrl.AddTextBoxToActiveSlide("Callout note");
    ctrl.AddTableToActiveSlide(2, 2);
    const std::size_t tbl_el = ctrl.Document()->PresentationData()->slides[1].elements.size() - 1;
    ctrl.EditActiveSlideTableCell(tbl_el, 0, 1, "Q4");
    EXPECT(ctrl.Document()->PresentationData()->slides[1].elements[tbl_el].table->rows[0].cells[1].PlainText() ==
           "Q4");
    EXPECT(ctrl.InsertSlideTableRow(tbl_el, 0, true));
    EXPECT(ctrl.InsertSlideTableColumn(tbl_el, 0, true));
    EXPECT(ctrl.DeleteSlideTableRow(tbl_el, 2));
    EXPECT(ctrl.DeleteSlideTableColumn(tbl_el, 2));
    EXPECT(ctrl.AddImageToActiveSlide({std::byte{0x89}, std::byte{0x50}}, "slide.png", "Diagram"));
    EXPECT(ctrl.AddVideoToActiveSlide("Promo.mp4", "promo.mp4", "02:00"));
    EXPECT(ctrl.AddChartToActiveSlide(ChartKind::Bar, "Growth"));
    const std::size_t ch_el = ctrl.Document()->PresentationData()->slides[1].elements.size() - 1;
    EXPECT(ctrl.SetSlideChartKind(ch_el, ChartKind::Pie));
    EXPECT(ctrl.RemoveSlideElement(ch_el));
    EXPECT(ctrl.SetActiveSlideTransition("fade"));
    EXPECT(ctrl.SetActiveSlideBackground("F8FAFC"));
    EXPECT(ctrl.SetPresentationAspectRatio(false));
    EXPECT(ctrl.Document()->PresentationData()->slide_width_pt < 800.0);
    ctrl.SetSlideSorterMode(true);
    EXPECT(ctrl.SlideSorterMode());
    ctrl.SetSlideSorterMode(false);
    ctrl.SetPresentationTheme("midnight");
    EXPECT(ctrl.PresentationTheme() == "midnight");
    ctrl.SetPresenting(true);
    EXPECT(ctrl.IsPresenting());
    ctrl.SetPresenting(false);
    EXPECT(!ctrl.IsPresenting());
  }

  // Word cross-table continuous range selection: copy + formatting across paragraph -> table -> paragraph
  {
    OfficeController ctrl(OfficeDocument::CreateWord("Cross Table"));
    const std::size_t p_top = ctrl.AddParagraph("Top intro");
    const std::size_t tbl_idx = ctrl.InsertTable(2, 2);
    ctrl.EditTableCellText(tbl_idx, 0, 0, "ColA");
    ctrl.EditTableCellText(tbl_idx, 0, 1, "ColB");
    ctrl.EditTableCellText(tbl_idx, 1, 0, "Val1");
    ctrl.EditTableCellText(tbl_idx, 1, 1, "Val2");
    const std::size_t p_bot = ctrl.AddParagraph("Bottom outro");

    ctrl.SetWordRangeSelection(p_top, 4, p_bot, 6);
    const std::string copied = ctrl.CopySelectionText();
    EXPECT(copied.find("intro") != std::string::npos);
    EXPECT(copied.find("ColA\tColB") != std::string::npos);
    EXPECT(copied.find("Val1\tVal2") != std::string::npos);
    EXPECT(copied.find("Bottom") != std::string::npos);

    EXPECT(ctrl.ToggleSelectedParagraphBold());
    const auto& tbl = ctrl.Document()->Word()->blocks[tbl_idx].table;
    EXPECT(!tbl.rows[1].cells[0].paragraphs.empty());
    EXPECT(!tbl.rows[1].cells[0].paragraphs[0].runs.empty());
    EXPECT(tbl.rows[1].cells[0].paragraphs[0].runs[0].bold);
  }

  // Word table cell sub-range rich formatting, style-preserving edit, and multi-paragraph cells
  {
    OfficeController ctrl(OfficeDocument::CreateWord("Rich Table Cell"));
    const std::size_t tbl_idx = ctrl.InsertTable(2, 2);
    ctrl.EditTableCellText(tbl_idx, 1, 0, "Hello Rich Table");
    ctrl.EditTableCellText(tbl_idx, 1, 1, "Other Cell");

    // Select only "Rich" [6, 10) inside cell (1, 0) and apply bold + yellow highlight
    ctrl.SetTableCellSelection(tbl_idx, 1, 0, 6, 1, 0, 10);
    EXPECT(ctrl.CopySelectionText() == "Rich");
    EXPECT(ctrl.ToggleSelectedParagraphBold());
    EXPECT(ctrl.SetSelectedParagraphHighlight("FFF59D"));

    const auto& c10 = ctrl.Document()->Word()->blocks[tbl_idx].table.rows[1].cells[0];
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
    const auto& c11 = ctrl.Document()->Word()->blocks[tbl_idx].table.rows[1].cells[1];
    EXPECT(!c11.paragraphs[0].runs[0].bold);
    EXPECT(c11.paragraphs[0].runs[0].highlight.empty());

    // ActiveWordRunStyle inside cell (1, 0) at offset 7 must report bold + highlight!
    ctrl.SetTableCellSelection(tbl_idx, 1, 0, 7, 1, 0, 7);
    const OfficeRun sampled = ctrl.ActiveWordRunStyle();
    EXPECT(sampled.bold);
    EXPECT(sampled.highlight == "FFF59D");

    // Style-preserving edit + multi-paragraph split inside table cell
    EXPECT(ctrl.ReplaceTableCellRange(tbl_idx, 1, 0, 10, 10, "\nSecond"));
    const auto& c10_after = ctrl.Document()->Word()->blocks[tbl_idx].table.rows[1].cells[0];
    EXPECT(c10_after.paragraphs.size() == 2);
    EXPECT(c10_after.paragraphs[0].PlainText() == "Hello Rich");
    EXPECT(c10_after.paragraphs[1].PlainText() == "Second Table");
    EXPECT(c10_after.paragraphs[0].runs[1].bold);
    EXPECT(c10_after.paragraphs[0].runs[1].highlight == "FFF59D");

    // Table merge, split, column/row resize, vertical align, and border presets
    const std::size_t m_tbl = ctrl.InsertTable(3, 3);
    ctrl.EditTableCellText(m_tbl, 1, 0, "A1");
    ctrl.EditTableCellText(m_tbl, 1, 1, "B1");
    ctrl.EditTableCellText(m_tbl, 2, 0, "A2");
    ctrl.SetTableCellSelection(m_tbl, 1, 0, 0, 2, 1, 0);
    EXPECT(ctrl.MergeSelectedTableCells(m_tbl));
    const auto& mt = ctrl.Document()->Word()->blocks[m_tbl].table;
    EXPECT(mt.rows[1].cells[0].row_span == 2);
    EXPECT(mt.rows[1].cells[0].col_span == 2);
    EXPECT(mt.rows[1].cells[1].is_merged_continuation);
    EXPECT(mt.rows[2].cells[0].is_merged_continuation);
    EXPECT(mt.rows[1].cells[0].PlainText().find("A1") != std::string::npos);
    EXPECT(mt.rows[1].cells[0].PlainText().find("B1") != std::string::npos);
    EXPECT(mt.rows[1].cells[0].PlainText().find("A2") != std::string::npos);

    EXPECT(ctrl.SplitTableCell(m_tbl, 1, 0));
    const auto& mt_split = ctrl.Document()->Word()->blocks[m_tbl].table;
    EXPECT(mt_split.rows[1].cells[0].row_span == 1);
    EXPECT(mt_split.rows[1].cells[0].col_span == 1);
    EXPECT(!mt_split.rows[1].cells[1].is_merged_continuation);

    EXPECT(ctrl.ResizeTableColumn(m_tbl, 0, 200.0));
    EXPECT(ctrl.Document()->Word()->blocks[m_tbl].table.col_widths_pt.size() == 3);
    EXPECT(std::fabs(ctrl.Document()->Word()->blocks[m_tbl].table.col_widths_pt[0] - 200.0) < 0.1);
    EXPECT(ctrl.ResizeTableRow(m_tbl, 1, 64.0));
    EXPECT(std::fabs(ctrl.Document()->Word()->blocks[m_tbl].table.rows[1].min_height_pt - 64.0) < 0.1);
    EXPECT(ctrl.SetTableCellVerticalAlign(m_tbl, 1, 0, TableVerticalAlign::Center));
    EXPECT(ctrl.Document()->Word()->blocks[m_tbl].table.rows[1].cells[0].vertical_align == TableVerticalAlign::Center);
    EXPECT(ctrl.SetTableBorderPreset(m_tbl, TableBorderPreset::ThreeLine));
    EXPECT(ctrl.Document()->Word()->blocks[m_tbl].table.border_preset == TableBorderPreset::ThreeLine);

    // Pending typing style at collapsed caret + rich-text clipboard copy/paste
    const std::size_t p_pending = ctrl.AddParagraph("Hello ");
    ctrl.SetTypingCaretMode(true);
    ctrl.SetWordSelection(p_pending, 6, 6);
    EXPECT(ctrl.ToggleSelectedParagraphBold());
    EXPECT(ctrl.SetSelectedParagraphHighlight("FFF59D"));
    EXPECT(ctrl.PendingTypingStyle().has_value());
    EXPECT(ctrl.ActiveWordRunStyle().bold);
    EXPECT(!ctrl.Document()->Word()->blocks[p_pending].paragraph.runs[0].bold); // Existing text untouched!
    EXPECT(ctrl.ReplaceWordSelection("Bolded"));
    const auto& pp = ctrl.Document()->Word()->blocks[p_pending].paragraph;
    EXPECT(pp.PlainText() == "Hello Bolded");
    EXPECT(pp.runs.size() == 2);
    EXPECT(!pp.runs[0].bold);
    EXPECT(pp.runs[1].bold);
    EXPECT(pp.runs[1].highlight == "FFF59D");

    // Rich copy & paste preserves bold + highlight into another paragraph
    ctrl.SetWordSelection(p_pending, 6, 12);
    const std::string rich_plain = ctrl.CopySelectionText();
    EXPECT(rich_plain == "Bolded");
    EXPECT(ctrl.HasRichClipboard());
    const std::size_t p_dest = ctrl.AddParagraph("Target: ");
    ctrl.SetWordSelection(p_dest, 8, 8);
    EXPECT(ctrl.PasteRichAtSelection(rich_plain, false));
    const auto& pd = ctrl.Document()->Word()->blocks[p_dest].paragraph;
    EXPECT(pd.PlainText() == "Target: Bolded");
    EXPECT(pd.runs.size() == 2);
    EXPECT(pd.runs[1].bold);
    EXPECT(pd.runs[1].highlight == "FFF59D");
    ctrl.SetTypingCaretMode(false);

    // Interactive ruler indent, spacing, multi-level lists, checklist toggle, selection hyperlink & replace-current
    const std::size_t p_adv = ctrl.AddParagraph("alpha beta alpha");
    ctrl.SelectBlock(p_adv);
    EXPECT(ctrl.SetSelectedParagraphIndent(36.0, 24.0));
    EXPECT(ctrl.SetSelectedParagraphSpacing(6.0, 12.0));
    EXPECT(std::fabs(ctrl.Document()->Word()->blocks[p_adv].paragraph.indent_left_pt - 36.0) < 0.1);
    EXPECT(std::fabs(ctrl.Document()->Word()->blocks[p_adv].paragraph.first_line_indent_pt - 24.0) < 0.1);
    EXPECT(std::fabs(ctrl.Document()->Word()->blocks[p_adv].paragraph.space_after_pt - 12.0) < 0.1);

    EXPECT(ctrl.ToggleSelectedParagraphList(true));
    EXPECT(ctrl.AdjustSelectedParagraphListLevel(1));
    EXPECT(ctrl.Document()->Word()->blocks[p_adv].paragraph.list->level == 1);
    EXPECT(ctrl.ToggleSelectedParagraphChecklist());
    EXPECT(ctrl.Document()->Word()->blocks[p_adv].paragraph.list->marker == "[ ]");
    EXPECT(ctrl.ToggleParagraphChecklistChecked(p_adv));
    EXPECT(ctrl.Document()->Word()->blocks[p_adv].paragraph.list->marker == "[x]");

    ctrl.SetWordSelection(p_adv, 6, 10);
    EXPECT(ctrl.SetSelectionHyperlink("https://huxerui.org"));
    EXPECT(ctrl.Document()->Word()->blocks[p_adv].paragraph.runs[1].hyperlink == "https://huxerui.org");

    ctrl.SetSearchQuery("alpha");
    EXPECT(!ctrl.SearchMatches().empty());
    EXPECT(ctrl.ReplaceCurrentSearchMatch("ALPHA"));
    EXPECT(ctrl.Document()->Word()->blocks[p_adv].paragraph.PlainText() == "ALPHA beta alpha");

    // In-place TextBox rich editing and Chart height resize
    const std::size_t tb_idx = ctrl.InsertTextBox("Callout Text");
    EXPECT(ctrl.ReplaceTextBoxRange(tb_idx, 8, 12, "Rich\nLine2"));
    const auto& tb_paras = ctrl.Document()->Word()->blocks[tb_idx].textbox_paragraphs;
    EXPECT(tb_paras.size() == 2);
    EXPECT(tb_paras[0].PlainText() == "Callout Rich");
    EXPECT(tb_paras[1].PlainText() == "Line2");
    ctrl.SetWordSelection(tb_idx, 8, 12);
    EXPECT(ctrl.ToggleSelectedParagraphBold());
    EXPECT(ctrl.Document()->Word()->blocks[tb_idx].textbox_paragraphs[0].runs.size() == 2);
    EXPECT(ctrl.Document()->Word()->blocks[tb_idx].textbox_paragraphs[0].runs[1].bold);

    const std::size_t ch_idx = ctrl.InsertChart(ChartKind::Bar, "Metrics", {"Q1", "Q2"}, {10.0, 20.0});
    EXPECT(ctrl.ResizeChartBlock(ch_idx, 260.0));
    EXPECT(std::fabs(ctrl.Document()->Word()->blocks[ch_idx].chart.height_pt - 260.0) < 0.1);

    // P3: Character-level Track Changes, per-change Accept/Reject, Comment replies/resolve, Footnotes, TOC, 3-Columns
    const std::size_t p_tc = ctrl.AddParagraph("Budget is 50k");
    ctrl.SetTrackChangesRecording(true);
    ctrl.SetWordSelection(p_tc, 10, 13);
    EXPECT(ctrl.ReplaceWordSelection("65k"));
    ctrl.SetTrackChangesRecording(false);
    const auto& tcs = ctrl.Document()->Word()->tracked_changes;
    EXPECT(tcs.size() >= 2);
    const std::size_t tc_count_before = tcs.size();
    EXPECT(ctrl.AcceptTrackedChange(tc_count_before - 1));
    EXPECT(ctrl.Document()->Word()->tracked_changes.size() == tc_count_before - 1);
    EXPECT(ctrl.RejectTrackedChange(tc_count_before - 2));
    EXPECT(ctrl.Document()->Word()->blocks[p_tc].paragraph.PlainText().find("50k") != std::string::npos);

    EXPECT(ctrl.AddWordComment("Alice", "Check numbers"));
    const std::size_t ci = ctrl.Document()->Word()->comments.size() - 1;
    EXPECT(ctrl.ReplyToWordComment(ci, "Bob", "Verified"));
    EXPECT(ctrl.Document()->Word()->comments[ci].replies.size() == 1);
    EXPECT(ctrl.ToggleWordCommentResolved(ci));
    EXPECT(ctrl.Document()->Word()->comments[ci].resolved);
    EXPECT(ctrl.DeleteWordComment(ci));

    EXPECT(ctrl.InsertFootnote("Q4 audited figure.") == 1);
    EXPECT(ctrl.Document()->Word()->footnotes.size() == 1);
    EXPECT(ctrl.SetWordColumns(3));
    EXPECT(ctrl.Document()->Word()->columns == 3);
    EXPECT(ctrl.InsertTableOfContents() <= 1);
  }

  // B1-1: Spreadsheet rectangular TSV paste, multi-cell range clear, and first-column freeze
  {
    OfficeController ctrl(OfficeDocument::CreateWorkbook("GridTest"));
    ctrl.SelectCell(2, 2);
    EXPECT(ctrl.PasteTextAtSelection("10\t20\n30\t=B2+C2"));
    const auto& ws0 = ctrl.Document()->WorkbookData()->sheets[0];
    EXPECT(ws0.CellAt(2, 2) && ws0.CellAt(2, 2)->DisplayText() == "10");
    EXPECT(ws0.CellAt(2, 3) && ws0.CellAt(2, 3)->DisplayText() == "20");
    EXPECT(ws0.CellAt(3, 2) && ws0.CellAt(3, 2)->DisplayText() == "30");
    EXPECT(ws0.CellAt(3, 3) && ws0.CellAt(3, 3)->numeric_value &&
           std::fabs(*ws0.CellAt(3, 3)->numeric_value - 30.0) < 0.01);

    ctrl.SelectRange(2, 2, 3, 3);
    EXPECT(ctrl.ClearActiveCell());
    const auto& ws1 = ctrl.Document()->WorkbookData()->sheets[0];
    EXPECT(!ws1.CellAt(2, 2) || ws1.CellAt(2, 2)->DisplayText().empty());
    EXPECT(!ws1.CellAt(3, 3) || ws1.CellAt(3, 3)->DisplayText().empty());

    EXPECT(!ctrl.IsFirstColumnFrozen());
    EXPECT(ctrl.ToggleFreezeFirstColumn());
    EXPECT(ctrl.IsFirstColumnFrozen());
    EXPECT(ctrl.ToggleFreezeFirstColumn());
    EXPECT(!ctrl.IsFirstColumnFrozen());

    // B1-2: Fill Handle AutoFill (arithmetic progression, suffix increment, relative formula shift),
    // column/row resize + auto-fit, Merge & Center, borders, vertical alignment, and decimal places
    ctrl.EditCell(1, 1, "Q1");
    EXPECT(ctrl.AutoFillRange(1, 1, 1, 1, 1, 1, 1, 4));
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(1, 4)->DisplayText() == "Q4");

    ctrl.EditCell(2, 1, "10");
    ctrl.EditCell(3, 1, "20");
    EXPECT(ctrl.AutoFillRange(2, 1, 3, 1, 2, 1, 5, 1));
    EXPECT(std::fabs(*ctrl.Document()->WorkbookData()->sheets[0].CellAt(5, 1)->numeric_value - 40.0) < 0.01);

    ctrl.EditCell(2, 2, "=A2*2+$A$2");
    EXPECT(ctrl.AutoFillRange(2, 2, 2, 2, 2, 2, 4, 2));
    const auto* f4 = ctrl.Document()->WorkbookData()->sheets[0].CellAt(4, 2);
    EXPECT(f4 && f4->formula == "A4*2+$A$2");
    EXPECT(f4 && f4->numeric_value && std::fabs(*f4->numeric_value - 70.0) < 0.01);

    EXPECT(ctrl.ResizeSheetColumn(1, 160.0));
    EXPECT(std::fabs(ctrl.Document()->WorkbookData()->sheets[0].col_widths_pt.at(1) - 160.0) < 0.1);
    EXPECT(ctrl.AutoFitSheetColumn(1));
    EXPECT(ctrl.ResizeSheetRow(2, 42.0));

    ctrl.SelectRange(7, 1, 8, 3);
    ctrl.EditCell(7, 1, "Merged Header");
    ctrl.SelectRange(7, 1, 8, 3);
    EXPECT(!ctrl.IsActiveSelectionMerged());
    EXPECT(ctrl.ToggleMergeAndCenterSelection());
    EXPECT(ctrl.IsActiveSelectionMerged());
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].merged_ranges.size() == 1);
    EXPECT(ctrl.ToggleMergeAndCenterSelection());
    EXPECT(!ctrl.IsActiveSelectionMerged());

    ctrl.SelectRange(2, 1, 3, 2);
    EXPECT(ctrl.SetActiveCellBorders("outer", "1F2937"));
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1)->border_top);
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1)->border_left);
    EXPECT(ctrl.SetActiveCellVerticalAlign(TableVerticalAlign::Top));
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1)->vertical_align == TableVerticalAlign::Top);

    ctrl.SelectCell(2, 1);
    EXPECT(ctrl.FormatActiveCellNumber("fixed2"));
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1)->DisplayText() == "10.00");
    EXPECT(ctrl.AdjustActiveCellDecimals(1));
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1)->DisplayText() == "10.000");
    EXPECT(ctrl.AdjustActiveCellDecimals(-2));
    EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 1)->DisplayText() == "10.0");

    // B1-3: Extended formula engine (IF, SUMIF, COUNTIF, VLOOKUP, MEDIAN, CONCAT/LEFT/RIGHT/LEN, cross-sheet refs),
    // AutoFilter row hiding, Conditional Formatting, and Sheet Tab Color
    OfficeController fctrl(OfficeDocument::CreateWorkbook("FormulaLab"));
    fctrl.RenameActiveSheet("Summary");
    fctrl.EditCell(1, 1, "Region");
    fctrl.EditCell(1, 2, "Revenue");
    fctrl.EditCell(2, 1, "APAC");
    fctrl.EditCell(2, 2, "120");
    fctrl.EditCell(3, 1, "EMEA");
    fctrl.EditCell(3, 2, "80");
    fctrl.EditCell(4, 1, "APAC");
    fctrl.EditCell(4, 2, "200");

    fctrl.EditCell(2, 3, "=IF(B2>100,\"High\",\"Low\")");
    fctrl.EditCell(3, 3, "=IF(B3>100,\"High\",\"Low\")");
    fctrl.EditCell(5, 1, "=SUMIF(A2:A4,\"APAC\",B2:B4)");
    fctrl.EditCell(5, 2, "=COUNTIF(B2:B4,\">100\")");
    fctrl.EditCell(5, 3, "=VLOOKUP(\"EMEA\",A2:B4,2,FALSE)");
    fctrl.EditCell(6, 1, "=MEDIAN(B2:B4)");
    fctrl.EditCell(6, 2, "=CONCAT(LEFT(A2,2),\"-\",LEN(A2))");
    fctrl.EditCell(6, 3, "=POWER(3,2)+SQRT(16)");

    const auto& s0 = fctrl.Document()->WorkbookData()->sheets[0];
    EXPECT(s0.CellAt(2, 3)->DisplayText() == "High");
    EXPECT(s0.CellAt(3, 3)->DisplayText() == "Low");
    EXPECT(std::fabs(*s0.CellAt(5, 1)->numeric_value - 320.0) < 0.01);
    EXPECT(std::fabs(*s0.CellAt(5, 2)->numeric_value - 2.0) < 0.01);
    EXPECT(std::fabs(*s0.CellAt(5, 3)->numeric_value - 80.0) < 0.01);
    EXPECT(std::fabs(*s0.CellAt(6, 1)->numeric_value - 120.0) < 0.01);
    EXPECT(s0.CellAt(6, 2)->DisplayText() == "AP-4");
    EXPECT(std::fabs(*s0.CellAt(6, 3)->numeric_value - 13.0) < 0.01);

    // Cross-sheet formula reference
    fctrl.AddSheet("Q2 Data");
    fctrl.EditCell(1, 1, "500");
    fctrl.EditCell(1, 2, "=Summary!B4+'Q2 Data'!A1");
    EXPECT(std::fabs(*fctrl.Document()->WorkbookData()->sheets[1].CellAt(1, 2)->numeric_value - 700.0) < 0.01);
    fctrl.SetActiveSheet(0);
    fctrl.EditCell(4, 2, "250");
    EXPECT(std::fabs(*fctrl.Document()->WorkbookData()->sheets[1].CellAt(1, 2)->numeric_value - 750.0) < 0.01);

    // AutoFilter + Conditional Formatting + Tab Color
    EXPECT(!fctrl.IsAutoFilterEnabled());
    EXPECT(fctrl.ToggleAutoFilter());
    EXPECT(fctrl.IsAutoFilterEnabled());
    const auto vals = fctrl.DistinctColumnValues(1);
    EXPECT(vals.size() >= 2);
    EXPECT(fctrl.ApplyColumnFilter(1, {"EMEA"}));
    bool row2_hidden = false;
    bool row3_hidden = false;
    for (const auto& sr : fctrl.Document()->WorkbookData()->sheets[0].rows) {
      if (sr.row_index == 2) row2_hidden = sr.hidden;
      if (sr.row_index == 3) row3_hidden = sr.hidden;
    }
    EXPECT(row2_hidden && !row3_hidden);
    EXPECT(fctrl.ApplyColumnFilter(1, {}));

    fctrl.SelectRange(2, 2, 4, 2);
    EXPECT(fctrl.AddConditionalFormatRule(ConditionalRuleKind::DataBar));
    EXPECT(fctrl.Document()->WorkbookData()->sheets[0].conditional_rules.size() == 1);
    EXPECT(fctrl.ClearConditionalFormatRules());
    EXPECT(fctrl.Document()->WorkbookData()->sheets[0].conditional_rules.empty());

    EXPECT(fctrl.SetActiveSheetTabColor("2B579A"));
    EXPECT(fctrl.Document()->WorkbookData()->sheets[0].tab_color_rgb == "2B579A");
  }

  // B2-1: Freeform slide canvas selection, move/resize, z-order, and duplicate element
  {
    OfficeController pctrl(OfficeDocument::CreatePresentation("Freeform Deck"));
    pctrl.AddSlide("Roadmap", "Q1-Q4 Milestones");
    EXPECT(pctrl.AddTextBoxToActiveSlide("Callout A"));
    const auto sel0 = pctrl.SelectedSlideElementIndex();
    EXPECT(sel0.has_value());
    EXPECT(pctrl.MoveResizeSlideElement(*sel0, 120.0, 260.0, 360.0, 88.0));
    const auto& el = pctrl.Document()->PresentationData()->slides[1].elements[*sel0];
    EXPECT(std::fabs(el.x_pt - 120.0) < 0.1 && std::fabs(el.width_pt - 360.0) < 0.1);
    EXPECT(pctrl.DuplicateSlideElement(*sel0));
    const std::size_t n_els = pctrl.Document()->PresentationData()->slides[1].elements.size();
    EXPECT(pctrl.SelectedSlideElementIndex() == n_els - 1);
    EXPECT(pctrl.ReorderSlideElementZ(n_els - 1, false));
    EXPECT(pctrl.SelectedSlideElementIndex() == 0);
    EXPECT(pctrl.ReorderSlideElementZ(0, true));
    EXPECT(pctrl.SelectedSlideElementIndex() == n_els - 1);

    // B2-2: Geometric shapes library, in-place element text & style editing, and slide drag reorder
    EXPECT(pctrl.AddShapeToActiveSlide(SlideShapeKind::ArrowRight, "Launch", "2B579A", "1E3A5F"));
    const auto sh_i = pctrl.SelectedSlideElementIndex();
    EXPECT(sh_i.has_value());
    EXPECT(pctrl.Document()->PresentationData()->slides[1].elements[*sh_i].shape_kind == SlideShapeKind::ArrowRight);
    EXPECT(pctrl.EditSlideElementText(*sh_i, "Ship v1.0"));
    EXPECT(pctrl.Document()->PresentationData()->slides[1].elements[*sh_i].PlainText() == "Ship v1.0");
    EXPECT(pctrl.StyleSlideElement(*sh_i, std::string("217346"), std::nullopt, std::string("FFFFFF"), 18.0,
                                   ParagraphAlign::Center));
    const auto& styled = pctrl.Document()->PresentationData()->slides[1].elements[*sh_i];
    EXPECT(styled.fill_rgb == "217346" && styled.text_rgb == "FFFFFF" &&
           styled.font_size_pt.has_value() && std::fabs(*styled.font_size_pt - 18.0) < 0.1);
    EXPECT(pctrl.MoveSlideTo(1, 0));
    EXPECT(pctrl.ActiveSlideIndex() == 0);
    EXPECT(pctrl.Document()->PresentationData()->slides[0].title == "Roadmap");
  }
}

void TestXlsxHighFidelityRoundTrip() {
  std::cout << "[TEST] C1: XLSX High-Fidelity OOXML Round-Trip...\n";
  OfficeController ctrl(OfficeDocument::CreateWorkbook("StyledBook"));
  ctrl.RenameActiveSheet("Finance");
  ctrl.EditCell(1, 1, "Region");
  ctrl.EditCell(1, 2, "Revenue");
  ctrl.EditCell(2, 1, "APAC");
  ctrl.EditCell(2, 2, "12500.5");
  ctrl.EditCell(3, 1, "EMEA");
  ctrl.EditCell(3, 2, "=B2*2");

  // Cell formatting: bold/italic/underline, font, size, text color, fill, borders, alignments, wrap, numFmt
  ctrl.SelectCell(1, 1);
  ctrl.ToggleActiveCellBold();
  ctrl.ToggleActiveCellItalic();
  ctrl.ToggleActiveCellUnderline();
  ctrl.SetActiveCellFontFamily("Microsoft YaHei");
  ctrl.SetActiveCellFontSize(13.0);
  ctrl.SetActiveCellTextColor("FFFFFF");
  ctrl.SetActiveCellFillColor("217346");
  ctrl.SetActiveCellAlign(ParagraphAlign::Center);
  ctrl.SetActiveCellVerticalAlign(TableVerticalAlign::Top);
  ctrl.ToggleActiveCellWrapText();
  ctrl.SetActiveCellBorders("all", "1F2937");

  ctrl.SelectCell(2, 2);
  ctrl.FormatActiveCellNumber("currency");

  // Sheet properties: col width, row height, freeze panes, tab color, autoFilter, merge, conditional rules, comment, link
  ctrl.ResizeSheetColumn(1, 180.0);
  ctrl.ResizeSheetRow(1, 34.0);
  ctrl.ToggleFreezeTopRow();
  ctrl.ToggleFreezeFirstColumn();
  ctrl.SetActiveSheetTabColor("2B579A");
  ctrl.ToggleAutoFilter();

  ctrl.SelectRange(5, 1, 5, 2);
  ctrl.EditCell(5, 1, "Merged Footer");
  ctrl.SelectRange(5, 1, 5, 2);
  ctrl.ToggleMergeAndCenterSelection();

  ctrl.SelectRange(2, 2, 3, 2);
  ctrl.AddConditionalFormatRule(ConditionalRuleKind::DataBar, 0.0, "3B82F6");
  ctrl.AddConditionalFormatRule(ConditionalRuleKind::GreaterThan, 15000.0, "DCFCE7", "166534");

  // Attach comment & hyperlink directly onto model before saving
  OfficeDocument doc = *ctrl.Document();
  bool found_b2 = false;
  for (auto& sr : doc.WorkbookData()->sheets[0].rows) {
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
  const auto* wb = loaded.Value().WorkbookData();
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
  ctrl.AddSlide("Architecture", "Modular C++20 Engine");
  ctrl.SetActiveSlideBackground("F8FAFC");
  ctrl.SetActiveSlideTransition("wipe");
  EXPECT(ctrl.AddShapeToActiveSlide(SlideShapeKind::ArrowRight, "Phase 1", "2B579A", "1E3A5F"));
  auto sh_idx = ctrl.SelectedSlideElementIndex();
  EXPECT(sh_idx.has_value());
  EXPECT(ctrl.MoveResizeSlideElement(*sh_idx, 140.0, 250.0, 310.0, 92.0));
  EXPECT(ctrl.StyleSlideElement(*sh_idx, std::string("217346"), std::string("14532D"), std::string("FFFFFF"),
                                20.0, ParagraphAlign::Center));

  // Add an embedded PNG image + rotation + comment to slide 2
  OfficeDocument doc = *ctrl.Document();
  doc.PresentationData()->slides[1].elements[*sh_idx].rotation_deg = 15.0;
  doc.PresentationData()->slides[1].comments.push_back(OfficeComment{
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
  doc.PresentationData()->slides[1].elements.push_back(std::move(pic));

  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());

  // Verify valid slideMaster, slideLayout, theme, and embedded media exist in package
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  EXPECT(pkg.Value().ReadPart("ppt/slideMasters/slideMaster1.xml").Succeeded());
  EXPECT(pkg.Value().ReadPart("ppt/slideLayouts/slideLayout1.xml").Succeeded());
  EXPECT(pkg.Value().ReadPart("ppt/theme/theme1.xml").Succeeded());
  EXPECT(pkg.Value().ReadPart("ppt/media/image1.png").Succeeded());

  ParseOptions popts;
  popts.extract_media_bytes = true;
  auto loaded = OfficeDocument::Open(saved.Value(), popts);
  EXPECT(loaded.Succeeded());
  const auto* pres = loaded.Value().PresentationData();
  EXPECT(pres != nullptr && pres->slides.size() == 2);
  const auto& s2 = pres->slides[1];
  EXPECT(s2.background_rgb == "F8FAFC");
  EXPECT(s2.transition == "wipe");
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
      const MediaAsset* loaded_media = loaded.Value().FindMedia(el.image_id);
      EXPECT(loaded_media != nullptr && loaded_media->bytes.size() == sizeof(kTinyPng));
    }
  }
  EXPECT(found_arrow && found_pic);
}

void TestDocxHighFidelityRoundTrip() {
  std::cout << "[TEST] C3: DOCX High-Fidelity OOXML Round-Trip...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("Spec v2");
  auto* wd = doc.Word();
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
      .kind = BlockKind::Image, .image_id = "w_img1", .image_caption = "Architecture Diagram",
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
  EXPECT(pkg.Value().ReadPart("word/media/image1.png").Succeeded());
  EXPECT(pkg.Value().ReadPart("word/header1.xml").Succeeded());
  EXPECT(pkg.Value().ReadPart("word/footer1.xml").Succeeded());
  EXPECT(pkg.Value().ReadPart("word/footnotes.xml").Succeeded());
  EXPECT(pkg.Value().ReadPart("word/endnotes.xml").Succeeded());

  ParseOptions popts;
  popts.extract_media_bytes = true;
  auto loaded = OfficeDocument::Open(saved.Value(), popts);
  EXPECT(loaded.Succeeded());
  const auto* lw = loaded.Value().Word();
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
      const MediaAsset* lm = loaded.Value().FindMedia(blk.image_id);
      EXPECT(lm != nullptr && lm->bytes.size() == sizeof(kTinyPng));
    }
  }
  EXPECT(found_para && found_tbl && found_img);
}

void TestExcelChartsHideSortAndFormulaPick() {
  std::cout << "[TEST] C4: Excel Live Charts, Hide Rows/Cols, Multi-Sort, Wrap Height & Formula Pick...\n";
  OfficeController ctrl(OfficeDocument::CreateWorkbook("ChartBook"));
  ctrl.EditCell(1, 1, "Region");
  ctrl.EditCell(1, 2, "Quarter");
  ctrl.EditCell(1, 3, "Sales");
  ctrl.EditCell(2, 1, "APAC");
  ctrl.EditCell(2, 2, "Q2");
  ctrl.EditCell(2, 3, "200");
  ctrl.EditCell(3, 1, "APAC");
  ctrl.EditCell(3, 2, "Q1");
  ctrl.EditCell(3, 3, "150");
  ctrl.EditCell(4, 1, "EMEA");
  ctrl.EditCell(4, 2, "Q1");
  ctrl.EditCell(4, 3, "300");

  // Multi-column sort: Region asc, then Quarter asc
  EXPECT(ctrl.SortActiveSheetMultiColumn(1, true, 2, true));
  const auto& ws_sorted = ctrl.Document()->WorkbookData()->sheets[0];
  EXPECT(ws_sorted.CellAt(2, 1)->DisplayText() == "APAC" && ws_sorted.CellAt(2, 2)->DisplayText() == "Q1");
  EXPECT(ws_sorted.CellAt(3, 1)->DisplayText() == "APAC" && ws_sorted.CellAt(3, 2)->DisplayText() == "Q2");
  EXPECT(ws_sorted.CellAt(4, 1)->DisplayText() == "EMEA");

  // Range-bound live chart updates automatically when underlying cell changes
  ctrl.SelectRange(2, 1, 4, 3);
  EXPECT(ctrl.InsertChartFromSelection(ChartKind::Bar));
  EXPECT(ctrl.Document()->WorkbookData()->sheets[0].charts.size() == 1);
  EXPECT(std::fabs(ctrl.Document()->WorkbookData()->sheets[0].charts[0].values[0] - 150.0) < 0.01);
  ctrl.EditCell(2, 3, "420");
  EXPECT(std::fabs(ctrl.Document()->WorkbookData()->sheets[0].charts[0].values[0] - 420.0) < 0.01);
  EXPECT(ctrl.MoveSheetChart(0, 500.0, 120.0));
  EXPECT(std::fabs(ctrl.Document()->WorkbookData()->sheets[0].charts[0].anchor_x_pt - 500.0) < 0.1);

  // Hide / Unhide rows & columns
  ctrl.SelectCell(3, 2);
  EXPECT(ctrl.HideActiveRow());
  EXPECT(ctrl.HideActiveColumn());
  EXPECT(ctrl.Document()->WorkbookData()->sheets[0].hidden_cols.size() == 1);
  EXPECT(ctrl.UnhideAllRows());
  EXPECT(ctrl.UnhideAllColumns());
  EXPECT(ctrl.Document()->WorkbookData()->sheets[0].hidden_cols.empty());

  // WrapText auto-expands row height for long text
  ctrl.SelectCell(4, 1);
  ctrl.EditCell(4, 1, "This is a deliberately long wrapped cell paragraph that spans multiple lines");
  EXPECT(ctrl.ToggleActiveCellWrapText());
  bool row4_tall = false;
  for (const auto& sr : ctrl.Document()->WorkbookData()->sheets[0].rows) {
    if (sr.row_index == 4 && sr.height_pt.has_value() && *sr.height_pt > 30.0) row4_tall = true;
  }
  EXPECT(row4_tall);

  // Formula click-to-insert reference mode
  ctrl.SetFormulaEditingDraft(true, "=SUM(");
  EXPECT(ctrl.IsFormulaReferencePickActive());
  EXPECT(ctrl.AppendFormulaReference("C2:C4"));
  EXPECT(ctrl.ActiveFormulaDraft() == "=SUM(C2:C4");
  EXPECT(!ctrl.IsFormulaReferencePickActive());
  ctrl.SetFormulaEditingDraft(false, {});

  // Name Box address jump, cell comment, and Paste Values Only
  EXPECT(ctrl.SelectCellByAddress("C12"));
  EXPECT(ctrl.ActiveCellSelection().anchor_row == 12 && ctrl.ActiveCellSelection().anchor_col == 3);
  EXPECT(ctrl.SelectCellByAddress("b2:d5"));
  EXPECT(ctrl.ActiveCellSelection().anchor_row == 2 && ctrl.ActiveCellSelection().end_row == 5 &&
         ctrl.ActiveCellSelection().anchor_col == 2 && ctrl.ActiveCellSelection().end_col == 4);
  ctrl.SelectCell(2, 3);
  EXPECT(ctrl.SetActiveCellComment("Reviewer", "Check Q2 target"));
  EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(2, 3)->comment == "Check Q2 target");
  EXPECT(!ctrl.Document()->WorkbookData()->sheets[0].comments.empty());
  ctrl.SelectCell(6, 1);
  EXPECT(ctrl.PasteSpecialAtSelection("=SUM(A1:A2)\t123", "values"));
  EXPECT(ctrl.Document()->WorkbookData()->sheets[0].CellAt(6, 1)->formula.empty());
}

void TestWordRulerMarginsImageWrapAndChartEdit() {
  std::cout << "[TEST] C5: Word Independent Margins, Image Wrap Modes & Chart Data Editing...\n";
  OfficeController ctrl(OfficeDocument::CreateWord("LayoutSpec"));
  EXPECT(ctrl.SetWordPageMarginsLR(52.0, 96.0));
  const auto& sec = ctrl.Document()->Word()->sections[0];
  EXPECT(std::fabs(sec.margin_left_pt - 52.0) < 0.1 && std::fabs(sec.margin_right_pt - 96.0) < 0.1);

  huxerui::Bytes dummy_png = {std::byte{0x89}, std::byte{0x50}, std::byte{0x4E}, std::byte{0x47}};
  const std::size_t img_blk = ctrl.InsertImage(dummy_png, "fig1.png", "Figure 1");
  EXPECT(ctrl.SetImageBlockWrapMode(img_blk, ImageWrapMode::SquareRight));
  EXPECT(ctrl.Document()->Word()->blocks[img_blk].image_wrap == ImageWrapMode::SquareRight);

  const std::size_t ch_blk = ctrl.InsertChart(ChartKind::Bar, "Old Title", {"A", "B"}, {10.0, 20.0});
  EXPECT(ctrl.EditChartBlockData(ch_blk, "Revenue 2026", ChartKind::Line, {"Q1", "Q2", "Q3"}, {100.0, 180.0, 260.0}));
  const auto& ch = ctrl.Document()->Word()->blocks[ch_blk].chart;
  EXPECT(ch.title == "Revenue 2026" && ch.kind == ChartKind::Line && ch.values.size() == 3 &&
         std::fabs(ch.values[2] - 260.0) < 0.01);

  // Paragraph pagination flags round-trip + evenly distributed table columns
  const std::size_t p_blk = ctrl.AddParagraph("Chapter 2 Start", 1);
  ctrl.SelectBlock(p_blk);
  EXPECT(ctrl.SetSelectedParagraphPagination(true, true));
  const std::size_t t_blk = ctrl.InsertTable(2, 3);
  EXPECT(ctrl.DistributeTableColumnsEvenly(t_blk));
  const auto& tbl = ctrl.Document()->Word()->blocks[t_blk].table;
  EXPECT(tbl.col_widths_pt.size() == 3 && std::fabs(tbl.col_widths_pt[0] - tbl.col_widths_pt[2]) < 0.01);

  auto saved = ctrl.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded() && reopened.Value().Word() != nullptr);
  bool found_pbb = false;
  for (const auto& b : reopened.Value().Word()->blocks) {
    if (b.kind == BlockKind::Paragraph && b.paragraph.PlainText() == "Chapter 2 Start") {
      found_pbb = (b.paragraph.page_break_before && b.paragraph.keep_with_next);
    }
  }
  EXPECT(found_pbb);

  // Structured Table of Contents: insert, no-duplicate update, configure depth, and DOCX <w:sdt> round-trip
  ctrl.AddParagraph("Subtopic A", 2);
  ctrl.AddParagraph("Deep Detail", 3);
  const std::size_t toc_idx = ctrl.InsertTableOfContents("Contents", 2, true);
  EXPECT(ctrl.Document()->Word()->blocks[toc_idx].kind == BlockKind::Toc);
  EXPECT(ctrl.Document()->Word()->blocks[toc_idx].toc.title == "Contents");
  EXPECT(ctrl.Document()->Word()->blocks[toc_idx].toc.max_level == 2);
  const std::size_t cnt_lvl2 = ctrl.Document()->Word()->blocks[toc_idx].toc.entries.size();
  EXPECT(ctrl.ConfigureTableOfContents(toc_idx, "Document TOC", 3, true));
  EXPECT(ctrl.Document()->Word()->blocks[toc_idx].toc.entries.size() > cnt_lvl2);
  // Calling InsertTableOfContents again updates in place instead of inserting a second TOC block
  EXPECT(ctrl.InsertTableOfContents() == toc_idx);
  auto toc_saved = ctrl.SaveToBytes();
  EXPECT(toc_saved.Succeeded());
  auto toc_reopened = OfficeDocument::Open(toc_saved.Value());
  EXPECT(toc_reopened.Succeeded() && toc_reopened.Value().Word() != nullptr);
  bool found_toc = false;
  for (const auto& b : toc_reopened.Value().Word()->blocks) {
    if (b.kind == BlockKind::Toc && b.toc.title == "Document TOC" && b.toc.max_level == 3 && !b.toc.entries.empty()) {
      found_toc = true;
    }
  }
  EXPECT(found_toc);

  // Header/Footer editing mode, different first page, variant headers, and DOCX <w:titlePg/> round-trip
  ctrl.SetWordHeaderFooterEditMode(HeaderFooterEditTarget::Header);
  EXPECT(ctrl.WordHeaderFooterEditMode() == HeaderFooterEditTarget::Header);
  EXPECT(ctrl.SetWordHeaderFooterOptions(true, true, PageNumberFormat::ChinesePageOf,
                                         ParagraphAlign::Center, ParagraphAlign::Left, ParagraphAlign::Right));
  EXPECT(ctrl.SetWordVariantHeaderFooter("first", "Cover Page Header", "Cover Footer"));
  EXPECT(ctrl.SetWordVariantHeaderFooter("even", "Even Running Header", "Even Footer"));
  ctrl.SetWordHeaderFooterEditMode(HeaderFooterEditTarget::None);
  EXPECT(ctrl.WordHeaderFooterEditMode() == HeaderFooterEditTarget::None);
  auto hf_saved = ctrl.SaveToBytes();
  EXPECT(hf_saved.Succeeded());
  auto hf_reopened = OfficeDocument::Open(hf_saved.Value());
  EXPECT(hf_reopened.Succeeded() && hf_reopened.Value().Word() != nullptr);
  EXPECT(hf_reopened.Value().Word()->different_first_page);
  EXPECT(hf_reopened.Value().Word()->first_page_header_text == "Cover Page Header");

  // SectionBreak (landscape 2-col section) + Formatting Marks toggle + Footnote edit/delete + DOCX round-trip
  ctrl.SetShowFormattingMarks(true);
  EXPECT(ctrl.ShowFormattingMarks());
  const std::size_t sb_idx = ctrl.InsertSectionBreak(true, true, 2);
  EXPECT(ctrl.Document()->Word()->blocks[sb_idx].kind == BlockKind::SectionBreak);
  EXPECT(ctrl.Document()->Word()->sections.size() >= 2);
  EXPECT(ctrl.Document()->Word()->sections.back().landscape && ctrl.Document()->Word()->sections.back().columns == 2);
  const std::size_t fn_id = ctrl.InsertFootnote("Initial footnote");
  EXPECT(fn_id >= 1);
  EXPECT(ctrl.EditFootnote(fn_id - 1, "Updated footnote text"));
  EXPECT(ctrl.Document()->Word()->footnotes[fn_id - 1].PlainText() == "Updated footnote text");
  auto sb_saved = ctrl.SaveToBytes();
  EXPECT(sb_saved.Succeeded());
  auto sb_reopened = OfficeDocument::Open(sb_saved.Value());
  EXPECT(sb_reopened.Succeeded() && sb_reopened.Value().Word() != nullptr);
  bool found_sb = false;
  for (const auto& b : sb_reopened.Value().Word()->blocks) {
    if (b.kind == BlockKind::SectionBreak) found_sb = true;
  }
  EXPECT(found_sb);
  EXPECT(ctrl.DeleteFootnote(fn_id - 1));
}

void TestPptMultiSelectAlignRotateAndTableEdit() {
  std::cout << "[TEST] C6: PPT Multi-Select, Align/Distribute, Rotation & Table Cell Edit...\n";
  OfficeController ctrl(OfficeDocument::CreatePresentation("Design Deck"));
  ctrl.AddShapeToActiveSlide(SlideShapeKind::Rectangle, "Box A");
  const auto a = *ctrl.SelectedSlideElementIndex();
  ctrl.MoveResizeSlideElement(a, 60.0, 120.0, 120.0, 60.0);
  ctrl.AddShapeToActiveSlide(SlideShapeKind::RoundedRect, "Box B");
  const auto b = *ctrl.SelectedSlideElementIndex();
  ctrl.MoveResizeSlideElement(b, 280.0, 200.0, 120.0, 60.0);
  ctrl.AddShapeToActiveSlide(SlideShapeKind::Ellipse, "Box C");
  const auto c = *ctrl.SelectedSlideElementIndex();
  ctrl.MoveResizeSlideElement(c, 600.0, 310.0, 120.0, 60.0);

  // Multi-select + Distribute Horizontally + Align Top + Batch Move + Rotation
  ctrl.SetSelectedSlideElements({a, b, c});
  EXPECT(ctrl.SelectedSlideElements().size() == 3);
  EXPECT(ctrl.AlignSelectedSlideElements("distribute_h"));
  const auto& els1 = ctrl.Document()->PresentationData()->slides[0].elements;
  EXPECT(std::fabs(els1[b].x_pt - 330.0) < 0.5);
  EXPECT(ctrl.AlignSelectedSlideElements("top"));
  EXPECT(std::fabs(ctrl.Document()->PresentationData()->slides[0].elements[c].y_pt - 120.0) < 0.5);
  EXPECT(ctrl.MoveSlideElementsBy({a, b}, 20.0, 10.0));
  EXPECT(std::fabs(ctrl.Document()->PresentationData()->slides[0].elements[a].x_pt - 80.0) < 0.5);
  EXPECT(ctrl.RotateSlideElement(a, 45.0));
  EXPECT(std::fabs(ctrl.Document()->PresentationData()->slides[0].elements[a].rotation_deg - 45.0) < 0.1);

  // In-place table cell editing + batch remove
  EXPECT(ctrl.AddTableToActiveSlide(2, 2));
  const auto tbl_idx = *ctrl.SelectedSlideElementIndex();
  EXPECT(ctrl.EditActiveSlideTableCell(tbl_idx, 1, 1, "Q4 Target"));
  EXPECT(ctrl.Document()->PresentationData()->slides[0].elements[tbl_idx].table->rows[1].cells[1].PlainText() == "Q4 Target");

  const std::size_t before_del = ctrl.Document()->PresentationData()->slides[0].elements.size();
  ctrl.SetSelectedSlideElements({a, b});
  EXPECT(ctrl.RemoveSelectedSlideElements());
  EXPECT(ctrl.Document()->PresentationData()->slides[0].elements.size() == before_del - 2);

  // Step Z-order, RotateSelectedSlideElementsBy +90, and Hide Slide toggle
  ctrl.AddShapeToActiveSlide(SlideShapeKind::Rectangle, "Front");
  const auto front_idx = *ctrl.SelectedSlideElementIndex();
  EXPECT(ctrl.StepSlideElementZ(front_idx, false));
  EXPECT(*ctrl.SelectedSlideElementIndex() == front_idx - 1);
  EXPECT(ctrl.RotateSelectedSlideElementsBy(90.0));
  EXPECT(std::fabs(ctrl.Document()->PresentationData()->slides[0].elements[*ctrl.SelectedSlideElementIndex()].rotation_deg - 90.0) < 0.01);
  EXPECT(ctrl.ToggleActiveSlideHidden());
  EXPECT(ctrl.Document()->PresentationData()->slides[0].hidden);
  EXPECT(ctrl.ToggleActiveSlideHidden());
  EXPECT(!ctrl.Document()->PresentationData()->slides[0].hidden);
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
  auto reader = pkg.Value().OpenWorkbookReader();
  EXPECT(reader.Succeeded());
  std::size_t row_count = 0;
  std::uint32_t last_row_idx = 0;
  auto sres = reader.Value().StreamRows(0, [&](const SheetRow& row) -> bool {
    ++row_count;
    last_row_idx = row.row_index;
    return true;
  });
  const double ms = std::chrono::duration<double, std::milli>(std::chrono::steady_clock::now() - t0).count();
  std::cout << "  -> Streamed " << row_count << " rows (400k cells) in " << ms << " ms\n";
  EXPECT(sres.Succeeded() && row_count == 100001 && last_row_idx == 100001);

  // 2. Complex CJK cross-sheet formula + Markdown/JSON/Chunk export + PrintableDocument
  OfficeController cjk(OfficeDocument::CreateWorkbook("财务总表2026"));
  cjk.RenameActiveSheet("华东区");
  cjk.EditCell(1, 1, "项目");
  cjk.EditCell(1, 2, "预算");
  cjk.EditCell(2, 1, "研发中心");
  cjk.EditCell(2, 2, "88000");
  cjk.AddSheet("汇总");
  cjk.EditCell(1, 1, "='华东区'!B2*1.2");
  EXPECT(std::fabs(*cjk.Document()->WorkbookData()->sheets[1].CellAt(1, 1)->numeric_value - 105600.0) < 0.01);
  // Circular / div-by-zero formula resilience (must not hang or crash!)
  cjk.EditCell(2, 1, "=10/0");
  EXPECT(cjk.Document()->WorkbookData()->sheets[1].CellAt(2, 1)->type == CellValueType::Error);
  cjk.EditCell(3, 1, "=A4+1");
  cjk.EditCell(4, 1, "=A3+1");
  EXPECT(cjk.Document()->WorkbookData()->sheets[1].CellAt(3, 1) != nullptr);

  auto cjk_saved = cjk.Document()->SaveToBytes();
  EXPECT(cjk_saved.Succeeded());
  auto cjk_reloaded = OfficeDocument::Open(cjk_saved.Value());
  EXPECT(cjk_reloaded.Succeeded());
  EXPECT(cjk_reloaded.Value().WorkbookData()->sheets[0].name == "华东区");
  EXPECT(cjk_reloaded.Value().WorkbookData()->sheets[0].CellAt(2, 1)->DisplayText() == "研发中心");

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
}

int main() {
  TestOle2AndEncryptedProbe();
  TestDocxRoundTripStreamingAndWpsQuirks();
  TestHugeXlsxStreamingAndFormulaEval();
  TestPptxLazyReaderAndController();
  TestInteractiveEditingAndFormatting();
  TestXlsxHighFidelityRoundTrip();
  TestPptxHighFidelityRoundTrip();
  TestDocxHighFidelityRoundTrip();
  TestExcelChartsHideSortAndFormulaPick();
  TestWordRulerMarginsImageWrapAndChartEdit();
  TestPptMultiSelectAlignRotateAndTableEdit();
  TestStressLargeXlsxAndResilience();

  if (g_failures == 0) {
    std::cout << "ALL LIB-OFFICE TESTS PASSED!\n";
    return 0;
  }
  std::cerr << "LIB-OFFICE TESTS FAILED: " << g_failures << " failure(s).\n";
  return 1;
}
