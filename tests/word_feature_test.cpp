#include "test_support.h"

#include "render/para_layout.h"
#include "core/text_util.h"

#include <filesystem>
#include <string>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

OfficeController MakeWordController() {
  OfficeDocument doc = OfficeDocument::CreateWord("Feature Spec");
  doc.AppendParagraph("Heading", 1);
  doc.AppendParagraph("First body paragraph with enough words to wrap across lines.", 0);
  doc.AppendParagraph("Second body paragraph.", 0);
  return OfficeController(std::move(doc));
}

const OfficeParagraph& Para(const OfficeController& c, std::size_t i) {
  return c.Document()->AsWord()->blocks[i].paragraph;
}

void TestParagraphSettingsApplyAndRoundTrip() {
  std::cout << "Running TestParagraphSettingsApplyAndRoundTrip...\n";
  OfficeController c = MakeWordController();
  c.Word().SelectBlock(1);
  ParagraphSettings s;
  s.align = ParagraphAlign::Justify;
  s.outline_level = 2;
  s.indent_left_pt = 18.0;
  s.indent_right_pt = 12.0;
  s.first_line_indent_pt = -24.0;
  s.space_before_pt = 6.0;
  s.space_after_pt = 9.0;
  s.line_spacing = 1.5;
  s.shading_rgb = "E8F0FE";
  s.page_break_before = true;
  s.keep_with_next = true;
  s.keep_lines_together = true;
  s.widow_control = false;
  EXPECT(c.Word().ApplyParagraphSettings(s));
  const auto& p = Para(c, 1);
  EXPECT(p.align == ParagraphAlign::Justify);
  EXPECT(p.heading_level == 2);
  EXPECT(Near(p.indent_left_pt, 18.0));
  EXPECT(Near(p.indent_right_pt, 12.0));
  EXPECT(Near(p.first_line_indent_pt, -24.0));
  EXPECT(Near(p.line_spacing, 1.5));
  EXPECT(p.shading_rgb == "E8F0FE");
  EXPECT(p.keep_lines_together && !p.widow_control && p.page_break_before && p.keep_with_next);
  EXPECT(c.CanUndo());
  EXPECT(c.Undo());
  EXPECT(Para(c, 1).indent_right_pt < 0.01);
  EXPECT(c.Redo());

  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rp = reopened->AsWord()->blocks[1].paragraph;
  EXPECT(Near(rp.indent_right_pt, 12.0));
  EXPECT(Near(rp.first_line_indent_pt, -24.0));
  EXPECT(rp.keep_lines_together);
  EXPECT(!rp.widow_control);
  EXPECT(rp.page_break_before && rp.keep_with_next);
  EXPECT(rp.align == ParagraphAlign::Justify);
}

void TestParagraphSettingsClampAndBodyLevel() {
  std::cout << "Running TestParagraphSettingsClampAndBodyLevel...\n";
  OfficeController c = MakeWordController();
  c.Word().SelectBlock(0);
  ParagraphSettings s;
  s.outline_level = 0;
  s.indent_left_pt = 9999.0;
  s.first_line_indent_pt = -9999.0;
  s.line_spacing = 99.0;
  s.space_before_pt = -10.0;
  EXPECT(c.Word().ApplyParagraphSettings(s));
  const auto& p = Para(c, 0);
  EXPECT(p.heading_level == 0);
  EXPECT(p.style_id.rfind("Heading", 0) != 0);
  EXPECT(Near(p.indent_left_pt, 240.0));
  EXPECT(Near(p.first_line_indent_pt, -72.0));
  EXPECT(Near(p.line_spacing, 4.0));
  EXPECT(Near(p.space_before_pt, 0.0));
}

void TestParagraphIndentGeometryAndSpacing() {
  std::cout << "Running TestParagraphIndentGeometryAndSpacing...\n";
  using namespace huxerui::office::internal;
  const auto first = ComputeParagraphIndentGeometry(400.0F, 20.0F, 10.0F, 30.0F);
  EXPECT(Near(first.origin_shift, 20.0));
  EXPECT(Near(first.first_offset, 30.0));
  EXPECT(Near(first.rest_offset, 0.0));
  EXPECT(Near(first.first_width, 340.0));
  EXPECT(Near(first.rest_width, 370.0));

  const auto hang = ComputeParagraphIndentGeometry(400.0F, 36.0F, 0.0F, -24.0F);
  EXPECT(Near(hang.origin_shift, 12.0));
  EXPECT(Near(hang.first_offset, 0.0));
  EXPECT(Near(hang.rest_offset, 24.0));
  EXPECT(Near(hang.first_width, 388.0));
  EXPECT(Near(hang.rest_width, 364.0));

  const auto over = ComputeParagraphIndentGeometry(400.0F, 10.0F, 0.0F, -50.0F);
  EXPECT(Near(over.origin_shift, 0.0));
  EXPECT(Near(over.rest_offset, 10.0));

  const auto narrow = ComputeParagraphIndentGeometry(60.0F, 100.0F, 100.0F, 0.0F, 40.0F);
  EXPECT(Near(narrow.first_width, 40.0));
  EXPECT(Near(narrow.rest_width, 40.0));

  EXPECT(Near(ResolveLineAdvance(20.0F, 1.0), 20.0));
  EXPECT(Near(ResolveLineAdvance(20.0F, 1.15), 23.0));
  EXPECT(Near(ResolveLineAdvance(20.0F, 2.0), 40.0));
  EXPECT(Near(ResolveLineAdvance(20.0F, 1.0, {LineHeightRule::Exact, 12}, 1.5F), 18.0));
  EXPECT(Near(ResolveLineAdvance(20.0F, 1.0, {LineHeightRule::AtLeast, 12}, 1.5F), 20.0));
  EXPECT(Near(ResolveLineAdvance(20.0F, 1.0, {LineHeightRule::AtLeast, 18}, 1.5F), 27.0));

  const auto gaps = DistributeJustifyGaps(30.0F, 3);
  EXPECT(gaps.size() == 3 && Near(gaps[0], 10.0) && Near(gaps[2], 10.0));
  EXPECT(DistributeJustifyGaps(-5.0F, 2)[1] == 0.0F);
  EXPECT(DistributeJustifyGaps(10.0F, 0).empty());
}

void TestTabStopsResolveParseAndRoundTrip() {
  std::cout << "Running TestTabStopsResolveParseAndRoundTrip...\n";
  using namespace huxerui::office::internal;
  const std::vector<TabStop> stops = {{72.0, TabAlign::Left}, {216.0, TabAlign::Center}, {360.0, TabAlign::Right}};
  EXPECT(Near(ResolveTabStopX(10.0F, stops, 1.0F, 36.0F), 72.0));
  EXPECT(Near(ResolveTabStopX(80.0F, stops, 1.0F, 36.0F), 216.0));
  EXPECT(Near(ResolveTabStopX(400.0F, stops, 1.0F, 36.0F), 432.0));
  EXPECT(Near(ResolveTabStopX(10.0F, stops, 2.0F, 72.0F), 144.0));
  EXPECT(Near(ResolveTabStopX(10.0F, {}, 1.0F, 36.0F), 36.0));
  EXPECT(ResolveTabStopAlign(100.0F, stops, 1.0F) == TabAlign::Center);
  EXPECT(ResolveTabStopAlign(500.0F, stops, 1.0F) == TabAlign::Left);

  EXPECT(FormatTabStopList(stops) == "72L, 216C, 360R");
  const auto parsed = ParseTabStopList("360r; 72, 216 C, 100.5D, junk");
  EXPECT(parsed.size() == 4);
  EXPECT(Near(parsed[0].position_pt, 72.0) && parsed[0].align == TabAlign::Left);
  EXPECT(Near(parsed[1].position_pt, 100.5) && parsed[1].align == TabAlign::Decimal);
  EXPECT(parsed[2].align == TabAlign::Center);
  EXPECT(parsed[3].align == TabAlign::Right);
  EXPECT(ParseTabStopList("").empty());

  OfficeController c = MakeWordController();
  c.Word().SelectBlock(2);
  EXPECT(c.Word().AddTabStop(144.0, TabAlign::Right));
  EXPECT(c.Word().AddTabStop(72.0));
  EXPECT(c.Word().AddTabStop(143.0, TabAlign::Center));
  const auto& ts = Para(c, 2).tab_stops;
  EXPECT(ts.size() == 2);
  EXPECT(Near(ts[0].position_pt, 72.0));
  EXPECT(ts[1].align == TabAlign::Center);
  EXPECT(!c.Word().RemoveTabStop(300.0));
  EXPECT(c.Word().RemoveTabStop(75.0));
  EXPECT(Para(c, 2).tab_stops.size() == 1);
  EXPECT(c.Word().SetTabStops({{432.0, TabAlign::Decimal}, {36.0, TabAlign::Left}}));
  EXPECT(Near(Para(c, 2).tab_stops[0].position_pt, 36.0));

  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rts = reopened->AsWord()->blocks[2].paragraph.tab_stops;
  EXPECT(rts.size() == 2);
  EXPECT(Near(rts[1].position_pt, 432.0) && rts[1].align == TabAlign::Decimal);

  ParagraphSettings s;
  s.tab_stops = ParseTabStopList("200R, 100");
  c.Word().SelectBlock(1);
  EXPECT(c.Word().ApplyParagraphSettings(s));
  EXPECT(Para(c, 1).tab_stops.size() == 2 && Near(Para(c, 1).tab_stops[0].position_pt, 100.0));
}

void TestSquareImageWrapLineBoxAndCustomTableProps() {
  std::cout << "Running TestSquareImageWrapLineBoxAndCustomTableProps...\n";
  using namespace huxerui::office::internal;
  const ParagraphIndentGeometry ig = ComputeParagraphIndentGeometry(400.0F, 10.0F, 0.0F, 20.0F);
  const ParagraphExclusion left_ex{.until_y = 100.0F, .left_cut = 150.0F, .right_cut = 0.0F};
  const LineBox b0 = ResolveLineBox(ig, left_ex, true, 0.0F);
  EXPECT(Near(b0.x, 150.0));
  EXPECT(Near(b0.width, 240.0));
  const LineBox b1 = ResolveLineBox(ig, left_ex, false, 120.0F);
  EXPECT(Near(b1.x, 0.0) && Near(b1.width, 390.0));
  const ParagraphExclusion right_ex{.until_y = 80.0F, .left_cut = 0.0F, .right_cut = 140.0F};
  const LineBox br = ResolveLineBox(ig, right_ex, false, 20.0F);
  EXPECT(Near(br.x, 0.0) && Near(br.width, 250.0));

  OfficeController c = MakeWordController();
  const std::size_t ti = c.Word().InsertTable(3, 3).value();
  EXPECT(c.Word().SetTableCustomBorders(ti, {true, true, false, false, true, false}, 1.25, "2B579A"));
  const auto& t1 = c.Document()->AsWord()->blocks[ti].table;
  EXPECT(t1.border_preset == TableBorderPreset::Custom);
  EXPECT(t1.EffectiveBorders() == (TableBorderSides{true, true, false, false, true, false}));
  EXPECT(Near(t1.border_width_pt, 1.25) && t1.border_color_rgb == "2B579A");

  TableProperties tp;
  tp.align = ParagraphAlign::Center;
  tp.width_percent = 75.0;
  tp.cell_padding_pt = 9.0;
  tp.border_preset = TableBorderPreset::Custom;
  tp.custom_borders = {true, false, true, false, false, true};
  tp.border_width_pt = 1.5;
  tp.border_color_rgb = "217346";
  tp.header_row = true;
  tp.banded_rows = false;
  tp.rows_cant_split = true;
  EXPECT(c.Word().ApplyTableProperties(ti, tp));
  const auto& t2 = c.Document()->AsWord()->blocks[ti].table;
  EXPECT(t2.table_align == ParagraphAlign::Center);
  EXPECT(Near(t2.width_percent, 75.0) && Near(t2.cell_padding_pt, 9.0));
  EXPECT(t2.rows[0].is_header_row && t2.rows[1].cant_split && !t2.banded_rows);

  auto saved = c.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  const auto& rt = reopened->AsWord()->blocks[ti].table;
  EXPECT(rt.border_preset == TableBorderPreset::Custom);
  EXPECT(rt.EffectiveBorders() == tp.custom_borders);
  EXPECT(rt.table_align == ParagraphAlign::Center);
  EXPECT(Near(rt.width_percent, 75.0));
  EXPECT(Near(rt.cell_padding_pt, 9.0));
  EXPECT(Near(rt.border_width_pt, 1.5));
  EXPECT(rt.rows[0].cant_split && rt.rows[0].is_header_row);
}

void TestFontSettingsAndAdvancedSearchReplace() {
  std::cout << "Running TestFontSettingsAndAdvancedSearchReplace...\n";
  OfficeController c = MakeWordController();
  c.Word().SelectBlock(1);
  FontSettings fs;
  fs.font_family = "Georgia";
  fs.font_size_pt = 14.5;
  fs.bold = true;
  fs.italic = true;
  fs.underline = true;
  fs.strikethrough = true;
  fs.superscript = true;
  fs.color_rgb = "2B579A";
  fs.highlight = "FFF59D";
  fs.char_spacing_pt = 2.5;
  fs.char_scale_percent = 120;
  EXPECT(c.Word().ApplyFontSettings(fs));
  const OfficeRun& r = Para(c, 1).runs.front();
  EXPECT(r.font_family == "Georgia" && r.font_size_pt && Near(*r.font_size_pt, 14.5));
  EXPECT(r.bold && r.italic && r.underline && r.strikethrough && r.superscript && !r.subscript);
  EXPECT(r.color_rgb == "2B579A" && r.highlight == "FFF59D");
  EXPECT(Near(r.char_spacing_pt, 2.5) && r.char_scale_percent == 120);

  auto saved = c.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  const OfficeRun& rr = reopened->AsWord()->blocks[1].paragraph.runs.front();
  EXPECT(Near(rr.char_spacing_pt, 2.5));
  EXPECT(rr.char_scale_percent == 120);

  OfficeDocument sdoc = OfficeDocument::CreateWord("Search");
  sdoc.AppendParagraph("cat catalog Cat C_at cat123", 0);
  sdoc.AppendParagraph("item-01 item-99 item-ab", 0);
  OfficeController sc(std::move(sdoc));

  sc.SetSearchQuery("Cat", SearchOptions{.case_sensitive = true});
  EXPECT(sc.SearchMatches().size() == 1);
  EXPECT(sc.ActiveSearchOptions().case_sensitive);

  const std::size_t ww_n = sc.ReplaceAll("cat", "dog", SearchOptions{.case_sensitive = true, .whole_word = true});
  EXPECT(ww_n == 1);
  EXPECT(Para(sc, 1).PlainText() == "dog catalog Cat C_at cat123");

  const std::size_t rx_n = sc.ReplaceAll("item-[0-9]{2}", "ITEM", SearchOptions{.use_regex = true});
  EXPECT(rx_n == 2);
  EXPECT(Para(sc, 2).PlainText() == "ITEM ITEM item-ab");

  const std::size_t wc_n = sc.ReplaceAll("c?t*", "X", SearchOptions{.case_sensitive = false, .whole_word = true, .use_wildcards = true});
  EXPECT(wc_n >= 1);

  sc.SetSearchQuery("[unclosed", SearchOptions{.use_regex = true});
  EXPECT(sc.SearchMatches().empty());
}

void TestUtf8Boundaries() {
  std::string text = "\U0001F600\u4E2D";
  EXPECT(internal::WordReplacementUtf16Length("") == 0);
  EXPECT(internal::WordReplacementUtf16Length("\r\n\n\U0001F600\r\n") == 5);
  EXPECT(internal::WordReplacementUtf16Length("A\rB") == 3);
  EXPECT(internal::WordReplacementUtf16Length("A\r") == 1);
  EXPECT(internal::SafeFirstUtf8CodePoint(text, "R") == "\U0001F600");
  EXPECT(internal::SafeFirstUtf8CodePoint("", "R") == "R");
  EXPECT(internal::Utf16OffsetToUtf8Byte(text, 1) == 0);
  EXPECT(internal::Utf16OffsetToUtf8Byte(text, 2) == 4);
  internal::SafeTruncateUtf8(text, 5);
  EXPECT(text == "\U0001F600");
}

void TestRichSelectionAcrossSurrogatePair() {
  OfficeController c(OfficeDocument::CreateWord());
  auto word = c.Word();
  const auto source = word.AddParagraph("A\U0001F600\u4E2DB").value();
  word.SetSelection(source, 1, 4);
  EXPECT(word.ToggleBold());
  const auto copied = c.CopySelectionText();
  EXPECT(copied == "\U0001F600\u4E2D");
  const auto dest = word.AddParagraph("XY").value();
  word.SetSelection(dest, 1, 1);
  EXPECT(c.PasteRichAtSelection(copied, false));
  EXPECT(word.Selection().utf16_end == 4);
  const auto& p = Para(c, dest);
  EXPECT(p.PlainText() == "X\U0001F600\u4E2DY");
  EXPECT(p.runs.size() == 3 && p.runs[1].bold && p.runs[1].text == copied);
}

TEST_CASE("Word uses the same run for the toolbar and replacement in every text container", "[word][format_edit]") {
  for (const auto kind : {BlockKind::Paragraph, BlockKind::Table, BlockKind::TextBox}) {
    CAPTURE(kind);
    OfficeParagraph p;
    p.runs = {{.text = "A\U0001F600", .bold = true}, {.text = "BC", .italic = true}};
    p.align = ParagraphAlign::Right;
    p.line_spacing = 2;
    p.first_line_indent_pt = -10;
    p.indent_right_pt = 12;
    p.list = ListInfo{.is_ordered = true, .level = 1};
    p.bookmarks = {"start"};
    p.page_break_before = true;
    auto doc = OfficeDocument::CreateWord();
    auto& blocks = doc.AsWord()->blocks;
    blocks.resize(1);
    auto& block = blocks.front();
    block.kind = kind;
    if (kind == BlockKind::Table) block.table.rows.emplace_back().cells.emplace_back().paragraphs = {p};
    else if (kind == BlockKind::TextBox) block.textbox_paragraphs = {p};
    else block.paragraph = p;

    OfficeController c(std::move(doc));
    auto word = c.Word();
    auto select = [&](std::size_t anchor, std::size_t focus) {
      if (kind == BlockKind::Table) word.SetTableCellSelection(0, {0, 0, anchor}, {0, 0, focus});
      else word.SetSelection(0, anchor, focus);
    };
    auto replace = [&](std::string_view text) {
      const auto sel = word.Selection();
      if (kind == BlockKind::Table) return word.ReplaceTableCellRange(0, 0, 0, sel.anchor_utf16, sel.focus_utf16, text);
      if (kind == BlockKind::TextBox) return word.ReplaceTextBoxRange(0, sel.anchor_utf16, sel.focus_utf16, text);
      return word.ReplaceSelection(text);
    };
    auto paragraph = [&]() -> const OfficeParagraph& {
      const auto& b = c.Document()->AsWord()->blocks.front();
      if (kind == BlockKind::Table) return b.table.rows[0].cells[0].paragraphs.front();
      if (kind == BlockKind::TextBox) return b.textbox_paragraphs.front();
      return b.paragraph;
    };

    select(3, 3);
    CHECK(word.ActiveRunStyle().bold);
    REQUIRE(replace("x"));
    CHECK(paragraph().runs.front().text == "A\U0001F600x");
    REQUIRE(c.Undo());
    for (bool reverse : {false, true}) {
      select(reverse ? 4 : 3, reverse ? 3 : 4);
      CHECK(word.ActiveRunStyle().italic);
      REQUIRE(replace("x"));
      CHECK(paragraph().runs.back().text == "xC");
      CHECK(paragraph().runs.back().italic);
      REQUIRE(c.Undo());
      CHECK(word.Selection().anchor_utf16 == (reverse ? 4 : 3));
    }

    word.SetTypingCaretMode(true);
    select(3, 3);
    REQUIRE(word.ToggleUnderline());
    REQUIRE(replace("u"));
    select(5, 5);
    CHECK_FALSE(word.PendingTypingStyle());
    REQUIRE(c.Undo());
    CHECK(word.Selection().focus_utf16 == 3);
    CHECK(word.ActiveRunStyle().underline);
    CHECK(word.ActiveRunStyle().bold);
    REQUIRE(c.Redo());
    CHECK(word.Selection().focus_utf16 == 5);
    CHECK_FALSE(word.ActiveRunStyle().underline);
    REQUIRE(c.Undo());
    REQUIRE(replace("v"));
    REQUIRE(paragraph().runs.size() == 3);
    CHECK(paragraph().runs[1].underline);
    CHECK(paragraph().runs[1].bold);
    REQUIRE(c.Undo());

    select(1, 1);
    REQUIRE(replace("x"));
    select(5, 5);
    REQUIRE(word.ToggleUnderline());
    REQUIRE(c.Undo());
    CHECK_FALSE(word.PendingTypingStyle());
    CHECK_FALSE(word.ActiveRunStyle().underline);
    REQUIRE(replace("y"));
    CHECK(paragraph().runs.front().text == "Ay\U0001F600");
    REQUIRE(c.Undo());

    select(4, 3);
    REQUIRE(c.PasteTextAtSelection("paste"));
    CHECK(paragraph().runs.back().text == "pasteC");
    CHECK(paragraph().runs.back().italic);
    REQUIRE(c.Undo());
    select(5, 0);
    REQUIRE(replace(""));
    CHECK(word.ActiveRunStyle().bold);
    REQUIRE(replace("z"));
    CHECK(paragraph().runs.front().bold);
    REQUIRE(c.Undo());
    REQUIRE(c.Undo());

    select(5, 5);
    REQUIRE(replace("\r\n"));
    CHECK(word.ActiveRunStyle().italic);
    REQUIRE(replace("z"));
    const auto& result = c.Document()->AsWord()->blocks;
    const auto& next = kind == BlockKind::Table ? result[0].table.rows[0].cells[0].paragraphs.at(1)
                       : kind == BlockKind::TextBox ? result[0].textbox_paragraphs.at(1) : result.at(1).paragraph;
    CHECK(next.PlainText() == "z");
    CHECK(next.runs.front().italic);
    CHECK(next.align == p.align);
    CHECK(next.line_spacing == p.line_spacing);
    CHECK(next.first_line_indent_pt == p.first_line_indent_pt);
    CHECK(next.indent_right_pt == p.indent_right_pt);
    CHECK(next.list == p.list);
    CHECK(next.bookmarks.empty());
    CHECK_FALSE(next.page_break_before);
    CHECK(paragraph().bookmarks == p.bookmarks);
  }
}

TEST_CASE("Word replaces mixed ranges without removing objects or losing clipboard runs", "[word][word_cross]") {
  auto doc = OfficeDocument::CreateWord();
  auto& blocks = doc.AsWord()->blocks;
  blocks.resize(5);
  blocks[0].paragraph.runs = {{.text = "abc", .bold = true}};
  blocks[1].paragraph.runs = {{.text = "D"}};
  blocks[2].kind = BlockKind::Table;
  auto& cells = blocks[2].table.rows.emplace_back().cells;
  cells.resize(3);
  cells[0].paragraphs = {{.runs = {{.text = "EF", .italic = true}}}};
  cells[0].col_span = 2;
  cells[1].is_merged_continuation = true;
  cells[2].paragraphs = {{.runs = {{.text = "G"}}}, {.runs = {{.text = "H"}}}};
  blocks[3].kind = BlockKind::TextBox;
  blocks[3].textbox_paragraphs = {{.runs = {{.text = "IJ", .underline = true}}}};
  blocks[4].paragraph.runs = {{.text = "KL"}};
  OfficeController c(std::move(doc));
  const auto word = c.Word();
  word.SetRangeSelection({3, 1}, {0, 1});
  const auto before = word.Selection();
  const auto copied = c.CutSelectionText();
  CHECK(copied == "bc\nD\nEF\tG\nH\nI");
  REQUIRE(c.UndoCount() == 1);
  const auto& cut = c.Document()->AsWord()->blocks;
  REQUIRE(cut.size() == 4);
  CHECK(cut[0].paragraph.PlainText() == "a");
  REQUIRE(cut[1].kind == BlockKind::Table);
  const auto& row = cut[1].table.rows.at(0);
  CHECK(row.cells.at(0).PlainText().empty());
  CHECK(row.cells.at(0).col_span == 2);
  CHECK(row.cells.at(1).is_merged_continuation);
  CHECK(row.cells.at(2).PlainText().empty());
  CHECK(cut[2].textbox_paragraphs.at(0).PlainText() == "J");
  CHECK(cut[2].textbox_paragraphs.at(0).runs.at(0).underline);
  CHECK(cut[3].paragraph.PlainText() == "KL");
  REQUIRE(c.Undo());
  CHECK(word.Selection() == before);
  REQUIRE(c.PasteRichAtSelection(copied, false));
  REQUIRE(c.UndoCount() == 1);
  CHECK(Para(c, 0).PlainText() == "abc");
  CHECK(Para(c, 2).PlainText() == "EF\tG");
  CHECK(Para(c, 2).runs.at(0).italic);
  CHECK(Para(c, 4).runs.at(0).underline);
  CHECK(word.Selection().focus_block == 4);
  CHECK(word.Selection().focus_utf16 == 1);
  REQUIRE(c.Undo());
  CHECK(word.Selection() == before);
  CHECK(c.CopySelectionText() == copied);
  word.SelectTableCell(2, 0, 1);
  CHECK(word.Selection().focus_col == 0);
  REQUIRE(c.PasteTextAtSelection("Z"));
  CHECK(c.Document()->AsWord()->blocks.at(2).table.rows.at(0).cells.at(0).PlainText() == "ZEF");
  REQUIRE(c.Undo());
  word.SetRangeSelection({3, 1}, {0, 1});
  REQUIRE(c.PasteTextAtSelection("X\r\nY"));
  CHECK(Para(c, 0).PlainText() == "aX");
  CHECK(Para(c, 1).PlainText() == "Y");
  CHECK(c.Document()->AsWord()->blocks.at(2).kind == BlockKind::Table);
}

TEST_CASE("Word edits only the selected characters across cell boundaries", "[word][word_cross]") {
  auto doc = OfficeDocument::CreateWord();
  auto& blocks = doc.AsWord()->blocks;
  blocks.resize(1);
  blocks[0].kind = BlockKind::Table;
  auto& rows = blocks[0].table.rows;
  rows.resize(2);
  rows[0].cells.resize(2);
  rows[0].cells[0].paragraphs = {{.runs = {{.text = "left"}}}};
  rows[0].cells[1].paragraphs = {{.runs = {{.text = "ab", .italic = true}}}};
  rows[1].cells.emplace_back().paragraphs = {{.runs = {{.text = "CD"}}}};
  OfficeController c(std::move(doc));
  const auto word = c.Word();
  auto cell = [&](std::size_t r, std::size_t col) -> const OfficeTableCell& {
    return c.Document()->AsWord()->blocks.at(0).table.rows.at(r).cells.at(col);
  };
  word.SetTableCellSelection(0, {1, 0, 1}, {0, 1, 1});
  auto before = word.Selection();
  CHECK(c.CopySelectionText() == "b\nC");
  REQUIRE(word.ToggleBold());
  CHECK_FALSE(cell(0, 1).paragraphs.at(0).runs.front().bold);
  CHECK(cell(0, 1).paragraphs.at(0).runs.back().bold);
  CHECK(cell(1, 0).paragraphs.at(0).runs.front().bold);
  CHECK_FALSE(cell(1, 0).paragraphs.at(0).runs.back().bold);
  REQUIRE(c.Undo());
  REQUIRE(c.PasteRichAtSelection("b\nC", false));
  CHECK(cell(0, 1).PlainText() == "ab\nC");
  CHECK(cell(0, 1).paragraphs.at(0).runs.back().italic);
  CHECK_FALSE(cell(0, 1).paragraphs.at(1).runs.front().italic);
  CHECK(cell(1, 0).PlainText() == "D");
  CHECK(word.Selection().focus_col == 1);
  CHECK(word.Selection().focus_utf16 == 4);
  REQUIRE(c.Undo());
  CHECK(word.Selection() == before);
  REQUIRE(c.PasteTextAtSelection("X"));
  CHECK(cell(0, 0).PlainText() == "left");
  CHECK(cell(0, 1).PlainText() == "aX");
  CHECK(cell(1, 0).PlainText() == "D");
  REQUIRE(c.Undo());
  word.SetTableCellSelection(0, {0, 1, 2}, {1, 0, 0});
  REQUIRE(word.ReplaceSelection(""));
  CHECK_FALSE(word.Selection().HasRange());
  CHECK(word.Selection().focus_col == 1);
  CHECK(word.Selection().focus_utf16 == 2);
  CHECK(c.UndoCount() == 0);
  word.SetTableCellSelection(0, {0, 0, 4}, {0, 1, 1});
  CHECK(word.ActiveRunStyle().italic);
  REQUIRE(word.ReplaceSelection("x"));
  CHECK(cell(0, 0).PlainText() == "leftx");
  CHECK(cell(0, 0).paragraphs.at(0).runs.back().italic);
  CHECK(cell(0, 1).PlainText() == "b");
  REQUIRE(c.Undo());
  CHECK_FALSE(word.ReplaceTableCellRange(0, 3, 0, 0, 1, "invalid"));
  CHECK(c.UndoCount() == 0);
}

TEST_CASE("Word selection samples the earliest selected character across paragraphs", "[word][format_edit]") {
  auto doc = OfficeDocument::CreateWord();
  auto& blocks = doc.AsWord()->blocks;
  blocks.resize(3);
  blocks[0].paragraph.runs = {{.text = "AB", .bold = true}};
  blocks[1].paragraph.runs = {{.text = "", .underline = true}};
  blocks[2].paragraph.runs = {{.text = "CD", .italic = true}};
  OfficeController c(std::move(doc));
  auto word = c.Word();
  word.SetRangeSelection({0, 1}, {2, 1});
  CHECK(word.ActiveRunStyle().bold);
  word.SetRangeSelection({2, 1}, {0, 2});
  CHECK(word.ActiveRunStyle().italic);
  REQUIRE(word.ReplaceSelection("x"));
  CHECK(Para(c, 0).runs.back().text == "xD");
  CHECK(Para(c, 0).runs.back().italic);
}

TEST_CASE("Word split and merge preserve inline styles and exit headings", "[word][format_edit]") {
  auto doc = OfficeDocument::CreateWord();
  auto& blocks = doc.AsWord()->blocks;
  blocks.resize(1);
  auto& p = blocks.front().paragraph;
  p.runs = {{.text = "A", .bold = true, .font_size_pt = 24}, {.text = "B", .italic = true}};
  p.style_id = "Heading1";
  p.heading_level = 1;
  OfficeController c(std::move(doc));
  const auto word = c.Word();
  REQUIRE(word.SplitParagraphAt(0, 0));
  CHECK(Para(c, 0).runs.front().bold);
  CHECK(Para(c, 1).heading_level == 0);
  CHECK(Para(c, 1).style_id == "Normal");
  CHECK(Para(c, 1).runs.front().bold);
  CHECK(Para(c, 1).runs.back().italic);
  REQUIRE(word.MergeParagraphWithPrevious(1));
  CHECK(Para(c, 0).PlainText() == "AB");
  word.SetSelection(0, 1, 2);
  REQUIRE(word.ReplaceSelection("\n"));
  CHECK(Para(c, 1).style_id == "Normal");
  CHECK_FALSE(word.ActiveRunStyle().bold);
  CHECK_FALSE(word.ActiveRunStyle().font_size_pt);
  CHECK(word.ActiveRunStyle().italic);
}

TEST_CASE("Word formatting and target changes delimit typing history", "[word][format_edit]") {
  auto c = MakeWordController();
  auto word = c.Word();
  word.SetTypingCaretMode(true);
  word.SetSelection(1, 0, 0);
  REQUIRE(word.ReplaceSelection("a"));
  const auto before_format = Para(c, 1);
  REQUIRE(word.ToggleUnderline());
  REQUIRE(word.ReplaceSelection("b"));
  REQUIRE(c.Undo());
  CHECK(Para(c, 1) == before_format);
  CHECK(word.ActiveRunStyle().underline);
  REQUIRE(word.SetSelectionHyperlink("https://example.org", "link"));
  REQUIRE(c.Undo());
  CHECK(word.ActiveRunStyle().hyperlink.empty());
  CHECK(word.ActiveRunStyle().underline);
  word.SelectBlock(2);
  CHECK_FALSE(word.PendingTypingStyle());
  REQUIRE(word.ToggleItalic());
  REQUIRE(word.AddParagraph("Other"));
  CHECK_FALSE(word.PendingTypingStyle());
  CHECK(word.Selection().focus_block == word.SelectedBlockIndex());
  REQUIRE(c.Undo());
  CHECK(word.PendingTypingStyle().has_value());
  REQUIRE(word.InsertTextBox("box"));
  CHECK_FALSE(word.PendingTypingStyle());
  REQUIRE(word.ToggleItalic());
  REQUIRE(word.ReplaceTextBoxRange(word.SelectedBlockIndex(), 1, 1, "z"));
  CHECK_FALSE(word.ActiveRunStyle().italic);
  CHECK_FALSE(word.PendingTypingStyle());
}

TEST_CASE("Word edits retain unchanged cell runs and delimit pending styles by cell", "[word][format_edit]") {
  auto doc = OfficeDocument::CreateWord();
  auto& block = doc.AsWord()->blocks.front();
  block.kind = BlockKind::Table;
  auto& cells = block.table.rows.emplace_back().cells;
  cells.resize(2);
  cells[0].paragraphs = {{.runs = {{.text = "ab", .bold = true}, {.text = "cd", .italic = true}}},
                         {.runs = {{.text = "ef", .underline = true}}}};
  OfficeController c(std::move(doc));
  const auto word = c.Word();
  REQUIRE(word.EditTableCellText(0, 0, 0, "abXd\nef"));
  const auto& updated = c.Document()->AsWord()->blocks[0].table.rows[0].cells[0].paragraphs;
  REQUIRE(updated.size() == 2);
  CHECK(updated[0].runs.front().bold);
  CHECK(updated[0].runs.back().text == "Xd");
  CHECK(updated[0].runs.back().italic);
  CHECK(updated[1].runs.front().underline);
  word.SetTypingCaretMode(true);
  word.SelectTableCell(0, 0, 0);
  REQUIRE(word.ToggleItalic());
  word.SelectTableCell(0, 0, 1);
  CHECK_FALSE(word.PendingTypingStyle());
  REQUIRE(word.ToggleUnderline());
  REQUIRE(word.ReplaceTableCellRange(0, 0, 0, 0, 0, "x"));
  CHECK_FALSE(word.ActiveRunStyle().underline);
  REQUIRE(c.Undo());
  CHECK(word.Selection().focus_col == 1);
  CHECK(word.ActiveRunStyle().underline);
}

TEST_CASE("Word hidden and deleted runs do not supply the typing style", "[word][format_edit]") {
  auto doc = OfficeDocument::CreateWord();
  auto& p = doc.AsWord()->blocks.front().paragraph;
  p.runs = {{.text = "abc", .bold = true}, {.text = "secret", .hidden = true},
            {.text = "old", .is_deletion = true}, {.text = "DEF", .italic = true}};
  OfficeController c(std::move(doc));
  const auto word = c.Word();
  word.SetSelection(0, 1, 1);
  REQUIRE(word.ReplaceSelection("x"));
  CHECK(Para(c, 0).runs.front().text == "axbc");
  CHECK(Para(c, 0).runs.at(1).hidden);
  word.SetSelection(0, 4, 6);
  CHECK(word.ActiveRunStyle().italic);
  REQUIRE(word.ReplaceSelection("y"));
  CHECK(Para(c, 0).runs.back().text == "yF");
  word.SetTrackChangesRecording(true);
  word.SetSelection(0, 0, 6);
  REQUIRE(word.ReplaceSelection(""));
  CHECK(word.ActiveRunStyle().bold);
  CHECK(c.Document()->AsWord()->tracked_changes.back().text == "axbcyF");
  CHECK_FALSE(word.ActiveRunStyle().is_deletion);
  REQUIRE(word.ReplaceSelection("z"));
  CHECK(Para(c, 0).runs.back().is_insertion);
  CHECK(Para(c, 0).runs.back().bold);
}

void TestNestedRangeReplacement() {
  for (auto kind : {BlockKind::Table, BlockKind::TextBox}) {
    auto doc = OfficeDocument::CreateWord();
    auto& blocks = doc.AsWord()->blocks;
    blocks.clear();
    auto& block = blocks.emplace_back();
    block.kind = kind;
    OfficeParagraph initial;
    initial.align = ParagraphAlign::Right;
    initial.runs = {{.text = "AB", .bold = true}, {.text = "CD", .italic = true}};
    if (kind == BlockKind::Table) {
      block.table.rows.emplace_back().cells.emplace_back().paragraphs.push_back(initial);
    } else {
      block.textbox_paragraphs.push_back(initial);
    }

    OfficeController c(std::move(doc));
    auto word = c.Word();
    auto replace = [&](std::size_t start, std::size_t end, std::string_view text) {
      return kind == BlockKind::Table ? word.ReplaceTableCellRange(0, 0, 0, start, end, text)
                                      : word.ReplaceTextBoxRange(0, start, end, text);
    };
    auto paragraphs = [&]() -> const std::vector<OfficeParagraph>& {
      const auto& current = c.Document()->AsWord()->blocks.front();
      return kind == BlockKind::Table ? current.table.rows[0].cells[0].paragraphs : current.textbox_paragraphs;
    };
    EXPECT(replace(3, 1, "x\n\ny"));
    EXPECT(paragraphs().size() == 3);
    if (paragraphs().size() != 3) continue;
    EXPECT(paragraphs()[0].PlainText() == "Ax" && paragraphs()[0].runs.front().bold);
    EXPECT(paragraphs()[1].PlainText().empty());
    EXPECT(paragraphs()[2].PlainText() == "yD" && paragraphs()[2].runs.back().italic);
    EXPECT(paragraphs()[2].align == ParagraphAlign::Right);
    EXPECT(word.Selection().utf16_end == 5);
    EXPECT(replace(1, 5, ""));
    EXPECT(paragraphs().size() == 1 && paragraphs()[0].PlainText() == "AD");
    EXPECT(c.Undo());
    EXPECT(paragraphs().size() == 3);

    EXPECT(replace(1, 5, "\U0001F600\r\nX\r\n"));
    const auto caret = word.Selection();
    EXPECT(caret.utf16_start == 6 && caret.utf16_end == 6);
    EXPECT(caret.anchor_utf16 == 6 && caret.focus_utf16 == 6);
    EXPECT(replace(caret.utf16_start, caret.utf16_end, "!"));
    EXPECT(paragraphs().size() == 3 && paragraphs().back().PlainText() == "!D");
  }
}

void TestUndoRestoresWordSelection() {
  OfficeController c(OfficeDocument::CreateWord());
  auto word = c.Word();
  const auto block = word.AddParagraph("abcd").value();
  word.SetSelection(block, 3, 1);
  const auto before = word.Selection();
  EXPECT(word.ReplaceSelection("X\nY"));
  const auto after = word.Selection();
  EXPECT(after.focus_block == block + 1 && after.focus_utf16 == 1);
  EXPECT(c.Undo());
  EXPECT(word.Selection() == before && word.SelectedBlockIndex() == block);
  EXPECT(Para(c, block).PlainText() == "abcd");
  EXPECT(c.Redo());
  EXPECT(word.Selection() == after && word.SelectedBlockIndex() == block + 1);
  EXPECT(c.Undo());
  EXPECT(word.ReplaceSelection("!"));
  EXPECT(Para(c, block).PlainText() == "a!d");
  EXPECT(!c.CanRedo());

  const auto table = word.InsertTable(2, 2).value();
  EXPECT(word.EditTableCellText(table, 1, 0, "AB"));
  word.SetTableCellSelection(table, {1, 0, 1}, {1, 0, 1});
  const auto in_cell = word.Selection();
  EXPECT(c.PasteTextAtSelection("x\r\ny"));
  const auto pasted = word.Selection();
  word.SelectBlock(block);
  EXPECT(c.Undo());
  EXPECT(word.Selection() == in_cell && word.SelectedBlockIndex() == table);
  EXPECT(word.SelectedTableCell().first == 1 && word.SelectedTableCell().second == 0);
  EXPECT(c.Redo());
  EXPECT(word.SelectedBlockIndex() == block);
  EXPECT(c.Undo());
  EXPECT(c.PasteTextAtSelection("!"));
  EXPECT(c.Document()->AsWord()->blocks[table].table.rows[1].cells[0].PlainText() == "A!B");
  EXPECT(pasted.focus_utf16 == 4);

  c.Load(OfficeDocument::CreateWord());
  EXPECT(!c.CanUndo() && !c.CanRedo());
  EXPECT(word.Selection() == WordSelection{} && word.SelectedBlockIndex() == 0);
}

void TestWordPagination() {
  auto doc = OfficeDocument::CreateWord();
  auto& word = *doc.AsWord();
  word.blocks.clear();
  word.show_page_numbers = false;
  auto lines = [](std::size_t n) {
    std::string text = "Line";
    while (--n) text += "\nLine";
    return text;
  };
  auto pages = [&]() {
    auto result = OfficeController(doc).BuildPrintableDocument().paginate(
        {.paper_size = {320, 140}, .printable_area = {10, 20, 300, 100}});
    EXPECT(result.Succeeded());
    return result.Succeeded() ? result->size() : 0u;
  };
  doc.AppendParagraph(lines(4));
  doc.AppendParagraph(lines(6));
  doc.AppendParagraph(lines(2));
  auto& middle = word.blocks[1].paragraph;
  EXPECT(pages() == 2);
  middle.keep_lines_together = true;
  EXPECT(pages() == 3);
  middle.keep_lines_together = false;
  word.blocks[0].paragraph.runs.front().text = lines(5);
  middle.runs.front().text = lines(5);
  EXPECT(pages() == 3);
  middle.widow_control = false;
  EXPECT(pages() == 2);

  word.blocks[0].paragraph.runs.front().text = lines(4);
  auto& table = word.blocks[1];
  table.kind = BlockKind::Table;
  auto& row = table.table.rows.emplace_back();
  auto& run = row.cells.emplace_back().paragraphs.emplace_back().runs.emplace_back();
  run.text = lines(6);
  EXPECT(pages() == 2);
  row.cant_split = true;
  EXPECT(pages() == 3);
  run.text = lines(40);
  EXPECT(pages() >= 6);
}

void TestWordTableCutAndHighFidelityChartTextBoxBookmarks() {
  OfficeController ctrl(OfficeDocument::CreateWord("Phase 1 Spec"));
  auto word = ctrl.Word();
  auto t_idx = word.InsertTable(2, 2);
  EXPECT(t_idx.has_value());
  EXPECT(word.EditTableCellText(*t_idx, 0, 0, "Alpha Beta"));
  EXPECT(word.EditTableCellText(*t_idx, 0, 1, "Gamma"));
  word.SetTableCellSelection(*t_idx, {0, 0, 0}, {0, 0, 5});
  const std::string cut_single = ctrl.CutSelectionText();
  EXPECT(cut_single == "Alpha");
  EXPECT(ctrl.Document()->AsWord()->blocks[*t_idx].table.rows[0].cells[0].PlainText() == " Beta");
  EXPECT(ctrl.Undo());
  EXPECT(ctrl.Document()->AsWord()->blocks[*t_idx].table.rows[0].cells[0].PlainText() == "Alpha Beta");

  // Multi-cell cut removes range atomically
  word.SetTableCellSelection(*t_idx, {0, 0, 6}, {0, 1, 3});
  const std::string cut_multi = ctrl.CutSelectionText();
  EXPECT(cut_multi == "Beta\tGam");
  EXPECT(ctrl.Document()->AsWord()->blocks[*t_idx].table.rows[0].cells[0].PlainText() == "Alpha ");
  EXPECT(ctrl.Document()->AsWord()->blocks[*t_idx].table.rows[0].cells[1].PlainText() == "ma");

  // Round-trip Word Chart, TextBox, Bookmark, and CommentRange
  auto c_idx = word.InsertChart(ChartKind::Line, "Monthly ARR", {"Jan", "Feb", "Mar"}, {10.0, 22.5, 35.0});
  EXPECT(c_idx.has_value());
  auto tb_idx = word.InsertTextBox("Important Callout");
  EXPECT(tb_idx.has_value());
  auto p_idx = word.AddParagraph("Anchored text");
  EXPECT(p_idx.has_value());
  word.SelectBlock(*p_idx);
  EXPECT(word.AddComment("Alice", "Check bookmark"));

  OfficeDocument doc = *ctrl.Document();
  doc.AsWord()->blocks[*p_idx].paragraph.bookmarks.push_back("sec_intro");
  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const WordDocument* rw = reopened->AsWord();
  EXPECT(rw != nullptr);
  bool found_chart = false;
  bool found_tb = false;
  bool found_bm = false;
  for (const auto& b : rw->blocks) {
    if (b.kind == BlockKind::Chart && b.chart.title == "Monthly ARR" && b.chart.kind == ChartKind::Line &&
        b.chart.values.size() == 3 && Near(b.chart.values[1], 22.5)) {
      found_chart = true;
    }
    if (b.kind == BlockKind::TextBox && !b.textbox_paragraphs.empty() &&
        b.textbox_paragraphs.front().PlainText() == "Important Callout") {
      found_tb = true;
    }
    if (b.kind == BlockKind::Paragraph && !b.paragraph.bookmarks.empty() &&
        b.paragraph.bookmarks.front() == "sec_intro") {
      found_bm = true;
    }
  }
  EXPECT(found_chart);
  EXPECT(found_tb);
  EXPECT(found_bm);
  EXPECT(rw->comments.size() == 1 && rw->comments[0].author == "Alice");

  // Phase 4 + Stage 8: Structured OMML math round-trip (<m:oMath>, <m:f>, <m:rad>, <m:sSup>)
  OfficeDocument mdoc = OfficeDocument::CreateWord("Math Spec");
  mdoc.AsWord()->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = "Quadratic:"}},
          .math_expressions = {"x = (-b +/- sqrt(b^2 - 4ac)) / (2a)", "E = mc^2"},
      },
  });
  auto mbytes = mdoc.SaveToBytes();
  EXPECT(mbytes.Succeeded());
  auto mpkg = OfficePackage::Open(mbytes.Value());
  EXPECT(mpkg.Succeeded());
  auto doc_xml = mpkg->ReadPart("word/document.xml");
  EXPECT(doc_xml.Succeeded());
  std::string dxml(reinterpret_cast<const char*>(doc_xml->data()), doc_xml->size());
  EXPECT(dxml.find("<m:oMath>") != std::string::npos);
  EXPECT(dxml.find("<m:f>") != std::string::npos);
  EXPECT(dxml.find("<m:rad>") != std::string::npos);
  EXPECT(dxml.find("<m:sSup>") != std::string::npos);

  auto mreopened = OfficeDocument::Open(mbytes.Value());
  EXPECT(mreopened.Succeeded());
  bool found_math = false;
  for (const auto& b : mreopened->AsWord()->blocks) {
    if (b.kind == BlockKind::Paragraph && b.paragraph.math_expressions.size() == 2 &&
        b.paragraph.math_expressions[0].find("sqrt(b^2") != std::string::npos &&
        b.paragraph.math_expressions[0].find("2a") != std::string::npos &&
        b.paragraph.math_expressions[1] == "E = mc^2") {
      found_math = true;
    }
  }
  EXPECT(found_math);

  // Stage 8: WordController::InsertEquation + Undo/Redo + <m:sSubSup> round-trip + 2D PDF export
  OfficeController eq_ctrl(OfficeDocument::CreateWord("Equations"));
  const auto eq_idx = eq_ctrl.Word().InsertEquation("sum_(i=1)^n x_i^2 = (n(n+1)(2n+1))/6");
  EXPECT(eq_idx.has_value());
  EXPECT(eq_ctrl.Document()->AsWord()->blocks[*eq_idx].kind == BlockKind::Paragraph);
  EXPECT(eq_ctrl.Document()->AsWord()->blocks[*eq_idx].paragraph.math_expressions.size() == 1);
  EXPECT(eq_ctrl.CanUndo());
  EXPECT(eq_ctrl.Undo());
  EXPECT(eq_ctrl.Redo());
  auto eq_bytes = eq_ctrl.Document()->SaveToBytes();
  EXPECT(eq_bytes.Succeeded());
  auto eq_pkg = OfficePackage::Open(eq_bytes.Value());
  EXPECT(eq_pkg.Succeeded());
  auto eq_xml_b = eq_pkg->ReadPart("word/document.xml");
  EXPECT(eq_xml_b.Succeeded());
  std::string eq_xml(reinterpret_cast<const char*>(eq_xml_b->data()), eq_xml_b->size());
  EXPECT(eq_xml.find("<m:sSubSup>") != std::string::npos);
  EXPECT(eq_xml.find("<m:f>") != std::string::npos);
  auto eq_pdf = OfficeExporter::ToPdf(*eq_ctrl.Document());
  EXPECT(eq_pdf.Succeeded());
  EXPECT(eq_pdf->size() > 500);
  const std::string eq_pdf_str(reinterpret_cast<const char*>(eq_pdf->data()), eq_pdf->size());
  EXPECT(eq_pdf_str.find("/HUXMTH+FM1") != std::string::npos);

  // MicroTeX full LaTeX matrix + native OOXML <m:m><m:mr> round-trip
  const auto mat_idx = eq_ctrl.Word().InsertEquation("A = \\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}");
  EXPECT(mat_idx.has_value());
  auto mat_bytes = eq_ctrl.Document()->SaveToBytes();
  EXPECT(mat_bytes.Succeeded());
  auto mat_pkg = OfficePackage::Open(mat_bytes.Value());
  EXPECT(mat_pkg.Succeeded());
  auto mat_xml_b = mat_pkg->ReadPart("word/document.xml");
  EXPECT(mat_xml_b.Succeeded());
  const std::string mat_xml(reinterpret_cast<const char*>(mat_xml_b->data()), mat_xml_b->size());
  EXPECT(mat_xml.find("<m:m>") != std::string::npos);
  EXPECT(mat_xml.find("<m:mr>") != std::string::npos);
  auto mat_reopened = OfficeDocument::Open(mat_bytes.Value());
  EXPECT(mat_reopened.Succeeded());
  bool found_matrix = false;
  for (const auto& b : mat_reopened->AsWord()->blocks) {
    if (b.kind == BlockKind::Paragraph) {
      for (const auto& m : b.paragraph.math_expressions) {
        if (m.find("\\begin{pmatrix}") != std::string::npos) found_matrix = true;
      }
    }
  }
  EXPECT(found_matrix);

  // EditEquation & DeleteEquation with Undo/Redo + deeply-nested linear math loop safety
  EXPECT(eq_ctrl.Word().EditEquation(*mat_idx, 0, "E = mc^2"));
  EXPECT(eq_ctrl.Document()->AsWord()->blocks[*mat_idx].paragraph.math_expressions[0] == "E = mc^2");
  EXPECT(eq_ctrl.Undo());
  EXPECT(eq_ctrl.Document()->AsWord()->blocks[*mat_idx].paragraph.math_expressions[0].find("\\begin{pmatrix}") != std::string::npos);
  EXPECT(eq_ctrl.Redo());
  EXPECT(eq_ctrl.Document()->AsWord()->blocks[*mat_idx].paragraph.math_expressions[0] == "E = mc^2");
  const std::size_t blocks_before_del = eq_ctrl.Document()->AsWord()->blocks.size();
  EXPECT(eq_ctrl.Word().DeleteEquation(*mat_idx, 0));
  EXPECT(eq_ctrl.Document()->AsWord()->blocks.size() == blocks_before_del - 1);
  EXPECT(eq_ctrl.Undo());
  EXPECT(eq_ctrl.Document()->AsWord()->blocks.size() == blocks_before_del);
  // Deeply nested expression (> 32 parens) must parse and export to PDF cleanly without hanging
  std::string deep_expr;
  for (int d = 0; d < 40; ++d) deep_expr += "(";
  deep_expr += "x + 1";
  for (int d = 0; d < 40; ++d) deep_expr += ")";
  const auto deep_idx = eq_ctrl.Word().InsertEquation(deep_expr);
  EXPECT(deep_idx.has_value());
  auto deep_pdf = OfficeExporter::ToPdf(*eq_ctrl.Document());
  EXPECT(deep_pdf.Succeeded() && deep_pdf->size() > 500);

  // PCRE2 Unicode/Chinese regex + ReDoS-bounded safety check + Area/Scatter chart round-trip & PDF
  OfficeDocument pcre_doc = OfficeDocument::CreateWord("Regex & Charts");
  pcre_doc.AppendParagraph("项目进度：2026年第4季度完成，编号 A123 与 B456");
  pcre_doc.AppendParagraph("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa!");
  OfficeController pcre_ctrl(std::move(pcre_doc));
  SearchOptions rx_opts;
  rx_opts.use_regex = true;
  EXPECT(pcre_ctrl.ReplaceAll("[A-Z]\\d{3}", "CODE", rx_opts) == 2);
  pcre_ctrl.SetSearchQuery("第\\d季度", rx_opts);
  EXPECT(pcre_ctrl.SearchMatches().size() == 1);
  // Adversarial backtracking pattern must terminate immediately via PCRE2 match/depth limits
  pcre_ctrl.SetSearchQuery("(a+)+$", rx_opts);
  EXPECT(pcre_ctrl.SearchMatches().empty());

  const auto area_blk = pcre_ctrl.Word().InsertChart(ChartKind::Area, "Area Trend", {"Q1", "Q2", "Q3"}, {10.0, 25.0, 40.0});
  const auto scat_blk = pcre_ctrl.Word().InsertChart(ChartKind::Scatter, "Scatter Points", {"1", "2", "3"}, {5.0, 18.0, 12.0});
  EXPECT(area_blk.has_value() && scat_blk.has_value());
  auto ch_bytes = pcre_ctrl.Document()->SaveToBytes();
  EXPECT(ch_bytes.Succeeded());
  auto ch_reopened = OfficeDocument::Open(ch_bytes.Value());
  EXPECT(ch_reopened.Succeeded());
  bool found_area = false, found_scatter = false;
  for (const auto& b : ch_reopened->AsWord()->blocks) {
    if (b.kind == BlockKind::Chart && b.chart.kind == ChartKind::Area) found_area = true;
    if (b.kind == BlockKind::Chart && b.chart.kind == ChartKind::Scatter) found_scatter = true;
  }
  EXPECT(found_area && found_scatter);
  auto ch_pdf = OfficeExporter::ToPdf(*pcre_ctrl.Document());
  EXPECT(ch_pdf.Succeeded() && ch_pdf->size() > 500);
}

void TestWordRepeatingHeadersNestedTablesCellBordersAndEndnotes() {
  std::printf("Running TestWordRepeatingHeadersNestedTablesCellBordersAndEndnotes...\n");
  OfficeDocument doc = OfficeDocument::CreateWord("TableAndEndnotes");
  OfficeController ctrl(std::move(doc));
  auto w = ctrl.Word();

  // 1. Create a 42-row table so it spans multiple pages in PDF & Print pagination
  auto tbl_blk = w.InsertTable(20, 3);
  EXPECT(tbl_blk.has_value());
  for (std::size_t extra = 0; extra < 22; ++extra) {
    EXPECT(w.InsertTableRow(*tbl_blk, 19 + extra, true));
  }
  EXPECT(ctrl.Document()->AsWord()->blocks[*tbl_blk].table.rows.size() == 42);
  EXPECT(w.EditTableCellText(*tbl_blk, 0, 0, "Quarter"));
  EXPECT(w.EditTableCellText(*tbl_blk, 0, 1, "Metric"));
  EXPECT(w.EditTableCellText(*tbl_blk, 0, 2, "Value"));
  EXPECT(w.EditTableCellText(*tbl_blk, 1, 0, "Sub-Hdr A"));
  EXPECT(w.EditTableCellText(*tbl_blk, 1, 1, "Sub-Hdr B"));
  EXPECT(w.EditTableCellText(*tbl_blk, 1, 2, "Sub-Hdr C"));
  EXPECT(w.SetTableRowHeader(*tbl_blk, 0, true));
  EXPECT(w.SetTableRowHeader(*tbl_blk, 1, true));
  for (std::size_t r = 2; r < 42; ++r) {
    EXPECT(w.EditTableCellText(*tbl_blk, r, 0, "Row " + std::to_string(r)));
  }

  // 2. Per-cell custom border styles including diagonal tl2br & tr2bl
  EXPECT(w.SetTableCellBorders(*tbl_blk, 0, 0,
                               CellBorderStyle::Thick, CellBorderStyle::Double,
                               CellBorderStyle::Dashed, CellBorderStyle::Medium,
                               CellBorderStyle::Thin, CellBorderStyle::Dashed,
                               "1D4ED8"));

  // 3. True nested table inside cell (2, 1)
  EXPECT(w.InsertNestedTable(*tbl_blk, 2, 1, 2, 2));
  EXPECT(ctrl.Document()->AsWord()->blocks[*tbl_blk].table.rows[2].cells[1].nested_tables.size() == 1);

  // 4. Endnotes CRUD + Undo
  w.SelectBlock(0);
  auto en0 = w.InsertEndnote("Primary endnote citation.");
  auto en1 = w.InsertEndnote("Secondary endnote citation.");
  EXPECT(en0.has_value() && *en0 == 0);
  EXPECT(en1.has_value() && *en1 == 1);
  EXPECT(w.EditEndnote(0, "Updated primary endnote."));
  EXPECT(ctrl.Document()->AsWord()->endnotes.size() == 2);
  EXPECT(ctrl.Document()->AsWord()->endnotes[0].is_endnote);
  EXPECT(ctrl.Document()->AsWord()->endnotes[0].PlainText() == "Updated primary endnote.");
  EXPECT(w.DeleteEndnote(1));
  EXPECT(ctrl.Document()->AsWord()->endnotes.size() == 1);
  EXPECT(ctrl.Undo());
  EXPECT(ctrl.Document()->AsWord()->endnotes.size() == 2);

  // 5. DOCX round-trip verification (XML inspection + reopen)
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  auto dxml_b = pkg->ReadPart("word/document.xml");
  EXPECT(dxml_b.Succeeded());
  const std::string dxml(reinterpret_cast<const char*>(dxml_b->data()), dxml_b->size());
  EXPECT(dxml.find("<w:tblHeader") != std::string::npos);
  EXPECT(dxml.find("<w:tcBorders>") != std::string::npos);
  EXPECT(dxml.find("<w:tl2br ") != std::string::npos);
  EXPECT(dxml.find("<w:tr2bl ") != std::string::npos);
  EXPECT(pkg->ReadPart("word/endnotes.xml").Succeeded());

  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto* rw = reopened->AsWord();
  EXPECT(rw != nullptr);
  EXPECT(rw->endnotes.size() == 2);
  EXPECT(rw->endnotes[0].PlainText() == "Updated primary endnote.");
  const auto& rtbl = rw->blocks[*tbl_blk].table;
  EXPECT(rtbl.rows[0].is_header_row && rtbl.rows[1].is_header_row);
  EXPECT(!rtbl.rows[2].is_header_row);
  const auto& rc00 = rtbl.rows[0].cells[0];
  EXPECT(rc00.border_top_style == CellBorderStyle::Thick);
  EXPECT(rc00.border_bottom_style == CellBorderStyle::Double);
  EXPECT(rc00.border_left_style == CellBorderStyle::Dashed);
  EXPECT(rc00.border_right_style == CellBorderStyle::Medium);
  EXPECT(rc00.border_diag_down_style == CellBorderStyle::Thin);
  EXPECT(rc00.border_diag_up_style == CellBorderStyle::Dashed);
  EXPECT(rc00.border_rgb == "1D4ED8");
  EXPECT(rtbl.rows[2].cells[1].nested_tables.size() == 1);
  EXPECT(rtbl.rows[2].cells[1].nested_tables[0].rows.size() == 2);
  EXPECT(rtbl.rows[2].cells[1].nested_tables[0].ColCount() == 2);

  // 6. Export multi-page PDF and verify success + multiple pages
  auto pdf = OfficeExporter::ToPdf(*ctrl.Document());
  EXPECT(pdf.Succeeded());
  const std::string pdf_str(reinterpret_cast<const char*>(pdf->data()), pdf->size());
  EXPECT(pdf_str.find("/Count 2") != std::string::npos || pdf_str.find("/Count 3") != std::string::npos);
}

void TestWordShapesStylesCaptionsDtlCompareAndSplitView() {
  std::printf("Running TestWordShapesStylesCaptionsDtlCompareAndSplitView...\n");
  OfficeDocument doc = OfficeDocument::CreateWord("DesignSpec");
  OfficeController ctrl(std::move(doc));
  auto w = ctrl.Word();

  // 1. Vector Shapes insert + edit + SplitView toggle
  auto sb = w.InsertShape("ellipse", "Core Engine", 200.0, 80.0, "DCFCE7", "15803D");
  EXPECT(sb.has_value());
  WordShape edited = ctrl.Document()->AsWord()->blocks[*sb].shape;
  edited.preset = "rightArrow";
  edited.text = "Data Flow";
  EXPECT(w.EditShape(*sb, edited));
  EXPECT(!w.SplitView());
  w.SetSplitView(true);
  EXPECT(w.SplitView());

  // 2. Style Manager: update Heading1 and verify propagation + styles.xml round-trip
  auto h1 = w.AddParagraph("Architecture");
  EXPECT(h1.has_value());
  w.SelectBlock(*h1);
  EXPECT(w.SetHeading(1));
  WordStyleDef h1_style;
  h1_style.style_id = "Heading1";
  h1_style.name = "heading 1";
  h1_style.font_family = "Georgia";
  h1_style.font_size_pt = 22.0;
  h1_style.bold = true;
  h1_style.color_rgb = "1E3A8A";
  h1_style.space_after_pt = 10.0;
  EXPECT(w.UpdateWordStyle(h1_style));
  EXPECT(ctrl.Document()->AsWord()->blocks[*h1].paragraph.runs[0].font_family == "Georgia");
  EXPECT(ctrl.Document()->AsWord()->blocks[*h1].paragraph.runs[0].color_rgb == "1E3A8A");

  // 3. Captions & Cross-References + dynamic renumbering
  w.SelectBlock(*h1);
  auto cap1 = w.InsertCaption("Figure", "System Diagram");
  EXPECT(cap1.has_value());
  EXPECT(ctrl.Document()->AsWord()->blocks[*cap1].paragraph.PlainText() == "Figure 1: System Diagram");
  auto xref = w.InsertCrossReference("_Ref_Figure_1", "See ");
  EXPECT(xref.has_value());
  EXPECT(ctrl.Document()->AsWord()->blocks[*xref].paragraph.PlainText() == "See Figure 1");
  // Insert a new Figure caption BEFORE cap1 and renumber via UpdateCrossReferences()
  w.SelectBlock(0);
  auto cap0 = w.InsertCaption("Figure", "Overview Banner");
  EXPECT(cap0.has_value());
  EXPECT(w.UpdateCrossReferences() >= 2);
  // Original cap1 (now shifted by +1) became Figure 2 and xref updated to "See Figure 2"!
  bool found_xref_fig2 = false;
  for (const auto& blk : ctrl.Document()->AsWord()->blocks) {
    if (blk.cross_ref_target == "_Ref_Figure_1" && blk.paragraph.PlainText() == "See Figure 2") {
      found_xref_fig2 = true;
    }
  }
  EXPECT(found_xref_fig2);

  // 4. DOCX round-trip of WordShape + WordStyleDef + PDF export
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  bool found_shape = false;
  for (const auto& blk : reopened->AsWord()->blocks) {
    if (blk.kind == BlockKind::Shape && blk.shape.preset == "rightArrow" && blk.shape.text == "Data Flow") {
      found_shape = true;
    }
  }
  EXPECT(found_shape);
  bool found_h1_style = false;
  for (const auto& st : reopened->AsWord()->styles) {
    if (st.style_id == "Heading1" && st.font_family == "Georgia" && st.color_rgb == "1E3A8A") {
      found_h1_style = true;
    }
  }
  EXPECT(found_h1_style);
  auto pdf = OfficeExporter::ToPdf(*ctrl.Document());
  EXPECT(pdf.Succeeded() && pdf->size() > 500);

  // 5. Document Compare powered by dtl (BSD-3 Myers O(ND) diff)
  OfficeDocument base = OfficeDocument::CreateWord("Base");
  base.AppendParagraph("Keep this introductory sentence.");
  base.AppendParagraph("The budget is 100k dollars.");
  base.AppendParagraph("Obsolete paragraph to remove.");

  OfficeDocument rev = OfficeDocument::CreateWord("Revised");
  rev.AppendParagraph("Keep this introductory sentence.");
  rev.AppendParagraph("The budget is 150k euros.");
  rev.AppendParagraph("Brand new concluding paragraph.");

  OfficeDocument redline = WordController::CompareDocuments(base, rev, "LegalBot");
  const auto* rdw = redline.AsWord();
  EXPECT(rdw != nullptr);
  EXPECT(!rdw->tracked_changes.empty());
  bool saw_ins = false, saw_del = false;
  for (const auto& tc : rdw->tracked_changes) {
    EXPECT(tc.author == "LegalBot");
    if (tc.kind == TrackedChange::Kind::Insertion && tc.text.find("150k") != std::string::npos) saw_ins = true;
    if (tc.kind == TrackedChange::Kind::Deletion && tc.text.find("100k") != std::string::npos) saw_del = true;
  }
  EXPECT(saw_ins && saw_del);
}

void TestWordSafetyFormulaAndFormatPainterRegressions() {
  std::printf("Running TestWordSafetyFormulaAndFormatPainterRegressions...\n");
  OfficeDocument doc = OfficeDocument::CreateWord("SafetyDoc");
  doc.AppendParagraph("Intro paragraph");
  OfficeController ctrl(std::move(doc));
  auto w = ctrl.Word();

  // 1. Insert equations, edit, and verify Unicode / oversized / recursive macro LaTeX stay safe
  EXPECT(w.InsertEquation(R"(\frac{-b \pm \sqrt{b^2 - 4ac}}{2a})").has_value());
  EXPECT(w.InsertEquation(std::string(5000, 'x')).has_value());
  EXPECT(w.InsertEquation(R"(\def\a{\a}\a)").has_value());
  EXPECT(w.InsertEquation("f(x) = \xF0\x9D\x91\xA5^2 + 1").has_value());
  auto pdf = OfficeExporter::ToPdf(*ctrl.Document());
  EXPECT(pdf.Succeeded() && pdf->size() > 200);

  // 2. Format Painter across COW detach (previously dereferenced stale blocks reference)
  w.SelectBlock(1);
  EXPECT(w.ToggleBold());
  EXPECT(ctrl.CopyFormatFromSelection());
  w.InsertParagraphAfter(1, "Target paragraph");
  w.SelectBlock(2);
  EXPECT(ctrl.ApplyCopiedFormatToSelection());
  const auto* wd = ctrl.Document()->AsWord();
  EXPECT(wd != nullptr && wd->blocks.size() > 2);
  EXPECT(wd->blocks[2].kind == BlockKind::Paragraph && !wd->blocks[2].paragraph.runs.empty());
  EXPECT(wd->blocks[2].paragraph.runs[0].bold);

  // 3. Table OOB Merge / Split / PasteRichAtSelection safety
  EXPECT(w.InsertTable(2, 2));
  const std::size_t tbl_idx = w.SelectedBlockIndex();
  EXPECT(!w.MergeTableCells(tbl_idx, TableCellRange{99, 99, 100, 100}));
  EXPECT(!w.MergeTableCells(tbl_idx, TableCellRange{0, 99, 0, 100}));
  EXPECT(w.SplitTableCell(tbl_idx, 0, 0));
  w.SelectTableCell(tbl_idx, 1, 1);
  EXPECT(ctrl.PasteRichAtSelection("A\tB\tC\nD\tE\tF"));
  EXPECT(ctrl.Undo());
}

void TestWordMultiColumnLayoutBreaksAndPdf() {
  std::cout << "Running TestWordMultiColumnLayoutBreaksAndPdf...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("MultiColumnSpec");
  doc.AppendParagraph("Left narrow column text block.");
  doc.AppendParagraph("Right wider column text block after explicit column break.");
  OfficeController ctrl(std::move(doc));
  auto w = ctrl.Word();

  // Configure asymmetric 2-column layout with custom gutter & separator rule
  w.SelectBlock(1);
  EXPECT(w.SetColumnLayout(2, 24.0, true, {140.0, 250.0}));
  auto cb = w.InsertColumnBreak();
  EXPECT(cb.has_value());
  EXPECT(ctrl.Document()->AsWord()->blocks[*cb].kind == BlockKind::ColumnBreak);

  // Add a continuous 3-column section break and trailing text
  w.SelectBlock(ctrl.Document()->AsWord()->blocks.size() - 1);
  auto sb = w.InsertSectionBreak(false, false, 3);
  EXPECT(sb.has_value());
  EXPECT(ctrl.Document()->AsWord()->blocks[*sb].section_continuous);
  auto p_after = w.AddParagraph("Three-column continuous section content.");
  EXPECT(p_after.has_value());
  w.SelectBlock(*p_after);
  EXPECT(w.SetColumnLayout(3, 14.0, true, {}));

  // Verify DOCX OOXML round-trip preserves w:cols (equalWidth=0, w:col, w:space, w:sep) and w:br type="column"
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto* rw = reopened->AsWord();
  EXPECT(rw != nullptr);
  EXPECT(rw->sections.size() == 2);
  if (rw->sections.size() >= 2) {
    EXPECT(rw->sections[0].columns == 2);
    EXPECT(std::fabs(rw->sections[0].column_spacing_pt - 24.0) < 0.6);
    EXPECT(rw->sections[0].column_separator);
    EXPECT(rw->sections[0].column_widths_pt.size() == 2);
    if (rw->sections[0].column_widths_pt.size() == 2) {
      EXPECT(std::fabs(rw->sections[0].column_widths_pt[0] - 140.0) < 1.0);
      EXPECT(std::fabs(rw->sections[0].column_widths_pt[1] - 250.0) < 1.0);
    }
    EXPECT(rw->sections[1].columns == 3);
    EXPECT(std::fabs(rw->sections[1].column_spacing_pt - 14.0) < 0.6);
    EXPECT(rw->sections[1].column_separator);
  }
  bool found_col_break = false;
  bool found_cont_sec = false;
  for (const auto& blk : rw->blocks) {
    if (blk.kind == BlockKind::ColumnBreak) found_col_break = true;
    if (blk.kind == BlockKind::SectionBreak && blk.section_continuous) found_cont_sec = true;
  }
  EXPECT(found_col_break);
  EXPECT(found_cont_sec);

  // Verify PDF export renders multi-column document with separator rules cleanly
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 800);
}

void TestWordFootnotesAndEndnotesPageBottomAndOoxmlRoundTrip() {
  std::cout << "Running TestWordFootnotesAndEndnotesPageBottomAndOoxmlRoundTrip...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("NotesSpec");
  doc.AppendParagraph("First page body paragraph with a citation.");
  OfficeController ctrl(std::move(doc));
  auto w = ctrl.Word();

  w.SelectBlock(1);
  auto fn1 = w.InsertFootnote("Page one bottom footnote explaining primary methodology in detail.");
  EXPECT(fn1.has_value() && *fn1 == 0);
  auto pb = w.InsertPageBreak();
  EXPECT(pb.has_value());
  auto p2 = w.AddParagraph("Second page body paragraph referencing both a footnote and an endnote.");
  EXPECT(p2.has_value());
  w.SelectBlock(*p2);
  auto fn2 = w.InsertFootnote("Page two bottom footnote with secondary dataset reference.");
  EXPECT(fn2.has_value() && *fn2 == 1);
  auto en1 = w.InsertEndnote("Document endnote summarizing archival bibliographic sources.");
  EXPECT(en1.has_value() && *en1 == 0);

  // Save and inspect raw OOXML parts for native w:footnoteReference / w:endnoteReference / separators / w:footnoteRef
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  auto read_str = [&](std::string_view part) -> std::string {
    auto r = pkg->ReadPart(part);
    EXPECT(r.Succeeded());
    if (!r.Succeeded()) return {};
    return std::string(reinterpret_cast<const char*>(r->data()), r->size());
  };
  const std::string doc_xml = read_str("word/document.xml");
  const std::string fn_xml = read_str("word/footnotes.xml");
  const std::string en_xml = read_str("word/endnotes.xml");
  EXPECT(doc_xml.find("w:footnoteReference w:id=\"1\"") != std::string::npos);
  EXPECT(doc_xml.find("w:footnoteReference w:id=\"2\"") != std::string::npos);
  EXPECT(doc_xml.find("w:endnoteReference w:id=\"1\"") != std::string::npos);
  EXPECT(fn_xml.find("w:type=\"separator\"") != std::string::npos);
  EXPECT(fn_xml.find("w:footnoteRef") != std::string::npos);
  EXPECT(en_xml.find("w:endnoteRef") != std::string::npos);

  // Reopen and verify anchor_block & inline ref IDs survive OOXML round-trip
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto* rw = reopened->AsWord();
  EXPECT(rw != nullptr);
  EXPECT(rw->footnotes.size() == 2);
  EXPECT(rw->endnotes.size() == 1);
  if (rw->footnotes.size() == 2) {
    EXPECT(rw->footnotes[0].id == "1");
    EXPECT(rw->footnotes[1].id == "2");
    EXPECT(rw->footnotes[0].anchor_block < rw->footnotes[1].anchor_block);
    EXPECT(rw->footnotes[0].PlainText().find("Page one") != std::string::npos);
    EXPECT(rw->footnotes[1].PlainText().find("Page two") != std::string::npos);
  }
  if (!rw->endnotes.empty()) {
    EXPECT(rw->endnotes[0].id == "1");
    EXPECT(rw->endnotes[0].anchor_block == rw->footnotes[1].anchor_block);
  }
  bool saw_fn2_run = false;
  bool saw_en1_run = false;
  for (const auto& blk : rw->blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    for (const auto& r : blk.paragraph.runs) {
      if (r.footnote_ref_id == "2") saw_fn2_run = true;
      if (r.endnote_ref_id == "1") saw_en1_run = true;
    }
  }
  EXPECT(saw_fn2_run && saw_en1_run);

  // Export multi-page PDF and confirm 2 pages are generated with page-bottom footnotes & endnotes
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 1000);
  const std::string pdf_str(reinterpret_cast<const char*>(pdf->data()), pdf->size());
  EXPECT(pdf_str.find("/Count 2") != std::string::npos);

  // Delete footnote 0 and verify inline reference removal + renumbering of footnote 2 -> 1
  OfficeController rctrl(std::move(reopened.Value()));
  EXPECT(rctrl.Word().DeleteFootnote(0));
  const auto* aw = rctrl.Document()->AsWord();
  EXPECT(aw->footnotes.size() == 1 && aw->footnotes[0].id == "1");
  bool found_renumbered = false;
  bool found_stale_2 = false;
  for (const auto& blk : aw->blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    for (const auto& r : blk.paragraph.runs) {
      if (r.footnote_ref_id == "1" && r.text == "[1]") found_renumbered = true;
      if (r.footnote_ref_id == "2") found_stale_2 = true;
    }
  }
  EXPECT(found_renumbered && !found_stale_2);
}

void TestWordMultiLevelNumberingLvlTextAndChineseFormats() {
  std::cout << "Running TestWordMultiLevelNumberingLvlTextAndChineseFormats...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("ChineseNumberingDoc");
  auto* wd = doc.AsWord();
  EXPECT(wd != nullptr);

  auto add_item = [&](std::string text, std::string num_id, std::uint32_t lvl,
                      std::string fmt, std::string lvl_text, std::uint32_t start = 1) {
    DocumentBlock b;
    b.kind = BlockKind::Paragraph;
    b.paragraph.runs.push_back(OfficeRun{.text = std::move(text)});
    b.paragraph.list = ListInfo{
        .is_ordered = true,
        .level = lvl,
        .num_id = std::move(num_id),
        .format = std::move(fmt),
        .level_text = std::move(lvl_text),
        .start = start,
    };
    wd->blocks.push_back(std::move(b));
  };

  // Chinese official numbering: 第一章 -> (一) -> (二) -> 第二章
  add_item("Overview", "cn_doc", 0, "chineseCounting", "\xE7\xAC\xAC%1\xE7\xAB\xA0", 1);
  add_item("Scope", "cn_doc", 1, "chineseCounting", "\xEF\xBC\x88%2\xEF\xBC\x89", 1);
  add_item("Goals", "cn_doc", 1, "chineseCounting", "\xEF\xBC\x88%2\xEF\xBC\x89", 1);
  add_item("Architecture", "cn_doc", 0, "chineseCounting", "\xE7\xAC\xAC%1\xE7\xAB\xA0", 1);
  // Multi-level Roman + Letter + Decimal with custom start=3
  add_item("Section III", "rom_doc", 0, "upperRoman", "%1.", 3);
  add_item("Sub A", "rom_doc", 1, "upperLetter", "%1.%2)", 1);

  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto* rw = reopened->AsWord();
  EXPECT(rw != nullptr && rw->blocks.size() >= 7);
  if (rw && rw->blocks.size() >= 7) {
    EXPECT(rw->blocks[1].paragraph.list.has_value());
    EXPECT(rw->blocks[1].paragraph.list->format == "chineseCounting");
    EXPECT(rw->blocks[1].paragraph.list->level_text == "\xE7\xAC\xAC%1\xE7\xAB\xA0");
    EXPECT(rw->blocks[1].paragraph.list->marker == "\xE7\xAC\xAC\xE4\xB8\x80\xE7\xAB\xA0");
    EXPECT(rw->blocks[2].paragraph.list->marker == "\xEF\xBC\x88\xE4\xB8\x80\xEF\xBC\x89");
    EXPECT(rw->blocks[3].paragraph.list->marker == "\xEF\xBC\x88\xE4\xBA\x8C\xEF\xBC\x89");
    EXPECT(rw->blocks[4].paragraph.list->marker == "\xE7\xAC\xAC\xE4\xBA\x8C\xE7\xAB\xA0");
    EXPECT(rw->blocks[5].paragraph.list->marker == "III.");
    EXPECT(rw->blocks[6].paragraph.list->marker == "III.A)");
  }

  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 800);
}

void TestWordPdfRichRunsAndVariantRichHeadersFooters() {
  std::cout << "Running TestWordPdfRichRunsAndVariantRichHeadersFooters...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("RichPdfSpec");
  auto* wd = doc.AsWord();
  EXPECT(wd != nullptr);
  wd->different_first_page = true;
  wd->different_odd_even = true;
  wd->first_page_header_text = "CoverHeader";
  wd->header_text = "OddHeader";
  wd->even_page_header_text = "EvenHeader";
  wd->footer_text = "DefaultFooter";
  wd->page_number_format = PageNumberFormat::RomanLower;

  // Add a rich header table
  HeaderFooter rich_hdr;
  rich_hdr.is_footer = false;
  rich_hdr.kind = HeaderFooterVariant::Default;
  OfficeTable htbl;
  OfficeTableRow hrow;
  OfficeTableCell hc1, hc2;
  hc1.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "LeftColHdr"}}});
  hc2.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "RightColHdr"}}});
  hrow.cells = {hc1, hc2};
  htbl.rows.push_back(std::move(hrow));
  rich_hdr.tables.push_back(std::move(htbl));
  wd->headers_footers.push_back(std::move(rich_hdr));

  // Add mixed-run paragraph: bold + red italic + yellow highlight + underline + strikethrough + superscript + link
  DocumentBlock p1;
  p1.kind = BlockKind::Paragraph;
  p1.paragraph.runs = {
      OfficeRun{.text = "Normal "},
      OfficeRun{.text = "BoldRed", .bold = true, .color_rgb = "DC2626"},
      OfficeRun{.text = " "},
      OfficeRun{.text = "Highlighted", .italic = true, .underline = true, .highlight = "yellow"},
      OfficeRun{.text = " H"},
      OfficeRun{.text = "2", .subscript = true},
      OfficeRun{.text = "O x"},
      OfficeRun{.text = "2", .superscript = true},
      OfficeRun{.text = " "},
      OfficeRun{.text = "Strike", .strikethrough = true},
      OfficeRun{.text = " "},
      OfficeRun{.text = "Link", .hyperlink = "https://example.com"},
  };
  wd->blocks.push_back(std::move(p1));
  wd->blocks.push_back(DocumentBlock{.kind = BlockKind::PageBreak});
  wd->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph,
                                     .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Second page body"}}}});
  wd->blocks.push_back(DocumentBlock{.kind = BlockKind::PageBreak});
  wd->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph,
                                     .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Third page body"}}}});

  auto pdf = OfficeExporter::ToPdf(doc);
  EXPECT(pdf.Succeeded() && pdf->size() > 1400);
  const std::string pdf_str(reinterpret_cast<const char*>(pdf->data()), pdf->size());
  EXPECT(pdf_str.find("/Count 3") != std::string::npos);
  EXPECT(pdf_str.find("https://example.com") != std::string::npos);
  EXPECT(pdf_str.find("/Subtype /Link") != std::string::npos);
}

void TestWordContentControlsAndFloatingShapeWrapRoundTrip() {
  std::cout << "Running TestWordContentControlsAndFloatingShapeWrapRoundTrip...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("FormContract");
  OfficeController ctrl(std::move(doc));
  auto w = ctrl.Word();

  auto cb = w.InsertContentControl(WordContentControl{
      .kind = ContentControlKind::CheckBox,
      .tag = "agree_terms",
      .alias = "Agree Terms",
      .value = "I accept the contract terms",
      .checked = false,
  });
  EXPECT(cb.has_value());
  EXPECT(w.ToggleContentControlCheck(*cb));

  auto dd = w.InsertContentControl(WordContentControl{
      .kind = ContentControlKind::DropDownList,
      .tag = "region",
      .alias = "Region",
      .value = "APAC",
      .options = {"NA", "EMEA", "APAC"},
  });
  EXPECT(dd.has_value());
  EXPECT(w.SetContentControlValue(*dd, "EMEA"));

  auto dt = w.InsertContentControl(WordContentControl{
      .kind = ContentControlKind::DatePicker,
      .tag = "effective_date",
      .alias = "Effective Date",
      .value = "2026-12-15",
      .date_format = "yyyy-MM-dd",
  });
  EXPECT(dt.has_value());

  auto sh = w.InsertShape("roundRect", "Floating Callout", 150.0, 64.0, "DBEAFE", "2563EB");
  EXPECT(sh.has_value());
  EXPECT(w.SetShapeWrap(*sh, ImageWrapMode::SquareLeft, 12.0, 8.0));

  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto* rw = reopened->AsWord();
  EXPECT(rw != nullptr);
  int found_cb = 0, found_dd = 0, found_dt = 0, found_sh = 0;
  for (const auto& blk : rw->blocks) {
    if (blk.kind == BlockKind::ContentControl) {
      const auto& cc = blk.content_control;
      if (cc.kind == ContentControlKind::CheckBox && cc.tag == "agree_terms" && cc.checked) ++found_cb;
      if (cc.kind == ContentControlKind::DropDownList && cc.tag == "region" && cc.value == "EMEA" &&
          cc.options.size() == 3) ++found_dd;
      if (cc.kind == ContentControlKind::DatePicker && cc.tag == "effective_date" &&
          cc.value == "2026-12-15") ++found_dt;
    } else if (blk.kind == BlockKind::Shape) {
      if (blk.shape.wrap == ImageWrapMode::SquareLeft && std::fabs(blk.shape.offset_x_pt - 12.0) < 0.5) ++found_sh;
    }
  }
  EXPECT(found_cb == 1 && found_dd == 1 && found_dt == 1 && found_sh == 1);

  const std::string md = OfficeExporter::ToMarkdown(reopened.Value());
  EXPECT(md.find("Agree Terms") != std::string::npos && md.find("EMEA") != std::string::npos);
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 800);
}

void TestWordMailMergeDynamicFieldsAndCsvBatchExport() {
  std::printf("Running TestWordMailMergeDynamicFieldsAndCsvBatchExport...\n");
  OfficeDocument tpl = OfficeDocument::CreateWord("Quarterly Invoice");
  tpl.Metadata().creator = "Finance Bot";
  tpl.AppendParagraph("Dear ");
  tpl.AppendParagraph("Total words: ");
  OfficeController ctrl(std::move(tpl));
  auto w = ctrl.Word();

  // 1. Insert MERGEFIELD run and dynamic NUMWORDS / TITLE / AUTHOR / DATE fields
  w.SelectBlock(1);
  EXPECT(w.InsertMergeField("CustomerName"));
  w.SelectBlock(2);
  EXPECT(w.InsertDynamicField("NUMWORDS"));
  EXPECT(w.InsertDynamicField("TITLE"));
  EXPECT(w.InsertDynamicField("AUTHOR"));
  EXPECT(w.InsertDynamicField("DATE"));
  EXPECT(w.SetHeaderFooter("Invoice for {{Company}}", "Confidential", true));

  // Add a table with a {{Amount}} placeholder
  auto tbl_idx = w.InsertTable(2, 2);
  EXPECT(tbl_idx.has_value());
  EXPECT(w.EditTableCellText(*tbl_idx, 0, 0, "Item"));
  EXPECT(w.EditTableCellText(*tbl_idx, 0, 1, "Amount"));
  EXPECT(w.EditTableCellText(*tbl_idx, 1, 0, "Enterprise License"));
  EXPECT(w.EditTableCellText(*tbl_idx, 1, 1, "{{Amount}}"));

  // UpdateAllFields refreshes NUMWORDS and captions/TOC cleanly
  (void)w.UpdateAllFields();

  // ExtractMergeFields discovers MERGEFIELD run, table {{Amount}}, and header {{Company}}
  const auto fields = WordController::ExtractMergeFields(*ctrl.Document());
  EXPECT(fields.size() == 3);
  if (fields.size() == 3) {
    EXPECT(fields[0] == "CustomerName");
    EXPECT(fields[1] == "Amount");
    EXPECT(fields[2] == "Company");
  }

  // 2. DOCX Round-trip preserves native <w:fldSimple w:instr=" MERGEFIELD CustomerName "/> & dynamic fields
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  auto doc_part = pkg->ReadPart("word/document.xml");
  EXPECT(doc_part.Succeeded());
  const std::string dxml(reinterpret_cast<const char*>(doc_part->data()), doc_part->size());
  EXPECT(dxml.find("MERGEFIELD CustomerName") != std::string::npos);
  EXPECT(dxml.find("NUMWORDS") != std::string::npos);

  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  const auto rfields = WordController::ExtractMergeFields(reopened.Value());
  EXPECT(rfields.size() == 3);

  // 3. Batch Mail Merge directly from RFC 4180 CSV via rapidcsv
  const std::string csv =
      "CustomerName,Company,Amount\n"
      "Alice Chen,Acme Corp,$1200\n"
      "Bob Smith,Globex Inc,$3450\n";
  auto merged_docs = WordController::MailMergeFromCsv(reopened.Value(), csv);
  EXPECT(merged_docs.size() == 2);
  if (merged_docs.size() == 2) {
    const std::string md0 = OfficeExporter::ToMarkdown(merged_docs[0]);
    const std::string md1 = OfficeExporter::ToMarkdown(merged_docs[1]);
    EXPECT(md0.find("Alice Chen") != std::string::npos && md0.find("$1200") != std::string::npos);
    EXPECT(merged_docs[0].AsWord()->header_text == "Invoice for Acme Corp");
    EXPECT(md1.find("Bob Smith") != std::string::npos && md1.find("$3450") != std::string::npos);
    EXPECT(merged_docs[1].AsWord()->header_text == "Invoice for Globex Inc");
  }

  // 4. MailMergeCombined produces a single 2-page combined document with PageBreak & valid multi-page PDF
  const OfficeDocument combined = WordController::MailMergeCombined(
      reopened.Value(),
      {{{"CustomerName", "Alice Chen"}, {"Company", "Acme Corp"}, {"Amount", "$1200"}},
       {{"CustomerName", "Bob Smith"}, {"Company", "Globex Inc"}, {"Amount", "$3450"}}});
  bool has_pb = false;
  for (const auto& blk : combined.AsWord()->blocks) {
    if (blk.kind == BlockKind::PageBreak) has_pb = true;
  }
  EXPECT(has_pb);
  auto cpdf = OfficeExporter::ToPdf(combined);
  EXPECT(cpdf.Succeeded() && cpdf->size() > 1000);
  const std::string cpdf_str(reinterpret_cast<const char*>(cpdf->data()), cpdf->size());
  EXPECT(cpdf_str.find("/Count 2") != std::string::npos);
}

void TestWordHighlightBookmarkDataIntegrityAndMarginsRegressions() {
  std::cout << "Running TestWordHighlightBookmarkDataIntegrityAndMarginsRegressions...\n";
  OfficeController ctrl;
  OfficeDocument doc = OfficeDocument::CreateWord("Regressions");
  auto* w = doc.AsWord();
  w->blocks.clear();
  OfficeParagraph p;
  p.runs.push_back(OfficeRun{.text = "Highlighted", .highlight = "yellow"});
  p.runs.push_back(OfficeRun{.text = " Jump", .hyperlink = "#target_sec"});
  w->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
  ctrl.Load(std::move(doc));

  // 4-margin single-undo SetPageMargins preserves distinct top/bottom/left/right margins
  EXPECT(ctrl.Word().SetPageMargins(54.0, 60.0, 84.0, 72.0));
  const auto& sec = ctrl.Document()->AsWord()->sections[0];
  EXPECT(std::fabs(sec.margin_top_pt - 54.0) < 0.01);
  EXPECT(std::fabs(sec.margin_right_pt - 60.0) < 0.01);
  EXPECT(std::fabs(sec.margin_bottom_pt - 84.0) < 0.01);
  EXPECT(std::fabs(sec.margin_left_pt - 72.0) < 0.01);
  EXPECT(ctrl.Undo());
  EXPECT(std::fabs(ctrl.Document()->AsWord()->sections[0].margin_top_pt - 72.0) < 0.01);

  // Named highlight "yellow" and internal "#target_sec" anchor survive DOCX save + reopen
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  auto doc_xml = pkg->ReadPart("word/document.xml");
  EXPECT(doc_xml.Succeeded());
  const std::string xml_s(reinterpret_cast<const char*>(doc_xml->data()), doc_xml->size());
  EXPECT(xml_s.find("w:highlight w:val=\"yellow\"") != std::string::npos);
  EXPECT(xml_s.find("w:anchor=\"target_sec\"") != std::string::npos);
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  const auto& rp = reopened->AsWord()->blocks[0].paragraph;
  EXPECT(rp.runs.size() >= 2);
  EXPECT(rp.runs[0].highlight == "yellow");
  EXPECT(rp.runs[1].hyperlink == "#target_sec");

  // Agile encryption <dataIntegrity> rejects tampered ciphertext
  WriteOptions enc_opts;
  enc_opts.password = "Secret#2026";
  auto enc = ctrl.Document()->SaveToBytes(enc_opts);
  EXPECT(enc.Succeeded());
  ParseOptions dec_opts;
  dec_opts.open.password = "Secret#2026";
  auto ok_dec = OfficeDocument::Open(enc.Value(), dec_opts);
  EXPECT(ok_dec.Succeeded());
  Bytes tampered = enc.Value();
  // Flip a byte inside the EncryptedPackage ciphertext stream (immediately following the EncryptionInfo sector)
  const std::string_view raw_sv(reinterpret_cast<const char*>(tampered.data()), tampered.size());
  const std::size_t enc_xml_end = raw_sv.find("</encryption>");
  EXPECT(enc_xml_end != std::string_view::npos);
  if (enc_xml_end != std::string_view::npos) {
    const std::size_t pkg_off = (((enc_xml_end + 13) + 511) / 512) * 512 + 24;
    EXPECT(pkg_off < tampered.size());
    if (pkg_off < tampered.size()) tampered[pkg_off] ^= std::byte{0x5A};
  }
  auto bad_dec = OfficeDocument::Open(tampered, dec_opts);
  EXPECT(!bad_dec.Succeeded());
}

void TestCreateWordFromMarkdownRoundTripAndFeatures() {
  std::cout << "Running TestCreateWordFromMarkdownRoundTripAndFeatures...\n";

  // UTF-8 BOM + headings, rich inline styles, math, lists, task controls, GFM table, admonition, code, HR, footnote
  const std::string md =
      "\xEF\xBB\xBF"
      "# Quarterly Architecture Spec\n\n"
      "Intro with **bold**, *italic*, ~~strike~~, ==mark==, `code`, [HuxerUI](https://huxerui.org), "
      "and footnote[^1].\n\n"
      "## Equations\n\n"
      "Inline math $E = mc^2$ in body.\n\n"
      "$$\\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}$$\n\n"
      "---\n\n"
      "- First bullet\n"
      "  - Nested bullet\n"
      "1. Ordered step\n\n"
      "- [x] Complete core engine\n"
      "- [ ] Publish release notes\n\n"
      "| Metric | Q1 | Q2 |\n"
      "|:-------|:---:|---:|\n"
      "| Latency | 12ms | 8ms |\n\n"
      "> [!WARNING]\n"
      "> Verify migrations before deploying.\n\n"
      "```cpp\n"
      "int x = 42;\n"
      "```\n\n"
      "[^1]: Footnote explanation text.\n";

  auto res = OfficeDocument::CreateWordFromMarkdown(md);
  EXPECT(res.Succeeded());
  if (!res.Succeeded()) return;

  const OfficeDocument& doc = res.Value();
  EXPECT(doc.Format() == DocumentFormat::Docx);
  EXPECT(doc.Metadata().title == "Quarterly Architecture Spec");
  const WordDocument* w = doc.AsWord();
  EXPECT(w != nullptr);

  bool found_h1 = false, found_h2 = false, found_hr = false, found_code = false, found_admon = false;
  bool found_bold = false, found_italic = false, found_strike = false, found_hl = false;
  bool found_inline_code = false, found_link = false, found_fn_ref = false;
  bool found_inline_math = false, found_display_math = false;
  bool found_nested_list = false, found_ordered = false;
  int checked_tasks = 0, unchecked_tasks = 0;
  bool found_table = false;

  for (const auto& blk : w->blocks) {
    if (blk.kind == BlockKind::HorizontalRule) found_hr = true;
    if (blk.kind == BlockKind::ContentControl && blk.content_control.kind == ContentControlKind::CheckBox) {
      if (blk.content_control.checked) ++checked_tasks;
      else ++unchecked_tasks;
    }
    if (blk.kind == BlockKind::Table) {
      found_table = true;
      EXPECT(blk.table.rows.size() == 2);
      if (blk.table.rows.size() == 2 && blk.table.rows[0].cells.size() == 3) {
        EXPECT(blk.table.rows[0].is_header_row);
        EXPECT(blk.table.rows[0].cells[0].align == ParagraphAlign::Left);
        EXPECT(blk.table.rows[0].cells[1].align == ParagraphAlign::Center);
        EXPECT(blk.table.rows[0].cells[2].align == ParagraphAlign::Right);
        EXPECT(blk.table.rows[1].cells[2].PlainText() == "8ms");
      }
    }
    if (blk.kind == BlockKind::Paragraph) {
      const auto& p = blk.paragraph;
      if (p.heading_level == 1 && p.PlainText() == "Quarterly Architecture Spec") found_h1 = true;
      if (p.heading_level == 2 && p.PlainText() == "Equations") found_h2 = true;
      if (p.shading_rgb == "F1F5F9" && p.PlainText().find("int x = 42;") != std::string::npos) found_code = true;
      if (p.shading_rgb == "FFFBEB" && p.PlainText().find("Verify migrations") != std::string::npos) found_admon = true;
      if (p.list && !p.list->is_ordered && p.list->level == 1) found_nested_list = true;
      if (p.list && p.list->is_ordered) found_ordered = true;
      for (const auto& m : p.math_expressions) {
        if (m.find("E = mc^2") != std::string::npos) found_inline_math = true;
        if (m.find("\\frac") != std::string::npos) found_display_math = true;
      }
      for (const auto& r : p.runs) {
        if (r.bold && r.text == "bold") found_bold = true;
        if (r.italic && r.text == "italic") found_italic = true;
        if (r.strikethrough && r.text == "strike") found_strike = true;
        if (!r.highlight.empty() && r.text == "mark") found_hl = true;
        if (r.monospace && r.text == "code") found_inline_code = true;
        if (r.hyperlink == "https://huxerui.org" && r.text == "HuxerUI") found_link = true;
        if (r.footnote_ref_id == "1") found_fn_ref = true;
      }
    }
  }

  EXPECT(found_h1 && found_h2 && found_hr && found_code && found_admon);
  EXPECT(found_bold && found_italic && found_strike && found_hl && found_inline_code && found_link && found_fn_ref);
  EXPECT(found_inline_math && found_display_math);
  EXPECT(found_nested_list && found_ordered);
  EXPECT(checked_tasks == 1 && unchecked_tasks == 1);
  EXPECT(found_table);
  EXPECT(w->footnotes.size() == 1);
  if (w->footnotes.size() == 1) {
    EXPECT(w->footnotes[0].id == "1");
    EXPECT(w->footnotes[0].PlainText().find("Footnote explanation text.") != std::string::npos);
  }

  // Round-trip save -> reopen -> PDF export
  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  EXPECT(reopened->AsWord()->footnotes.size() == 1);
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 1000);

  // File overload & error cases
  const std::filesystem::path tmp_md = std::filesystem::temp_directory_path() / "huxerui_office_md_import.md";
  File md_file(tmp_md.string());
  const std::string md_body = "Simple body without heading.\n";
  const std::span<const std::byte> md_bytes(reinterpret_cast<const std::byte*>(md_body.data()), md_body.size());
  EXPECT(md_file.WriteBytes(md_bytes));
  auto from_file = OfficeDocument::CreateWordFromMarkdown(md_file);
  EXPECT(from_file.Succeeded());
  EXPECT(from_file->Metadata().title == "huxerui_office_md_import");
  std::error_code ec;
  std::filesystem::remove(tmp_md, ec);

  auto missing = OfficeDocument::CreateWordFromMarkdown(File((std::filesystem::temp_directory_path() / "definitely_missing_office_md_file.md").string()));
  EXPECT(!missing.Succeeded() && missing.Error().code == OfficeErrorCode::FileNotFound);

  // Invalid UTF-8 rejected cleanly
  const std::string bad_utf8("\xFF\xFE\x00", 3);
  auto bad_res = OfficeDocument::CreateWordFromMarkdown(bad_utf8);
  EXPECT(!bad_res.Succeeded() && bad_res.Error().code == OfficeErrorCode::InvalidArgument);
}

void TestDocxRoundTripFidelity() {
  std::cout << "Running TestDocxRoundTripFidelity...\n";
  OfficeDocument doc = OfficeDocument::CreateWord("Spec Title");
  auto* w = doc.AsWord();
  EXPECT(w != nullptr && !w->blocks.empty());

  // 1. Title stays Title (heading_level == 0) + WordStyleDef without space_after stays 0
  w->blocks[0].paragraph.heading_level = 0;
  w->blocks[0].paragraph.style_id = "Title";
  w->styles.push_back(WordStyleDef{.style_id = "CompactNote", .name = "Compact Note", .space_after_pt = 0.0, .line_spacing = 1.0});

  // 2. Watermark + multi-section header/footer with table + different first page
  w->watermark_text = "CONFIDENTIAL DRAFT";
  w->different_first_page = true;
  w->first_page_footer_text = "Cover Page Footer";
  w->footer_text = "Standard Footer";
  HeaderFooter hdr;
  hdr.is_footer = false;
  hdr.kind = HeaderFooterVariant::Default;
  hdr.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Header Line"}}});
  OfficeTable htbl;
  htbl.rows.resize(1);
  htbl.rows[0].cells.resize(2);
  htbl.rows[0].cells[0].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Doc ID"}}});
  htbl.rows[0].cells[1].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "REV-2026"}}});
  hdr.tables.push_back(std::move(htbl));
  w->headers_footers.push_back(std::move(hdr));

  // 3. Headings + HorizontalRule + LaTeX equations (including bmatrix & spec equations)
  w->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph,
                                    .paragraph = {.runs = {OfficeRun{.text = "1. Architecture"}}, .heading_level = 1}});
  w->blocks.push_back(DocumentBlock{.kind = BlockKind::HorizontalRule});
  w->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = {.math_expressions = {
          R"(\mathcal{C}(\Delta G) = \mathcal{O}\!\left(|V_{\mathrm{dirty}}| + |E_{\mathrm{dirty}}|\log |V_{\mathrm{dirty}}|\right),\quad \int_{-\infty}^{\infty} e^{-x^2}\,dx = \sqrt{\pi})",
          R"(R_{\mathrm{eff}} = \frac{1}{N}\sum_{i=1}^{N}\left(1 - \frac{t_i}{T_{\max}}\right)\sqrt{\frac{\mu_i^2 + \sigma_i^2}{2}})",
          R"(M = \begin{bmatrix} a & b \\ c & d \end{bmatrix})",
      }}});

  // 4. Checklist items + default bullet list + merge/revision runs with distinct dates
  w->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = {.runs = {OfficeRun{.text = "Open task"}},
                    .list = ListInfo{.is_ordered = false, .level = 0, .marker = "[ ]"}}});
  w->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = {.runs = {OfficeRun{.text = "Done task"}},
                    .list = ListInfo{.is_ordered = false, .level = 0, .marker = "[x]"}}});
  w->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = {.runs = {
          OfficeRun{.text = "Alice", .merge_field = "Name"},
          OfficeRun{.text = " logged in"},
          OfficeRun{.text = " A", .is_insertion = true, .revision_author = "Bob", .revision_date = "2026-01-01T00:00:00Z"},
          OfficeRun{.text = " B", .is_insertion = true, .revision_author = "Bob", .revision_date = "2026-01-02T00:00:00Z"},
      }}});

  // 5. Table with banded_rows=false, style_id, nested table, and inline image in cell
  // Minimal valid 4x2 PNG (2:1 aspect ratio) to verify intrinsic aspect ratio preservation
  const Bytes png_4x2 = {
      std::byte{0x89}, std::byte{0x50}, std::byte{0x4E}, std::byte{0x47}, std::byte{0x0D}, std::byte{0x0A}, std::byte{0x1A}, std::byte{0x0A},
      std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x0D}, std::byte{0x49}, std::byte{0x48}, std::byte{0x44}, std::byte{0x52},
      std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x04}, std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x02},
      std::byte{0x08}, std::byte{0x02}, std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x21}, std::byte{0xB6}, std::byte{0x38}, std::byte{0x6E},
      std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x0E}, std::byte{0x49}, std::byte{0x44}, std::byte{0x41}, std::byte{0x54},
      std::byte{0x78}, std::byte{0x9C}, std::byte{0x63}, std::byte{0x60}, std::byte{0x60}, std::byte{0x60}, std::byte{0x60}, std::byte{0x00},
      std::byte{0x02}, std::byte{0x46}, std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x1B}, std::byte{0x00}, std::byte{0x01},
      std::byte{0x0A}, std::byte{0x49}, std::byte{0xAC}, std::byte{0x4E},
      std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x00}, std::byte{0x49}, std::byte{0x45}, std::byte{0x4E}, std::byte{0x44},
      std::byte{0xAE}, std::byte{0x42}, std::byte{0x60}, std::byte{0x82},
  };
  doc.Media().push_back(MediaAsset{.id = "img_2to1", .content_type = "image/png", .bytes = png_4x2});
  w->blocks.push_back(DocumentBlock{.kind = BlockKind::Image, .image_id = "img_2to1", .image_width_percent = 50.0});

  OfficeTable tbl;
  tbl.style_id = "AcademicThreeLine";
  tbl.banded_rows = false;
  tbl.rows.resize(1);
  tbl.rows[0].cells.resize(1);
  tbl.rows[0].cells[0].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Outer"}}, .image_ids = {"img_2to1"}});
  OfficeTable nested;
  nested.rows.resize(1);
  nested.rows[0].cells.resize(1);
  nested.rows[0].cells[0].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Inner"}}});
  tbl.rows[0].cells[0].nested_tables.push_back(std::move(nested));
  w->blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});

  // 6. Shape with empty fill/stroke + ContentControls (checkbox with label + non-ISO date)
  {
    DocumentBlock sb;
    sb.kind = BlockKind::Shape;
    sb.shape.preset = "rect";
    sb.shape.text = "Plain";
    sb.shape.fill_rgb.clear();
    sb.shape.stroke_rgb.clear();
    sb.shape.text_rgb.clear();
    w->blocks.push_back(std::move(sb));
  }
  {
    DocumentBlock ccb;
    ccb.kind = BlockKind::ContentControl;
    ccb.content_control.kind = ContentControlKind::CheckBox;
    ccb.content_control.alias = "SignOff";
    ccb.content_control.value = "Security approved";
    ccb.content_control.checked = true;
    w->blocks.push_back(std::move(ccb));
  }
  {
    DocumentBlock dpb;
    dpb.kind = BlockKind::ContentControl;
    dpb.content_control.kind = ContentControlKind::DatePicker;
    dpb.content_control.alias = "Quarter";
    dpb.content_control.value = "Q4 2026";
    w->blocks.push_back(std::move(dpb));
  }

  // 7. Second section with heading + TOC inserted after Title
  PageSetup sec2 = w->sections.front();
  sec2.columns = 2;
  w->sections.push_back(sec2);
  w->blocks.push_back(DocumentBlock{.kind = BlockKind::SectionBreak, .section_index = 1});
  w->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph,
                                    .paragraph = {.runs = {OfficeRun{.text = "2. Appendix"}}, .heading_level = 1}});

  OfficeController ctrl(std::move(doc));
  ctrl.Word().SelectBlock(0);
  EXPECT(ctrl.Word().InsertTableOfContents("Contents", 2, true).has_value());

  // First round-trip
  auto bytes1 = ctrl.Document()->SaveToBytes();
  EXPECT(bytes1.Succeeded());
  auto pkg1 = OfficePackage::Open(bytes1.Value());
  EXPECT(pkg1.Succeeded());
  auto doc_xml1 = pkg1->ReadPart("word/document.xml");
  EXPECT(doc_xml1.Succeeded());
  const std::string dxml1(reinterpret_cast<const char*>(doc_xml1->data()), doc_xml1->size());
  // Multi-section: headerReference & titlePg live on Section 0 sectPr (inside body paragraph), not only final sectPr
  const std::size_t first_sect = dxml1.find("<w:sectPr>");
  const std::size_t second_sect = dxml1.find("<w:sectPr>", first_sect + 10);
  EXPECT(first_sect != std::string::npos && second_sect != std::string::npos);
  if (first_sect != std::string::npos && second_sect != std::string::npos) {
    const std::string s0_xml = dxml1.substr(first_sect, second_sect - first_sect);
    EXPECT(s0_xml.find("w:headerReference") != std::string::npos);
    EXPECT(s0_xml.find("<w:titlePg/>") != std::string::npos);
  }
  auto opened1 = OfficeDocument::Open(bytes1.Value());
  EXPECT(opened1.Succeeded());
  if (!opened1.Succeeded()) return;

  // Second round-trip (verifies nested table doesn't grow trailing blank paragraphs & defaults stay clean)
  auto bytes2 = opened1->SaveToBytes();
  EXPECT(bytes2.Succeeded());
  auto opened2 = OfficeDocument::Open(bytes2.Value());
  EXPECT(opened2.Succeeded());
  if (!opened2.Succeeded()) return;
  const auto* rw = opened2->AsWord();
  EXPECT(rw != nullptr);
  EXPECT(rw->watermark_text == "CONFIDENTIAL DRAFT");
  EXPECT(rw->different_first_page);
  EXPECT(rw->sections.size() == 2);

  // Title style intact and NOT turned into Heading1
  EXPECT(rw->blocks[0].paragraph.style_id == "Title");
  EXPECT(rw->blocks[0].paragraph.heading_level == 0);

  // CompactNote style has space_after_pt == 0.0 (no fabricated 6.0)
  bool checked_style = false;
  for (const auto& sd : rw->styles) {
    if (sd.style_id == "CompactNote") {
      checked_style = true;
      EXPECT(Near(sd.space_after_pt, 0.0));
    }
  }
  EXPECT(checked_style);

  // Header table survived without duplicating header parts
  bool checked_hdr_tbl = false;
  for (const auto& hf : rw->headers_footers) {
    if (!hf.is_footer && hf.kind == HeaderFooterVariant::Default && !hf.tables.empty()) {
      checked_hdr_tbl = true;
      EXPECT(hf.tables[0].rows[0].cells[1].PlainText() == "REV-2026");
    }
  }
  EXPECT(checked_hdr_tbl);

  bool checked_toc = false, checked_hr = false, checked_math = false;
  bool checked_chk_open = false, checked_chk_done = false, checked_runs = false;
  bool checked_img_aspect = false, checked_tbl = false, checked_shape = false;
  bool checked_cb = false, checked_dp = false;

  for (const auto& b : rw->blocks) {
    if (b.kind == BlockKind::Toc) {
      checked_toc = true;
      EXPECT(b.toc.entries.size() == 2);
      if (b.toc.entries.size() == 2) {
        EXPECT(b.toc.entries[0].target_block_index > 0);
        EXPECT(b.toc.entries[1].target_block_index > b.toc.entries[0].target_block_index);
        EXPECT(rw->blocks[b.toc.entries[0].target_block_index].paragraph.PlainText() == "1. Architecture");
        EXPECT(rw->blocks[b.toc.entries[1].target_block_index].paragraph.PlainText() == "2. Appendix");
      }
    } else if (b.kind == BlockKind::HorizontalRule) {
      checked_hr = true;
    } else if (b.kind == BlockKind::Paragraph && b.paragraph.math_expressions.size() == 3) {
      checked_math = true;
      for (const auto& m : b.paragraph.math_expressions) {
        EXPECT(m.find("mathrm") == std::string::npos);
        EXPECT(m.find("mathcal") == std::string::npos);
        EXPECT(m.find("quad") == std::string::npos);
        EXPECT(m.find("left") == std::string::npos);
        EXPECT(m.find("right") == std::string::npos);
      }
      EXPECT(b.paragraph.math_expressions[2].find("\\begin{bmatrix}") != std::string::npos);
    } else if (b.kind == BlockKind::Paragraph && b.paragraph.list.has_value() && b.paragraph.PlainText() == "Open task") {
      checked_chk_open = (b.paragraph.list->marker == "[ ]");
    } else if (b.kind == BlockKind::Paragraph && b.paragraph.list.has_value() && b.paragraph.PlainText() == "Done task") {
      checked_chk_done = (b.paragraph.list->marker == "[x]");
    } else if (b.kind == BlockKind::Paragraph && b.paragraph.runs.size() >= 4 && b.paragraph.runs[0].merge_field == "Name") {
      checked_runs = (b.paragraph.runs[2].revision_date == "2026-01-01T00:00:00Z" &&
                      b.paragraph.runs[3].revision_date == "2026-01-02T00:00:00Z");
    } else if (b.kind == BlockKind::Image) {
      const auto* asset = opened2->FindMedia(b.image_id);
      if (asset && asset->width_pt && asset->height_pt && *asset->height_pt > 0.0) {
        // 4x2 PNG => width/height ratio == 2.0 (NOT 16:9 == 1.778)
        checked_img_aspect = std::fabs((*asset->width_pt / *asset->height_pt) - 2.0) < 0.05;
      }
    } else if (b.kind == BlockKind::Table) {
      checked_tbl = true;
      EXPECT(b.table.style_id == "AcademicThreeLine");
      EXPECT(!b.table.banded_rows);
      // Nested table cell must still have 1 paragraph (NOT grown to 2 or 3 on double round-trip!)
      EXPECT(b.table.rows[0].cells[0].paragraphs.size() == 1);
      EXPECT(b.table.rows[0].cells[0].nested_tables.size() == 1);
      EXPECT(!b.table.rows[0].cells[0].paragraphs[0].image_ids.empty());
    } else if (b.kind == BlockKind::Shape) {
      checked_shape = (b.shape.fill_rgb.empty() && b.shape.stroke_rgb.empty() && b.shape.text_rgb.empty());
    } else if (b.kind == BlockKind::ContentControl && b.content_control.kind == ContentControlKind::CheckBox) {
      checked_cb = (b.content_control.checked && b.content_control.value == "Security approved");
    } else if (b.kind == BlockKind::ContentControl && b.content_control.kind == ContentControlKind::DatePicker) {
      checked_dp = (b.content_control.value == "Q4 2026");
    }
  }
  EXPECT(checked_toc && checked_hr && checked_math && checked_chk_open && checked_chk_done &&
         checked_runs && checked_img_aspect && checked_tbl && checked_shape && checked_cb && checked_dp);

  // Verify PDF export renders all round-tripped equations & watermark cleanly
  auto pdf = OfficeExporter::ToPdf(opened2.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 1000);
}

} // namespace

TEST_CASE("Word: UTF-8 boundaries", "[word]") { TestUtf8Boundaries(); }
TEST_CASE("Word: Rich selection across surrogate pair", "[word]") { TestRichSelectionAcrossSurrogatePair(); }
TEST_CASE("Word: Nested range replacement", "[word]") { TestNestedRangeReplacement(); }
TEST_CASE("Word: Undo restores selection", "[word]") { TestUndoRestoresWordSelection(); }
TEST_CASE("Word: Pagination", "[word]") { TestWordPagination(); }
TEST_CASE("Word: Table cut, chart, textbox, and bookmarks", "[word]") { TestWordTableCutAndHighFidelityChartTextBoxBookmarks(); }
TEST_CASE("Word: Paragraph settings apply and round-trip", "[word]") { TestParagraphSettingsApplyAndRoundTrip(); }
TEST_CASE("Word: Paragraph settings clamp and body level", "[word]") { TestParagraphSettingsClampAndBodyLevel(); }
TEST_CASE("Word: Paragraph indent geometry and spacing", "[word]") { TestParagraphIndentGeometryAndSpacing(); }
TEST_CASE("Word: Tab stops resolve, parse, and round-trip", "[word]") { TestTabStopsResolveParseAndRoundTrip(); }
TEST_CASE("Word: Square image wrap, line box, and custom table props", "[word]") { TestSquareImageWrapLineBoxAndCustomTableProps(); }
TEST_CASE("Word: Font settings and advanced search/replace", "[word]") { TestFontSettingsAndAdvancedSearchReplace(); }
TEST_CASE("Word: Repeating headers, nested tables, cell borders, and endnotes", "[word]") { TestWordRepeatingHeadersNestedTablesCellBordersAndEndnotes(); }
TEST_CASE("Word: Shapes, styles, captions, dtl compare, and split view", "[word]") { TestWordShapesStylesCaptionsDtlCompareAndSplitView(); }
TEST_CASE("Word: Safety, equation, and format painter regressions", "[word][regression]") { TestWordSafetyFormulaAndFormatPainterRegressions(); }
TEST_CASE("Word: Multi-column layout, column breaks, separator lines, and PDF export", "[word][columns]") { TestWordMultiColumnLayoutBreaksAndPdf(); }
TEST_CASE("Word: Page-bottom footnotes, endnotes, OOXML references, and renumbering", "[word][footnotes]") { TestWordFootnotesAndEndnotesPageBottomAndOoxmlRoundTrip(); }
TEST_CASE("Word: Multi-level lvlText numbering and Chinese/Roman/Alpha formats", "[word][numbering]") { TestWordMultiLevelNumberingLvlTextAndChineseFormats(); }
TEST_CASE("Word: PDF per-run rich text layout and variant rich headers/footers", "[word][pdf]") { TestWordPdfRichRunsAndVariantRichHeadersFooters(); }
TEST_CASE("Word: Interactive SDT content controls and floating shape wrap", "[word][sdt]") { TestWordContentControlsAndFloatingShapeWrapRoundTrip(); }
TEST_CASE("Word: Mail Merge, dynamic fields, CSV batch export, and combined PDF", "[word][mailmerge]") { TestWordMailMergeDynamicFieldsAndCsvBatchExport(); }
TEST_CASE("Word: Highlight, bookmark anchor, margins, and Agile dataIntegrity regressions", "[word][regression]") { TestWordHighlightBookmarkDataIntegrityAndMarginsRegressions(); }
TEST_CASE("Word: CreateWordFromMarkdown via Lib-Markdown AST and DOCX/PDF round-trip", "[word][markdown]") { TestCreateWordFromMarkdownRoundTripAndFeatures(); }
TEST_CASE("Word: DOCX round-trip fidelity (TOC, OMML math, rules, styles, sections, tables, media)", "[word][ooxml]") { TestDocxRoundTripFidelity(); }

} // namespace office_test
