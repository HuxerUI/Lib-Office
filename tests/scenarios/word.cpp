#include "../test_support.h"

using namespace huxerui;
using namespace huxerui::office;

namespace {

OfficeDocument ReloadWord(const OfficeDocument& input, ParseOptions options = {}) {
  auto bytes = input.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto doc = OfficeDocument::Open(bytes.Value(), options);
  REQUIRE(doc.Succeeded());
  REQUIRE(doc->AsWord());
  return std::move(doc.Value());
}

TEST_CASE("Reverse replacement restores both selection endpoints across a page boundary", "[scenario][word][W01-01][W01-07]") {
  auto doc = OfficeDocument::CreateWord("Text");
  REQUIRE(doc.AppendParagraph("A😀near").has_value());
  REQUIRE(doc.AppendParagraph("远端Z").has_value());
  auto& blocks = doc.AsWord()->blocks;
  blocks[1].paragraph.runs[0].italic = true;
  blocks[2].paragraph.page_break_before = true;
  blocks[2].paragraph.runs[0].bold = true;
  OfficeController ctrl(doc);
  auto word = ctrl.Word();
  word.SetRangeSelection({2, 2}, {1, 3});
  const auto before = word.Selection();
  REQUIRE(word.ReplaceSelection("重写"));
  CHECK(ctrl.Document()->AsWord()->blocks.at(1).paragraph.PlainText() == "A😀重写Z");
  REQUIRE(ctrl.Undo());
  CHECK(word.Selection() == before);
  CHECK(ctrl.Document()->AsWord()->blocks == blocks);
  REQUIRE(ctrl.Redo());
  REQUIRE(word.SplitParagraphAt(1, 3).has_value());
  REQUIRE(word.MergeParagraphWithPrevious(2).has_value());
  const auto copy = ReloadWord(*ctrl.Document());
  CHECK(copy.AsWord()->blocks.at(1).paragraph.PlainText() == "A😀重写Z");
  CHECK(copy.AsWord()->blocks.at(1).paragraph.runs.at(0).italic);
}

TEST_CASE("Replacing a whole paragraph preserves the leading link and no stale text", "[scenario][word][W01-06]") {
  auto doc = OfficeDocument::CreateWord("Before");
  auto& runs = doc.AsWord()->blocks.at(0).paragraph.runs;
  runs.at(0).hyperlink = "https://example.org";
  runs.push_back({.text = "obsolete", .italic = true});
  REQUIRE(doc.SetParagraphText(0, "After"));
  CHECK_FALSE(doc.SetParagraphText(9, "invalid"));
  const auto copy = ReloadWord(doc);
  const auto& paragraph = copy.AsWord()->blocks.at(0).paragraph;
  CHECK(paragraph.PlainText() == "After");
  CHECK(paragraph.runs.at(0).hyperlink == "https://example.org");
  CHECK(paragraph.runs.at(0).bold);
}

TEST_CASE("Script and strike toggles are local and undo separately", "[scenario][word][W01-05]") {
  OfficeController ctrl(OfficeDocument::CreateWord("abc"));
  auto word = ctrl.Word();
  word.SetSelection(0, 1, 2);
  REQUIRE(word.ToggleSuperscript());
  REQUIRE(word.ToggleSubscript());
  REQUIRE(word.ToggleStrike());
  REQUIRE(word.ClearFormatting());
  REQUIRE(ctrl.Undo());
  const auto& runs = ctrl.Document()->AsWord()->blocks.at(0).paragraph.runs;
  REQUIRE(runs.size() == 3);
  CHECK_FALSE(runs[0].subscript);
  CHECK_FALSE(runs[2].strikethrough);
  CHECK(runs[1].subscript);
  CHECK_FALSE(runs[1].superscript);
  CHECK(runs[1].strikethrough);
  REQUIRE(ctrl.Undo());
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWord()->blocks.at(0).paragraph.runs.at(1).superscript);
}

TEST_CASE("Merged and nested cells keep their own margins and borders across two saves", "[scenario][word][W03-01][W03-02][W03-06]") {
  OfficeController ctrl(OfficeDocument::CreateWord("Table"));
  auto word = ctrl.Word();
  const auto index = word.InsertTable(3, 3);
  REQUIRE(index);
  REQUIRE(word.EditTableCellText(*index, 0, 0, "merged"));
  REQUIRE(word.MergeTableCells(*index, {0, 0, 1, 1}));
  REQUIRE(word.InsertNestedTable(*index, 2, 1, 2, 2));
  REQUIRE(word.DistributeTableColumnsEvenly(*index));
  REQUIRE(word.ToggleTableHeaderRow(*index));
  REQUIRE(word.ToggleTableBandedRows(*index));
  auto doc = *ctrl.Document();
  auto& cell = doc.AsWord()->blocks.at(*index).table.rows.at(0).cells.at(0);
  cell.margins = TableCellMargins{1, 2, 3, 4};
  cell.vertical_align = TableVerticalAlign::Center;
  cell.border_left_style = CellBorderStyle::Double;
  cell.border_right_style = CellBorderStyle::Dashed;
  CHECK_FALSE(doc.SetParagraphText(*index, "invalid"));
  const auto copy = ReloadWord(ReloadWord(doc));
  const auto& rows = copy.AsWord()->blocks.at(*index).table.rows;
  const auto& merged = rows.at(0).cells.at(0);
  CHECK(merged.col_span == 2);
  CHECK(merged.row_span == 2);
  CHECK(merged.PlainText().find("merged") != std::string::npos);
  CHECK(merged.margins == cell.margins);
  CHECK(merged.vertical_align == cell.vertical_align);
  CHECK(merged.border_left_style == cell.border_left_style);
  CHECK(merged.border_right_style == cell.border_right_style);
  CHECK(rows.at(2).cells.at(1).nested_tables.at(0).rows.size() == 2);
}

TEST_CASE("Notes and review threads are filtered independently on reopen", "[scenario][word][C02-06][W04-04][W04-07]") {
  OfficeController ctrl(OfficeDocument::CreateWord("Contract"));
  auto word = ctrl.Word();
  REQUIRE(word.SetHeaderFooter("Header", "Footer", true));
  REQUIRE(word.AddComment("Alice", "item"));
  REQUIRE(word.ReplyToComment(0, "Bob", "one"));
  REQUIRE(word.ReplyToComment(0, "Jane", "two"));
  REQUIRE(word.ToggleCommentResolved(0));
  REQUIRE(word.InsertFootnote("First note"));
  REQUIRE(word.InsertFootnote("Last note"));
  REQUIRE(word.DeleteFootnote(0));
  REQUIRE(ctrl.Undo());
  REQUIRE(word.InsertEndnote("End note"));
  for (bool reviews : {false, true}) {
    for (bool notes : {false, true}) {
      const auto copy = ReloadWord(*ctrl.Document(), {.include_headers_footers = !notes,
                                   .include_comments = reviews, .include_footnotes = notes});
      const auto& result = *copy.AsWord();
      CHECK(result.comments.size() == (reviews ? 1 : 0));
      CHECK(result.footnotes.size() == (notes ? 2 : 0));
      CHECK(result.endnotes.size() == (notes ? 1 : 0));
      CHECK(result.headers_footers.empty() == notes);
      if (reviews) {
        REQUIRE(result.comments.at(0).replies.size() == 2);
        CHECK(result.comments[0].resolved);
        OfficeController reopened(copy);
        REQUIRE(reopened.Word().DeleteComment(0));
        CHECK(reopened.Stats().comment_count == 0);
        REQUIRE(reopened.Undo());
        CHECK(reopened.Stats().comment_count == 1);
      }
    }
  }
}

TEST_CASE("Updating a table of contents twice is idempotent after a heading changes", "[scenario][word][W04-05]") {
  OfficeController ctrl(OfficeDocument::CreateWord("First"));
  auto word = ctrl.Word();
  REQUIRE(word.AddParagraph("Second", 2));
  REQUIRE(word.AddParagraph("Body", 0));
  auto toc = word.InsertTableOfContents("Index");
  REQUIRE(toc);
  word.SelectBlock(0);
  REQUIRE(word.SetHeading(0));
  REQUIRE(word.UpdateTableOfContents());
  const auto once = ctrl.Document()->AsWord()->blocks.at(*toc).toc.entries;
  CHECK(once.size() == 1);
  REQUIRE(word.UpdateTableOfContents());
  CHECK(ctrl.Document()->AsWord()->blocks.at(*toc).toc.entries == once);
}

TEST_CASE("CSV mail merge respects quoted newlines, Unicode and empty fields", "[scenario][word][W05-03][W05-04][W05-05]") {
  auto doc = OfficeDocument::CreateWord("Letter");
  REQUIRE(doc.AppendParagraph("{{name}}{{city}}|{{name}}|{{note}}|{{missing}}"));
  const auto letters = WordController::MailMergeFromCsv(doc,
      "name,city,note\r\n李,上海,\"x,y\"\r\n山田,東京,\"one\ntwo\"\r\n김,서울,\r\n");
  REQUIRE(letters.size() == 3);
  const std::vector<std::string> expected{"李上海|李|x,y|{{missing}}", "山田東京|山田|one\ntwo|{{missing}}",
                                           "김서울|김||{{missing}}"};
  for (std::size_t i = 0; i < letters.size(); ++i) {
    const auto result = ReloadWord(letters[i]);
    CHECK(result.AsWord()->blocks.at(1).paragraph.PlainText() == expected[i]);
  }
  const auto combined = ReloadWord(WordController::MailMergeCombined(doc, {{{"name", "First"}}, {{"name", "Last"}}}));
  const auto plain = OfficeExporter::ToPlainText(combined);
  CHECK(plain.find("First") < plain.find("Last"));
  CHECK(plain.find("Last") != std::string::npos);
}

TEST_CASE("Accepting or rejecting a comparison affects only the changed repeated clause", "[scenario][word][W05-07]") {
  auto original = OfficeDocument::CreateWord("Clauses");
  for (auto text : {"same", "middle", "same", "end"}) REQUIRE(original.AppendParagraph(text));
  auto changed = original;
  REQUIRE(changed.SetParagraphText(3, "revised"));
  for (bool accept : {true, false}) {
    OfficeController ctrl(WordController::CompareDocuments(original, changed));
    auto word = ctrl.Word();
    REQUIRE((accept ? word.AcceptAllTrackedChanges() : word.RejectAllTrackedChanges()));
    const auto copy = ReloadWord(*ctrl.Document());
    const auto text = OfficeExporter::ToPlainText(copy);
    CHECK(text.find("same") < text.find("middle"));
    CHECK(text.find("middle") < text.rfind(accept ? "revised" : "same"));
    CHECK((text.find("revised") != std::string::npos) == accept);
    CHECK(copy.Stats().tracked_change_count == 0);
  }
}

TEST_CASE("Tracked replacement retains removed text across a paragraph boundary after save", "[scenario][word][W04-01]") {
  auto doc = OfficeDocument::CreateWord("Report");
  REQUIRE(doc.AppendParagraph("A😀old"));
  REQUIRE(doc.AppendParagraph("前文B"));
  OfficeController ctrl(std::move(doc));
  auto word = ctrl.Word();
  word.SetTrackChangesRecording(true);
  word.SetRangeSelection({2, 2}, {1, 3});
  REQUIRE(word.ReplaceSelection("new"));
  auto saved = ReloadWord(*ctrl.Document());
  const auto& changes = saved.AsWord()->tracked_changes;
  REQUIRE(changes.size() == 2);
  CHECK(changes[0].kind == TrackedChange::Kind::Deletion);
  CHECK(changes[0].text == "old\n前文");
  CHECK(changes[1].kind == TrackedChange::Kind::Insertion);
  CHECK(changes[1].text == "new");
  CHECK(changes[0].author == changes[1].author);
  for (bool accept : {true, false}) {
    ctrl.Load(saved);
    REQUIRE((accept ? word.AcceptTrackedChange(1) : word.RejectTrackedChange(1)));
    REQUIRE(ctrl.Document()->AsWord()->tracked_changes.size() == 1);
    CHECK(ctrl.Document()->AsWord()->tracked_changes.front() == changes.front());
    REQUIRE((accept ? word.AcceptTrackedChange(0) : word.RejectTrackedChange(0)));
    const auto& result = *ctrl.Document()->AsWord();
    CHECK(result.tracked_changes.empty());
    CHECK(result.blocks.at(1).paragraph.PlainText() == (accept ? "A😀newB" : "A😀old\n前文B"));
    REQUIRE(ctrl.Undo());
    REQUIRE(ctrl.Undo());
    CHECK(ctrl.Document()->AsWord()->tracked_changes == changes);
  }
}

TEST_CASE("Bulk revision decisions apply equally to body, table, text box and footer text", "[scenario][word][W04-03]") {
  auto doc = OfficeDocument::CreateWord();
  auto& word = *doc.AsWord();
  const OfficeParagraph edit{.runs = {{.text = "old", .is_deletion = true}, {.text = "new", .is_insertion = true}}};
  word.blocks.front().paragraph = edit;
  auto& table = word.blocks.emplace_back();
  table.kind = BlockKind::Table;
  table.table.rows.emplace_back().cells.emplace_back().paragraphs.push_back(edit);
  auto& box = word.blocks.emplace_back();
  box.kind = BlockKind::TextBox;
  box.textbox_paragraphs.push_back(edit);
  word.headers_footers.push_back({.is_footer = true, .paragraphs = {edit}});
  for (int i = 0; i < 4; ++i) {
    word.tracked_changes.push_back({.kind = TrackedChange::Kind::Deletion, .text = "old"});
    word.tracked_changes.push_back({.kind = TrackedChange::Kind::Insertion, .text = "new"});
  }
  OfficeController ctrl(doc);
  for (bool accept : {true, false}) {
    REQUIRE((accept ? ctrl.Word().AcceptAllTrackedChanges() : ctrl.Word().RejectAllTrackedChanges()));
    const auto& resolved = *ctrl.Document()->AsWord();
    CHECK(resolved.tracked_changes.empty());
    for (const auto* p : {&resolved.blocks.at(0).paragraph, &resolved.blocks.at(1).table.rows.at(0).cells.at(0).paragraphs.at(0),
                          &resolved.blocks.at(2).textbox_paragraphs.at(0), &resolved.headers_footers.at(0).paragraphs.at(0)}) {
      REQUIRE(p->runs.size() == 1);
      CHECK(p->PlainText() == (accept ? "new" : "old"));
      CHECK_FALSE(p->runs.front().is_insertion);
      CHECK_FALSE(p->runs.front().is_deletion);
    }
    REQUIRE(ctrl.Undo());
    CHECK(ctrl.Document()->AsWord()->blocks == word.blocks);
    CHECK(ctrl.Document()->AsWord()->headers_footers == word.headers_footers);
    CHECK(ctrl.Document()->AsWord()->tracked_changes == word.tracked_changes);
  }
}

} // namespace
