#include "test_support.h"

using namespace huxerui::office;

namespace office_test {
namespace {

constexpr SearchOptions with_comments{.search_comments = true};

void CheckSavedComment(const OfficeDocument& doc, std::string_view query, std::string_view location) {
  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  if (!saved.Succeeded()) return;
  auto parsed = OfficeDocument::Open(saved.Value());
  EXPECT(parsed.Succeeded());
  if (!parsed.Succeeded()) return;
  const auto hits = parsed->Search(query, with_comments);
  EXPECT(hits.size() == 1);
  if (!hits.empty()) {
    EXPECT(hits.front().kind == SearchMatchKind::Comment);
    EXPECT(hits.front().locator.starts_with(location));
  }
  auto skipped = OfficeDocument::Open(saved.Value(), {.include_comments = false});
  EXPECT(skipped.Succeeded() && skipped->Search(query, with_comments).empty());
}

void TestThreadRoundTrip() {
  auto doc = OfficeDocument::CreateWord();
  auto book = OfficeDocument::CreateWorkbook();
  auto deck = OfficeDocument::CreatePresentation();
  auto threads = [](OfficeDocument& d) -> std::vector<OfficeComment>& {
    if (auto* word = d.AsWord()) return word->comments;
    if (auto* wb = d.AsWorkbook()) return wb->sheets.front().comments;
    return d.AsPresentation()->slides.front().comments;
  };
  for (auto* source : {&doc, &book, &deck}) {
    const std::string anchor = source == &doc ? "docx:block=1" : source == &book ? "Sheet1!B2" : "slide:1";
    const std::string second = source == &book ? "Sheet1!C3" : anchor;
    auto& comments = threads(*source);
    comments.push_back({.author = "Alice", .text = "Topic & details", .anchor = anchor, .resolved = true,
                        .replies = {"Bob: <first>", "Second reply"}});
    comments.push_back({.author = "Lee", .text = "Open", .anchor = second, .replies = {"One"}});
    const auto expected = comments;
    for (int pass = 0; pass < 2; ++pass) {
      auto bytes = source->SaveToBytes();
      EXPECT(bytes.Succeeded());
      if (!bytes.Succeeded()) return;
      auto skipped = OfficeDocument::Open(bytes.Value(), {.include_comments = false});
      EXPECT(skipped.Succeeded() && threads(skipped.Value()).empty());
      auto package = OfficePackage::Open(std::move(bytes.Value()));
      EXPECT(package.Succeeded());
      if (!package.Succeeded()) return;
      auto parsed = package->ReadDocument();
      EXPECT(parsed.Succeeded());
      if (!parsed.Succeeded()) return;
      auto& imported = threads(parsed.Value());
      EXPECT(imported.size() == 2);
      if (imported.size() != 2) return;
      EXPECT(imported[0].resolved && !imported[1].resolved);
      EXPECT(imported[0].anchor == anchor && imported[1].anchor == second);
      EXPECT(imported[0].author == "Alice" && imported[1].author == "Lee");
      EXPECT(imported[0].text == "Topic & details" && imported[1].text == "Open");
      EXPECT(imported[0].replies == expected[0].replies && imported[1].replies == expected[1].replies);
      EXPECT(parsed->Search("Second reply", with_comments).size() == 1);
      std::size_t hits = 0;
      auto streamed = DocumentChunker({.include_comments = true}).StreamChunks(package.Value(), [&](const auto& chunk) {
        if (chunk.text.find("Second reply") != std::string::npos) ++hits;
        return true;
      });
      EXPECT(streamed.Succeeded() && hits == 1);
      *source = std::move(parsed.Value());
    }
  }
}

void TestWordComments() {
  auto doc = OfficeDocument::CreateWord("Title");
  doc.AppendParagraph("Target");
  OfficeController ctrl(std::move(doc));
  const auto word = ctrl.Word();
  ctrl.SetSearchQuery("review", with_comments);
  word.SelectBlock(1);
  EXPECT(word.AddComment("Alice", "Review review"));
  EXPECT(ctrl.SearchMatches().size() == 1);
  EXPECT(word.ReplyToComment(0, "Bob", "Review again"));
  EXPECT(word.ToggleCommentResolved(0));
  const auto hits = ctrl.SearchMatches();
  EXPECT(hits.size() == 2);
  if (hits.size() != 2) return;
  EXPECT(hits[0].block_index == 1 && hits[0].comment_index == 0);
  EXPECT(hits[0].kind == SearchMatchKind::Comment && hits[0].snippet == "Review review");
  EXPECT(hits[1].kind == SearchMatchKind::CommentReply && hits[1].reply_index == 0);
  EXPECT(hits[1].locator == "docx:block=2,comment=1,reply=1");
  const auto* before = ctrl.Document();
  EXPECT(before->Search("review").empty());
  EXPECT(before->Search("REVIEW", {.case_sensitive = true, .search_comments = true}).empty());
  EXPECT(before->Search("rev", {.whole_word = true, .search_comments = true}).empty());
  EXPECT(before->Search("rev?ew", {.use_wildcards = true, .search_comments = true}).size() == 2);
  EXPECT(before->Search("rev[ie]+w", {.use_regex = true, .search_comments = true, .max_matches = 1}).size() == 1);
  EXPECT(before->Search("review", {.search_comments = true, .max_matches = 0}).empty());
  EXPECT(before->Search("[", {.use_regex = true, .search_comments = true}).empty());
  EXPECT(ctrl.ReplaceAll("review", "ignored") == 0);

  word.SelectBlock(0);
  ctrl.NextSearchMatch();
  EXPECT(word.SelectedBlockIndex() == 1 && word.Selection().block_index == 1);
  EXPECT(ctrl.ReplaceCurrentSearchMatch("Checked"));
  EXPECT(ctrl.Document()->AsWord()->comments[0].replies[0] == "Bob: Checked again");
  EXPECT(ctrl.Document()->AsWord()->comments[0].text == "Review review");
  EXPECT(ctrl.Undo() && ctrl.SearchMatches().size() == 2);
  EXPECT(ctrl.Redo() && ctrl.SearchMatches().size() == 1);
  EXPECT(ctrl.ReplaceAll("review", "done", with_comments) == 2);
  EXPECT(ctrl.SearchMatches().empty());
  CheckSavedComment(*ctrl.Document(), "done", "docx:block=2,comment=");
  ctrl.SetSearchQuery("done", with_comments);
  EXPECT(word.DeleteComment(0));
  EXPECT(ctrl.SearchMatches().empty());

  auto unanchored = OfficeDocument::CreateWord("Example");
  unanchored.AppendParagraph("Other");
  unanchored.AsWord()->comments.push_back({.text = "Example", .anchor = "docx:block=999"});
  ctrl.Load(std::move(unanchored));
  ctrl.SetSearchQuery("Example", with_comments);
  word.SelectBlock(1);
  ctrl.PrevSearchMatch();
  EXPECT(word.SelectedBlockIndex() == 1);
  EXPECT(ctrl.ReplaceCurrentSearchMatch("Fixed"));
  EXPECT(ctrl.Document()->AsWord()->blocks[0].paragraph.PlainText() == "Example");
}

void TestSheetComments() {
  auto doc = OfficeDocument::CreateWorkbook();
  doc.AddWorksheet("Q!2");
  doc.SetCellInput(1, 3, 2, "Marker");
  doc.SetCellInput(1, 4, 3, "=1+2");
  auto& sheet = doc.AsWorkbook()->sheets[1];
  sheet.MutableCellAt(3, 2)->comment = "Marker";
  sheet.MutableCellAt(4, 3)->comment = "Marker only";
  sheet.comments.push_back({.text = "Marker", .anchor = "Q!2!$B$3", .replies = {"Marker reply"}});
  sheet.comments.push_back({.text = "Marker blank", .anchor = "D5"});
  EXPECT(doc.Stats().comment_count == 3);
  EXPECT(doc.Search("marker").size() == 1);
  EXPECT(doc.Search("marker", {.search_comments = true, .max_matches = 2}).size() == 2);
  OfficeController ctrl(std::move(doc));
  ctrl.SetSearchQuery("marker", with_comments);
  const auto hits = ctrl.SearchMatches();
  EXPECT(hits.size() == 5);
  if (hits.size() != 5) return;
  EXPECT(hits[1].comment_index == 0 && hits[1].sheet_index == 1);
  EXPECT(hits[1].row == 3 && hits[1].col == 2);
  EXPECT(hits.back().kind == SearchMatchKind::Comment && !hits.back().comment_index);
  ctrl.NextSearchMatch();
  EXPECT(ctrl.ReplaceCurrentSearchMatch("Updated"));
  const auto& edited = ctrl.Document()->AsWorkbook()->sheets[1];
  EXPECT(edited.CellAt(3, 2)->raw_value == "Marker");
  EXPECT(edited.CellAt(3, 2)->comment == "Updated" && edited.comments[0].text == "Updated");
  EXPECT(ctrl.Undo());
  EXPECT(ctrl.ReplaceAll("marker", "done", with_comments) == 5);
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].CellAt(3, 2)->comment == "done");
  CheckSavedComment(*ctrl.Document(), "done blank", "xlsx:Q!2!D5,comment=");
  ctrl.SetSearchQuery("done only", with_comments);
  const auto grid = ctrl.Spreadsheet();
  EXPECT(grid.ActiveSheetIndex() == 1 && grid.ActiveCellSelection().Address() == "C4");
  EXPECT(ctrl.ReplaceCurrentSearchMatch("Checked"));
  EXPECT(!ctrl.Document()->AsWorkbook()->sheets[1].CellAt(4, 3)->formula.empty());
  grid.SelectCell(6, 5);
  EXPECT(grid.SetActiveCellComment("Alice", "Done only"));
  EXPECT(ctrl.SearchMatches().size() == 1);
  EXPECT(grid.SetActiveCellComment("Alice", ""));
  EXPECT(ctrl.SearchMatches().empty());
}

void TestSheetCommentCoordinates() {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto grid = ctrl.Spreadsheet();
  EXPECT(grid.EditCell(2, 2, "Source"));
  grid.SelectCell(2, 2);
  EXPECT(grid.SetActiveCellComment("Ada", "Marker"));
  ctrl.SetSearchQuery("Marker", with_comments);
  auto check = [&](std::string_view address) {
    const auto hits = ctrl.SearchMatches();
    EXPECT(hits.size() == 1);
    if (hits.size() != 1) return;
    EXPECT(CellAddress::Format(hits[0].row, hits[0].col) == address);
    const auto& sheet = ctrl.Document()->AsWorkbook()->sheets.front();
    EXPECT(sheet.comments.size() == 1 && sheet.comments.front().anchor == address);
    const auto* cell = sheet.CellByRef(address);
    EXPECT(cell && cell->comment == "Marker");
  };

  EXPECT(grid.InsertRowAtSelection());
  check("B3");
  CheckSavedComment(*ctrl.Document(), "Marker", "xlsx:Sheet1!B3,comment=");
  EXPECT(ctrl.Undo());
  check("B2");
  EXPECT(ctrl.Redo());
  check("B3");
  EXPECT(grid.InsertColumnAtSelection());
  check("C3");
  EXPECT(grid.DeleteRowAtSelection());
  check("C2");
  EXPECT(grid.DeleteColumnAtSelection());
  check("B2");
  EXPECT(grid.ClearActiveCell());
  check("B2");
  EXPECT(grid.DeleteColumnAtSelection());
  EXPECT(ctrl.SearchMatches().empty());
  EXPECT(ctrl.Undo());
  EXPECT(grid.DeleteRowAtSelection());
  EXPECT(ctrl.SearchMatches().empty());
  EXPECT(ctrl.Document()->Stats().comment_count == 0);
}

void TestSheetCommentsAfterSort() {
  auto doc = OfficeDocument::CreateWorkbook();
  doc.SetCellInput(0, 1, 1, "Title");
  doc.SetCellInput(0, 2, 1, "B");
  doc.SetCellInput(0, 3, 1, "A");
  doc.SetCellInput(0, 4, 1, "A");
  auto& sheet = doc.AsWorkbook()->sheets[0];
  sheet.MutableCellAt(2, 1)->comment = "Retained";
  sheet.comments.push_back({.text = "Retained", .anchor = "Sheet1!$A$2", .replies = {"Reply"}});
  sheet.comments.push_back({.text = "Duplicate", .anchor = "Sheet1!B4"});
  sheet.comments.push_back({.text = "Blank", .anchor = "Sheet1!C6"});
  OfficeController ctrl(std::move(doc));
  const auto grid = ctrl.Spreadsheet();
  EXPECT(grid.SortActiveSheetByColumn(true));
  CheckSavedComment(*ctrl.Document(), "Retained", "xlsx:Sheet1!A4,comment=");
  EXPECT(grid.SortActiveSheetMultiColumn(1, false, 2, true));
  CheckSavedComment(*ctrl.Document(), "Retained", "xlsx:Sheet1!A2,comment=");
  EXPECT(grid.SortActiveSheetByColumn(true));
  EXPECT(grid.RemoveDuplicateRows() == 1);
  EXPECT(ctrl.Document()->Search("Duplicate", with_comments).empty());
  EXPECT(grid.RenameActiveSheet("New"));
  const auto& comments = ctrl.Document()->AsWorkbook()->sheets[0].comments;
  EXPECT(comments.size() == 2);
  if (comments.size() != 2) return;
  EXPECT(comments[0].anchor == "New!A3" && comments[0].replies.size() == 1);
  EXPECT(comments[1].anchor == "New!C6");
  CheckSavedComment(*ctrl.Document(), "Retained", "xlsx:New!A3,comment=");
  EXPECT(grid.DuplicateActiveSheet() == 1);
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[1].comments[0].anchor == "New (2)!A3");
}

void TestReplacementScopes() {
  OfficeController ctrl(OfficeDocument::CreateWord("Report"));
  const auto block = ctrl.Word().InsertTextBox("Old label");
  EXPECT(block.has_value());
  if (!block) return;
  ctrl.SetSearchQuery("Old");
  EXPECT(ctrl.ReplaceCurrentSearchMatch("New"));
  EXPECT(ctrl.Document()->AsWord()->blocks[*block].textbox_paragraphs.front().PlainText() == "New label");

  auto book = OfficeDocument::CreateWorkbook();
  book.SetCellInput(0, 1, 1, "10");
  book.SetCellInput(0, 2, 1, "=A1+A1");
  book.SetCellInput(0, 3, 1, "=A2*2");
  ctrl.Load(std::move(book));
  ctrl.SetSearchQuery("A1", {.search_formulas = false});
  EXPECT(ctrl.SearchMatches().empty());
  EXPECT(ctrl.ReplaceAll("A1", "2", {.search_formulas = false}) == 0);
  ctrl.SetSearchQuery("A1");
  const auto hits = ctrl.SearchMatches();
  EXPECT(hits.size() == 1 && hits.front().snippet == "=A1+A1");
  EXPECT(ctrl.ReplaceCurrentSearchMatch("2"));
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->formula == "2+A1");
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(3, 1)->numeric_value == 24);
  EXPECT(ctrl.Undo());
  EXPECT(ctrl.ReplaceAll("A1", "3") == 2);
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(3, 1)->numeric_value == 12);
  ctrl.SetSearchQuery("12");
  EXPECT(!ctrl.ReplaceCurrentSearchMatch("99"));
  EXPECT(ctrl.ReplaceAll("3+3", "") == 1);
  EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(2, 1)->DisplayText().empty());

  auto deck = OfficeDocument::CreatePresentation("Intro");
  deck.AddSlide("Budget");
  deck.SetSlideNotes(1, "Review costs");
  deck.AsPresentation()->slides[1].hidden = true;
  ctrl.Load(std::move(deck));
  ctrl.SetSearchQuery("Review", {.search_notes = false});
  EXPECT(ctrl.SearchMatches().empty());
  EXPECT(ctrl.ReplaceAll("Review", "Skip", {.search_notes = false}) == 0);
  ctrl.SetSearchQuery("Review");
  EXPECT(ctrl.ReplaceCurrentSearchMatch("Verify"));
  EXPECT(ctrl.Document()->AsPresentation()->slides[1].NotesText() == "Verify costs");
  EXPECT(ctrl.ReplaceAll("Verify", "Approve") == 1);
  EXPECT(ctrl.ReplaceAll("Budget", "Expenses") == 1);
  const auto& slide = ctrl.Document()->AsPresentation()->slides[1];
  EXPECT(slide.title == "Expenses" && slide.elements.front().PlainText() == slide.title);
  auto saved = ctrl.SaveToBytes();
  EXPECT(saved.Succeeded());
  if (!saved.Succeeded()) return;
  auto package = OfficePackage::Open(std::move(saved.Value()));
  EXPECT(package.Succeeded());
  if (!package.Succeeded()) return;
  auto reader = package->OpenPresentationReader();
  EXPECT(reader.Succeeded());
  if (!reader.Succeeded()) return;
  auto parsed = reader->ReadSlide(1);
  EXPECT(parsed.Succeeded() && parsed->NotesText() == "Approve costs");
  auto summaries = reader->SlideSummaries();
  EXPECT(summaries.size() == 2 && summaries[1].hidden && summaries[1].title_preview == "Expenses");
}

void TestSlideComments() {
  auto doc = OfficeDocument::CreatePresentation("Intro");
  doc.AddSlide("Second");
  doc.AsPresentation()->slides[1].comments.push_back({.text = "Check 17", .replies = {"Check 23"}});
  EXPECT(doc.Search("Check").empty());
  OfficeController ctrl(std::move(doc));
  SearchOptions opts{.use_regex = true, .search_notes = false, .search_comments = true};
  ctrl.SetSearchQuery("Check [0-9]+", opts);
  EXPECT(ctrl.Presentation().ActiveSlideIndex() == 1);
  EXPECT(ctrl.SearchMatches().size() == 2);
  EXPECT(ctrl.ReplaceCurrentSearchMatch("Approved"));
  EXPECT(ctrl.Document()->AsPresentation()->slides[1].title == "Second");
  EXPECT(ctrl.ReplaceAll("Check [0-9]+", "OK", opts) == 1);
  EXPECT(ctrl.Document()->AsPresentation()->slides[1].comments[0].replies[0] == "OK");
  CheckSavedComment(*ctrl.Document(), "Approved", "pptx:slide=2,comment=");
}

} // namespace

TEST_CASE("Search: Comment thread round-trip", "[search]") { TestThreadRoundTrip(); }
TEST_CASE("Search: Word comments", "[search][word]") { TestWordComments(); }
TEST_CASE("Search: Sheet comments", "[search][spreadsheet]") { TestSheetComments(); }
TEST_CASE("Search: Sheet comment coordinates", "[search][spreadsheet]") { TestSheetCommentCoordinates(); }
TEST_CASE("Search: Sheet comments after sort", "[search][spreadsheet]") { TestSheetCommentsAfterSort(); }
TEST_CASE("Search: Slide comments", "[search][presentation]") { TestSlideComments(); }
TEST_CASE("Search: Replacement scopes", "[search]") { TestReplacementScopes(); }

} // namespace office_test
