#include "../test_support.h"
#include "core/temporary_file.h"

#include <filesystem>
#include <fstream>

using namespace huxerui;
using namespace huxerui::office;

namespace {

TEST_CASE("Saving a session does not move the save point in its sibling", "[scenario][C01-01][C01-02][C01-05]") {
  auto seed = OfficeDocument::CreateWorkbook("Start");
  OfficeController a(seed);
  auto b = a.CreateSession();
  b.Load(seed);
  const auto initial = a.Revision();
  a.SetZoom(1.5F);
  a.Spreadsheet().SelectCell(3, 2);
  CHECK(a.Revision() != initial);
  CHECK_FALSE(a.IsDirty());
  CHECK_FALSE(a.CanUndo());
  REQUIRE(a.Spreadsheet().EditCell(1, 1, "a"));
  REQUIRE(b.Spreadsheet().EditCell(1, 1, "b"));
  internal::TemporaryFile file(File(std::filesystem::temp_directory_path().u8string()), "xlsx");
  REQUIRE(a.Save(file.file).Succeeded());
  CHECK_FALSE(a.IsDirty());
  CHECK(b.IsDirty());
  REQUIRE(a.Undo());
  CHECK(a.IsDirty());
  CHECK(b.Document()->AsWorkbook()->sheets.at(0).CellAt(1, 1)->raw_value == "b");
  a.SetDocumentPassword("temporary");
  REQUIRE(a.Redo());
  CHECK(a.IsDirty());
  a.SetDocumentPassword({});
  CHECK_FALSE(a.IsDirty());
  REQUIRE(b.Undo());
  CHECK_FALSE(b.IsDirty());
  auto saved = OfficeDocument::Open(file.file);
  REQUIRE(saved.Succeeded());
  CHECK(saved->AsWorkbook()->sheets.at(0).CellAt(1, 1)->raw_value == "a");
}

TEST_CASE("Transactions distinguish a rejected edit from a rollback and a new history branch", "[scenario][C01-03][C01-04]") {
  for (bool commit : {false, true}) {
    CAPTURE(commit);
    OfficeController ctrl(OfficeDocument::CreateWorkbook("History"));
    auto sheet = ctrl.Spreadsheet();
    sheet.SelectCell(3, 2);
    const auto start = sheet.ActiveCellSelection();
    CHECK(ctrl.RunTransaction([&] {
      REQUIRE(sheet.EditCell(1, 1, "first"));
      CHECK_FALSE(sheet.EditCell(0, 1, "invalid"));
      sheet.SelectCell(2, 1);
      REQUIRE(sheet.EditCell(2, 1, "second"));
      return commit;
    }) == commit);
    CHECK(ctrl.UndoCount() == (commit ? 1 : 0));
    CHECK(ctrl.IsDirty() == commit);
    CHECK(ctrl.Stats().cell_count == (commit ? 2 : 0));
    if (!commit) CHECK(sheet.ActiveCellSelection() == start);
    REQUIRE(sheet.EditCell(4, 1, "next"));
    REQUIRE(sheet.EditCell(5, 1, "last"));
    REQUIRE(ctrl.Undo());
    REQUIRE(ctrl.Undo());
    CHECK_FALSE(sheet.EditCell(1, 0, "invalid"));
    CHECK(ctrl.RedoCount() == 2);
    REQUIRE(sheet.EditCell(6, 1, "branch"));
    CHECK_FALSE(ctrl.CanRedo());
  }
}

TEST_CASE("Document switches drop search, pending selections, history and cached counts", "[scenario][C01-06][C01-07][C01-08]") {
  OfficeController ctrl;
  for (int repeat = 0; repeat < 2; ++repeat) {
    CHECK_FALSE(ctrl.Word().AddParagraph("x").has_value());
    CHECK_FALSE(ctrl.Spreadsheet().EditCell(1, 1, "x"));
    CHECK_FALSE(ctrl.Presentation().AddSlide("x").has_value());
    CHECK_FALSE(ctrl.IsDirty());
    CHECK_FALSE(ctrl.CanUndo());
    ctrl.Load(OfficeDocument::CreateWord("Search"));
    REQUIRE(ctrl.Word().AddParagraph("Search").has_value());
    ctrl.SetSearchQuery("Search");
    REQUIRE(ctrl.SearchMatches().size() == 2);
    ctrl.NextSearchMatch();
    ctrl.Load(OfficeDocument::CreateWorkbook("Sheet"));
    CHECK(ctrl.SearchQuery().empty());
    CHECK(ctrl.SearchMatches().empty());
    CHECK_FALSE(ctrl.CanUndo());
    CHECK_FALSE(ctrl.Word().EditParagraphText(0, "lost"));
    REQUIRE(ctrl.Spreadsheet().AddSheet("more").has_value());
    CHECK(ctrl.Stats().sheet_count == 2);
    REQUIRE(ctrl.Spreadsheet().DeleteActiveSheet());
    CHECK(ctrl.Stats().sheet_count == 1);
    REQUIRE(ctrl.Undo());
    CHECK(ctrl.Stats().sheet_count == 2);
    ctrl.Load(OfficeDocument::CreatePresentation("Deck"));
    CHECK(ctrl.Stats().sheet_count == 0);
    REQUIRE(ctrl.Presentation().AddSlide("Page").has_value());
    CHECK(ctrl.Stats().slide_count == 2);
    REQUIRE(ctrl.Presentation().DeleteActiveSlide());
    CHECK(ctrl.Stats().slide_count == 1);
    REQUIRE(ctrl.Undo());
    CHECK(ctrl.Stats().slide_count == 2);
    ctrl.SetSearchQuery("Deck");
    ctrl.Clear();
    CHECK(ctrl.SearchQuery().empty());
    CHECK(ctrl.Stats() == DocumentStats{});
    CHECK_FALSE(ctrl.HasDocument());
  }
}

TEST_CASE("Replacing a search match is scoped to the selected Unicode paragraph", "[scenario][C05-01][C05-02][C05-03][C05-04]") {
  OfficeController ctrl(OfficeDocument::CreateWord("Start"));
  const std::string line = "📘é 北京 東京 끝";
  for (int i = 0; i < 3; ++i) REQUIRE(ctrl.Word().AddParagraph(line).has_value());
  ctrl.SetSearchQuery("北京");
  REQUIRE(ctrl.SearchMatches().size() == 3);
  ctrl.PrevSearchMatch();
  CHECK(ctrl.ActiveSearchMatchIndex() == 2);
  ctrl.NextSearchMatch();
  ctrl.NextSearchMatch();
  REQUIRE(ctrl.ActiveSearchMatchIndex() == 1);
  REQUIRE(ctrl.ReplaceCurrentSearchMatch("城市"));
  const auto& blocks = ctrl.Document()->AsWord()->blocks;
  CHECK(blocks.at(1).paragraph.PlainText() == line);
  CHECK(blocks.at(2).paragraph.PlainText() == "📘é 城市 東京 끝");
  CHECK(blocks.at(3).paragraph.PlainText() == line);
  REQUIRE(ctrl.Undo());
  const auto depth = ctrl.UndoCount();
  CHECK(ctrl.ReplaceAll("[", "invalid", {.case_sensitive = true, .whole_word = true, .use_regex = true, .use_wildcards = true}) == 0);
  CHECK(ctrl.UndoCount() == depth);
  ctrl.SetSearchQuery("北京", {.max_matches = 1});
  CHECK(ctrl.SearchMatches().size() == 1);
  CHECK(ctrl.ReplaceAll("北京", "北京北京", {.max_matches = 1}) == 3);
  CHECK(ctrl.Document()->AsWord()->blocks.at(2).paragraph.PlainText() == "📘é 北京北京 東京 끝");
}

TEST_CASE("Replacement respects protected cells and never rewrites a cached formula result", "[scenario][C05-05][C05-08]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  auto sheet = ctrl.Spreadsheet();
  REQUIRE(sheet.EditCell(1, 1, "42"));
  REQUIRE(sheet.EditCell(2, 1, "42"));
  REQUIRE(sheet.EditCell(3, 1, "=40+2"));
  sheet.SelectCell(2, 1);
  REQUIRE(sheet.SetActiveCellLocked(false));
  REQUIRE(sheet.ProtectActiveSheet("protect"));
  const auto depth = ctrl.UndoCount();
  ctrl.SetSearchQuery("42");
  REQUIRE_FALSE(ctrl.SearchMatches().empty());
  CHECK_FALSE(ctrl.ReplaceCurrentSearchMatch("9"));
  CHECK(ctrl.UndoCount() == depth);
  CHECK(ctrl.ReplaceAll("42", "9", {.search_formulas = false}) == 1);
  const auto& current = ctrl.Document()->AsWorkbook()->sheets.at(0);
  CHECK(current.CellAt(1, 1)->numeric_value == 42);
  CHECK(current.CellAt(2, 1)->numeric_value == 9);
  CHECK(current.CellAt(3, 1)->numeric_value == 42);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets.at(0).CellAt(2, 1)->numeric_value == 42);
}

TEST_CASE("A long edit sequence has reversible checkpoints", "[scenario][O05-03]") {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  for (int i = 1; i <= 80; ++i) REQUIRE(ctrl.Spreadsheet().EditCell(i, 2, std::to_string(i)));
  for (int i = 80; i > 0; --i) {
    CAPTURE(i);
    CHECK(ctrl.Stats().cell_count == i);
    REQUIRE(ctrl.Undo());
  }
  CHECK_FALSE(ctrl.IsDirty());
  for (int i = 1; i <= 80; ++i) {
    REQUIRE(ctrl.Redo());
    REQUIRE(ctrl.Stats().cell_count == i);
    const auto* cell = ctrl.Document()->AsWorkbook()->sheets.at(0).CellAt(i, 2);
    REQUIRE(cell);
    CHECK(cell->numeric_value == i);
  }
}

TEST_CASE("A failed final rename preserves each document and its dirty history", "[scenario][C04-01]") {
  for (auto doc : {OfficeDocument::CreateWord("Word"), OfficeDocument::CreateWorkbook("Excel"),
                   OfficeDocument::CreatePresentation("Slides")}) {
    CAPTURE(doc.Format());
    internal::TemporaryFile target(File(std::filesystem::temp_directory_path().u8string()), "office");
    REQUIRE(doc.Save(target.file).Succeeded());
    auto before = target.file.ReadBytes();
    REQUIRE(before.Succeeded());
    OfficeController ctrl(doc);
    switch (doc.Format()) {
      case DocumentFormat::Docx: REQUIRE(ctrl.Word().AddParagraph("edit").has_value()); break;
      case DocumentFormat::Xlsx: REQUIRE(ctrl.Spreadsheet().EditCell(1, 1, "edit")); break;
      case DocumentFormat::Pptx: REQUIRE(ctrl.Presentation().AddSlide("edit").has_value()); break;
      default: FAIL("Missing document type");
    }
    {
#ifdef _WIN32
      // The CRT handle denies delete sharing at the final rename.
      std::ifstream locked(std::filesystem::path(reinterpret_cast<const char8_t*>(target.file.Path().c_str())), std::ios::binary);
      REQUIRE(locked.is_open());
      const auto failed = ctrl.Save(target.file);
#else
      internal::TemporaryFile blocked(File(std::filesystem::temp_directory_path().u8string()), "dir");
      REQUIRE(blocked.file.CreateDirectories());
      const auto failed = ctrl.Save(blocked.file);
      CHECK(blocked.file.Delete());
#endif
      REQUIRE_FALSE(failed.Succeeded());
      CHECK(failed.Error().code == OfficeErrorCode::IoError);
      CHECK(ctrl.IsDirty());
      CHECK(ctrl.CanUndo());
      const auto unchanged = target.file.ReadBytes();
      REQUIRE(unchanged.Succeeded());
      EXPECT(unchanged.Value() == before.Value());
    }
    REQUIRE(ctrl.Save(target.file).Succeeded());
    CHECK_FALSE(ctrl.IsDirty());
    const auto reopened = OfficeDocument::Open(target.file);
    REQUIRE(reopened.Succeeded());
    CHECK(reopened->Stats() == ctrl.Stats());
  }
}

TEST_CASE("New clipboard text cannot inherit stale formatting across document types", "[scenario][C06-06][C06-07]") {
  auto source = OfficeDocument::CreateWord("First");
  REQUIRE(source.AppendParagraph("Second"));
  auto& link = source.AsWord()->blocks.front().paragraph.runs.front();
  link.hyperlink = "https://example.org/";
  OfficeController word(std::move(source));
  word.Word().SetRangeSelection({0, 0}, {1, 6});
  const auto text = word.CopySelectionText();
  REQUIRE(text == "First\nSecond");
  REQUIRE(word.HasRichClipboard());
  word.Word().SetSelection(1, 0, 6);
  REQUIRE(word.PasteRichAtSelection("external"));
  const auto& paragraph = word.Document()->AsWord()->blocks.at(1).paragraph;
  CHECK(paragraph.PlainText() == "external");
  REQUIRE_FALSE(paragraph.runs.empty());
  CHECK_FALSE(paragraph.runs.front().bold);
  CHECK(paragraph.runs.front().hyperlink.empty());

  OfficeController workbook(OfficeDocument::CreateWorkbook());
  const auto grid = workbook.Spreadsheet();
  REQUIRE(grid.SetActiveCellRichRuns({{.text = "Old", .italic = true}}));
  REQUIRE(workbook.CopySelectionText() == "Old");
  grid.SelectCell(1, 2);
  REQUIRE(workbook.PasteRichAtSelection(text));
  const auto& sheet = workbook.Document()->AsWorkbook()->sheets.front();
  REQUIRE(sheet.CellAt(1, 2));
  REQUIRE(sheet.CellAt(2, 2));
  CHECK(sheet.CellAt(1, 2)->raw_value == "First");
  CHECK(sheet.CellAt(2, 2)->raw_value == "Second");
  CHECK(sheet.CellAt(1, 2)->rich_runs.empty());
  grid.SelectRange({{1, 2}, {2, 2}});
  const auto cells = workbook.CopySelectionText();
  CHECK(cells == text);

  OfficeController deck(OfficeDocument::CreatePresentation());
  REQUIRE(deck.Presentation().AddSlide("Title", "Previous"));
  REQUIRE(deck.PasteRichAtSelection(cells));
  const auto& body = deck.Document()->AsPresentation()->slides.back().elements.at(1).paragraphs;
  REQUIRE(body.size() == 2);
  CHECK(body[0].PlainText() == "First");
  CHECK(body[1].PlainText() == "Second");
  REQUIRE(deck.Undo());
  CHECK(deck.Document()->AsPresentation()->slides.back().elements.at(1).paragraphs.front().PlainText() == "Previous");
}

} // namespace
