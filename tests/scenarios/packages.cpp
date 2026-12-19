#include "../test_support.h"
#include "core/temporary_file.h"

#include <filesystem>

using namespace huxerui;
using namespace huxerui::office;

namespace {

OfficePackage PackageOf(const OfficeDocument& doc) {
  auto bytes = doc.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto package = OfficePackage::Open(std::move(bytes.Value()));
  REQUIRE(package.Succeeded());
  return std::move(package.Value());
}

TEST_CASE("A cell limit cannot silently turn a preview into a replacement file", "[scenario][package][C02-05]") {
  for (bool word : {true, false}) {
    CAPTURE(word);
    OfficeController ctrl(word ? OfficeDocument::CreateWord("Table") : OfficeDocument::CreateWorkbook("Sheet"));
    if (word) {
      REQUIRE(ctrl.Word().InsertTable(2, 2).has_value());
    } else {
      for (int i = 0; i < 4; ++i) REQUIRE(ctrl.Spreadsheet().EditCell(1 + i / 2, 1 + i % 2, std::to_string(i)));
    }
    internal::TemporaryFile target(File(std::filesystem::temp_directory_path().u8string()), word ? "docx" : "xlsx");
    REQUIRE(ctrl.Save(target.file).Succeeded());
    auto package = OfficePackage::Open(target.file);
    REQUIRE(package.Succeeded());

    for (std::size_t limit : {0, 1, 2, 3}) {
      CAPTURE(limit);
      const auto preview = package->ReadDocument({.max_cells = limit});
      REQUIRE(preview.Succeeded());
      if (!word) {
        const auto& sheet = preview->AsWorkbook()->sheets.at(0);
        std::size_t cells = 0;
        for (const auto& row : sheet.rows) cells += row.cells.size();
        CHECK(cells == limit);
      }
      OfficeController editing(preview.Value());
      const auto replacement = editing.Save(target.file);
      REQUIRE_FALSE(replacement.Succeeded());
      CHECK(replacement.Error().code == OfficeErrorCode::LimitExceeded);
    }
    const auto complete = package->ReadDocument({.max_cells = 4});
    REQUIRE(complete.Succeeded());
    REQUIRE(complete->SaveToBytes().Succeeded());
    auto original = OfficeDocument::Open(target.file);
    REQUIRE(original.Succeeded());
    if (word) {
      CHECK(original->AsWord()->blocks.back().table.rows.size() == 2);
    } else {
      CHECK(original->AsWorkbook()->sheets.at(0).CellAt(2, 2) != nullptr);
    }
  }
}

TEST_CASE("Package entry and random access limits are inclusive", "[scenario][package][C02-03][C02-04]") {
  OfficeController controller(OfficeDocument::CreateWorkbook("Data"));
  for (int i = 1; i <= 200; ++i) REQUIRE(controller.Spreadsheet().EditCell(i, 1, "sample"));
  const auto bytes = controller.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto package = OfficePackage::Open(bytes.Value());
  REQUIRE(package.Succeeded());
  const auto count = package->PartNames().size();
  REQUIRE(count > 1);
  CHECK(OfficePackage::Open(bytes.Value(), {.max_entries = count}).Succeeded());
  const auto rejected = OfficePackage::Open(bytes.Value(), {.max_entries = count - 1});
  REQUIRE_FALSE(rejected.Succeeded());
  CHECK(rejected.Error().code == OfficeErrorCode::LimitExceeded);
  const auto limited = OfficePackage::Open(bytes.Value(), {.max_part_bytes = 8192});
  REQUIRE(limited.Succeeded());
  const auto part = limited->ReadPart("xl/worksheets/sheet1.xml");
  REQUIRE_FALSE(part.Succeeded());
  CHECK(part.Error().code == OfficeErrorCode::LimitExceeded);
  const auto reader = limited->OpenWorkbookReader();
  REQUIRE(reader.Succeeded());
  std::size_t rows = 0;
  REQUIRE(reader->StreamRows(0, [&](const SheetRow& row) {
    ++rows;
    CHECK(row.cells.at(0).raw_value == "sample");
    return true;
  }).Succeeded());
  CHECK(rows == 200);
}

TEST_CASE("Sparse windows and stopped streams retain their own absolute row positions", "[scenario][package][C03-01][C03-02][C03-04][C03-06]") {
  auto reader = [] {
    OfficeController ctrl(OfficeDocument::CreateWorkbook("Sparse"));
    for (int row : {2, 20, 80}) REQUIRE(ctrl.Spreadsheet().EditCell(row, 3, std::to_string(row)));
    REQUIRE(ctrl.Spreadsheet().AddSheet("Other").has_value());
    ctrl.Spreadsheet().SetActiveSheet(1);
    REQUIRE(ctrl.Spreadsheet().EditCell(4, 1, "Other"));
    auto doc = *ctrl.Document();
    doc.AsWorkbook()->sheets.at(0).rows.at(1).hidden = true;
    return PackageOf(doc).OpenWorkbookReader();
  }();
  REQUIRE(reader.Succeeded());
  for (unsigned count : {0, 2}) {
    auto slice = reader->ReadSheet(0, {.start_row = 3, .max_rows = count});
    REQUIRE(slice.Succeeded());
    REQUIRE(slice->rows.size() == 2);
    CHECK(slice->rows.front().row_index == 20);
    CHECK(slice->rows.back().row_index == 80);
  }
  auto visible = reader->ReadSheet(0, {.start_row = 3, .max_rows = 1, .include_hidden_rows = false});
  REQUIRE(visible.Succeeded());
  REQUIRE(visible->rows.size() == 1);
  CHECK(visible->rows.front().row_index == 80);

  std::vector<unsigned> seen;
  for (unsigned sheet : {0, 1, 0}) {
    REQUIRE(reader->StreamRows(sheet, [&](const SheetRow& row) {
      seen.push_back(row.row_index);
      CHECK(row.cells.at(0).col == (sheet ? 1 : 3));
      return false;
    }).Succeeded());
  }
  CHECK(seen == std::vector<unsigned>{2, 4, 2});
}

TEST_CASE("Stopping at a Word table leaves the next enumeration intact", "[scenario][package][C03-03][C03-06]") {
  OfficeController editor(OfficeDocument::CreateWord("Before"));
  REQUIRE(editor.Word().InsertTable(2, 2).has_value());
  REQUIRE(editor.Word().InsertTable(1, 3).has_value());
  auto reader = PackageOf(*editor.Document()).OpenWordReader();
  REQUIRE(reader.Succeeded());
  for (int stop : {1, 2}) {
    int tables = 0;
    REQUIRE(reader->StreamBlocks([&](const DocumentBlock& block) {
      if (block.kind == BlockKind::Table) ++tables;
      return tables < stop;
    }).Succeeded());
    CHECK(tables == stop);
  }
}

TEST_CASE("Random slide reads and streaming sessions do not inherit navigation state", "[scenario][package][C03-05][C03-06][C03-08]") {
  auto deck = OfficeDocument::CreatePresentation("First");
  REQUIRE(deck.AddSlide("Last").has_value());
  const auto reader = PackageOf(deck).OpenPresentationReader();
  REQUIRE(reader.Succeeded());
  REQUIRE(reader->SlideCount() == 2);
  const auto full = PackageOf(deck).ReadDocument();
  REQUIRE(full.Succeeded());
  for (int i : {1, 0, 1}) {
    const auto slide = reader->ReadSlide(i);
    REQUIRE(slide.Succeeded());
    CHECK(slide->index == i + 1);
    CHECK(slide->slide_id == deck.AsPresentation()->slides.at(i).slide_id);
    CHECK(slide->elements.size() == full->AsPresentation()->slides.at(i).elements.size());
  }
  CHECK_FALSE(reader->ReadSlide(2).Succeeded());
  OfficeController session;
  REQUIRE(session.LoadStreamingPackage(std::make_shared<OfficePackage>(PackageOf(deck))).Succeeded());
  CHECK(session.IsStreamingMode());
  session.Load(OfficeDocument::CreateWorkbook("Sheet"));
  CHECK_FALSE(session.IsStreamingMode());
  REQUIRE(session.Spreadsheet().EditCell(1, 1, "fresh"));
  CHECK(session.UndoCount() == 1);
}

TEST_CASE("Compression and default producer are independent across formats and Unicode filenames", "[scenario][package][C04-05][C04-06][C04-08]") {
  for (auto doc : {OfficeDocument::CreateWord("合同"), OfficeDocument::CreateWorkbook("账单"),
                   OfficeDocument::CreatePresentation("日程")}) {
    for (bool existing : {true, false}) {
      doc.Metadata().application = existing ? "Original Editor" : "";
      for (bool compress : {false, true}) {
        for (bool defaults : {false, true}) {
          CAPTURE(doc.Format(), existing, compress, defaults);
          internal::TemporaryFile destination(File(std::filesystem::temp_directory_path().u8string()), "资料 v1.📁.ooxml");
          REQUIRE(doc.Save(destination.file, {.compress = compress, .set_default_producer = defaults}).Succeeded());
          const auto reopened = OfficeDocument::Open(destination.file);
          REQUIRE(reopened.Succeeded());
          CHECK(reopened->Format() == doc.Format());
          CHECK(reopened->Metadata().title == doc.Metadata().title);
          CHECK(reopened->Metadata().application == (existing ? "Original Editor" : defaults ? "HuxerUI Lib-Office" : ""));
        }
      }
    }
  }
}

} // namespace
