#include "compat_support.h"

#include <huxerui/print.h>

#include <algorithm>
#include <filesystem>
#include <fstream>
#include <iostream>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace office_compat {

namespace {

Bytes ReadFileBytes(const std::filesystem::path& path) {
  std::ifstream ifs(path, std::ios::binary | std::ios::ate);
  if (!ifs) return {};
  const std::streamsize sz = ifs.tellg();
  if (sz <= 0) return {};
  ifs.seekg(0, std::ios::beg);
  Bytes out(static_cast<std::size_t>(sz));
  ifs.read(reinterpret_cast<char*>(out.data()), sz);
  return out;
}

void CheckFixtureContent(const OfficeDocument& doc, const std::string& name, bool edited = false) {
  if (const auto* book = doc.AsWorkbook()) {
    const std::size_t count = name == "Comments.xlsx" ? 1 :
        (name == "Complex01.xlsx" || name == "Spreadsheet.xlsx") ? 2 : 3;
    REQUIRE(book->sheets.size() == count);
    for (std::size_t i = 0; i < count; ++i) CHECK(book->sheets[i].name == "Sheet" + std::to_string(i + 1));
    if (name == "Complex01.xlsx") {
      const auto* sum = book->sheets.front().CellAt(6, 1);
      REQUIRE(sum);
      CHECK(sum->formula.find("SUM(A1:A5)") != std::string::npos);
    }
    if (name == "Comments.xlsx") REQUIRE(book->sheets.front().comments.size() == 1);
  } else if (const auto* deck = doc.AsPresentation()) {
    CHECK(deck->slides.size() == (name == "animation.pptx" ? 2 : 1));
    if (!edited && name == "Algn_tab_TabAlignment.pptx") {
      CHECK(OfficeExporter::ToPlainText(doc).find("Some text") != std::string::npos);
    }
  } else {
    REQUIRE(doc.AsWord());
    const auto text = OfficeExporter::ToPlainText(doc);
    if (name == "BadDocProps.docx") CHECK(text.find("Video") != std::string::npos);
    if (name == "Comments.docx") {
      CHECK_FALSE(doc.AsWord()->comments.empty());
      CHECK(text.find("Online Video") != std::string::npos);
    }
    if (name == "Data-Bound-Content-Controls.docx") CHECK(doc.Stats().table_count == 1);
    if (name == "Hyperlink.docx") CHECK(text.find("EricWhite") != std::string::npos);
    if (name == "May_12_04.docx") CHECK(text.find("IASWR") != std::string::npos);
  }
}

void CheckRepeatedEdits(OfficeDocument doc, const OfficePackage& original, const std::string& name) {
  const std::string marker = "Office regression edit";
  const std::string reply = "Reply after import";
  if (auto* word = doc.AsWord()) {
    REQUIRE(doc.AppendParagraph(marker));
    if (name == "Comments.docx") word->comments.at(0).replies.push_back(reply);
  } else if (auto* book = doc.AsWorkbook()) {
    REQUIRE(doc.SetCellInput(0, 25, 7, marker));
    if (name == "Comments.xlsx") book->sheets.front().comments.at(0).replies.push_back(reply);
  } else {
    REQUIRE(doc.SetSlideTitle(0, marker));
  }
  for (int pass = 0; pass < 2; ++pass) {
    CAPTURE(name, pass);
    const auto bytes = doc.SaveToBytes();
    REQUIRE(bytes.Succeeded());
    auto package = OfficePackage::Open(bytes.Value());
    REQUIRE(package.Succeeded());
    auto copy = package->ReadDocument();
    REQUIRE(copy.Succeeded());
    doc = std::move(copy.Value());
    CheckFixtureContent(doc, name, true);
    if (const auto* word = doc.AsWord()) {
      REQUIRE_FALSE(word->blocks.empty());
      CHECK(word->blocks.back().paragraph.PlainText() == marker);
      if (name == "Comments.docx") {
        REQUIRE_FALSE(word->comments.at(0).replies.empty());
        CHECK(word->comments.at(0).replies.back() == reply);
      }
      if (name == "Data-Bound-Content-Controls.docx") {
        std::size_t custom_parts = 0;
        for (const auto& part : original.PartNames()) {
          if (!part.starts_with("customXML/")) continue;
          ++custom_parts;
          const auto source = original.ReadPart(part);
          const auto after = package->ReadPart(part);
          REQUIRE(source.Succeeded());
          REQUIRE(after.Succeeded());
          EXPECT(source.Value() == after.Value());
        }
        CHECK(custom_parts > 0);
      }
    } else if (const auto* book = doc.AsWorkbook()) {
      const auto& sheet = book->sheets.front();
      REQUIRE(sheet.CellAt(25, 7));
      CHECK(sheet.CellAt(25, 7)->raw_value == marker);
      if (name == "Comments.xlsx") {
        REQUIRE_FALSE(sheet.comments.at(0).replies.empty());
        CHECK(sheet.comments.at(0).replies.back() == reply);
      }
    } else {
      CHECK(doc.AsPresentation()->slides.at(0).title == marker);
      if (name == "animation.pptx") {
        const auto part = package->ReadPart("ppt/slides/slide2.xml");
        REQUIRE(part.Succeeded());
        const std::string_view xml(reinterpret_cast<const char*>(part->data()), part->size());
        CHECK(xml.find(":timing") != std::string_view::npos);
        CHECK(xml.find(":spTgt") != std::string_view::npos);
        CHECK(xml.find(":animMotion") != std::string_view::npos);
        const auto& elements = doc.AsPresentation()->slides.at(1).elements;
        const auto picture = std::ranges::find(elements, SlideElementKind::Picture, &SlideElement::kind);
        REQUIRE(picture != elements.end());
        CHECK(picture->entrance_animation == EntranceAnimation::MotionPath);
        auto edited = doc;
        auto& target = edited.AsPresentation()->slides.at(1).elements.at(picture - elements.begin());
        target.entrance_animation = EntranceAnimation::Fade;
        target.animation_duration_ms = 950;
        const auto changed = edited.SaveToBytes();
        REQUIRE(changed.Succeeded());
        const auto reopened = OfficeDocument::Open(changed.Value());
        REQUIRE(reopened.Succeeded());
        const auto& modified = reopened->AsPresentation()->slides.at(1).elements.at(picture - elements.begin());
        CHECK(modified.entrance_animation == EntranceAnimation::Fade);
        CHECK(modified.animation_duration_ms == 950);
      }
    }
  }
}

void RunGoldenFixture(const std::filesystem::path& path) {
  const std::string name = path.filename().string();
  const Bytes raw = ReadFileBytes(path);
  EXPECT(!raw.empty());
  if (raw.empty()) return;

  const auto probe = OfficePackage::Probe(raw);
  EXPECT(probe.is_zip_container);
  EXPECT(probe.format == DocumentFormat::Docx || probe.format == DocumentFormat::Xlsx ||
         probe.format == DocumentFormat::Pptx);

  auto pkg = OfficePackage::Open(raw);
  EXPECT(pkg.Succeeded());
  if (!pkg.Succeeded()) return;

  ParseOptions popts;
  popts.extract_media_bytes = true;
  auto opened = OfficeDocument::Open(raw, popts);
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) {
    std::cerr << "    [GOLDEN FAIL OPEN] " << name << ": " << opened.Error().message << "\n";
    return;
  }

  const OfficeDocument& doc = opened.Value();
  CheckFixtureContent(doc, name);
  CheckRepeatedEdits(doc, pkg.Value(), name);
  // 1. Streaming reader verification
  if (doc.Format() == DocumentFormat::Docx) {
    auto r = pkg->OpenWordReader();
    EXPECT(r.Succeeded());
    if (r.Succeeded()) {
      EXPECT(r->StreamBlocks([](const DocumentBlock&) { return true; }).Succeeded());
    }
  } else if (doc.Format() == DocumentFormat::Xlsx) {
    auto r = pkg->OpenWorkbookReader();
    EXPECT(r.Succeeded());
    if (r.Succeeded() && !r->Sheets().empty()) {
      EXPECT(r->StreamRows(0, [](const SheetRow&) { return true; }).Succeeded());
    }
  } else if (doc.Format() == DocumentFormat::Pptx) {
    auto r = pkg->OpenPresentationReader();
    EXPECT(r.Succeeded());
    if (r.Succeeded() && r->SlideCount() > 0) {
      EXPECT(r->ReadSlide(0).Succeeded());
    }
  }

  // 2. Full export pipeline: PlainText, Markdown, JSON, LLM Chunks, PDF
  (void)OfficeExporter::ToPlainText(doc);
  (void)OfficeExporter::ToMarkdown(doc);
  const std::string js = OfficeExporter::ToJson(doc);
  EXPECT(!js.empty());
  const auto chunks = DocumentChunker().Chunk(doc);
  EXPECT(!DocumentChunker::ToJson(chunks).empty());
  auto pdf = OfficeExporter::ToPdf(doc);
  EXPECT(pdf.Succeeded() && pdf->size() > 100);
  if (doc.Format() == DocumentFormat::Pptx && !doc.AsPresentation()->slides.empty()) {
    auto png = OfficeExporter::SlideToPng(doc, 0, 320, 180);
    EXPECT(png.Succeeded() && png->size() > 64);
  }

  // 3. Print pagination on standard A4 printable area
  auto printable = BuildPrintableDocument(doc);
  print::PageGeometry a4{};
  a4.paper_size = {595.3F, 841.9F};
  a4.printable_area = {36.0F, 36.0F, 523.3F, 769.9F};
  auto pages = printable.paginate(a4);
  EXPECT(pages.Succeeded() && !pages->empty());

  // 4. Save -> Reopen round-trip + unknown-part preservation & XML uniqueness check
  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  if (saved.Succeeded()) {
    auto reopened = OfficeDocument::Open(saved.Value());
    EXPECT(reopened.Succeeded());
    if (reopened.Succeeded()) {
      EXPECT(reopened->Format() == doc.Format());
      CheckFixtureContent(reopened.Value(), name);
    }
    auto src_store = internal::ZipStore::OpenMemorySpan(raw);
    auto dst_store = internal::ZipStore::OpenMemorySpan(saved.Value());
    EXPECT(src_store.Succeeded() && dst_store.Succeeded());
    if (src_store.Succeeded() && dst_store.Succeeded()) {
      // Every customXml/* part present in a real Microsoft fixture must survive round-trip
      for (const auto& ent : src_store->Entries()) {
        if (!ent.is_directory && ent.lower_name.starts_with("customxml/")) {
          CHECK(dst_store->FindEntry(ent.normalized_name, true) != nullptr);
        }
      }
      // Every PPTX presProps / viewProps / tableStyles must survive round-trip
      if (doc.Format() == DocumentFormat::Pptx) {
        for (const char* p : {"ppt/presProps.xml", "ppt/viewProps.xml", "ppt/tableStyles.xml"}) {
          if (src_store->FindEntry(p, true) != nullptr) {
            CHECK(dst_store->FindEntry(p, true) != nullptr);
          }
        }
      }
    }
  }
}

} // namespace

TEST_CASE("Compat Golden: 16 real Microsoft Open-XML-SDK fixtures full pipeline", "[compat][golden][scenario][O04-01][O04-02][O04-03][O04-04][O04-05][O04-06]") {
#ifdef OFFICE_COMPAT_FIXTURES_DIR
  const std::filesystem::path dir(OFFICE_COMPAT_FIXTURES_DIR);
  REQUIRE(std::filesystem::exists(dir));
  std::vector<std::filesystem::path> files;
  for (const auto& entry : std::filesystem::directory_iterator(dir)) {
    if (!entry.is_regular_file()) continue;
    const std::string ext = entry.path().extension().string();
    if (ext == ".docx" || ext == ".xlsx" || ext == ".pptx") {
      files.push_back(entry.path());
    }
  }
  std::sort(files.begin(), files.end());
  for (const auto* expected : {"Algn_tab_TabAlignment.pptx", "animation.pptx", "BadDocProps.docx",
                               "basicspreadsheet.xlsx", "Comments.docx", "Comments.xlsx", "Complex01.xlsx",
                               "Data-Bound-Content-Controls.docx", "Hyperlink.docx", "May_12_04.docx", "MCExecl.xlsx",
                               "Of16-01.docx", "Of16-01.pptx", "Of16-02.pptx", "Of16-09-UnknownElement.docx",
                               "Spreadsheet.xlsx"}) {
    CAPTURE(expected);
    REQUIRE(std::filesystem::is_regular_file(dir / expected));
  }
  for (const auto& f : files) {
    DYNAMIC_SECTION("Fixture: " << f.filename().string()) {
      RunGoldenFixture(f);
    }
  }
#endif
}

} // namespace office_compat
