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
  // 1. Streaming reader verification
  if (doc.Format() == DocumentFormat::Docx) {
    auto r = pkg.Value().OpenWordReader();
    EXPECT(r.Succeeded());
    if (r.Succeeded()) {
      EXPECT(r.Value().StreamBlocks([](const DocumentBlock&) { return true; }).Succeeded());
    }
  } else if (doc.Format() == DocumentFormat::Xlsx) {
    auto r = pkg.Value().OpenWorkbookReader();
    EXPECT(r.Succeeded());
    if (r.Succeeded() && !r.Value().Sheets().empty()) {
      EXPECT(r.Value().StreamRows(0, [](const SheetRow&) { return true; }).Succeeded());
    }
  } else if (doc.Format() == DocumentFormat::Pptx) {
    auto r = pkg.Value().OpenPresentationReader();
    EXPECT(r.Succeeded());
    if (r.Succeeded() && r.Value().SlideCount() > 0) {
      EXPECT(r.Value().ReadSlide(0).Succeeded());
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
  EXPECT(pdf.Succeeded() && pdf.Value().size() > 100);
  if (doc.Format() == DocumentFormat::Pptx && !doc.AsPresentation()->slides.empty()) {
    auto png = OfficeExporter::SlideToPng(doc, 0, 320, 180);
    EXPECT(png.Succeeded() && png.Value().size() > 64);
  }

  // 3. Print pagination on standard A4 printable area
  auto printable = BuildPrintableDocument(doc);
  print::PageGeometry a4{};
  a4.paper_size = {595.3F, 841.9F};
  a4.printable_area = {36.0F, 36.0F, 523.3F, 769.9F};
  auto pages = printable.paginate(a4);
  EXPECT(pages.Succeeded() && !pages.Value().empty());

  // 4. Save -> Reopen round-trip + unknown-part preservation & XML uniqueness check
  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  if (saved.Succeeded()) {
    auto reopened = OfficeDocument::Open(saved.Value());
    EXPECT(reopened.Succeeded());
    if (reopened.Succeeded()) {
      EXPECT(reopened.Value().Format() == doc.Format());
    }
    auto src_store = internal::ZipStore::OpenMemorySpan(raw);
    auto dst_store = internal::ZipStore::OpenMemorySpan(saved.Value());
    EXPECT(src_store.Succeeded() && dst_store.Succeeded());
    if (src_store.Succeeded() && dst_store.Succeeded()) {
      // Every customXml/* part present in a real Microsoft fixture must survive round-trip
      for (const auto& ent : src_store.Value().Entries()) {
        if (!ent.is_directory && ent.lower_name.starts_with("customxml/")) {
          CHECK(dst_store.Value().FindEntry(ent.normalized_name, true) != nullptr);
        }
      }
      // Every PPTX presProps / viewProps / tableStyles must survive round-trip
      if (doc.Format() == DocumentFormat::Pptx) {
        for (const char* p : {"ppt/presProps.xml", "ppt/viewProps.xml", "ppt/tableStyles.xml"}) {
          if (src_store.Value().FindEntry(p, true) != nullptr) {
            CHECK(dst_store.Value().FindEntry(p, true) != nullptr);
          }
        }
      }
    }
  }
}

} // namespace

TEST_CASE("Compat Golden: 16 real Microsoft Open-XML-SDK fixtures full pipeline", "[compat][golden]") {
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
  REQUIRE(files.size() >= 15);
  for (const auto& f : files) {
    DYNAMIC_SECTION("Fixture: " << f.filename().string()) {
      RunGoldenFixture(f);
    }
  }
#endif
}

} // namespace office_compat
