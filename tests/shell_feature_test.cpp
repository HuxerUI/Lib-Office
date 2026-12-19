#include "test_support.h"
#include "../examples/clear_office/src/document_files.h"
#include "internal/paint.h"
#include "internal/video.h"
#include "internal/view_chrome.h"
#include "internal/zip.h"

#include <chrono>
#include <cmath>
#include <cstring>
#include <filesystem>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

void TestPaintConversions() {
  const auto fallback = Color::White();
  EXPECT(internal::ParseHexColor("#aB01fF", fallback) == Color::Rgb(171, 1, 255));
  EXPECT(internal::ParseHexColor("ab01ff", fallback) == Color::Rgb(171, 1, 255));
  EXPECT(internal::ParseHexColor("ab01fg", fallback) == fallback);
  EXPECT(internal::ParseHexColor("#abc", fallback) == fallback);
  EXPECT(internal::ToTextAlign(ParagraphAlign::Center) == TextAlign::Center);
  EXPECT(internal::ToTextAlign(ParagraphAlign::Right) == TextAlign::Trailing);
  EXPECT(internal::ToTextAlign(ParagraphAlign::Justify) == TextAlign::Leading);
}

void TestVideoRoundTrip() {
  using internal::VideoAccess;
  EXPECT(VideoAccess::MimeForFilename("clip.part.MoV") == "video/quicktime");
  EXPECT(VideoAccess::MimeForFilename("clip").empty());
  EXPECT(VideoAccess::MimeForFilename("clip.mp4.bak").empty());
  EXPECT(VideoAccess::Extension("video/avi") == ".avi");
  for (auto ext : {".mp4", ".mov", ".webm", ".mkv", ".avi", ".wmv", ".m4v", ".mpeg", ".ogv", ".3gp"}) {
    EXPECT(VideoAccess::Extension(VideoAccess::MimeForFilename(ext)) == ext);
  }

  const Bytes payload{std::byte{0x1A}, std::byte{0x45}, std::byte{0xDF}, std::byte{0xA3}};
  const OfficeVideo embedded{.media_id = "movie", .title = "Demo", .mime_type = "video/webm",
                             .duration_text = "00:08"};
  const OfficeVideo linked{.title = "Link", .source_path = "https://example.com/demo.mp4", .duration_text = "00:09"};
  auto image_doc = OfficeDocument::CreateWord();
  image_doc.Media().push_back({.id = "movie", .content_type = "image/png", .bytes = payload});
  EXPECT(!OfficeController(std::move(image_doc)).Word().InsertVideo(embedded));
  for (bool is_word : {false, true}) {
    OfficeController session(is_word ? OfficeDocument::CreateWord() : OfficeDocument::CreatePresentation());
    auto insert = [&](OfficeVideo video, Bytes bytes) {
      if (is_word) return session.Word().InsertVideo(std::move(video), std::move(bytes)).has_value();
      return session.Presentation().AddVideo(std::move(video), std::move(bytes));
    };
    EXPECT(!insert(embedded, {}));
    EXPECT(!insert(linked, payload));
    EXPECT(!insert(OfficeVideo{.mime_type = "image/png"}, payload));
    EXPECT(insert(OfficeVideo{.title = "Clip", .mime_type = "video/webm"}, payload));
    EXPECT(session.Document()->Media().size() == 1);
    if (session.Document()->Media().empty()) return;
    const auto id = session.Document()->Media().front().id;
    EXPECT(insert(OfficeVideo{.media_id = id, .title = "Clip again"}, {}));
    EXPECT(session.Document()->Media().size() == 1);
    EXPECT(session.Undo() && session.Undo() && session.Document()->Media().empty());
    EXPECT(session.Redo() && session.Document()->Media().size() == 1);
    EXPECT(session.SaveToBytes().Succeeded());
  }
  auto word = OfficeDocument::CreateWord();
  auto deck = OfficeDocument::CreatePresentation();
  for (const auto& video : {embedded, linked, embedded}) {
    word.AsWord()->blocks.push_back({.kind = BlockKind::Video, .video = video});
    deck.AsPresentation()->slides.front().elements.push_back({.kind = SlideElementKind::Video, .video = video});
  }
  for (auto* source : {&word, &deck}) {
    EXPECT(!source->SaveToBytes().Succeeded());
    source->Media().push_back({.id = "movie", .filename = "input.invalid", .bytes = payload});
    auto saved = source->SaveToBytes();
    EXPECT(saved.Succeeded());
    if (!saved.Succeeded()) return;
    for (bool extract : {false, true}) {
      auto opened = OfficeDocument::Open(saved.Value(), {.extract_media_bytes = extract});
      EXPECT(opened.Succeeded());
      if (!opened.Succeeded()) return;
      auto& doc = opened.Value();
      EXPECT(doc.Media().size() == 1);
      if (doc.Media().size() != 1) return;
      const auto& asset = doc.Media().front();
      EXPECT(asset.bytes.empty() != extract);
      EXPECT(asset.content_type == "video/webm" && asset.filename.ends_with(".webm"));
      if (extract) EXPECT(asset.bytes == payload);
      std::vector<OfficeVideo> videos;
      if (auto* w = doc.AsWord()) {
        for (auto& block : w->blocks) {
          if (block.kind == BlockKind::Video) videos.push_back(block.video);
        }
      } else {
        for (auto& el : doc.AsPresentation()->slides.front().elements) {
          if (el.kind == SlideElementKind::Video && el.video) videos.push_back(*el.video);
        }
      }
      EXPECT(videos.size() == 3);
      if (videos.size() != 3) return;
      EXPECT(videos[0].media_id == asset.id && videos[2].media_id == asset.id);
      EXPECT(videos[0].title == "Demo" && videos[0].duration_text == "00:08");
      EXPECT(videos[0].mime_type == "video/webm" && videos[0].source_path.empty());
      EXPECT(videos[1].source_path == linked.source_path && videos[1].media_id.empty());
      auto prepared = internal::VideoAccess::PlaybackFile(doc, videos[0], File("."));
      EXPECT(prepared.Succeeded());
      if (!prepared.Succeeded()) return;
      const File temp = *prepared.Value();
      EXPECT(temp.Path().ends_with(".webm"));
      auto data = temp.ReadBytes();
      EXPECT(data.Succeeded() && data.Value() == payload);
      prepared->reset();
      EXPECT(!temp.Exists());
      saved = doc.SaveToBytes();
      EXPECT(saved.Succeeded());
      if (!saved.Succeeded()) return;
    }
  }
}

void TestThemesPageModesRecentsBackstageAndTemplates() {
  OfficeDocument doc = OfficeDocument::CreateWord("Shell Test");
  OfficeController c(doc);

  // 1. Theme modes & palette contrast
  EXPECT(c.ThemeMode() == OfficeThemeMode::Light);
  c.SetThemeMode(OfficeThemeMode::Dark);
  EXPECT(c.ThemeMode() == OfficeThemeMode::Dark);
  const auto dark_pal = internal::PaletteFor(DocumentFormat::Docx, OfficeThemeMode::Dark);
  const auto light_pal = internal::PaletteFor(DocumentFormat::Docx, OfficeThemeMode::Light);
  const auto eye_pal = internal::PaletteFor(DocumentFormat::Docx, OfficeThemeMode::EyeCare);
  EXPECT(dark_pal.surface.red < 0.25F && dark_pal.ink.red > 0.80F);
  EXPECT(light_pal.surface.red > 0.95F && light_pal.ink.red < 0.25F);
  EXPECT(eye_pal.desk_bg.green > eye_pal.desk_bg.red);
  c.SetThemeMode(OfficeThemeMode::EyeCare);
  EXPECT(c.ThemeMode() == OfficeThemeMode::EyeCare);

  // 2. Word PageView modes (SinglePage, FitWidth, DualPage) & continuous Zoom clamping
  EXPECT(c.Word().PageView() == WordPageViewMode::SinglePage);
  c.Word().SetPageView(WordPageViewMode::FitWidth);
  EXPECT(c.Word().PageView() == WordPageViewMode::FitWidth);
  c.Word().SetPageView(WordPageViewMode::DualPage);
  EXPECT(c.Word().PageView() == WordPageViewMode::DualPage);

  c.SetZoom(0.1F);
  EXPECT(std::fabs(c.Zoom() - 0.5F) < 1e-4F);
  c.SetZoom(9.0F);
  EXPECT(std::fabs(c.Zoom() - 3.0F) < 1e-4F);
  c.ResetZoom();
  EXPECT(std::fabs(c.Zoom() - 1.0F) < 1e-4F);

  // 3. Backstage toggle & Recent Documents deduplication / cap
  EXPECT(!c.BackstageOpen());
  c.SetBackstageOpen(true);
  EXPECT(c.BackstageOpen());
  c.RecordRecentDocument("Spec.docx", "/docs/spec.docx", DocumentFormat::Docx);
  c.RecordRecentDocument("Budget.xlsx", "/docs/budget.xlsx", DocumentFormat::Xlsx);
  c.RecordRecentDocument("Spec Updated", "/docs/spec.docx", DocumentFormat::Docx);
  const auto recents = c.RecentDocuments();
  EXPECT(recents.size() == 2);
  EXPECT(recents[0].path == "/docs/spec.docx" && recents[0].title == "Spec Updated");
  EXPECT(recents[1].path == "/docs/budget.xlsx");
  for (int i = 0; i < 15; ++i) {
    c.RecordRecentDocument("Doc " + std::to_string(i), "/tmp/" + std::to_string(i), DocumentFormat::Docx);
  }
  EXPECT(c.RecentDocuments().size() == 12);
  c.ClearRecentDocuments();
  EXPECT(c.RecentDocuments().empty());
  c.SetBackstageOpen(false);
  EXPECT(!c.BackstageOpen());

  // 4. Built-in Backstage starter templates + OOXML round-trip for every format
  for (DocumentTemplate tid : {DocumentTemplate::BlankWord, DocumentTemplate::BusinessReport, DocumentTemplate::BudgetSheet, DocumentTemplate::PitchDeck}) {
    OfficeDocument tdoc = OfficeController::CreateDocumentFromTemplate(tid);
    auto bytes = tdoc.SaveToBytes();
    EXPECT(bytes.Succeeded());
    auto opened = OfficeDocument::Open(bytes.Value());
    EXPECT(opened.Succeeded());
    EXPECT(opened->Format() == tdoc.Format());
    if (tid == DocumentTemplate::BudgetSheet) {
      const auto* wb = opened->AsWorkbook();
      EXPECT(wb != nullptr && !wb->sheets.empty());
      const auto* tot = wb->sheets[0].CellAt(5, 2);
      EXPECT(tot != nullptr && tot->numeric_value.has_value() && std::fabs(*tot->numeric_value - 340000.0) < 0.01);
    } else if (tid == DocumentTemplate::PitchDeck) {
      const auto* pr = opened->AsPresentation();
      EXPECT(pr != nullptr && pr->slides.size() == 4);
      EXPECT(pr->master.logo_text == "HUXERUI");
    } else if (tid == DocumentTemplate::BusinessReport) {
      const auto* w = opened->AsWord();
      EXPECT(w != nullptr && w->blocks.size() >= 5);
      EXPECT(w->header_text == "Quarterly Business Report");
    }
  }
  // 5. Video insertion in Word & PPT + Markdown export for Lib-Markdown rendering
  {
    OfficeDocument wdoc = OfficeController::CreateDocumentFromTemplate(DocumentTemplate::BusinessReport);
    OfficeController wc(wdoc);
    EXPECT(wc.Word().InsertVideo("Demo Clip", "https://example.com/demo.mp4", "01:20") > 0);
    const std::string md = wc.ExportMarkdown({.include_frontmatter = true});
    EXPECT(md.find("Quarterly Business Report") != std::string::npos);
    EXPECT(md.find("Demo Clip") != std::string::npos);

    OfficeDocument pdoc = OfficeController::CreateDocumentFromTemplate(DocumentTemplate::PitchDeck);
    OfficeController pc(pdoc);
    EXPECT(pc.Presentation().AddVideo("Product Walkthrough", "https://example.com/walkthrough.mp4", "02:30"));
    const auto& els = pc.Document()->AsPresentation()->slides[pc.Presentation().ActiveSlideIndex()].elements;
    EXPECT(!els.empty() && els.back().kind == SlideElementKind::Video && els.back().video.has_value());
    EXPECT(els.back().video->source_path == "https://example.com/walkthrough.mp4");
  }
  // 6. Phase 2 shell features: Ribbon collapse, Print Preview, sticky Format Painter, and typing coalescing
  {
    OfficeController ctrl(OfficeDocument::CreateWord("Coalesce"));
    auto word = ctrl.Word();
    EXPECT(!ctrl.RibbonCollapsed());
    ctrl.SetRibbonCollapsed(true);
    EXPECT(ctrl.RibbonCollapsed());
    EXPECT(!ctrl.PrintPreviewOpen());
    ctrl.SetPrintPreviewOpen(true);
    EXPECT(ctrl.PrintPreviewOpen() && !ctrl.BackstageOpen());
    ctrl.SetBackstageOpen(true);
    EXPECT(ctrl.BackstageOpen() && !ctrl.PrintPreviewOpen());
    ctrl.SetBackstageOpen(false);
    ctrl.SetFormatPainterLocked(true);
    EXPECT(ctrl.FormatPainterLocked());

    // Rapid sequential single-character typing coalesces into one undo step
    auto b = word.AddParagraph("");
    EXPECT(b.has_value());
    const std::size_t base_undo = ctrl.UndoCount();
    word.SetSelection(*b, 0, 0);
    EXPECT(word.ReplaceSelection("h"));
    EXPECT(word.ReplaceSelection("e"));
    EXPECT(word.ReplaceSelection("l"));
    EXPECT(word.ReplaceSelection("l"));
    EXPECT(word.ReplaceSelection("o"));
    EXPECT(ctrl.Document()->AsWord()->blocks[*b].paragraph.PlainText() == "hello");
    EXPECT(ctrl.UndoCount() == base_undo + 1);
    EXPECT(ctrl.Undo());
    EXPECT(ctrl.Document()->AsWord()->blocks[*b].paragraph.PlainText().empty());
  }
}

void TestAutoRecoveryDraftAndMacroPackagePreservation() {
  std::printf("Running TestAutoRecoveryDraftAndMacroPackagePreservation...\n");

  // 1. Auto-Recovery Draft snapshot lifecycle
  const std::filesystem::path draft_path =
      std::filesystem::temp_directory_path() / "huxerui_office_test_recovery_draft.docx";
  File draft_file(draft_path.string());
  (void)OfficeController::ClearRecoveryDraft(draft_file);
  EXPECT(!OfficeController::HasRecoveryDraft(draft_file));

  {
    OfficeDocument doc = OfficeDocument::CreateWord("UnsavedMemo");
    OfficeController ctrl(std::move(doc));
    EXPECT(ctrl.Word().AddParagraph("Critical unsaved paragraph").has_value());
    EXPECT(ctrl.IsDirty());
    EXPECT(ctrl.SaveRecoveryDraft(draft_file).Succeeded());
    EXPECT(ctrl.IsDirty()); // saving a recovery draft must NOT clear dirty state
    EXPECT(OfficeController::HasRecoveryDraft(draft_file));
  }
  {
    OfficeController restored;
    EXPECT(restored.RestoreRecoveryDraft(draft_file, "UnsavedMemo.docx").Succeeded());
    EXPECT(restored.HasDocument() && restored.IsDirty());
    EXPECT(restored.DisplayName() == "UnsavedMemo.docx");
    bool found_text = false;
    for (const auto& blk : restored.Document()->AsWord()->blocks) {
      if (blk.kind == BlockKind::Paragraph && blk.paragraph.PlainText() == "Critical unsaved paragraph") {
        found_text = true;
      }
    }
    EXPECT(found_text);
  }
  EXPECT(OfficeController::ClearRecoveryDraft(draft_file));
  EXPECT(!OfficeController::HasRecoveryDraft(draft_file));

  // 2. Macro-enabled package preservation (.docm / .xlsm / .pptm) across edit + re-save
  auto inject_vba = [](const OfficeDocument& base_doc, const std::string& vba_path, const std::string& payload) -> Bytes {
    auto b = base_doc.SaveToBytes();
    EXPECT(b.Succeeded());
    auto pkg = OfficePackage::Open(b.Value());
    EXPECT(pkg.Succeeded());
    std::vector<internal::ZipWriteEntry> entries;
    for (const auto& pn : pkg->PartNames()) {
      auto part = pkg->ReadPart(pn);
      EXPECT(part.Succeeded());
      entries.push_back(internal::ZipWriteEntry{pn, std::move(part.Value()), true});
    }
    std::vector<std::byte> vba_bytes(payload.size());
    std::memcpy(vba_bytes.data(), payload.data(), payload.size());
    entries.push_back(internal::ZipWriteEntry{vba_path, std::move(vba_bytes), true});
    auto zipped = internal::BuildZipArchive(entries);
    EXPECT(zipped.Succeeded());
    return std::move(zipped.Value());
  };

  auto verify_vba_preserved = [](const Bytes& saved, const std::string& vba_path,
                                 const std::string& expected_payload, const std::string& expected_ct) {
    auto pkg = OfficePackage::Open(saved);
    EXPECT(pkg.Succeeded());
    auto vba = pkg->ReadPart(vba_path);
    EXPECT(vba.Succeeded());
    const std::string got(reinterpret_cast<const char*>(vba->data()), vba->size());
    EXPECT(got == expected_payload);
    auto ct = pkg->ReadPart("[Content_Types].xml");
    EXPECT(ct.Succeeded());
    const std::string ct_str(reinterpret_cast<const char*>(ct->data()), ct->size());
    EXPECT(ct_str.find(expected_ct) != std::string::npos);
    auto reopened = OfficeDocument::Open(saved);
    EXPECT(reopened.Succeeded());
  };

  // .docm
  {
    const Bytes docm_in = inject_vba(OfficeDocument::CreateWord("MacroDoc"), "word/vbaProject.bin", "VBA_WORD_BIN_1234");
    auto opened = OfficeDocument::Open(docm_in);
    EXPECT(opened.Succeeded());
    OfficeController c(std::move(opened.Value()));
    EXPECT(c.Word().AddParagraph("Edited inside .docm").has_value());
    auto resaved = c.Document()->SaveToBytes();
    EXPECT(resaved.Succeeded());
    verify_vba_preserved(resaved.Value(), "word/vbaProject.bin", "VBA_WORD_BIN_1234",
                         "application/vnd.ms-word.document.macroEnabled.main+xml");
  }
  // .xlsm
  {
    const Bytes xlsm_in = inject_vba(OfficeDocument::CreateWorkbook("MacroBook"), "xl/vbaProject.bin", "VBA_XL_BIN_5678");
    auto opened = OfficeDocument::Open(xlsm_in);
    EXPECT(opened.Succeeded());
    OfficeController c(std::move(opened.Value()));
    EXPECT(c.Spreadsheet().EditCell(1, 1, "42"));
    auto resaved = c.Document()->SaveToBytes();
    EXPECT(resaved.Succeeded());
    verify_vba_preserved(resaved.Value(), "xl/vbaProject.bin", "VBA_XL_BIN_5678",
                         "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
  }
  // .pptm
  {
    const Bytes pptm_in = inject_vba(OfficeDocument::CreatePresentation("MacroDeck"), "ppt/vbaProject.bin", "VBA_PPT_BIN_9012");
    auto opened = OfficeDocument::Open(pptm_in);
    EXPECT(opened.Succeeded());
    OfficeController c(std::move(opened.Value()));
    EXPECT(c.Presentation().AddSlide("Macro Slide").has_value());
    auto resaved = c.Document()->SaveToBytes();
    EXPECT(resaved.Succeeded());
    verify_vba_preserved(resaved.Value(), "ppt/vbaProject.bin", "VBA_PPT_BIN_9012",
                         "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml");
  }
}

void TestRunTransactionCommitRollbackNestedAndExceptions() {
  std::printf("Running TestRunTransactionCommitRollbackNestedAndExceptions...\n");

  // 1. Unloaded session or empty callback returns false
  {
    OfficeController empty;
    EXPECT(!empty.RunTransaction([] { return true; }));
  }

  // 2. Word: multi-edit commit collapses into a single undo entry
  {
    OfficeController ctrl(OfficeDocument::CreateWord("TxDoc"));
    const std::size_t initial_blocks = ctrl.Document()->AsWord()->blocks.size();
    EXPECT(ctrl.UndoCount() == 0);
    EXPECT(!ctrl.IsDirty());

    const bool ok = ctrl.RunTransaction([&] {
      EXPECT(ctrl.Word().AddParagraph("Paragraph A").has_value());
      EXPECT(ctrl.Word().AddParagraph("Paragraph B").has_value());
      EXPECT(ctrl.Word().InsertTable(2, 2).has_value());
      return true;
    });
    EXPECT(ok);
    EXPECT(ctrl.IsDirty());
    EXPECT(ctrl.UndoCount() == 1);
    EXPECT(ctrl.Document()->AsWord()->blocks.size() == initial_blocks + 3);

    // Single Undo reverts the entire batch
    EXPECT(ctrl.Undo());
    EXPECT(ctrl.Document()->AsWord()->blocks.size() == initial_blocks);
    EXPECT(ctrl.UndoCount() == 0);

    // Single Redo restores the entire batch
    EXPECT(ctrl.Redo());
    EXPECT(ctrl.Document()->AsWord()->blocks.size() == initial_blocks + 3);
  }

  // 3. Explicit rollback (return false) leaves document, dirty flag, and undo stack untouched
  {
    OfficeController ctrl(OfficeDocument::CreateWorkbook("TxSheet"));
    EXPECT(!ctrl.IsDirty());
    EXPECT(ctrl.UndoCount() == 0);

    const bool ok = ctrl.RunTransaction([&] {
      EXPECT(ctrl.Spreadsheet().EditCell(1, 1, "100"));
      EXPECT(ctrl.Spreadsheet().EditCell(1, 2, "=A1*2"));
      EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 2)->DisplayText() == "200");
      return false;
    });
    EXPECT(!ok);
    EXPECT(!ctrl.IsDirty());
    EXPECT(ctrl.UndoCount() == 0);
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 1) == nullptr);
    EXPECT(ctrl.Document()->AsWorkbook()->sheets[0].CellAt(1, 2) == nullptr);
  }

  // 4. Exception rollback restores pre-transaction state and rethrows
  {
    OfficeController ctrl(OfficeDocument::CreatePresentation("TxDeck"));
    const std::size_t initial_slides = ctrl.Document()->AsPresentation()->slides.size();
    bool caught = false;
    try {
      (void)ctrl.RunTransaction([&]() -> bool {
        EXPECT(ctrl.Presentation().AddSlide("Temporary Slide").has_value());
        EXPECT(ctrl.Document()->AsPresentation()->slides.size() == initial_slides + 1);
        throw std::runtime_error("simulated failure");
      });
    } catch (const std::runtime_error&) {
      caught = true;
    }
    EXPECT(caught);
    EXPECT(!ctrl.IsDirty());
    EXPECT(ctrl.UndoCount() == 0);
    EXPECT(ctrl.Document()->AsPresentation()->slides.size() == initial_slides);
  }

  // 5. Nested transaction savepoint: inner rollback keeps outer edits intact under 1 undo step
  {
    OfficeController ctrl(OfficeDocument::CreateWord("NestedTx"));
    const std::size_t initial_blocks = ctrl.Document()->AsWord()->blocks.size();
    const bool outer_ok = ctrl.RunTransaction([&] {
      EXPECT(ctrl.Word().AddParagraph("Outer Kept 1").has_value());
      const bool inner_ok = ctrl.RunTransaction([&] {
        EXPECT(ctrl.Word().AddParagraph("Inner Rolled Back").has_value());
        return false;
      });
      EXPECT(!inner_ok);
      EXPECT(ctrl.Word().AddParagraph("Outer Kept 2").has_value());
      return true;
    });
    EXPECT(outer_ok);
    EXPECT(ctrl.UndoCount() == 1);
    const auto& blocks = ctrl.Document()->AsWord()->blocks;
    EXPECT(blocks.size() == initial_blocks + 2);
    EXPECT(blocks[initial_blocks].paragraph.PlainText() == "Outer Kept 1");
    EXPECT(blocks[initial_blocks + 1].paragraph.PlainText() == "Outer Kept 2");

    EXPECT(ctrl.Undo());
    EXPECT(ctrl.Document()->AsWord()->blocks.size() == initial_blocks);
  }
}

} // namespace

TEST_CASE("ClearOffice saves imports as native documents without overwriting their sources", "[shell][save]") {
  using namespace clear_office;
  for (const auto* input : {"data.csv", "data.TSV"}) {
    CHECK_FALSE(CanSaveInPlace(LowerExtension(input), DocumentFormat::Xlsx, true));
    CHECK(SaveName(input, DocumentFormat::Xlsx) == "data.xlsx");
  }
  for (const auto* input : {"notes.md", "notes.MARKDOWN"}) {
    CHECK_FALSE(CanSaveInPlace(LowerExtension(input), DocumentFormat::Docx, true));
    CHECK(SaveName(input, DocumentFormat::Docx) == "notes.docx");
  }
  CHECK_FALSE(CanSaveInPlace("xlsx", DocumentFormat::Docx, true));
  CHECK_FALSE(CanSaveInPlace("", DocumentFormat::Pptx, true));
  CHECK_FALSE(CanSaveInPlace("docx", DocumentFormat::Docx, false));
  CHECK_FALSE(CanSaveInPlace("docx", DocumentFormat::Docx, false, File("report.docx")));
  CHECK_FALSE(CanSaveInPlace("xlsx", DocumentFormat::Xlsx, true, File("report.csv")));
  CHECK_FALSE(CanSaveInPlace("md", DocumentFormat::Docx, true, File("report.docx")));
  CHECK(CanSaveInPlace("docx", DocumentFormat::Docx, true, File("report.DOCX")));
  CHECK(CanSaveInPlace("xlsx", DocumentFormat::Xlsx, true));
  CHECK(CanSaveInPlace("xlsm", DocumentFormat::Xlsx, true));
  CHECK(CanSaveInPlace("pptm", DocumentFormat::Pptx, true));
  CHECK(SaveName("../report.Q1.PPTM", DocumentFormat::Pptx) == "report.Q1.pptm");
  CHECK(SaveName("book", DocumentFormat::Xlsx) == "book.xlsx");
}

TEST_CASE("A rejected command inside a transaction keeps earlier edits and history", "[shell][transaction]") {
  OfficeController ctrl(OfficeDocument::CreateWord("History"));
  const auto initial = ctrl.Document()->AsWord()->blocks.size();
  REQUIRE(ctrl.Word().AddParagraph("Before").has_value());
  REQUIRE(ctrl.RunTransaction([&] {
    CHECK(ctrl.Word().AddParagraph("Inside").has_value());
    CHECK_FALSE(ctrl.Word().AcceptAllTrackedChanges());
    return true;
  }));
  CHECK(ctrl.Document()->AsWord()->blocks.size() == initial + 2);
  CHECK(ctrl.UndoCount() == 2);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWord()->blocks.size() == initial + 1);
  REQUIRE(ctrl.RunTransaction([&] {
    CHECK_FALSE(ctrl.Word().RejectAllTrackedChanges());
    return true;
  }));
  CHECK(ctrl.UndoCount() == 1);
  CHECK(ctrl.CanRedo());
  CHECK_FALSE(ctrl.RunTransaction([&] {
    ctrl.SetDocumentPassword("changed");
    ctrl.SetZoom(1.75F);
    ctrl.SetBackstageOpen(true);
    return false;
  }));
  CHECK_FALSE(ctrl.IsPasswordProtected());
  CHECK(ctrl.Zoom() == 1.0F);
  CHECK_FALSE(ctrl.BackstageOpen());
  CHECK(ctrl.CanRedo());
}

TEST_CASE("Drafts belong to individual tabs and survive failed recovery", "[shell][recovery]") {
  using namespace clear_office;
  const auto root = std::filesystem::temp_directory_path() / internal::UniqueFileId();
  const File directory(root.u8string());
  REQUIRE(directory.CreateDirectory());
  DocumentTab first, second;
  for (auto* tab : {&first, &second}) {
    tab->controller.Load(OfficeDocument::CreateWord("Draft"), "same.docx");
    tab->files->draft = NewDraft(directory, tab->controller);
    REQUIRE(tab->controller.SaveRecoveryDraft(*tab->files->draft).Succeeded());
  }
  REQUIRE(first.files->draft != second.files->draft);
  const auto legacy = directory.Child("clear_office_recovery.xlsx");
  REQUIRE(OfficeDocument::CreateWorkbook("Legacy").Save(legacy).Succeeded());
  const auto broken = directory.Child("draft-1_broken.docx");
  REQUIRE(broken.WriteString("bad input"));
  const auto unrelated = directory.Child("other.docx");
  REQUIRE(unrelated.WriteString("unrelated"));
  const auto entries = FindDrafts(directory, directory);
  REQUIRE(entries.size() == 4);
  CHECK(entries.back().file == legacy);
  CHECK(std::ranges::count(entries, "same.docx", &RecoveryDraft::name) == 2);
  OfficeController restored;
  REQUIRE_FALSE(restored.RestoreRecoveryDraft(broken).Succeeded());
  CHECK(broken.Exists());
  first.files->DiscardDraft();
  first.files->draft = NewDraft(directory, first.controller);
  first.files->DiscardDraft();
  CHECK_FALSE(first.files->draft);
  CHECK(FindDrafts(directory, std::nullopt).size() == 2);
  REQUIRE(restored.RestoreRecoveryDraft(*second.files->draft).Succeeded());
  CHECK(restored.IsDirty());
  CHECK(second.files->draft->Exists());
  second.files->DiscardDraft();
  CHECK(unrelated.Delete());
  CHECK(broken.Delete());
  CHECK(legacy.Delete());
  CHECK(std::filesystem::remove(root));
}

TEST_CASE("Protected recovery retains the password and a failed restore leaves the session intact", "[shell][recovery]") {
  const auto root = std::filesystem::temp_directory_path() / (u8"\u8349\u7a3f-" +
                    std::filesystem::path(internal::UniqueFileId()).u8string());
  REQUIRE(std::filesystem::create_directory(root));
  const File directory(root.u8string());
  const auto draft = directory.Child("draft.docx");
  OfficeController ctrl;
  internal::ControllerAccess::LoadDocument(ctrl, OfficeDocument::CreateWord("Protected"), "test.docx", "secret", false);
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.SaveRecoveryDraft(draft).Succeeded());
  CHECK(OfficeController::HasRecoveryDraft(draft));
  OfficeController restored;
  restored.Load(OfficeDocument::CreateWord("Existing"), "old.docx");
  REQUIRE_FALSE(restored.RestoreRecoveryDraft(draft).Succeeded());
  CHECK(restored.DisplayName() == "old.docx");
  CHECK_FALSE(restored.IsDirty());
  CHECK(OfficeController::HasRecoveryDraft(draft));
  restored.SetDocumentPassword("secret");
  REQUIRE(restored.RestoreRecoveryDraft(draft, "restored.docx").Succeeded());
  CHECK(restored.IsDirty());
  CHECK(restored.DocumentPassword() == "secret");
  REQUIRE(restored.SaveRecoveryDraft(draft).Succeeded());
  const auto locked = OfficeDocument::Open(draft);
  REQUIRE_FALSE(locked.Succeeded());
  CHECK(locked.Error().code == OfficeErrorCode::EncryptedDocument);
  CHECK(OfficeController::ClearRecoveryDraft(draft));
  CHECK_FALSE(OfficeController::ClearRecoveryDraft(directory));
  CHECK(std::filesystem::remove(root));
}

TEST_CASE("Undo and redo recognize the loaded and saved versions across document formats", "[shell][savepoint]") {
  for (const std::string ext : {"docx", "xlsx", "pptx"}) {
    CAPTURE(ext);
    OfficeController ctrl(ext == "docx" ? OfficeDocument::CreateWord("Title") :
                          ext == "xlsx" ? OfficeDocument::CreateWorkbook() : OfficeDocument::CreatePresentation());
    auto change = [&](std::string text) {
      if (ext == "docx") return ctrl.Word().ReplaceSelection(text);
      if (ext == "xlsx") return ctrl.Spreadsheet().EditCell(1, 1, text);
      return ctrl.Presentation().EditActiveSlideTitle(text);
    };
    REQUIRE_FALSE(ctrl.IsDirty());
    REQUIRE(change("saved"));
    CHECK(ctrl.IsDirty());
    REQUIRE(ctrl.Undo());
    CHECK_FALSE(ctrl.IsDirty());
    REQUIRE(ctrl.Redo());
    CHECK(ctrl.IsDirty());

    internal::TemporaryFile file(File(std::filesystem::temp_directory_path().u8string()), ext);
    REQUIRE(ctrl.Save(file.file).Succeeded());
    const auto opened = OfficeDocument::Open(file.file);
    REQUIRE(opened.Succeeded());
    CHECK_FALSE(opened->Search("saved").empty());
    CHECK_FALSE(ctrl.IsDirty());
    REQUIRE(change("later"));
    REQUIRE(ctrl.Undo());
    CHECK_FALSE(ctrl.IsDirty());
    REQUIRE(ctrl.Undo());
    CHECK(ctrl.IsDirty());
    REQUIRE(ctrl.Redo());
    CHECK_FALSE(ctrl.IsDirty());
    REQUIRE(ctrl.Redo());
    CHECK(ctrl.IsDirty());
    REQUIRE(ctrl.Undo());
    REQUIRE(ctrl.Undo());
    REQUIRE(change("branch"));
    CHECK_FALSE(ctrl.CanRedo());
    CHECK(ctrl.IsDirty());
  }
}

TEST_CASE("Word typing, failed edits and transactions preserve the save boundary", "[shell][savepoint]") {
  OfficeController ctrl(OfficeDocument::CreateWord("A"));
  const auto word = ctrl.Word();
  word.SetSelection(0, 1, 1);
  REQUIRE(word.ReplaceSelection("x"));
  internal::TemporaryFile target(File(std::filesystem::temp_directory_path().u8string()), "docx");
  REQUIRE(ctrl.Save(target.file).Succeeded());
  REQUIRE(word.ReplaceSelection("y"));
  REQUIRE(ctrl.UndoCount() == 2);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWord()->blocks.front().paragraph.PlainText() == "Ax");
  CHECK_FALSE(ctrl.IsDirty());
  CHECK_FALSE(word.RejectAllTrackedChanges());
  CHECK(ctrl.CanRedo());
  CHECK_FALSE(ctrl.IsDirty());
  CHECK_FALSE(ctrl.RunTransaction([&] {
    REQUIRE(word.ReplaceSelection("branch"));
    CHECK(ctrl.IsDirty());
    return false;
  }));
  REQUIRE(ctrl.CanRedo());
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.RunTransaction([&] {
    REQUIRE(word.ReplaceSelection("a"));
    return ctrl.RunTransaction([&] { return word.ReplaceSelection("b"); });
  }));
  CHECK_FALSE(ctrl.CanRedo());
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.Redo());
  CHECK(ctrl.IsDirty());
  const auto blocked = std::filesystem::temp_directory_path() / internal::UniqueFileId();
  REQUIRE(std::filesystem::create_directory(blocked));
  REQUIRE_FALSE(ctrl.Save(File(blocked.u8string())).Succeeded());
  CHECK(std::filesystem::remove(blocked));
  REQUIRE(ctrl.RunTransaction([&] { return ctrl.Undo(); }));
  CHECK_FALSE(ctrl.IsDirty());
  CHECK(ctrl.UndoCount() == 1);
  REQUIRE(ctrl.RunTransaction([&] { return ctrl.Redo(); }));
  CHECK(ctrl.IsDirty());
  CHECK(ctrl.UndoCount() == 2);
}

TEST_CASE("PPT in-place typing keeps the saved text and caret reachable", "[shell][savepoint]") {
  using internal::ControllerAccess;
  auto doc = OfficeDocument::CreatePresentation();
  auto& box = doc.AsPresentation()->slides.front().elements.emplace_back();
  box.kind = SlideElementKind::TextBox;
  box.paragraphs = {{.runs = {{.text = "A"}}}};
  OfficeController ctrl(std::move(doc));
  ctrl.Presentation().SelectElement(0);
  ControllerAccess::SetSlideEdit(ctrl, internal::SlideTextEdit{.selection = {1, 1}});
  REQUIRE(ControllerAccess::ReplaceSlideText(ctrl, {1, 1}, "x", false, true));
  internal::TemporaryFile file(File(std::filesystem::temp_directory_path().u8string()), "pptx");
  REQUIRE(ctrl.Save(file.file).Succeeded());
  REQUIRE(ControllerAccess::ReplaceSlideText(ctrl, {2, 2}, "y", false, true));
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ControllerAccess::SlideEdit(ctrl));
  CHECK(ControllerAccess::SlideEdit(ctrl)->selection == TextSelection{2, 2});
  REQUIRE(ControllerAccess::SlideParagraphs(ctrl));
  CHECK(ControllerAccess::SlideParagraphs(ctrl)->at(0).PlainText() == "Ax");
  REQUIRE(ctrl.Redo());
  CHECK(ctrl.IsDirty());
  REQUIRE(ControllerAccess::SlideParagraphs(ctrl));
  CHECK(ControllerAccess::SlideParagraphs(ctrl)->at(0).PlainText() == "Axy");
}

TEST_CASE("Recovery snapshots and byte exports do not move the save point", "[shell][savepoint][recovery]") {
  OfficeController ctrl(OfficeDocument::CreateWord("Document"));
  REQUIRE(ctrl.Word().AddParagraph("draft").has_value());
  internal::TemporaryFile draft(File(std::filesystem::temp_directory_path().u8string()), "docx");
  REQUIRE(ctrl.SaveRecoveryDraft(draft.file).Succeeded());
  REQUIRE(ctrl.SaveToBytes().Succeeded());
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.Redo());
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.RestoreRecoveryDraft(draft.file).Succeeded());
  CHECK(ctrl.IsDirty());
  CHECK_FALSE(ctrl.CanUndo());
  REQUIRE(ctrl.Word().AddParagraph("extra").has_value());
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.IsDirty());
  internal::TemporaryFile file(File(std::filesystem::temp_directory_path().u8string()), "docx");
  REQUIRE(ctrl.Save(file.file).Succeeded());
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.Redo());
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.IsDirty());
}

TEST_CASE("Late saves track the written version and cannot rename a replacement tab", "[shell][savepoint][save]") {
  using internal::ControllerAccess;
  clear_office::DocumentTab tab;
  const auto& ctrl = tab.controller;
  ctrl.Load(OfficeDocument::CreateWord("A"), "original.docx");
  REQUIRE(ctrl.Word().ReplaceSelection("x"));
  const auto snapshot = ControllerAccess::BeginSave(ctrl);
  REQUIRE(ctrl.Word().ReplaceSelection("y"));
  REQUIRE(tab.FinishSaveAs({.saved = true}, "copy.docx", snapshot));
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.Redo());
  const auto next = ControllerAccess::BeginSave(ctrl);
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ControllerAccess::FinishSave(ctrl, next));
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Redo());
  CHECK_FALSE(ctrl.IsDirty());

  ctrl.Clear();
  CHECK_FALSE(ControllerAccess::FinishSave(ctrl, snapshot));
  ctrl.Load(OfficeDocument::CreateWord("New"), "new.docx");
  REQUIRE(ctrl.Word().ReplaceSelection("typed"));
  CHECK_FALSE(tab.FinishSaveAs({.saved = true}, "stale.docx", snapshot));
  CHECK(ctrl.DisplayName() == "new.docx");
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.IsDirty());
}

TEST_CASE("Excel view changes and cell drafts are independent of saved history", "[shell][savepoint][spreadsheet]") {
  using internal::ControllerAccess;
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto sheet = ctrl.Spreadsheet();
  REQUIRE(sheet.EditCell(1, 1, "base"));
  const auto snapshot = ControllerAccess::BeginSave(ctrl);
  ctrl.SetZoom(1.5F);
  sheet.SetShowGridLines(!sheet.ShowGridLines());
  REQUIRE(ControllerAccess::FinishSave(ctrl, snapshot));
  CHECK_FALSE(ctrl.IsDirty());
  sheet.SetFormulaEditingDraft(true, "draft");
  CHECK(ctrl.IsDirty());
  internal::TemporaryFile draft(File(std::filesystem::temp_directory_path().u8string()), "xlsx");
  REQUIRE(ctrl.SaveRecoveryDraft(draft.file).Succeeded());
  const auto opened = OfficeDocument::Open(draft.file);
  REQUIRE(opened.Succeeded());
  const auto* cell = opened->AsWorkbook()->sheets.at(0).CellAt(1, 1);
  REQUIRE(cell);
  CHECK(cell->FormulaBarText() == "draft");
  CHECK(sheet.ActiveFormulaBarText() == "base");
  REQUIRE(ControllerAccess::StepHistory(ctrl, false));
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ControllerAccess::StepHistory(ctrl, true));
  CHECK(ctrl.IsDirty());
  ControllerAccess::CancelCellEdit(ctrl);
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.IsDirty());
  ctrl.ZoomIn();
  REQUIRE(ctrl.Redo());
  CHECK_FALSE(ctrl.IsDirty());
}

TEST_CASE("Save As changes the tab name without resetting history or losing later edits", "[shell][save]") {
  using internal::ControllerAccess;
  using namespace clear_office;
  DocumentTab tab;
  const auto& ctrl = tab.controller;
  ctrl.Load(OfficeDocument::CreateWord("Title"), "original.docx");
  REQUIRE(ctrl.Word().AddParagraph("saved").has_value());
  const auto snapshot = ControllerAccess::BeginSave(ctrl);
  const auto revision = ControllerAccess::MetaRevision(ctrl);
  const auto undo = ctrl.UndoCount();

  tab.FinishSaveAs(SaveFileResult{}, "cancelled.docx", snapshot);
  CHECK(ctrl.DisplayName() == "original.docx");
  CHECK(ctrl.IsDirty());
  CHECK(ControllerAccess::MetaRevision(ctrl) == revision);

  tab.FinishSaveAs(SaveFileResult{.saved = true}, "copy.docx", snapshot);
  CHECK(ctrl.DisplayName() == "copy.docx");
  CHECK_FALSE(ctrl.IsDirty());
  CHECK_FALSE(tab.source);
  CHECK(ControllerAccess::MetaRevision(ctrl) > revision);
  CHECK(ControllerAccess::SharedDoc(ctrl) == snapshot.document);
  CHECK(ctrl.UndoCount() == undo);

  REQUIRE(ctrl.Word().AddParagraph("typed during save").has_value());
  tab.FinishSaveAs(SaveFileResult{.saved = true}, "second.docx", snapshot);
  CHECK(ctrl.DisplayName() == "second.docx");
  CHECK(ctrl.IsDirty());
  CHECK(ctrl.UndoCount() == undo + 1);
  CHECK(ctrl.Undo());
  CHECK(ControllerAccess::SharedDoc(ctrl) == snapshot.document);
  CHECK(ctrl.DisplayName() == "second.docx");
  CHECK_FALSE(ctrl.IsDirty());

  CHECK(CanSaveInPlace("", DocumentFormat::Docx, true, std::nullopt, DocumentFormat::Docx));
  CHECK_FALSE(CanSaveInPlace("docx", DocumentFormat::Docx, false, std::nullopt, DocumentFormat::Docx));
  CHECK_FALSE(CanSaveInPlace("", DocumentFormat::Xlsx, true, std::nullopt, DocumentFormat::Docx));
}

TEST_CASE("Save As keeps a newer worksheet draft dirty until the next save", "[shell][save][spreadsheet]") {
  using internal::ControllerAccess;
  clear_office::DocumentTab tab;
  auto book = OfficeDocument::CreateWorkbook();
  book.AddWorksheet("Second");
  const auto& ctrl = tab.controller;
  ctrl.Load(std::move(book), "original.xlsx");
  const auto sheet = ctrl.Spreadsheet();
  sheet.SetFormulaEditingDraft(true, "=1+2");
  REQUIRE(ctrl.IsDirty());
  REQUIRE(ControllerAccess::CommitCellEdit(ctrl));
  const auto snapshot = ControllerAccess::BeginSave(ctrl);
  sheet.SetActiveSheet(1);
  sheet.SelectCell(2, 3);
  sheet.SetFormulaEditingDraft(false, "after picker opened");
  tab.FinishSaveAs(SaveFileResult{.saved = true}, "renamed.xlsx", snapshot);
  CHECK(ctrl.DisplayName() == "renamed.xlsx");
  CHECK(ctrl.IsDirty());
  CHECK(ctrl.UndoCount() == 1);
  CHECK(sheet.ActiveFormulaBarText().empty());
  CHECK(sheet.ActiveFormulaDraft() == "after picker opened");
  CHECK_FALSE(snapshot.document->AsWorkbook()->sheets.at(1).CellAt(2, 3));

  internal::TemporaryFile destination(File(std::filesystem::temp_directory_path().u8string()), "xlsx");
  REQUIRE(ctrl.Save(destination.file).Succeeded());
  CHECK_FALSE(ctrl.IsDirty());
  CHECK(ctrl.UndoCount() == 2);
  const auto opened = OfficeDocument::Open(destination.file);
  REQUIRE(opened.Succeeded());
  const auto& sheets = opened->AsWorkbook()->sheets;
  REQUIRE(sheets.at(0).CellAt(1, 1));
  REQUIRE(sheets.at(1).CellAt(2, 3));
  CHECK(sheets.at(0).CellAt(1, 1)->formula == "1+2");
  CHECK(sheets.at(1).CellAt(2, 3)->FormulaBarText() == "after picker opened");
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Redo());
  CHECK_FALSE(ctrl.IsDirty());
}

TEST_CASE("Protected cell drafts cannot move to a different sheet or overwrite a snapshot", "[shell][save][spreadsheet]") {
  using internal::ControllerAccess;
  auto book = OfficeDocument::CreateWorkbook();
  book.AddWorksheet("Second");
  book.AsWorkbook()->sheets.front().protection.enabled = true;
  book.AsWorkbook()->sheets.back().SetCellInput(2, 2, "target");
  OfficeController ctrl(std::move(book));
  const auto sheet = ctrl.Spreadsheet();
  sheet.SetFormulaEditingDraft(false, "locked");
  CHECK_FALSE(ControllerAccess::CellEditValid(ctrl));
  sheet.SetActiveSheet(1);
  ctrl.SetSearchQuery("target");
  CHECK(sheet.ActiveSheetIndex() == 0);
  CHECK(sheet.ActiveFormulaDraft() == "locked");
  CHECK_FALSE(sheet.SelectCellByAddress("B2"));
  CHECK_FALSE(sheet.AddSheet("Third"));
  CHECK_FALSE(ctrl.SaveToBytes().Succeeded());
  CHECK_FALSE(ctrl.CanUndo());
  sheet.SetFormulaEditingDraft(false, {});
  CHECK_FALSE(ctrl.IsDirty());
  ctrl.SetSearchQuery("target");
  CHECK(sheet.ActiveSheetIndex() == 1);
  CHECK(sheet.ActiveCellSelection().Address() == "B2");
}

TEST_CASE("Picker cancellation and concurrent edits preserve the unsaved state", "[shell][save]") {
  using internal::ControllerAccess;
  clear_office::DocumentTab tab;
  const auto& ctrl = tab.controller;
  ctrl.Load(OfficeDocument::CreateWord("Test"));
  ctrl.SetDocumentPassword("first");
  const auto snapshot = ControllerAccess::BeginSave(ctrl);
  const auto directory = File(std::filesystem::temp_directory_path().u8string());
  std::optional<File> staged;
  {
    clear_office::SaveGuard guard(*tab.files);
    CHECK(tab.files->saving);
    internal::TemporaryFile temporary(directory, "docx");
    staged = temporary.file;
    REQUIRE(snapshot.document->Save(*staged).Succeeded());
    CHECK(ctrl.IsDirty());
  }
  CHECK_FALSE(tab.files->saving);
  CHECK_FALSE(staged->Exists());
  ctrl.SetDocumentPassword("second");
  REQUIRE(ControllerAccess::FinishSave(ctrl, snapshot));
  CHECK(ctrl.IsDirty());
  REQUIRE(ctrl.Word().AddParagraph("new").has_value());
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.IsDirty());
  ctrl.SetDocumentPassword("first");
  CHECK_FALSE(ctrl.IsDirty());
  ctrl.SetDocumentPassword("second");
  const auto second = ControllerAccess::BeginSave(ctrl);
  REQUIRE(ControllerAccess::FinishSave(ctrl, second));
  CHECK_FALSE(ctrl.IsDirty());
  REQUIRE(ctrl.Word().AddParagraph("edit").has_value());
  REQUIRE(ControllerAccess::FinishSave(ctrl, second));
  CHECK(ctrl.IsDirty());
}

TEST_CASE("PDF and PNG exports replace files atomically on UTF-8 paths", "[shell][save]") {
  const auto root = std::filesystem::temp_directory_path() / internal::UniqueFileId() / u8"\u56fe\u7247";
  const File directory(root.u8string());
  const auto pdf = directory.Child("slides.pdf");
  const auto png = directory.Child("slide.png");
  const auto doc = OfficeDocument::CreatePresentation("Slides");
  REQUIRE(OfficeExporter::ExportPdf(doc, pdf).Succeeded());
  REQUIRE(png.WriteString("original"));
  REQUIRE(OfficeExporter::ExportSlideToPng(doc, 0, png, 320, 180).Succeeded());
  CHECK(pdf.Stat()->size > 100);
  CHECK(png.Stat()->size > 100);
  CHECK_FALSE(OfficeExporter::ExportSlideToPng(doc, 0, directory, 320, 180).Succeeded());
  CHECK_FALSE(OfficeExporter::ExportPdf(doc, directory).Succeeded());
  CHECK(png.Delete());
  CHECK(pdf.Delete());
  CHECK(std::filesystem::remove(root));
  CHECK(std::filesystem::remove(root.parent_path()));
}

TEST_CASE("Saving replaces a complete file and cleans up a failed replacement", "[shell][save]") {
  const auto root = std::filesystem::temp_directory_path() /
                    ("office-save-" + std::to_string(std::chrono::steady_clock::now().time_since_epoch().count()));
  REQUIRE(std::filesystem::create_directory(root));
  const File target((root / u8"\u62a5\u544a.docx").u8string());
  REQUIRE(target.WriteString("original"));
  OfficeController controller;
  controller.Load(OfficeDocument::CreateWord("Report"));
  controller.SetDocumentPassword("edited");
  const auto blocked = root / "blocked.docx";
  REQUIRE(std::filesystem::create_directory(blocked));
  const auto failed = controller.Save(File(blocked.u8string()));
  REQUIRE_FALSE(failed.Succeeded());
  CHECK(failed.Error().code == OfficeErrorCode::IoError);
  CHECK(controller.IsDirty());
  CHECK(target.ReadString().Value() == "original");
  CHECK(std::filesystem::remove(blocked));
  controller.SetDocumentPassword("");
  {
    // A picker reference keeps a handle to the original file during replacement.
    const auto retained = target.OpenRandomAccess();
    REQUIRE(retained.Succeeded());
    REQUIRE(controller.Save(target).Succeeded());
    CHECK_FALSE(controller.IsDirty());
    CHECK(OfficeDocument::Open(target).Succeeded());
  }
  CHECK(target.Delete());
  CHECK(std::filesystem::is_empty(root));
  CHECK(std::filesystem::remove(root));
}

TEST_CASE("Shell: Paint conversions", "[shell]") { TestPaintConversions(); }
TEST_CASE("Shell: Video round-trip", "[shell]") { TestVideoRoundTrip(); }
TEST_CASE("Shell: Themes, page modes, recents, backstage, and templates", "[shell]") { TestThemesPageModesRecentsBackstageAndTemplates(); }
TEST_CASE("Shell: Auto-recovery draft and macro package preservation", "[shell]") { TestAutoRecoveryDraftAndMacroPackagePreservation(); }
TEST_CASE("Shell: RunTransaction atomic commit, rollback, nesting, and exceptions", "[shell][transaction]") {
  TestRunTransactionCommitRollbackNestedAndExceptions();
}

} // namespace office_test
