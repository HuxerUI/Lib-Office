#include "test_support.h"
#include "internal/view_chrome.h"

#include <cmath>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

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
    EXPECT(opened.Value().Format() == tdoc.Format());
    if (tid == DocumentTemplate::BudgetSheet) {
      const auto* wb = opened.Value().AsWorkbook();
      EXPECT(wb != nullptr && !wb->sheets.empty());
      const auto* tot = wb->sheets[0].CellAt(5, 2);
      EXPECT(tot != nullptr && tot->numeric_value.has_value() && std::fabs(*tot->numeric_value - 340000.0) < 0.01);
    } else if (tid == DocumentTemplate::PitchDeck) {
      const auto* pr = opened.Value().AsPresentation();
      EXPECT(pr != nullptr && pr->slides.size() == 4);
      EXPECT(pr->master.logo_text == "HUXERUI");
    } else if (tid == DocumentTemplate::BusinessReport) {
      const auto* w = opened.Value().AsWord();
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
}

} // namespace

void RunShellFeatureTests() {
  std::printf("Running TestThemesPageModesRecentsBackstageAndTemplates...\n");
  TestThemesPageModesRecentsBackstageAndTemplates();
}

} // namespace office_test
