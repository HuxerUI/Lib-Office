#include "documents.h"

#include <app_resources.h>

#include <algorithm>
#include <cmath>
#include <string>
#include <utility>

namespace clear_office {

using namespace huxerui;
using namespace huxerui::office;

namespace {

SlideElement MakeBox(std::string name, SlideShapeKind sk, double x, double y, double w, double h,
                   std::string text, std::string fill, std::string text_rgb, double font_pt,
                   bool bold = false, ParagraphAlign align = ParagraphAlign::Center,
                   std::string stroke = {}, std::string grad_end = {}, double grad_deg = 135.0) {
  SlideElement el;
  el.kind = SlideElementKind::Shape;
  el.shape_kind = sk;
  el.name = std::move(name);
  el.x_pt = x; el.y_pt = y; el.width_pt = w; el.height_pt = h;
  el.fill_rgb = std::move(fill);
  el.gradient_end_rgb = std::move(grad_end);
  el.gradient_angle_deg = grad_deg;
  el.stroke_rgb = std::move(stroke);
  el.text_rgb = std::move(text_rgb);
  el.font_size_pt = font_pt;
  el.align = align;
  el.has_shadow = !el.fill_rgb.empty();
  if (!text.empty()) {
    el.paragraphs.push_back(OfficeParagraph{
        .runs = {OfficeRun{.text = std::move(text), .bold = bold}},
        .align = align});
  }
  return el;
}

void BuildCover(OfficeDocument& doc, const Resources& res) {
  auto& pres = *doc.AsPresentation();
  pres.theme = SlideTheme::OfficeBlue;
  pres.master.accent_rgb = "2563EB";
  pres.master.logo_text = "ClearOffice";
  pres.master.footer_text = res.GetString(app::strings::demo_deck_footer);
  pres.master.show_slide_number = true;
  pres.master.layouts = {
      SlideLayoutTemplate{.name = "Hero Cover", .kind = SlideLayout::TitleSlide, .background_rgb = "0F172A"},
      SlideLayoutTemplate{.name = "Title & Content", .kind = SlideLayout::TitleAndContent, .background_rgb = "FFFFFF"},
      SlideLayoutTemplate{.name = "Two Column", .kind = SlideLayout::TwoColumn, .background_rgb = "F8FAFC"},
  };

  auto& s1 = pres.slides[0];
  s1.background_rgb = "0F172A";
  s1.elements.clear();
  {
    SlideElement bg_panel = MakeBox("CoverBackdrop", SlideShapeKind::Rectangle, 0.0, 0.0, 960.0, 540.0,
                                     {}, "0F172A", "FFFFFF", 14.0, false, ParagraphAlign::Left, {}, "1E3A8A", 135.0);
    bg_panel.has_shadow = false;
    s1.elements.push_back(std::move(bg_panel));
    s1.elements.push_back(MakeBox("AccentStripe", SlideShapeKind::Rectangle, 64.0, 118.0, 6.0, 260.0,
                                   {}, "38BDF8", "FFFFFF", 12.0, false, ParagraphAlign::Left, {}, "2563EB", 90.0));
    s1.elements.push_back(MakeBox("EditionBadge", SlideShapeKind::RoundedRect, 88.0, 118.0, 224.0, 32.0,
                                   res.GetString(app::strings::demo_deck_badge),
                                   "1D4ED8", "E0F2FE", 11.5, true, ParagraphAlign::Center, "60A5FA"));
    SlideElement title;
    title.kind = SlideElementKind::Title;
    title.name = "HeroTitle";
    title.x_pt = 88.0; title.y_pt = 166.0; title.width_pt = 760.0; title.height_pt = 74.0;
    title.font_size_pt = 42.0;
    title.text_rgb = "FFFFFF";
    title.paragraphs.push_back(OfficeParagraph{
        .runs = {OfficeRun{.text = res.GetString(app::strings::demo_deck_title), .bold = true, .color_rgb = "FFFFFF"}}});
    s1.elements.push_back(std::move(title));
    SlideElement sub;
    sub.kind = SlideElementKind::Subtitle;
    sub.name = "HeroSubtitle";
    sub.x_pt = 88.0; sub.y_pt = 252.0; sub.width_pt = 660.0; sub.height_pt = 96.0;
    sub.font_size_pt = 18.5;
    sub.text_rgb = "CBD5E1";
    sub.paragraphs.push_back(OfficeParagraph{
        .runs = {OfficeRun{.text = res.GetString(app::strings::demo_deck_slide1_body), .color_rgb = "CBD5E1"}}});
    s1.elements.push_back(std::move(sub));
    s1.elements.push_back(MakeBox("DecoOrb", SlideShapeKind::Ellipse, 790.0, 290.0, 120.0, 120.0,
                                   "C++20", "2563EB", "FFFFFF", 20.0, true, ParagraphAlign::Center,
                                   "93C5FD", "06B6D4", 45.0));
    s1.elements.push_back(MakeBox("CoverMetrics", SlideShapeKind::RoundedRect, 88.0, 424.0, 784.0, 52.0,
                                   res.GetString(app::strings::demo_deck_metrics),
                                   "1E293B", "E2E8F0", 12.5, true, ParagraphAlign::Center, "334155"));
  }
  doc.SetSlideNotes(0, res.GetString(app::strings::demo_deck_slide1_notes));
}

void AddAgenda(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_agenda_title),
               res.GetString(app::strings::demo_deck_agenda_sub));
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Fade;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_agenda_notes));
  {
    auto& s_ag = doc.AsPresentation()->slides.back();
    s_ag.background_rgb = "FFFFFF";
    struct Pillar { const char* num; std::string body; const char* fill; const char* stroke; };
    const Pillar pillars[4] = {
        {"01", res.GetString(app::strings::demo_deck_pillar_1), "EFF6FF", "2B579A"},
        {"02", res.GetString(app::strings::demo_deck_pillar_2), "ECFDF5", "217346"},
        {"03", res.GetString(app::strings::demo_deck_pillar_3), "FFF7ED", "B7472A"},
        {"04", res.GetString(app::strings::demo_deck_pillar_4), "F5F3FF", "6D28D9"},
    };
    for (int i = 0; i < 4; ++i) {
      const double px = 56.0 + static_cast<double>(i) * 216.0;
      s_ag.elements.push_back(MakeBox("PillarBadge" + std::to_string(i + 1), SlideShapeKind::RoundedRect,
                                       px, 186.0, 52.0, 32.0, pillars[i].num, pillars[i].stroke, "FFFFFF",
                                       13.0, true, ParagraphAlign::Center, pillars[i].stroke));
      s_ag.elements.push_back(MakeBox("PillarCard" + std::to_string(i + 1), SlideShapeKind::RoundedRect,
                                       px, 228.0, 200.0, 178.0, pillars[i].body, pillars[i].fill, "1E293B",
                                       13.5, false, ParagraphAlign::Left, pillars[i].stroke));
    }
    s_ag.elements.push_back(MakeBox("AgendaBar", SlideShapeKind::RoundedRect, 56.0, 428.0, 848.0, 48.0,
                                     res.GetString(app::strings::demo_deck_scope),
                                     "1E3A5F", "FFFFFF", 13.0, true, ParagraphAlign::Center, "1E3A5F"));
  }
}

void AddPipeline(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_slide2_title),
               res.GetString(app::strings::demo_deck_slide2_sub));
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Fade;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_slide2_notes));
  {
    auto& s2 = doc.AsPresentation()->slides.back();
    SlideElement notes_card = MakeBox("EngineHighlights", SlideShapeKind::RoundedRect, 60.0, 372.0, 840.0, 114.0,
                                       res.GetString(app::strings::demo_deck_slide2_body),
                                       "F1F5F9", "1E293B", 13.0, false, ParagraphAlign::Left, "CBD5E1");
    notes_card.entrance_animation = EntranceAnimation::FlyIn;
    notes_card.animation_trigger = AnimationTrigger::AfterPrevious;
    s2.elements.push_back(std::move(notes_card));
  }

  OfficeController controller;
  controller.Load(std::move(doc));
  auto ppt = controller.Presentation();
  ppt.SetActiveSlide(controller.Document()->AsPresentation()->slides.size() - 1);
  if (auto sa_idx = ppt.AddSmartArt(SmartArtLayout::Process,
                                    {"1. OOXML / CFBF", res.GetString(app::strings::demo_deck_model),
                                     "3. MicroTeX & HarfBuzz", res.GetString(app::strings::demo_deck_views)})) {
    ppt.SetElementBounds(*sa_idx, {60.0, 178.0, 840.0, 170.0});
    ppt.SelectElement(*sa_idx);
    ppt.SetSelectedElementAnimation(EntranceAnimation::Fade);
  }
  doc = *controller.Document();
}

void AddMetrics(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_slide3_title),
               res.GetString(app::strings::demo_deck_slide3_sub));
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Push;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_slide3_notes));
  {
    auto& s3 = doc.AsPresentation()->slides.back();
    s3.background_rgb = "F8FAFC";
    s3.elements.push_back(MakeBox("!!kpi_1", SlideShapeKind::RoundedRect, 72.0, 210.0, 248.0, 170.0,
                                   res.GetString(app::strings::demo_deck_native_platforms),
                                   "1E3A5F", "FFFFFF", 16.0, true, ParagraphAlign::Center, "1E3A5F", "2B579A", 135.0));
    s3.elements.push_back(MakeBox("!!kpi_2", SlideShapeKind::RoundedRect, 356.0, 210.0, 248.0, 170.0,
                                   res.GetString(app::strings::demo_deck_licenses),
                                   "1B5E3A", "FFFFFF", 16.0, true, ParagraphAlign::Center, "1B5E3A", "217346", 135.0));
    s3.elements.push_back(MakeBox("!!kpi_3", SlideShapeKind::RoundedRect, 640.0, 210.0, 248.0, 170.0,
                                   res.GetString(app::strings::demo_deck_rows),
                                   "9A3412", "FFFFFF", 16.0, true, ParagraphAlign::Center, "9A3412", "C2410C", 135.0));
    s3.elements.push_back(MakeBox("!!orb", SlideShapeKind::Ellipse, 444.0, 416.0, 72.0, 72.0,
                                   "60fps", "334155", "FFFFFF", 14.0, true, ParagraphAlign::Center, "475569"));
  }
}

void AddGrowth(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_slide4_title), "");
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Morph;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_slide4_notes));
  {
    auto& s4 = doc.AsPresentation()->slides.back();
    s4.background_rgb = "FFFFFF";
    if (s4.elements.size() > 1) s4.elements.resize(1);
    s4.elements.push_back(MakeBox("!!kpi_1", SlideShapeKind::RoundedRect, 56.0, 134.0, 220.0, 84.0,
                                   res.GetString(app::strings::demo_deck_native),
                                   "1E3A5F", "FFFFFF", 13.5, true, ParagraphAlign::Center, "1E3A5F", "2B579A", 90.0));
    s4.elements.push_back(MakeBox("!!kpi_2", SlideShapeKind::RoundedRect, 56.0, 236.0, 220.0, 84.0,
                                   res.GetString(app::strings::demo_deck_commercial),
                                   "1B5E3A", "FFFFFF", 13.5, true, ParagraphAlign::Center, "1B5E3A", "217346", 90.0));
    s4.elements.push_back(MakeBox("!!kpi_3", SlideShapeKind::RoundedRect, 56.0, 338.0, 220.0, 84.0,
                                   res.GetString(app::strings::demo_deck_live),
                                   "9A3412", "FFFFFF", 13.5, true, ParagraphAlign::Center, "9A3412", "C2410C", 90.0));
    s4.elements.push_back(MakeBox("!!orb", SlideShapeKind::Ellipse, 130.0, 440.0, 56.0, 56.0,
                                   "60fps", "334155", "FFFFFF", 12.0, true, ParagraphAlign::Center, "475569"));

    OfficeChart ch;
    ch.kind = ChartKind::Combo;
    ch.title = res.GetString(app::strings::demo_word_chart_title);
    ch.categories = {"Q1", "Q2", "Q3", "Q4"};
    ch.series_name = res.GetString(app::strings::demo_throughput);
    ch.values = {420.0, 680.0, 940.0, 1280.0};
    ch.accent_rgb = "2563EB";
    ch.primary_axis_title = "docs/s";
    ch.secondary_axis_title = "P99 (ms)";
    ch.show_data_labels = true;
    ch.show_trendline = true;
    ch.show_legend = true;
    ch.extra_series.push_back(ChartSeries{
        .name = res.GetString(app::strings::demo_latency),
        .values = {18.5, 14.2, 9.8, 6.4},
        .color_rgb = "EA580C",
        .kind_override = ChartKind::Line,
        .secondary_axis = true});
    SlideElement cel;
    cel.kind = SlideElementKind::Chart;
    cel.name = "PerfComboChart";
    cel.x_pt = 304.0; cel.y_pt = 132.0; cel.width_pt = 600.0; cel.height_pt = 340.0;
    cel.chart = std::move(ch);
    s4.elements.push_back(std::move(cel));
  }
}

void AddSuite(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_deep_title),
               res.GetString(app::strings::demo_deck_deep_sub));
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Fade;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_deep_notes));
  {
    auto& sd = doc.AsPresentation()->slides.back();
    sd.background_rgb = "F8FAFC";
    struct AppCol { std::string hdr; std::string bullets; const char* accent; const char* tint; };
    const AppCol cols[3] = {
        {res.GetString(app::strings::demo_deck_word_col), res.GetString(app::strings::demo_deck_features_1), "2B579A", "FFFFFF"},
        {res.GetString(app::strings::demo_deck_sheet_col), res.GetString(app::strings::demo_deck_features_2), "217346", "FFFFFF"},
        {res.GetString(app::strings::demo_deck_slide_col), res.GetString(app::strings::demo_deck_features_3), "B7472A", "FFFFFF"},
    };
    for (int i = 0; i < 3; ++i) {
      const double cx = 56.0 + static_cast<double>(i) * 292.0;
      sd.elements.push_back(MakeBox("AppHdr" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     cx, 180.0, 272.0, 44.0, cols[i].hdr, cols[i].accent, "FFFFFF",
                                     15.0, true, ParagraphAlign::Center, cols[i].accent));
      sd.elements.push_back(MakeBox("AppBody" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     cx, 232.0, 272.0, 240.0, cols[i].bullets, cols[i].tint, "1E293B",
                                     12.5, false, ParagraphAlign::Left, "CBD5E1"));
    }
  }
}

void AddComparison(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_slide5_title),
               res.GetString(app::strings::demo_deck_slide5_sub));
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Wipe;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_slide5_notes));
  std::size_t n1 = 0, n2 = 0, n3 = 0;
  {
    auto& s5 = doc.AsPresentation()->slides.back();
    n1 = s5.elements.size();
    s5.elements.push_back(MakeBox("NodePackage", SlideShapeKind::RoundedRect, 64.0, 186.0, 260.0, 68.0,
                                   "OPC / ZIP / Agile AES-256",
                                   "E8EEF7", "1F3864", 13.5, true, ParagraphAlign::Center, "2B579A"));
    n2 = s5.elements.size();
    s5.elements.push_back(MakeBox("NodeModel", SlideShapeKind::RoundedRect, 64.0, 294.0, 260.0, 68.0,
                                   res.GetString(app::strings::demo_deck_dag),
                                   "E8F2EC", "1B5E3A", 13.5, true, ParagraphAlign::Center, "217346"));
    n3 = s5.elements.size();
    s5.elements.push_back(MakeBox("NodeRender", SlideShapeKind::RoundedRect, 64.0, 402.0, 260.0, 68.0,
                                   res.GetString(app::strings::demo_deck_pdf_render),
                                   "FDF0EB", "9A3412", 13.5, true, ParagraphAlign::Center, "B7472A"));

    OfficeTable ptbl;
    OfficeTableRow th{.is_header_row = true};
    auto pcell = [](std::string txt, bool bold, std::string bg, std::string fg) {
      return OfficeTableCell{
          .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(txt), .bold = bold, .color_rgb = std::move(fg)}}}},
          .background_rgb = std::move(bg)};
    };
    th.cells = {pcell(res.GetString(app::strings::demo_deck_capability), true, "2F5496", "FFFFFF"),
                pcell("DOCX", true, "2F5496", "FFFFFF"),
                pcell("XLSX", true, "2F5496", "FFFFFF"),
                pcell("PPTX", true, "2F5496", "FFFFFF")};
    ptbl.rows.push_back(std::move(th));
    auto add_tr = [&](std::string cap, std::string a, std::string b, std::string c, const char* bg) {
      OfficeTableRow r;
      r.cells = {pcell(cap, true, bg, "1E293B"), pcell(a, false, bg, "334155"),
                 pcell(b, false, bg, "334155"), pcell(c, false, bg, "334155")};
      ptbl.rows.push_back(std::move(r));
    };
    add_tr(res.GetString(app::strings::demo_deck_save), res.GetString(app::strings::demo_deck_full), res.GetString(app::strings::demo_deck_full), res.GetString(app::strings::demo_deck_full), "FFFFFF");
    add_tr(res.GetString(app::strings::demo_deck_pdf), "HarfBuzz", "HarfBuzz", "HarfBuzz", "F8FAFC");
    add_tr(res.GetString(app::strings::demo_deck_encryption), "AES-256", "AES-256", "AES-256", "FFFFFF");
    add_tr(res.GetString(app::strings::demo_deck_charts), "Combo/Radar", "Combo/Spark", "Combo/Donut", "F8FAFC");
    add_tr(res.GetString(app::strings::demo_deck_ai), "MD / JSON", "MD / JSON", "MD / JSON", "FFFFFF");
    add_tr(res.GetString(app::strings::demo_deck_themes), res.GetString(app::strings::demo_deck_theme), res.GetString(app::strings::demo_deck_theme), res.GetString(app::strings::demo_deck_theme), "F8FAFC");
    SlideElement tel;
    tel.kind = SlideElementKind::Table;
    tel.name = "CapabilityTable";
    tel.x_pt = 380.0; tel.y_pt = 186.0; tel.width_pt = 520.0; tel.height_pt = 284.0;
    tel.table = std::move(ptbl);
    s5.elements.push_back(std::move(tel));
  }
  OfficeController controller;
  controller.Load(std::move(doc));
  auto ppt = controller.Presentation();
  ppt.SetActiveSlide(controller.Document()->AsPresentation()->slides.size() - 1);
  ppt.ConnectElements(n1, n2, 2, 0);
  ppt.ConnectElements(n2, n3, 2, 0);
  doc = *controller.Document();
}

void AddSecurity(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_sec_title),
               res.GetString(app::strings::demo_deck_sec_sub));
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Fade;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_sec_notes));
  {
    auto& ss = doc.AsPresentation()->slides.back();
    ss.background_rgb = "FFFFFF";
    ss.elements.push_back(MakeBox("SecCard1", SlideShapeKind::RoundedRect, 56.0, 182.0, 270.0, 118.0,
                                   res.GetString(app::strings::demo_deck_agile),
                                   "1E3A5F", "FFFFFF", 13.0, true, ParagraphAlign::Center, "1E3A5F"));
    ss.elements.push_back(MakeBox("SecCard2", SlideShapeKind::RoundedRect, 344.0, 182.0, 270.0, 118.0,
                                   res.GetString(app::strings::demo_deck_pdf_security),
                                   "1B5E3A", "FFFFFF", 13.0, true, ParagraphAlign::Center, "1B5E3A"));
    ss.elements.push_back(MakeBox("SecCard3", SlideShapeKind::RoundedRect, 632.0, 182.0, 270.0, 118.0,
                                   res.GetString(app::strings::demo_deck_stack),
                                   "9A3412", "FFFFFF", 13.0, true, ParagraphAlign::Center, "9A3412"));
    ss.elements.push_back(MakeBox("SecBanner", SlideShapeKind::RoundedRect, 56.0, 326.0, 846.0, 146.0,
                                   res.GetString(app::strings::demo_deck_security_banner),
                                   "F8FAFC", "1E293B", 13.0, false, ParagraphAlign::Left, "CBD5E1"));
  }
}

void AddCoverage(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_slide6_title), "");
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Zoom;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_slide6_notes));
  {
    auto& s6 = doc.AsPresentation()->slides.back();
    if (s6.elements.size() > 1) s6.elements.resize(1);

    OfficeChart donut;
    donut.kind = ChartKind::Doughnut;
    donut.title = res.GetString(app::strings::demo_deck_coverage);
    donut.categories = {"Word", "Excel", "PPT", "PDF & Crypto"};
    donut.values = {32.0, 34.0, 22.0, 12.0};
    donut.accent_rgb = "2563EB";
    donut.show_data_labels = true;
    donut.show_legend = true;
    SlideElement d_el;
    d_el.kind = SlideElementKind::Chart;
    d_el.name = "CoverageDonut";
    d_el.x_pt = 56.0; d_el.y_pt = 132.0; d_el.width_pt = 400.0; d_el.height_pt = 320.0;
    d_el.chart = std::move(donut);
    s6.elements.push_back(std::move(d_el));

    OfficeChart radar;
    radar.kind = ChartKind::Radar;
    radar.title = res.GetString(app::strings::demo_deck_radar);
    radar.categories = {"Word", "Excel", "PPT", "PDF", res.GetString(app::strings::demo_deck_crypto), res.GetString(app::strings::demo_deck_perf)};
    radar.series_name = "v2.6";
    radar.values = {95.0, 96.0, 94.0, 95.0, 98.0, 97.0};
    radar.accent_rgb = "0F766E";
    radar.show_data_labels = true;
    radar.show_legend = false;
    SlideElement r_el;
    r_el.kind = SlideElementKind::Chart;
    r_el.name = "ReadinessRadar";
    r_el.x_pt = 488.0; r_el.y_pt = 132.0; r_el.width_pt = 416.0; r_el.height_pt = 320.0;
    r_el.chart = std::move(radar);
    s6.elements.push_back(std::move(r_el));

    OfficeAudio bg_audio;
    bg_audio.title = res.GetString(app::strings::demo_deck_track);
    bg_audio.duration_text = "02:30";
    bg_audio.loop = true;
    bg_audio.play_across_slides = true;
    SlideElement a_el;
    a_el.kind = SlideElementKind::Audio;
    a_el.name = "KeynoteAudio";
    a_el.x_pt = 760.0; a_el.y_pt = 458.0; a_el.width_pt = 144.0; a_el.height_pt = 36.0;
    a_el.audio = std::move(bg_audio);
    s6.elements.push_back(std::move(a_el));

    s6.comments.push_back(OfficeComment{
        .id = "1",
        .author = res.GetString(app::strings::demo_word_comment_author),
        .text = res.GetString(app::strings::demo_deck_review)});
  }
}

void AddRoadmap(OfficeDocument& doc, const Resources& res) {
  doc.AddSlide(res.GetString(app::strings::demo_deck_road_title),
               res.GetString(app::strings::demo_deck_road_sub));
  doc.AsPresentation()->slides.back().transition = SlideTransitionEffect::Fade;
  doc.SetSlideNotes(doc.AsPresentation()->slides.size() - 1, res.GetString(app::strings::demo_deck_road_notes));
  {
    auto& sr = doc.AsPresentation()->slides.back();
    sr.background_rgb = "0F172A";
    if (!sr.elements.empty()) sr.elements[0].text_rgb = "FFFFFF";
    if (sr.elements.size() > 1) sr.elements[1].text_rgb = "CBD5E1";
    struct Milestone { std::string q; std::string body; const char* col; };
    const Milestone ms[4] = {
        {res.GetString(app::strings::demo_deck_quarter_1), res.GetString(app::strings::demo_deck_milestone_1), "217346"},
        {res.GetString(app::strings::demo_deck_quarter_2), res.GetString(app::strings::demo_deck_milestone_2), "2B579A"},
        {res.GetString(app::strings::demo_deck_quarter_3), res.GetString(app::strings::demo_deck_milestone_3), "D97706"},
        {res.GetString(app::strings::demo_deck_quarter_4), res.GetString(app::strings::demo_deck_milestone_4), "7C3AED"},
    };
    for (int i = 0; i < 4; ++i) {
      const double mx = 56.0 + static_cast<double>(i) * 216.0;
      sr.elements.push_back(MakeBox("RoadHdr" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     mx, 194.0, 200.0, 36.0, ms[i].q, ms[i].col, "FFFFFF",
                                     12.0, true, ParagraphAlign::Center, ms[i].col));
      sr.elements.push_back(MakeBox("RoadBody" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     mx, 238.0, 200.0, 152.0, ms[i].body, "1E293B", "E2E8F0",
                                     13.0, false, ParagraphAlign::Left, "334155"));
    }
    sr.elements.push_back(MakeBox("ClosingCTA", SlideShapeKind::RoundedRect, 56.0, 418.0, 848.0, 56.0,
                                   res.GetString(app::strings::demo_deck_closing),
                                   "2563EB", "FFFFFF", 14.5, true, ParagraphAlign::Center, "3B82F6", "1D4ED8", 90.0));
  }
}

} // namespace

OfficeDocument BuildDemoDeck(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreatePresentation(res.GetString(app::strings::demo_deck_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_deck_creator);

  BuildCover(doc, res);
  AddAgenda(doc, res);
  AddPipeline(doc, res);
  AddMetrics(doc, res);
  AddGrowth(doc, res);
  AddSuite(doc, res);
  AddComparison(doc, res);
  AddSecurity(doc, res);
  AddCoverage(doc, res);
  AddRoadmap(doc, res);
  return doc;
}

} // namespace clear_office
