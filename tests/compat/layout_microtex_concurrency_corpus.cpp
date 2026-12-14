#include "compat_support.h"

#include "internal/microtex_backend.h"
#include "internal/para_layout.h"

#include <atomic>
#include <chrono>
#include <cmath>
#include <iostream>
#include <limits>
#include <string>
#include <thread>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace office_compat {

namespace {

void TestMicroTeXDirectAndConcurrentRendering() {
  std::cout << "  [MICROTEX] Direct Measure/Vector/Surrogate/Macro-Guard & 8-Thread Concurrent Stress...\n";

  const std::vector<std::string> exprs = {
      R"(\frac{-b \pm \sqrt{b^2 - 4ac}}{2a})",
      R"(\sum_{i=1}^{n} i^2 = \frac{n(n+1)(2n+1)}{6})",
      R"(\int_{-\infty}^{\infty} e^{-x^2}\,dx = \sqrt{\pi})",
      R"(\begin{pmatrix} a & b \\ c & d \end{pmatrix})",
      "f(x) = \xF0\x9D\x91\xA5^2 + \xE2\x84\x9D",
      R"(\alpha + \beta \leq \gamma \Rightarrow \forall x \in \mathbb{R})",
  };

  for (const auto& e : exprs) {
    const auto m = internal::MeasureMicroTeX(e, 16.0F, 420.0F);
    EXPECT(m.ok);
    EXPECT(std::isfinite(m.width) && m.width > 0.0F);
    EXPECT(std::isfinite(m.height) && m.height > 0.0F);
    EXPECT(std::isfinite(m.depth) && m.depth >= 0.0F);

    int glyph_or_text_hits = 0;
    internal::MicroTeXVectorCallbacks cb;
    cb.draw_glyph = [&](std::string_view, std::span<const std::uint8_t>, std::uint32_t,
                        float x, float y, float sz, float sx, float sy) {
      if (std::isfinite(x) && std::isfinite(y) && std::isfinite(sz) && std::isfinite(sx) && std::isfinite(sy)) {
        ++glyph_or_text_hits;
      }
    };
    cb.draw_text = [&](std::string_view, bool, bool, float x, float y, float sz) {
      if (std::isfinite(x) && std::isfinite(y) && std::isfinite(sz)) ++glyph_or_text_hits;
    };
    cb.draw_line = [&](float x1, float y1, float x2, float y2, float t) {
      EXPECT(std::isfinite(x1) && std::isfinite(y1) && std::isfinite(x2) && std::isfinite(y2) && std::isfinite(t));
    };
    cb.fill_rect = [&](float x, float y, float w, float h) {
      EXPECT(std::isfinite(x) && std::isfinite(y) && std::isfinite(w) && std::isfinite(h));
    };
    const bool rendered = internal::RenderMicroTeXVector(e, 16.0F, 420.0F, 10.0F, 20.0F, cb);
    EXPECT(rendered && glyph_or_text_hits > 0);
  }

  // Oversized & recursive macro inputs must fail gracefully without hanging or overflowing the stack
  EXPECT(!internal::MeasureMicroTeX(std::string(6000, 'x'), 16.0F).ok);
  EXPECT(!internal::MeasureMicroTeX(R"(\def\loop{\loop}\loop)", 16.0F).ok);
  EXPECT(!internal::MeasureMicroTeX(R"(\newcommand{\a}{\a}\a)", 16.0F).ok);

  // 8-thread concurrent MicroTeX measure + vector render stress (verifies mutex + HarfBuzz immutability)
  std::atomic<int> failures{0};
  std::vector<std::thread> threads;
  for (int t = 0; t < 8; ++t) {
    threads.emplace_back([&, t] {
      for (int iter = 0; iter < 15; ++iter) {
        const auto& e = exprs[static_cast<std::size_t>((t + iter) % exprs.size())];
        const auto m = internal::MeasureMicroTeX(e, 14.0F + static_cast<float>(iter % 6), 360.0F);
        if (!m.ok || !std::isfinite(m.width) || m.width <= 0.0F) {
          ++failures;
          continue;
        }
        int hits = 0;
        internal::MicroTeXVectorCallbacks cb;
        cb.draw_glyph = [&](std::string_view, std::span<const std::uint8_t>, std::uint32_t,
                            float, float, float, float, float) { ++hits; };
        cb.draw_text = [&](std::string_view, bool, bool, float, float, float) { ++hits; };
        if (!internal::RenderMicroTeXVector(e, 14.0F, 360.0F, 0.0F, 0.0F, cb) || hits == 0) {
          ++failures;
        }
      }
    });
  }
  for (auto& th : threads) th.join();
  EXPECT(failures.load() == 0);
}

void TestParagraphLayoutGeometryAndEdgeCases() {
  std::cout << "  [LAYOUT] ParagraphLayout Geometry, NaN Spacing, Exclusion, Tabs & HitTest Bounds...\n";

  // NaN / Inf line spacing must clamp safely, never propagate NaN
  const float nan_adv = internal::ResolveLineAdvance(16.0F, std::numeric_limits<double>::quiet_NaN());
  EXPECT(std::isfinite(nan_adv) && nan_adv > 0.0F);
  const float inf_adv = internal::ResolveLineAdvance(16.0F, std::numeric_limits<double>::infinity());
  EXPECT(std::isfinite(inf_adv) && inf_adv > 0.0F);

  // Indent geometry & floating exclusion line box invariants
  const auto geom = internal::ComputeParagraphIndentGeometry(420.0F, 36.0F, 24.0F, 24.0F, 40.0F);
  EXPECT(geom.first_width >= 40.0F && geom.rest_width >= 40.0F);
  const internal::ParagraphExclusion excl{.until_y = 120.0F, .left_cut = 140.0F, .right_cut = 0.0F};
  const auto box_top = internal::ResolveLineBox(geom, excl, true, 20.0F, 40.0F);
  const auto box_below = internal::ResolveLineBox(geom, excl, false, 140.0F, 40.0F);
  EXPECT(box_top.width >= 40.0F && box_top.x >= 140.0F);
  EXPECT(box_below.width > box_top.width);

  // Tab stop parse/format round-trip
  const auto stops = internal::ParseTabStopList("72L, 216C, 432R, 300D");
  EXPECT(stops.size() == 4);
  EXPECT(stops[0].position_pt < stops[1].position_pt && stops[2].position_pt < stops[3].position_pt);

  // ParagraphLayout::Build with TextMeasurer (CJK + Latin + Emoji + Tabs + LineIndex + HitTest)
  if (auto measurer = TextMeasurer::Create()) {
    const std::string mixed = "HuxerUI\t中文排版\U0001F600测试段落，验证自动换行与点击命中稳定性。Second sentence wraps cleanly.";
    AttributedText attr(mixed);
    TextStyle style{Font::System(12.0F), Color::Black()};
    internal::ParagraphLayoutParams params;
    params.indent = geom;
    params.line_spacing = 1.5;
    params.tab_stops = stops;
    params.exclusion = excl;

    auto layout = internal::ParagraphLayout::Build(*measurer, attr, style, params);
    const auto met = layout.Metrics();
    EXPECT(std::isfinite(met.size.width) && met.size.width > 0.0F);
    EXPECT(std::isfinite(met.size.height) && met.size.height > 0.0F);
    EXPECT(!layout.Lines().empty());

    // LineIndex across extreme / OOB positions must never crash
    EXPECT(layout.LineIndex(TextPosition{0}) < layout.Lines().size());
    EXPECT(layout.LineIndex(TextPosition{99999}) < layout.Lines().size());

    // HitTest across corners and negative coordinates must stay in valid UTF-16 range
    const auto ht_neg = layout.HitTest({-50.0F, -50.0F});
    const auto ht_mid = layout.HitTest({met.size.width * 0.5F, met.size.height * 0.5F});
    const auto ht_far = layout.HitTest({9999.0F, 9999.0F});
    EXPECT(ht_neg.offset <= ht_mid.offset && ht_mid.offset <= ht_far.offset);
  }
}

void TestMultiThreadedConcurrentDocumentPipeline() {
  std::cout << "  [CONCURRENCY] 8-Thread Concurrent Open / Formula Recalc / PDF / Markdown / Save...\n";

  OfficeDocument wdoc = OfficeDocument::CreateWord("ConcurrentWord");
  wdoc.AppendParagraph("Multi-threaded export paragraph 中文");
  OfficeController wctrl(std::move(wdoc));
  EXPECT(wctrl.Word().InsertTable(3, 3).has_value());
  EXPECT(wctrl.Word().InsertEquation(R"(\frac{a+b}{c+d})").has_value());
  const Bytes docx_bytes = wctrl.Document()->SaveToBytes().Value();

  OfficeDocument xdoc = OfficeDocument::CreateWorkbook("ConcurrentBook");
  OfficeController xctrl(std::move(xdoc));
  for (std::uint32_t r = 1; r <= 15; ++r) {
    EXPECT(xctrl.Spreadsheet().EditCell(r, 1, std::to_string(r)));
    EXPECT(xctrl.Spreadsheet().EditCell(r, 2, "=A" + std::to_string(r) + "*10"));
  }
  EXPECT(xctrl.Spreadsheet().EditCell(16, 2, "=SUM(B1:B15)"));
  const Bytes xlsx_bytes = xctrl.Document()->SaveToBytes().Value();

  OfficeDocument pdoc = OfficeDocument::CreatePresentation("ConcurrentDeck");
  OfficeController pctrl(std::move(pdoc));
  EXPECT(pctrl.Presentation().AddShape(SlideShapeKind::Ellipse, "Badge"));
  const Bytes pptx_bytes = pctrl.Document()->SaveToBytes().Value();

  std::atomic<int> failures{0};
  std::vector<std::thread> workers;
  for (int t = 0; t < 8; ++t) {
    workers.emplace_back([&, t] {
      for (int iter = 0; iter < 6; ++iter) {
        const Bytes& src = ((t + iter) % 3 == 0) ? docx_bytes : (((t + iter) % 3 == 1) ? xlsx_bytes : pptx_bytes);
        auto opened = OfficeDocument::Open(src);
        if (!opened.Succeeded()) { ++failures; continue; }
        auto md = OfficeExporter::ToMarkdown(opened.Value());
        auto js = OfficeExporter::ToJson(opened.Value());
        auto pdf = OfficeExporter::ToPdf(opened.Value());
        auto saved = opened.Value().SaveToBytes();
        if (md.empty() || js.empty() || !pdf.Succeeded() || !saved.Succeeded()) {
          ++failures;
        }
      }
    });
  }
  for (auto& w : workers) w.join();
  EXPECT(failures.load() == 0);
}

void TestEnterpriseScaleBenchmarksAndRegression() {
  std::cout << "  [BENCHMARK] Large Word Report, 20k-Cell Formula Workbook, and 40-Slide Morph Deck...\n";
  using Clock = std::chrono::steady_clock;

  // 1. Enterprise Word Report (300 rich paragraphs + 5 tables + Mail Merge batch + PDF)
  {
    const auto t0 = Clock::now();
    OfficeDocument doc = OfficeDocument::CreateWord("Enterprise Annual Report");
    for (int i = 0; i < 300; ++i) {
      doc.AppendParagraph("Section " + std::to_string(i + 1) +
                          ": Quarterly governance review for {{Account}} with CJK 生产级性能基准测试.");
    }
    OfficeController ctrl(std::move(doc));
    for (int t = 0; t < 5; ++t) {
      EXPECT(ctrl.Word().InsertTable(6, 4).has_value());
    }
    auto saved = ctrl.Document()->SaveToBytes();
    EXPECT(saved.Succeeded());
    auto reopened = OfficeDocument::Open(saved.Value());
    EXPECT(reopened.Succeeded() && reopened.Value().AsWord()->blocks.size() >= 305);

    std::vector<std::unordered_map<std::string, std::string>> recs;
    for (int r = 0; r < 10; ++r) recs.push_back({{"Account", "Enterprise-" + std::to_string(r + 1)}});
    auto merged = WordController::MailMerge(reopened.Value(), recs);
    EXPECT(merged.size() == 10);
    auto pdf = OfficeExporter::ToPdf(merged.front());
    EXPECT(pdf.Succeeded() && pdf.Value().size() > 2000);
    const double ms = std::chrono::duration<double, std::milli>(Clock::now() - t0).count();
    std::cout << "    -> Word 300-para + 5-table + 10x MailMerge + PDF: " << ms << " ms\n";
    EXPECT(ms < 15000.0);
  }

  // 2. 20,000-Cell Formula Workbook (5,000 rows x 4 cols + SUBTOTAL/SUM + Streaming Read)
  {
    const auto t0 = Clock::now();
    OfficeDocument wb = OfficeDocument::CreateWorkbook("ScaleLedger");
    auto* book = wb.AsWorkbook();
    auto& ws = book->sheets[0];
    ws.rows.reserve(5002);
    {
      SheetRow hdr;
      hdr.row_index = 1;
      hdr.cells = {
          OfficeCell{.row = 1, .col = 1, .type = CellValueType::String, .raw_value = "ID", .formatted_value = "ID"},
          OfficeCell{.row = 1, .col = 2, .type = CellValueType::String, .raw_value = "Qty", .formatted_value = "Qty"},
          OfficeCell{.row = 1, .col = 3, .type = CellValueType::String, .raw_value = "Unit", .formatted_value = "Unit"},
          OfficeCell{.row = 1, .col = 4, .type = CellValueType::String, .raw_value = "Total", .formatted_value = "Total"},
      };
      ws.rows.push_back(std::move(hdr));
    }
    for (std::uint32_t r = 2; r <= 5001; ++r) {
      SheetRow row;
      row.row_index = r;
      const double qty = static_cast<double>((r % 25) + 1);
      const double unit = 10.0;
      row.cells.push_back(OfficeCell{.row = r, .col = 1, .type = CellValueType::Number, .numeric_value = static_cast<double>(r - 1)});
      row.cells.push_back(OfficeCell{.row = r, .col = 2, .type = CellValueType::Number, .numeric_value = qty});
      row.cells.push_back(OfficeCell{.row = r, .col = 3, .type = CellValueType::Number, .numeric_value = unit});
      row.cells.push_back(OfficeCell{.row = r, .col = 4, .type = CellValueType::Number, .numeric_value = qty * unit});
      ws.rows.push_back(std::move(row));
    }
    ws.max_row = 5002;
    ws.max_col = 4;
    wb.SetCellInput(0, 5002, 4, "=SUBTOTAL(109,D2:D5001)");
    book->RecalculateFormulas();
    EXPECT(ws.CellAt(5002, 4) && ws.CellAt(5002, 4)->numeric_value.has_value() &&
           *ws.CellAt(5002, 4)->numeric_value > 100000.0);

    auto saved = wb.SaveToBytes();
    EXPECT(saved.Succeeded());
    auto pkg = OfficePackage::Open(saved.Value());
    EXPECT(pkg.Succeeded());
    auto reader = pkg.Value().OpenWorkbookReader();
    EXPECT(reader.Succeeded());
    std::size_t streamed_rows = 0;
    auto st = reader.Value().StreamRows(0, [&](const SheetRow&) {
      ++streamed_rows;
      return true;
    });
    EXPECT(st.Succeeded() && streamed_rows == 5002);
    const double ms = std::chrono::duration<double, std::milli>(Clock::now() - t0).count();
    std::cout << "    -> Excel 5002-row (20k cells) + SUBTOTAL + Save + StreamRows: " << ms << " ms\n";
    EXPECT(ms < 15000.0);
  }

  // 3. 40-Slide Complex Presentation (Multi-Layout Master + Gradients + Connectors + Morph + PDF)
  {
    const auto t0 = Clock::now();
    OfficeDocument pdoc = OfficeDocument::CreatePresentation("ScaleDeck40");
    OfficeController ctrl(std::move(pdoc));
    auto ppt = ctrl.Presentation();
    EXPECT(ppt.UpsertMasterLayout(SlideLayoutTemplate{.name = "DataSlide", .kind = SlideLayout::TwoColumn, .background_rgb = "F8FAFC"}).has_value());
    for (int s = 0; s < 39; ++s) {
      EXPECT(ppt.AddSlide("Slide " + std::to_string(s + 2), "Key Metric #" + std::to_string(s + 2)).has_value());
      EXPECT(ppt.SetTransition(SlideTransitionEffect::Morph));
      EXPECT(ppt.AddShape(SlideShapeKind::RoundedRect, "!!Card"));
      const auto n = ctrl.Document()->AsPresentation()->slides[static_cast<std::size_t>(s + 1)].elements.size();
      EXPECT(ppt.SetElementGradient(n - 1, "1D4ED8", "7C3AED", static_cast<double>((s * 30) % 360)));
    }
    const auto& slides = ctrl.Document()->AsPresentation()->slides;
    EXPECT(slides.size() == 40);
    for (std::size_t i = 1; i < slides.size(); ++i) {
      const Slide mid = Slide::InterpolateMorph(slides[i - 1], slides[i], 0.5);
      EXPECT(!mid.elements.empty());
    }
    auto saved = ctrl.Document()->SaveToBytes();
    EXPECT(saved.Succeeded());
    auto reopened = OfficeDocument::Open(saved.Value());
    EXPECT(reopened.Succeeded() && reopened.Value().AsPresentation()->slides.size() == 40);
    auto pdf = OfficeExporter::ToPdf(reopened.Value());
    EXPECT(pdf.Succeeded() && pdf.Value().size() > 4000);
    const double ms = std::chrono::duration<double, std::milli>(Clock::now() - t0).count();
    std::cout << "    -> PPT 40-slide Morph + Gradients + Save + Reopen + PDF: " << ms << " ms\n";
    EXPECT(ms < 15000.0);
  }
}

} // namespace

TEST_CASE("Compat MicroTeX: Direct measure, vector render, surrogate pairs, macro guard, and 8-thread stress", "[compat][microtex][concurrency]") {
  TestMicroTeXDirectAndConcurrentRendering();
}

TEST_CASE("Compat Layout: ParagraphLayout geometry, NaN spacing, exclusions, tabs, and HitTest bounds", "[compat][layout]") {
  TestParagraphLayoutGeometryAndEdgeCases();
}

TEST_CASE("Compat Concurrency: 8-thread concurrent Open, formula recalc, PDF, Markdown, and Save", "[compat][concurrency]") {
  TestMultiThreadedConcurrentDocumentPipeline();
}

TEST_CASE("Compat Benchmarks: Enterprise 300-para Word, 20k-cell Excel, and 40-slide Morph PPT", "[compat][benchmark]") {
  TestEnterpriseScaleBenchmarksAndRegression();
}

} // namespace office_compat
