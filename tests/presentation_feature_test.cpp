#include "test_support.h"

#include <cmath>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

const Slide& ActiveSlide(const OfficeController& c) {
  return c.Document()->PresentationData()->slides[c.ActiveSlideIndex()];
}

void TestSlideRichTextShapesGroupTableChartsAndRoundTrip() {
  OfficeDocument doc = OfficeDocument::CreatePresentation("Q4 Launch");
  OfficeController c(doc);

  // 1. Rich text & bullets on TextBox + borderless appearance
  EXPECT(c.AddTextBoxToActiveSlide("First milestone\nSecond milestone"));
  const std::size_t tb_idx = *c.SelectedSlideElementIndex();
  EXPECT(c.EditSlideElementText(tb_idx, "Alpha point\nBeta point"));
  EXPECT(c.ToggleSelectedSlideElementBold());
  EXPECT(c.ToggleSelectedSlideElementItalic());
  EXPECT(c.ToggleSelectedSlideElementUnderline());
  EXPECT(c.ToggleSelectedSlideElementBullets(false));
  EXPECT(c.SetSelectedSlideElementAppearance(0.85, true, true, std::nullopt, true));
  {
    const auto& el = ActiveSlide(c).elements[tb_idx];
    EXPECT(el.paragraphs.size() == 2);
    EXPECT(el.paragraphs[0].list.has_value() && !el.paragraphs[0].list->is_ordered);
    EXPECT(el.paragraphs[0].runs[0].bold && el.paragraphs[0].runs[0].italic && el.paragraphs[0].runs[0].underline);
    EXPECT(el.borderless && el.has_shadow && el.dashed_stroke);
    EXPECT(std::fabs(el.opacity - 0.85) < 1e-4);
  }

  // 2. New vector shapes (Line, DoubleArrow, Connector) + gradient fill
  EXPECT(c.AddShapeToActiveSlide(SlideShapeKind::Line));
  const std::size_t line_idx = *c.SelectedSlideElementIndex();
  EXPECT(c.AddShapeToActiveSlide(SlideShapeKind::DoubleArrow, "Sync"));
  const std::size_t darr_idx = *c.SelectedSlideElementIndex();
  EXPECT(c.SetSelectedSlideElementAppearance(0.9, true, true, std::string("2B579A")));
  EXPECT(c.AddShapeToActiveSlide(SlideShapeKind::Connector));
  const std::size_t conn_idx = *c.SelectedSlideElementIndex();
  EXPECT(ActiveSlide(c).elements[line_idx].shape_kind == SlideShapeKind::Line);
  EXPECT(ActiveSlide(c).elements[darr_idx].shape_kind == SlideShapeKind::DoubleArrow);
  EXPECT(ActiveSlide(c).elements[conn_idx].shape_kind == SlideShapeKind::Connector);

  // 3. Group / Ungroup & synchronized group move
  const double darr_x0 = ActiveSlide(c).elements[darr_idx].x_pt;
  const double conn_x0 = ActiveSlide(c).elements[conn_idx].x_pt;
  c.SetSelectedSlideElements({darr_idx, conn_idx});
  EXPECT(c.GroupSelectedSlideElements());
  EXPECT(!ActiveSlide(c).elements[darr_idx].group_id.empty());
  EXPECT(ActiveSlide(c).elements[darr_idx].group_id == ActiveSlide(c).elements[conn_idx].group_id);
  // Moving only darr_idx automatically translates conn_idx too because they share group_id
  EXPECT(c.MoveSlideElementsBy({darr_idx}, 40.0, 15.0));
  EXPECT(std::fabs(ActiveSlide(c).elements[darr_idx].x_pt - (darr_x0 + 40.0)) < 0.1);
  EXPECT(std::fabs(ActiveSlide(c).elements[conn_idx].x_pt - (conn_x0 + 40.0)) < 0.1);

  // Ungroup restores independent movement
  c.SelectSlideElement(darr_idx);
  EXPECT(c.UngroupSelectedSlideElements());
  EXPECT(ActiveSlide(c).elements[darr_idx].group_id.empty());
  EXPECT(ActiveSlide(c).elements[conn_idx].group_id.empty());
  // Re-group for PPTX round-trip persistence check
  c.SetSelectedSlideElements({darr_idx, conn_idx});
  EXPECT(c.GroupSelectedSlideElements());
  const std::string saved_gid = ActiveSlide(c).elements[darr_idx].group_id;

  // 4. PPT Table add/delete row/col, cell fill, and merge
  EXPECT(c.AddTableToActiveSlide(2, 3));
  const std::size_t tbl_idx = *c.SelectedSlideElementIndex();
  EXPECT(c.InsertSlideTableRow(tbl_idx, 1, true));
  EXPECT(c.InsertSlideTableColumn(tbl_idx, 2, true));
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->rows.size() == 3);
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->ColCount() == 4);
  EXPECT(c.DeleteSlideTableColumn(tbl_idx, 3));
  EXPECT(c.SetSlideTableCellFill(tbl_idx, 1, 0, "E8F5EE"));
  EXPECT(c.EditActiveSlideTableCell(tbl_idx, 1, 0, "Total"));
  EXPECT(c.EditActiveSlideTableCell(tbl_idx, 1, 1, "98%"));
  EXPECT(c.MergeSlideTableCells(tbl_idx, 1, 0, 1, 1));
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->rows[1].cells[0].col_span == 2);
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->rows[1].cells[1].is_merged_continuation);

  // 5. PPT Embedded Chart insert & edit
  EXPECT(c.AddChartToActiveSlide(ChartKind::Bar, "Adoption"));
  const std::size_t chart_idx = *c.SelectedSlideElementIndex();
  EXPECT(c.EditSlideChart(chart_idx, "ARR Trajectory", ChartKind::Pie, {"Core", "Enterprise", "OEM"}, {45.0, 35.0, 20.0}, true));

  // 6. Full PPTX round-trip verification
  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const Presentation* pres = reopened.Value().PresentationData();
  EXPECT(pres != nullptr && !pres->slides.empty());
  const auto& els = pres->slides[0].elements;

  bool found_darr = false;
  bool found_line = false;
  bool found_conn = false;
  bool found_tbl = false;
  bool found_chart = false;
  bool found_tb = false;
  for (const auto& el : els) {
    if (el.kind == SlideElementKind::Shape && el.shape_kind == SlideShapeKind::DoubleArrow) {
      found_darr = true;
      EXPECT(el.has_shadow && el.dashed_stroke);
      EXPECT(el.gradient_end_rgb == "2B579A");
      EXPECT(std::fabs(el.opacity - 0.9) < 0.02);
      EXPECT(el.group_id == saved_gid);
    } else if (el.kind == SlideElementKind::Shape && el.shape_kind == SlideShapeKind::Line) {
      found_line = true;
    } else if (el.kind == SlideElementKind::Shape && el.shape_kind == SlideShapeKind::Connector) {
      found_conn = true;
      EXPECT(el.group_id == saved_gid);
    } else if (el.kind == SlideElementKind::Table && el.table) {
      found_tbl = true;
      EXPECT(el.table->rows[1].cells[0].col_span == 2);
      EXPECT(el.table->rows[1].cells[0].background_rgb == "E8F5EE");
    } else if (el.kind == SlideElementKind::Chart && el.chart) {
      found_chart = true;
      EXPECT(el.chart->kind == ChartKind::Pie);
      EXPECT(el.chart->title == "ARR Trajectory");
      EXPECT(el.chart->values.size() == 3 && std::fabs(el.chart->values[0] - 45.0) < 1e-6);
      EXPECT(el.chart->show_data_labels);
    } else if (el.kind == SlideElementKind::TextBox && el.borderless) {
      found_tb = true;
      EXPECT(el.paragraphs.size() == 2 && el.paragraphs[0].list.has_value());
    }
  }
  EXPECT(found_darr && found_line && found_conn && found_tbl && found_chart && found_tb);
}

void TestSlideAnimationsMasterPresenterAndRoundTrip() {
  OfficeDocument doc = OfficeDocument::CreatePresentation("Master Deck");
  OfficeController c(doc);
  c.AddSlide("Roadmap", "Q1 -> Q4 execution");
  c.SetActiveSlide(1);
  EXPECT(c.SetActiveSlideTransition("wipe"));
  EXPECT(c.AddShapeToActiveSlide(SlideShapeKind::RoundedRect, "Step 1"));
  EXPECT(c.SetSelectedSlideElementAnimation(EntranceAnimation::FlyIn));
  EXPECT(c.AddShapeToActiveSlide(SlideShapeKind::Badge, "Step 2"));
  EXPECT(c.SetSelectedSlideElementAnimation(EntranceAnimation::Fade));

  SlideMaster master;
  master.logo_text = "HUXERUI";
  master.header_text = "Confidential";
  master.footer_text = "Copyright 2026";
  master.accent_rgb = "2B579A";
  master.background_rgb = "F8FAFC";
  master.font_family = "Calibri";
  master.show_slide_number = false;
  EXPECT(c.UpdateSlideMaster(master));
  EXPECT(c.Document()->PresentationData()->master == master);

  EXPECT(!c.PresenterViewMode());
  c.SetPresenterViewMode(true);
  EXPECT(c.PresenterViewMode());
  c.SetPresenting(true);
  EXPECT(c.IsPresenting());
  c.SetPresenting(false);
  EXPECT(!c.IsPresenting());

  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const Presentation* pres = reopened.Value().PresentationData();
  EXPECT(pres != nullptr && pres->slides.size() == 2);
  EXPECT(pres->master.logo_text == "HUXERUI");
  EXPECT(pres->master.header_text == "Confidential");
  EXPECT(pres->master.footer_text == "Copyright 2026");
  EXPECT(pres->master.accent_rgb == "2B579A");
  EXPECT(pres->master.background_rgb == "F8FAFC");
  EXPECT(pres->master.font_family == "Calibri");
  EXPECT(!pres->master.show_slide_number);
  EXPECT(pres->slides[1].transition == "wipe");
  bool saw_fly = false;
  bool saw_fade = false;
  for (const auto& el : pres->slides[1].elements) {
    if (el.entrance_animation == EntranceAnimation::FlyIn) saw_fly = true;
    if (el.entrance_animation == EntranceAnimation::Fade) saw_fade = true;
  }
  EXPECT(saw_fly && saw_fade);
}

} // namespace

void RunPresentationFeatureTests() {
  std::printf("Running TestSlideRichTextShapesGroupTableChartsAndRoundTrip...\n");
  TestSlideRichTextShapesGroupTableChartsAndRoundTrip();
  std::printf("Running TestSlideAnimationsMasterPresenterAndRoundTrip...\n");
  TestSlideAnimationsMasterPresenterAndRoundTrip();
}

} // namespace office_test
