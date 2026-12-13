#include "test_support.h"

#include <huxerui/paint.h>

#include <cmath>
#include <limits>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

const Slide& ActiveSlide(const OfficeController& c) {
  return c.Document()->AsPresentation()->slides[c.Presentation().ActiveSlideIndex()];
}

void TestSlideDrawingStyles() {
  auto doc = OfficeDocument::CreatePresentation("Styles");
  auto& elements = doc.AsPresentation()->slides.front().elements;
  elements.clear();
  auto& element = elements.emplace_back();
  element.kind = SlideElementKind::Table;
  auto& table = element.table.emplace();
  table.style_id = "Example";
  table.col_widths_pt = {123, 65};
  auto& row = table.rows.emplace_back();
  row.min_height_pt = 32;
  row.cells.resize(2);
  row.cells.front().paragraphs.emplace_back().runs.push_back({.text = "Bold", .bold = true});
  auto& plot = elements.emplace_back();
  plot.kind = SlideElementKind::Chart;
  auto& chart = plot.chart.emplace();
  chart.kind = ChartKind::Bar;
  chart.values = {5, 3};
  chart.style_index = 7;
  chart.stacked = true;
  chart.horizontal_bars = true;
  auto& label = elements.emplace_back();
  label.kind = SlideElementKind::TextBox;
  label.text_frame = SlideTextFrame{.anchor = TableVerticalAlign::Bottom, .font_scale = 0.8, .rotation_deg = -90};
  label.paragraphs.emplace_back().runs.push_back({.text = "Heading"});
  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto opened = OfficeDocument::Open(bytes.Value());
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return;
  const auto& out = opened.Value().AsPresentation()->slides.front().elements;
  EXPECT(out.size() >= 3);
  if (out.size() < 3) return;
  auto i = out.size() - 3;
  EXPECT(out[i].table && out[i].table->col_widths_pt == std::vector<double>({123, 65}));
  EXPECT(out[i].table && out[i].table->style_id == "Example" && out[i].table->rows.front().min_height_pt == 32);
  EXPECT(out[i].table && out[i].table->rows.front().cells.front().paragraphs.front().runs.front().bold);
  EXPECT(out[i + 1].chart && out[i + 1].chart->style_index == 7 && out[i + 1].chart->stacked && out[i + 1].chart->horizontal_bars);
  EXPECT(out.back().text_frame == label.text_frame);
}

void TestNestedSlideGroups() {
  auto doc = OfficeDocument::CreatePresentation("Groups");
  SlideElement group;
  group.kind = SlideElementKind::Group;
  group.width_pt = 180;
  group.height_pt = 90;
  group.child_x_pt = -10;
  group.child_y_pt = 15;
  group.child_width_pt = 360;
  group.child_height_pt = 120;
  group.flip_vertical = true;
  group.children.push_back(group);
  auto& picture = group.children.front().children.emplace_back();
  picture.kind = SlideElementKind::Picture;
  picture.x_pt = -5;
  picture.width_pt = 6;
  picture.height_pt = 5;
  picture.image_id = "nested";
  picture.stroke_rgb = "EEDDCC";
  picture.has_shadow = true;
  picture.crop = {0.2, 0.1, 0.05, -0.1};
  doc.Media().push_back({.id = "nested", .content_type = "image/png", .bytes = {std::byte{42}}});
  doc.AsPresentation()->slides.front().elements = {group};
  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto opened = OfficeDocument::Open(saved.Value());
  EXPECT(opened.Succeeded());
  const auto& outer = opened.Value().AsPresentation()->slides.front().elements.back();
  EXPECT(outer.child_x_pt == -10 && outer.child_height_pt == 120 && outer.flip_vertical);
  EXPECT(outer.children.size() == 1 && outer.children.front().children.size() == 1);
  const auto& pic = outer.children.front().children.front();
  EXPECT(pic.x_pt == -5 && pic.y_pt == 0 && pic.width_pt == 6 && pic.height_pt == 5);
  EXPECT(pic.crop == picture.crop && pic.stroke_rgb == picture.stroke_rgb && pic.has_shadow);
  EXPECT(!pic.image_id.empty() && opened.Value().SaveToBytes().Succeeded());
}

void TestPrintedSlideCharts() {
  auto doc = OfficeDocument::CreatePresentation("Quarterly report");
  doc.AddSlide("Breakdown");
  auto& pres = *doc.AsPresentation();
  pres.slide_width_pt = 800;
  pres.slide_height_pt = 400;
  pres.master.footer_text = "Internal review";
  SlideElement element{
      .kind = SlideElementKind::Chart,
      .entrance_animation = EntranceAnimation::Appear,
      .x_pt = 60, .y_pt = 100, .width_pt = 650, .height_pt = 240,
      .chart = OfficeChart{.kind = ChartKind::Bar, .title = "Net change", .categories = {"Q1", "Q1"},
                           .values = {13, -13}, .accent_rgb = "146C94", .show_data_labels = true},
  };
  pres.slides.front().elements.push_back(element);
  element.chart = OfficeChart{.kind = ChartKind::Pie, .title = "Market share", .categories = {"Core", "Other"},
                              .values = {3, 1, -1, std::numeric_limits<double>::quiet_NaN()},
                              .show_data_labels = true};
  pres.slides.back().elements.push_back(element);
  auto& table = pres.slides.front().elements.emplace_back();
  table.kind = SlideElementKind::Table;
  table.x_pt = 60;
  table.y_pt = 345;
  table.width_pt = 650;
  table.height_pt = 25;
  auto& cell = table.table.emplace().rows.emplace_back().cells.emplace_back();
  cell.paragraphs.emplace_back().runs.emplace_back().text = "Source data";

  auto printable = BuildPrintableDocument(doc);
  pres.slides.clear();
  auto pages = printable.paginate({.paper_size = {260, 260}, .printable_area = {20, 40, 200, 180}});
  EXPECT(pages.Succeeded() && pages.Value().size() == 2);
  if (!pages.Succeeded() || pages.Value().size() != 2) return;

  for (std::size_t i = 0; i < pages.Value().size(); ++i) {
    Drawing drawing;
    PaintContext paint(drawing, {0, 0, 260, 260});
    pages.Value()[i](paint);
    paint.Finish();

    std::vector<Rect> bars;
    std::string text;
    bool fitted = false;
    for (const auto& command : drawing.Commands()) {
      if (auto* push = std::get_if<PushTransformCommand>(&command)) {
        fitted |= push->transform == Transform2D{.m11 = 0.25F, .m22 = 0.25F, .translate_x = 20, .translate_y = 80};
      } else if (auto* fill = std::get_if<FillPathCommand>(&command)) {
        if (fill->brush == Brush(Color::Rgb(20, 108, 148))) bars.push_back(fill->path.Bounds());
      } else if (auto* label = std::get_if<DrawTextCommand>(&command)) {
        text += label->text.PlainText() + "\n";
      }
    }
    EXPECT(fitted);
    EXPECT(text.find("Internal review") != std::string::npos);
    if (i == 0) {
      EXPECT(text.find("Net change") != std::string::npos);
      EXPECT(text.find("Source data") != std::string::npos);
      EXPECT(bars.size() == 2);
      if (bars.size() == 2) EXPECT(Near(bars[0].y + bars[0].height, bars[1].y));
    } else {
      EXPECT(text.find("Market share") != std::string::npos);
      EXPECT(text.find("Core 75%") != std::string::npos);
    }
  }
}

void TestMixedRunStyles() {
  OfficeController c(OfficeDocument::CreatePresentation());
  auto presentation = c.Presentation();
  EXPECT(presentation.AddTextBox("Alpha"));
  const auto a = presentation.SelectedElementIndex().value();
  EXPECT(presentation.AddTextBox("Beta"));
  const auto b = presentation.SelectedElementIndex().value();
  const auto bold = [&](std::size_t index) { return ActiveSlide(c).elements[index].paragraphs[0].runs[0].bold; };
  if (bold(a) == bold(b)) EXPECT(presentation.ToggleSelectedElementBold());
  EXPECT(bold(a) != bold(b));
  presentation.SetSelectedElements({a, b});
  EXPECT(presentation.ToggleSelectedElementBold());
  EXPECT(bold(a) && bold(b));
  EXPECT(presentation.ToggleSelectedElementBold());
  EXPECT(!bold(a) && !bold(b));
  EXPECT(c.Undo());
  EXPECT(bold(a) && bold(b));
}

void TestSlideRichTextShapesGroupTableChartsAndRoundTrip() {
  OfficeDocument doc = OfficeDocument::CreatePresentation("Q4 Launch");
  OfficeController c(doc);

  // 1. Rich text & bullets on TextBox + borderless appearance
  EXPECT(c.Presentation().AddTextBox("First milestone\nSecond milestone"));
  const std::size_t tb_idx = *c.Presentation().SelectedElementIndex();
  EXPECT(c.Presentation().EditElementText(tb_idx, "Alpha point\nBeta point"));
  EXPECT(c.Presentation().ToggleSelectedElementBold());
  EXPECT(c.Presentation().ToggleSelectedElementItalic());
  EXPECT(c.Presentation().ToggleSelectedElementUnderline());
  EXPECT(c.Presentation().ToggleSelectedElementBullets(false));
  EXPECT(c.Presentation().SetSelectedElementAppearance({.opacity = 0.85, .has_shadow = true, .dashed_stroke = true, .borderless = true}));
  {
    const auto& el = ActiveSlide(c).elements[tb_idx];
    EXPECT(el.paragraphs.size() == 2);
    EXPECT(el.paragraphs[0].list.has_value() && !el.paragraphs[0].list->is_ordered);
    EXPECT(el.paragraphs[0].runs[0].bold && el.paragraphs[0].runs[0].italic && el.paragraphs[0].runs[0].underline);
    EXPECT(el.borderless && el.has_shadow && el.dashed_stroke);
    EXPECT(std::fabs(el.opacity - 0.85) < 1e-4);
  }

  // 2. New vector shapes (Line, DoubleArrow, Connector) + gradient fill
  EXPECT(c.Presentation().AddShape(SlideShapeKind::Line));
  const std::size_t line_idx = *c.Presentation().SelectedElementIndex();
  EXPECT(c.Presentation().AddShape(SlideShapeKind::DoubleArrow, "Sync"));
  const std::size_t darr_idx = *c.Presentation().SelectedElementIndex();
  EXPECT(c.Presentation().SetSelectedElementAppearance({.opacity = 0.9, .has_shadow = true, .dashed_stroke = true, .gradient_end_rgb = std::string("2B579A")}));
  EXPECT(c.Presentation().AddShape(SlideShapeKind::Connector));
  const std::size_t conn_idx = *c.Presentation().SelectedElementIndex();
  EXPECT(ActiveSlide(c).elements[line_idx].shape_kind == SlideShapeKind::Line);
  EXPECT(ActiveSlide(c).elements[darr_idx].shape_kind == SlideShapeKind::DoubleArrow);
  EXPECT(ActiveSlide(c).elements[conn_idx].shape_kind == SlideShapeKind::Connector);

  // 3. Group / Ungroup & synchronized group move
  const double darr_x0 = ActiveSlide(c).elements[darr_idx].x_pt;
  const double conn_x0 = ActiveSlide(c).elements[conn_idx].x_pt;
  c.Presentation().SetSelectedElements({darr_idx, conn_idx});
  EXPECT(c.Presentation().GroupSelectedElements());
  EXPECT(!ActiveSlide(c).elements[darr_idx].group_id.empty());
  EXPECT(ActiveSlide(c).elements[darr_idx].group_id == ActiveSlide(c).elements[conn_idx].group_id);
  // Moving only darr_idx automatically translates conn_idx too because they share group_id
  EXPECT(c.Presentation().MoveElementsBy({darr_idx}, 40.0, 15.0));
  EXPECT(std::fabs(ActiveSlide(c).elements[darr_idx].x_pt - (darr_x0 + 40.0)) < 0.1);
  EXPECT(std::fabs(ActiveSlide(c).elements[conn_idx].x_pt - (conn_x0 + 40.0)) < 0.1);

  // Ungroup restores independent movement
  c.Presentation().SelectElement(darr_idx);
  EXPECT(c.Presentation().UngroupSelectedElements());
  EXPECT(ActiveSlide(c).elements[darr_idx].group_id.empty());
  EXPECT(ActiveSlide(c).elements[conn_idx].group_id.empty());
  // Re-group for PPTX round-trip persistence check
  c.Presentation().SetSelectedElements({darr_idx, conn_idx});
  EXPECT(c.Presentation().GroupSelectedElements());
  const std::string saved_gid = ActiveSlide(c).elements[darr_idx].group_id;

  // 4. PPT Table add/delete row/col, cell fill, and merge
  EXPECT(c.Presentation().AddTable(2, 3));
  const std::size_t tbl_idx = *c.Presentation().SelectedElementIndex();
  EXPECT(c.Presentation().InsertTableRow(tbl_idx, 1, true));
  EXPECT(c.Presentation().InsertTableColumn(tbl_idx, 2, true));
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->rows.size() == 3);
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->ColCount() == 4);
  EXPECT(c.Presentation().DeleteTableColumn(tbl_idx, 3));
  EXPECT(c.Presentation().SetTableCellFill(tbl_idx, 1, 0, "E8F5EE"));
  EXPECT(c.Presentation().EditActiveTableCell(tbl_idx, 1, 0, "Total"));
  EXPECT(c.Presentation().EditActiveTableCell(tbl_idx, 1, 1, "98%"));
  EXPECT(c.Presentation().MergeTableCells(tbl_idx, {1, 0, 1, 1}));
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->rows[1].cells[0].col_span == 2);
  EXPECT(ActiveSlide(c).elements[tbl_idx].table->rows[1].cells[1].is_merged_continuation);

  // 5. PPT Embedded Chart insert & edit
  EXPECT(c.Presentation().AddChart(ChartKind::Bar, "Adoption"));
  const std::size_t chart_idx = *c.Presentation().SelectedElementIndex();
  EXPECT(c.Presentation().EditChart(chart_idx, "ARR Trajectory", ChartKind::Pie, {"Core", "Enterprise", "OEM"}, {45.0, 35.0, 20.0}, true));

  // 6. Full PPTX round-trip verification
  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const Presentation* pres = reopened.Value().AsPresentation();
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
  c.Presentation().AddSlide("Roadmap", "Q1 -> Q4 execution");
  c.Presentation().SetActiveSlide(1);
  EXPECT(c.Presentation().SetTransition(SlideTransitionEffect::Wipe));
  EXPECT(c.Presentation().AddShape(SlideShapeKind::RoundedRect, "Step 1"));
  EXPECT(c.Presentation().SetSelectedElementAnimation(EntranceAnimation::FlyIn));
  EXPECT(c.Presentation().AddShape(SlideShapeKind::Badge, "Step 2"));
  EXPECT(c.Presentation().SetSelectedElementAnimation(EntranceAnimation::Fade));

  SlideMaster master;
  master.logo_text = "HUXERUI";
  master.header_text = "Confidential";
  master.footer_text = "Copyright 2026";
  master.accent_rgb = "2B579A";
  master.background_rgb = "F8FAFC";
  master.font_family = "Calibri";
  master.show_slide_number = false;
  EXPECT(c.Presentation().UpdateSlideMaster(master));
  EXPECT(c.Document()->AsPresentation()->master == master);

  EXPECT(!c.Presentation().PresenterViewMode());
  c.Presentation().SetPresenterViewMode(true);
  EXPECT(c.Presentation().PresenterViewMode());
  c.Presentation().SetPresenting(true);
  EXPECT(c.Presentation().IsPresenting());
  c.Presentation().SetPresenting(false);
  EXPECT(!c.Presentation().IsPresenting());

  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const Presentation* pres = reopened.Value().AsPresentation();
  EXPECT(pres != nullptr && pres->slides.size() == 2);
  EXPECT(pres->master.logo_text == "HUXERUI");
  EXPECT(pres->master.header_text == "Confidential");
  EXPECT(pres->master.footer_text == "Copyright 2026");
  EXPECT(pres->master.accent_rgb == "2B579A");
  EXPECT(pres->master.background_rgb == "F8FAFC");
  EXPECT(pres->master.font_family == "Calibri");
  EXPECT(!pres->master.show_slide_number);
  EXPECT(pres->slides[1].transition == SlideTransitionEffect::Wipe);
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
  TestSlideDrawingStyles();
  TestNestedSlideGroups();
  TestPrintedSlideCharts();
  TestMixedRunStyles();
  std::printf("Running TestSlideRichTextShapesGroupTableChartsAndRoundTrip...\n");
  TestSlideRichTextShapesGroupTableChartsAndRoundTrip();
  std::printf("Running TestSlideAnimationsMasterPresenterAndRoundTrip...\n");
  TestSlideAnimationsMasterPresenterAndRoundTrip();
}

} // namespace office_test
