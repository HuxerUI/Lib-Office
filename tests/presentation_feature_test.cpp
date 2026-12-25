#include "test_support.h"

#include "editor/rich_text.h"
#include "render/slide_theme.h"
#include "ooxml/zip.h"

#include <huxerui/paint.h>

#include <cmath>
#include <cstring>
#include <limits>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

const Slide& ActiveSlide(const OfficeController& c) {
  return c.Document()->AsPresentation()->slides[c.Presentation().ActiveSlideIndex()];
}

TEST_CASE("Paragraph editing preserves mixed runs and inherits slide list formatting", "[presentation][text]") {
  using namespace huxerui::office::internal;
  OfficeParagraph original;
  original.list = ListInfo{.is_ordered = true, .level = 2};
  original.indent_left_pt = 30;
  original.runs = {{.text = "A", .east_asia_font = "First"},
                   {.text = "\U0001F600B", .east_asia_font = "Second"}};
  std::vector<OfficeParagraph> paragraphs{original};
  ReplaceNestedRange(paragraphs, ParagraphBreakStyle::Inherit, 3, 3, "\n", {});
  REQUIRE(paragraphs.size() == 2);
  CHECK(paragraphs.front().runs.size() == 2);
  CHECK(paragraphs.back().runs.front().east_asia_font == "Second");
  CHECK(paragraphs.back().list == original.list);
  CHECK(paragraphs.back().indent_left_pt == 30);
  ReplaceNestedRange(paragraphs, ParagraphBreakStyle::SoftBreak, 1, 4, "\n", {});
  REQUIRE(paragraphs.size() == 1);
  CHECK(paragraphs.front().PlainText() == "A\nB");
  CHECK(paragraphs.front().runs.back().east_asia_font == "Second");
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
  const auto& out = opened->AsPresentation()->slides.front().elements;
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
  const auto& outer = opened->AsPresentation()->slides.front().elements.back();
  EXPECT(outer.child_x_pt == -10 && outer.child_height_pt == 120 && outer.flip_vertical);
  EXPECT(outer.children.size() == 1 && outer.children.front().children.size() == 1);
  const auto& pic = outer.children.front().children.front();
  EXPECT(pic.x_pt == -5 && pic.y_pt == 0 && pic.width_pt == 6 && pic.height_pt == 5);
  EXPECT(pic.crop == picture.crop && pic.stroke_rgb == picture.stroke_rgb && pic.has_shadow);
  EXPECT(!pic.image_id.empty() && opened->SaveToBytes().Succeeded());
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
  EXPECT(pages.Succeeded() && pages->size() == 2);
  if (!pages.Succeeded() || pages->size() != 2) return;

  for (std::size_t i = 0; i < pages->size(); ++i) {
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
  const Presentation* pres = reopened->AsPresentation();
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
  const Presentation* pres = reopened->AsPresentation();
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

void TestSlideHyperlinkEastAsiaAndCommentAuthorsRoundTrip() {
  OfficeDocument doc = OfficeDocument::CreatePresentation("Fidelity Deck");
  auto* pres = doc.AsPresentation();
  EXPECT(pres != nullptr && !pres->slides.empty());
  auto& slide = pres->slides.front();

  SlideElement link_box;
  link_box.kind = SlideElementKind::TextBox;
  link_box.x_pt = 60.0;
  link_box.y_pt = 160.0;
  link_box.width_pt = 420.0;
  link_box.height_pt = 80.0;
  link_box.paragraphs.push_back(OfficeParagraph{
      .runs = {OfficeRun{.text = "HuxerUI 文档",
                         .font_family = "Calibri",
                         .east_asia_font = "Microsoft YaHei",
                         .hyperlink = "https://huxerui.dev/docs"}}});
  slide.elements.push_back(std::move(link_box));

  // Table with vertical merge
  OfficeTable tbl;
  tbl.rows.resize(2);
  tbl.rows[0].cells.resize(2);
  tbl.rows[1].cells.resize(2);
  tbl.rows[0].cells[0].row_span = 2;
  tbl.rows[0].cells[0].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "MergedV"}}});
  tbl.rows[0].cells[1].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "R0C1"}}});
  tbl.rows[1].cells[0].is_merged_continuation = true;
  tbl.rows[1].cells[1].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "R1C1"}}});
  slide.elements.push_back(SlideElement{
      .kind = SlideElementKind::Table, .x_pt = 60.0, .y_pt = 260.0, .width_pt = 420.0, .height_pt = 120.0, .table = tbl});

  slide.comments.push_back(OfficeComment{.author = "Alice", .text = "First note"});
  slide.comments.push_back(OfficeComment{.author = "Bob", .text = "Second note"});

  auto bytes = doc.SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rs = reopened->AsPresentation()->slides.front();
  bool found_link = false;
  bool found_vmerge = false;
  for (const auto& el : rs.elements) {
    for (const auto& p : el.paragraphs) {
      for (const auto& r : p.runs) {
        if (r.hyperlink == "https://huxerui.dev/docs" && r.east_asia_font == "Microsoft YaHei") {
          found_link = true;
        }
      }
    }
    if (el.kind == SlideElementKind::Table && el.table && el.table->rows.size() == 2) {
      if (el.table->rows[0].cells[0].row_span == 2 && el.table->rows[1].cells[0].is_merged_continuation) {
        found_vmerge = true;
      }
    }
  }
  EXPECT(found_link);
  EXPECT(found_vmerge);
  EXPECT(rs.comments.size() == 2 && rs.comments[0].author == "Alice" && rs.comments[1].author == "Bob");
}

void TestPhase4ExpandedShapesRichTextGridAndTimingRoundTrip() {
  OfficeDocument doc = OfficeDocument::CreatePresentation("Phase 4 Deck");
  OfficeController c(doc);
  auto ppt = c.Presentation();

  // 1. Slide alignment gridlines toggle
  EXPECT(!ppt.ShowSlideGrid());
  ppt.SetShowSlideGrid(true);
  EXPECT(ppt.ShowSlideGrid());

  // 2. Expanded vector shapes + Pulse/FadeOut animations
  EXPECT(ppt.AddShape(SlideShapeKind::Triangle, "Peak"));
  EXPECT(ppt.SetSelectedElementAnimation(EntranceAnimation::Pulse));
  EXPECT(ppt.AddShape(SlideShapeKind::Diamond, "Gate"));
  EXPECT(ppt.SetSelectedElementAnimation(EntranceAnimation::FadeOut));
  EXPECT(ppt.AddShape(SlideShapeKind::Star5, "Star"));
  EXPECT(ppt.AddShape(SlideShapeKind::CalloutRect, "Note"));
  EXPECT(ppt.AddShape(SlideShapeKind::Cloud, "Cloud"));

  // 3. Mixed-run preservation inside EditElementText
  {
    OfficeDocument d = *c.Document();
    auto& els = d.AsPresentation()->slides[0].elements;
    SlideElement rich_box{
        .kind = SlideElementKind::TextBox, .name = "RichBox",
        .x_pt = 80.0, .y_pt = 120.0, .width_pt = 360.0, .height_pt = 80.0,
        .paragraphs = {OfficeParagraph{.runs = {
            OfficeRun{.text = "Hello ", .bold = true, .color_rgb = "D24726"},
            OfficeRun{.text = "World", .italic = true, .hyperlink = "https://huxerui.dev"},
        }}},
    };
    els.push_back(std::move(rich_box));
    c.Load(std::move(d));
  }
  const std::size_t rich_idx = ActiveSlide(c).elements.size() - 1;
  EXPECT(ppt.EditElementText(rich_idx, "Hello HuxerUI World"));
  const auto& edited_runs = ActiveSlide(c).elements[rich_idx].paragraphs.front().runs;
  EXPECT(edited_runs.size() >= 2);
  bool kept_bold_red = false;
  bool kept_link = false;
  for (const auto& r : edited_runs) {
    if (r.bold && r.color_rgb == "D24726") kept_bold_red = true;
    if (r.hyperlink == "https://huxerui.dev") kept_link = true;
  }
  EXPECT(kept_bold_red && kept_link);

  // 4. Round-trip expanded shapes + native <p:timing> animation XML
  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  auto slide_xml_bytes = pkg->ReadPart("ppt/slides/slide1.xml");
  EXPECT(slide_xml_bytes.Succeeded());
  std::string sxml(reinterpret_cast<const char*>(slide_xml_bytes->data()), slide_xml_bytes->size());
  EXPECT(sxml.find("<p:timing>") != std::string::npos);
  EXPECT(sxml.find("presetClass=\"emph\"") != std::string::npos);
  EXPECT(sxml.find("presetClass=\"exit\"") != std::string::npos);

  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& els = reopened->AsPresentation()->slides.front().elements;
  bool has_tri = false, has_dia = false, has_star = false, has_callout = false, has_cloud = false;
  for (const auto& el : els) {
    if (el.shape_kind == SlideShapeKind::Triangle && el.entrance_animation == EntranceAnimation::Pulse) has_tri = true;
    if (el.shape_kind == SlideShapeKind::Diamond && el.entrance_animation == EntranceAnimation::FadeOut) has_dia = true;
    if (el.shape_kind == SlideShapeKind::Star5) has_star = true;
    if (el.shape_kind == SlideShapeKind::CalloutRect) has_callout = true;
    if (el.shape_kind == SlideShapeKind::Cloud) has_cloud = true;
  }
  EXPECT(has_tri && has_dia && has_star && has_callout && has_cloud);
}

void TestStage8AnimationTimelineAndTimingRoundTrip() {
  OfficeController c(OfficeDocument::CreatePresentation("Timeline Deck"));
  auto ppt = c.Presentation();
  EXPECT(ppt.AddShape(SlideShapeKind::RoundedRect, "Step A"));
  const std::size_t idx_a = ActiveSlide(c).elements.size() - 1;
  ppt.SelectElement(idx_a);
  EXPECT(ppt.SetSelectedElementAnimation(EntranceAnimation::Fade));
  EXPECT(ppt.SetSelectedElementAnimationTiming(AnimationTrigger::OnClick, 500, 0));

  EXPECT(ppt.AddShape(SlideShapeKind::Ellipse, "Step B"));
  const std::size_t idx_b = ActiveSlide(c).elements.size() - 1;
  ppt.SelectElement(idx_b);
  EXPECT(ppt.SetSelectedElementAnimation(EntranceAnimation::FlyIn));
  EXPECT(ppt.SetSelectedElementAnimationTiming(AnimationTrigger::WithPrevious, 750, 250));

  EXPECT(ppt.AddShape(SlideShapeKind::Diamond, "Step C"));
  const std::size_t idx_c = ActiveSlide(c).elements.size() - 1;
  ppt.SelectElement(idx_c);
  EXPECT(ppt.SetSelectedElementAnimation(EntranceAnimation::Pulse));
  EXPECT(ppt.SetSelectedElementAnimationTiming(AnimationTrigger::AfterPrevious, 1000, 100));

  // Reorder Step C earlier twice so playback order becomes C(1), A(2), B(3)
  EXPECT(ppt.MoveElementAnimationOrder(idx_c, -1));
  EXPECT(ppt.MoveElementAnimationOrder(idx_c, -1));
  EXPECT(ActiveSlide(c).elements[idx_c].animation_order == 1);
  EXPECT(ActiveSlide(c).elements[idx_a].animation_order == 2);
  EXPECT(ActiveSlide(c).elements[idx_b].animation_order == 3);

  // Undo restores previous order
  EXPECT(c.Undo());
  EXPECT(ActiveSlide(c).elements[idx_c].animation_order == 2);
  EXPECT(c.Redo());
  EXPECT(ActiveSlide(c).elements[idx_c].animation_order == 1);

  // Round-trip through native <p:timing> + descr metadata
  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  auto sxml_b = pkg->ReadPart("ppt/slides/slide1.xml");
  EXPECT(sxml_b.Succeeded());
  std::string sxml(reinterpret_cast<const char*>(sxml_b->data()), sxml_b->size());
  EXPECT(sxml.find("nodeType=\"withEffect\"") != std::string::npos);
  EXPECT(sxml.find("nodeType=\"afterEffect\"") != std::string::npos);
  EXPECT(sxml.find("dur=\"750\"") != std::string::npos);
  EXPECT(sxml.find("delay=\"250\"") != std::string::npos);

  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& els = reopened->AsPresentation()->slides.front().elements;
  bool ok_a = false, ok_b = false, ok_c = false;
  for (const auto& el : els) {
    if (el.shape_kind == SlideShapeKind::RoundedRect && el.animation_order == 2 &&
        el.animation_trigger == AnimationTrigger::OnClick && el.animation_duration_ms == 500) {
      ok_a = true;
    }
    if (el.shape_kind == SlideShapeKind::Ellipse && el.animation_order == 3 &&
        el.animation_trigger == AnimationTrigger::WithPrevious &&
        el.animation_duration_ms == 750 && el.animation_delay_ms == 250) {
      ok_b = true;
    }
    if (el.shape_kind == SlideShapeKind::Diamond && el.animation_order == 1 &&
        el.animation_trigger == AnimationTrigger::AfterPrevious &&
        el.animation_duration_ms == 1000 && el.animation_delay_ms == 100) {
      ok_c = true;
    }
  }
  EXPECT(ok_a && ok_b && ok_c);
}

void TestCustomGeometryAndSmartArtRoundTrip() {
  // Build a minimal valid PPTX base, then inject a <a:custGeom> shape + hyperlink and two SmartArt diagrams
  // (slide 1: drawing1.xml via dataModelExt/@relId; slide 2: data2.xml ptLst fallback without drawing xml).
  auto base = OfficeDocument::CreatePresentation("CustomGeomAndSmartArt");
  OfficeController bc(base);
  bc.Presentation().AddSlide();
  auto base_bytes = bc.Document()->SaveToBytes();
  EXPECT(base_bytes.Succeeded());

  auto base_pkg = OfficePackage::Open(base_bytes.Value());
  EXPECT(base_pkg.Succeeded());

  // Re-pack all existing parts, overriding slide1.xml, slide1.xml.rels, slide2.xml, slide2.xml.rels,
  // and adding ppt/diagrams/data1.xml, ppt/diagrams/drawing1.xml, ppt/diagrams/data2.xml.
  std::vector<internal::ZipWriteEntry> entries;

  const std::string slide1_xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="CustomWave">
            <a:hlinkClick r:id="rIdH1"/>
          </p:cNvPr>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1371600"/></a:xfrm>
          <a:custGeom>
            <a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>
            <a:rect l="0" t="0" r="r" b="b"/>
            <a:pathLst>
              <a:path w="200" h="100">
                <a:moveTo><a:pt x="0" y="50"/></a:moveTo>
                <a:lnTo><a:pt x="60" y="10"/></a:lnTo>
                <a:cubicBezTo><a:pt x="80" y="0"/><a:pt x="120" y="100"/><a:pt x="140" y="50"/></a:cubicBezTo>
                <a:quadBezTo><a:pt x="170" y="20"/><a:pt x="190" y="50"/></a:quadBezTo>
                <a:arcTo wR="10" hR="10" stAng="0" swAng="5400000"/>
                <a:close/>
              </a:path>
            </a:pathLst>
          </a:custGeom>
          <a:solidFill><a:srgbClr val="2563EB"/></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="1E3A8A"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Wave</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="3" name="SmartArtFlow"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="914400" y="2743200"/><a:ext cx="5486400" cy="1828800"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
            <dgm:relIds r:dm="rIdD1"/>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>)";

  const std::string slide1_rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://huxerui.dev" TargetMode="External"/>
  <Relationship Id="rIdD1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
  <Relationship Id="rIdDr1" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/>
</Relationships>)";

  const std::string data1_xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram">
  <dgm:ptLst/>
  <dgm:extLst>
    <dgm:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}">
      <dsp:dataModelExt relId="rIdDr1"/>
    </dgm:ext>
  </dgm:extLst>
</dgm:dataModel>)";

  const std::string drawing1_xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dsp:spTree>
    <dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr>
    <dsp:grpSpPr/>
    <dsp:sp modelId="n1">
      <dsp:nvSpPr><dsp:cNvPr id="10" name="Node1"/><dsp:cNvSpPr/></dsp:nvSpPr>
      <dsp:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="2286000" cy="914400"/></a:xfrm>
        <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="10B981"/></a:solidFill>
      </dsp:spPr>
      <dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Discover</a:t></a:r></a:p></dsp:txBody>
    </dsp:sp>
    <dsp:sp modelId="n2">
      <dsp:nvSpPr><dsp:cNvPr id="11" name="Node2"/><dsp:cNvSpPr/></dsp:nvSpPr>
      <dsp:spPr>
        <a:xfrm><a:off x="2743200" y="0"/><a:ext cx="2286000" cy="914400"/></a:xfrm>
        <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="3B82F6"/></a:solidFill>
      </dsp:spPr>
      <dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Deliver</a:t></a:r></a:p></dsp:txBody>
    </dsp:sp>
  </dsp:spTree>
</dsp:drawing>)";

  const std::string slide2_xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="4" name="SmartArtFallback"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="1828800"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
            <dgm:relIds r:dm="rIdD2"/>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>)";

  const std::string slide2_rels = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdD2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data2.xml"/>
</Relationships>)";

  const std::string data2_xml = R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst>
    <dgm:pt modelId="doc" type="doc"/>
    <dgm:pt modelId="p1" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="p2" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Build</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="p3" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Ship</a:t></a:r></a:p></dgm:t></dgm:pt>
  </dgm:ptLst>
</dgm:dataModel>)";

  auto add_str = [&](const std::string& path, const std::string& content) {
    internal::ZipWriteEntry e;
    e.path = path;
    e.data.resize(content.size());
    if (!content.empty()) std::memcpy(e.data.data(), content.data(), content.size());
    entries.push_back(std::move(e));
  };

  for (const auto& path : base_pkg->PartNames()) {
    if (path == "ppt/slides/slide1.xml" || path == "ppt/slides/_rels/slide1.xml.rels" ||
        path == "ppt/slides/slide2.xml" || path == "ppt/slides/_rels/slide2.xml.rels") {
      continue;
    }
    auto part = base_pkg->ReadPart(path);
    EXPECT(part.Succeeded());
    internal::ZipWriteEntry e;
    e.path = path;
    e.data.assign(part->begin(), part->end());
    entries.push_back(std::move(e));
  }
  add_str("ppt/slides/slide1.xml", slide1_xml);
  add_str("ppt/slides/_rels/slide1.xml.rels", slide1_rels);
  add_str("ppt/slides/slide2.xml", slide2_xml);
  add_str("ppt/slides/_rels/slide2.xml.rels", slide2_rels);
  add_str("ppt/diagrams/data1.xml", data1_xml);
  add_str("ppt/diagrams/drawing1.xml", drawing1_xml);
  add_str("ppt/diagrams/data2.xml", data2_xml);
  auto custom_pptx = internal::BuildZipArchive(entries);
  EXPECT(custom_pptx.Succeeded());

  // 1. Parse and inspect custom geometry + hyperlink + both SmartArt variants
  auto opened = OfficeDocument::Open(custom_pptx.Value());
  EXPECT(opened.Succeeded());
  const auto* pres = opened->AsPresentation();
  EXPECT(pres != nullptr && pres->slides.size() == 2);

  const auto& s1 = pres->slides[0].elements;
  EXPECT(s1.size() == 2);
  const auto& wave = s1[0];
  EXPECT(wave.hyperlink == "https://huxerui.dev");
  EXPECT(wave.custom_paths.size() == 1);
  EXPECT(Near(wave.custom_paths[0].width, 200.0));
  EXPECT(Near(wave.custom_paths[0].height, 100.0));
  EXPECT(wave.custom_paths[0].commands.size() == 6);
  EXPECT(wave.custom_paths[0].commands[0].op == CustomPathOp::MoveTo);
  EXPECT(wave.custom_paths[0].commands[1].op == CustomPathOp::LineTo);
  EXPECT(wave.custom_paths[0].commands[2].op == CustomPathOp::CubicTo);
  EXPECT(wave.custom_paths[0].commands[3].op == CustomPathOp::QuadTo);
  EXPECT(wave.custom_paths[0].commands[4].op == CustomPathOp::ArcTo);
  EXPECT(wave.custom_paths[0].commands[5].op == CustomPathOp::Close);

  const auto& smart1 = s1[1];
  EXPECT(smart1.kind == SlideElementKind::Diagram);
  EXPECT(smart1.children.size() == 2);
  EXPECT(smart1.children[0].PlainText() == "Discover");
  EXPECT(smart1.children[1].PlainText() == "Deliver");

  const auto& s2 = pres->slides[1].elements;
  EXPECT(s2.size() == 1);
  EXPECT(s2[0].kind == SlideElementKind::Diagram);
  EXPECT(s2[0].children.size() == 3);
  EXPECT(s2[0].children[0].PlainText() == "Plan");
  EXPECT(s2[0].children[1].PlainText() == "Build");
  EXPECT(s2[0].children[2].PlainText() == "Ship");

  // 2. Round-trip save & re-open
  auto resaved = opened->SaveToBytes();
  EXPECT(resaved.Succeeded());
  auto resaved_pkg = OfficePackage::Open(resaved.Value());
  EXPECT(resaved_pkg.Succeeded());
  auto rslide1 = resaved_pkg->ReadPart("ppt/slides/slide1.xml");
  EXPECT(rslide1.Succeeded());
  const std::string rs1_str(reinterpret_cast<const char*>(rslide1->data()), rslide1->size());
  EXPECT(rs1_str.find("<a:custGeom>") != std::string::npos);
  EXPECT(rs1_str.find("<a:cubicBezTo>") != std::string::npos);
  EXPECT(rs1_str.find("<a:quadBezTo>") != std::string::npos);
  EXPECT(rs1_str.find("<a:arcTo ") != std::string::npos);
  EXPECT(rs1_str.find("<p:grpSp>") != std::string::npos);

  auto reopened = OfficeDocument::Open(resaved.Value());
  EXPECT(reopened.Succeeded());
  const auto& rs1_els = reopened->AsPresentation()->slides[0].elements;
  EXPECT(rs1_els.size() == 2);
  EXPECT(rs1_els[0].custom_paths.size() == 1);
  EXPECT(rs1_els[0].custom_paths[0].commands.size() == 6);
  EXPECT(rs1_els[1].children.size() == 2);

  // 3. Export to PDF and verify 2 pages, URI link annotation, and vector content stream
  auto pdf = OfficeExporter::ToPdf(opened.Value());
  EXPECT(pdf.Succeeded());
  const std::string pdf_str(reinterpret_cast<const char*>(pdf->data()), pdf->size());
  EXPECT(pdf_str.find("https://huxerui.dev") != std::string::npos);
  EXPECT(pdf_str.find("/Subtype /Link") != std::string::npos);
  EXPECT(pdf_str.find("/Count 2") != std::string::npos);
  auto empty_pdf = OfficeExporter::ToPdf(base);
  EXPECT(empty_pdf.Succeeded());
  EXPECT(pdf->size() > empty_pdf->size());
}

void TestSlideMasterMorphMotionPathAudioAndPngHandoutExport() {
  std::printf("Running TestSlideMasterMorphMotionPathAudioAndPngHandoutExport...\n");
  OfficeDocument doc = OfficeDocument::CreatePresentation("LaunchDeck");
  OfficeController ctrl(std::move(doc));
  auto ppt = ctrl.Presentation();

  // 1. Visual Slide Master editing mode + shared master elements
  EXPECT(!ppt.SlideMasterEditMode());
  ppt.SetSlideMasterEditMode(true);
  EXPECT(ppt.SlideMasterEditMode());
  SlideElement brand_bar;
  brand_bar.kind = SlideElementKind::Shape;
  brand_bar.shape_kind = SlideShapeKind::Rectangle;
  brand_bar.name = "BrandRibbon";
  brand_bar.x_pt = 0.0;
  brand_bar.y_pt = 500.0;
  brand_bar.width_pt = 960.0;
  brand_bar.height_pt = 40.0;
  brand_bar.fill_rgb = "1E3A8A";
  auto midx = ppt.AddMasterElement(brand_bar);
  EXPECT(midx.has_value() && *midx == 0);
  brand_bar.fill_rgb = "0F172A";
  EXPECT(ppt.UpdateMasterElement(0, brand_bar));
  EXPECT(ctrl.Document()->AsPresentation()->master.elements.size() == 1);

  // 2. Morph transition + MotionPath animation + Embedded Audio
  EXPECT(ppt.AddShape(SlideShapeKind::Ellipse, "Rocket"));
  EXPECT(ppt.SetSelectedElementMotionPath(180.0, -60.0));
  OfficeAudio clip;
  clip.title = "Keynote Theme";
  clip.duration_text = "02:30";
  clip.mime_type = "audio/mpeg";
  clip.loop = true;
  clip.play_across_slides = true;
  clip.auto_play = true;
  Bytes fake_mp3(16, std::byte{0x49});
  EXPECT(ppt.AddAudio(clip, fake_mp3));

  EXPECT(ppt.AddSlide("Slide 2", "After Morph").has_value());
  EXPECT(ppt.SetTransition(SlideTransitionEffect::Morph));
  EXPECT(ppt.AddSlide("Slide 3", "Handout Grid").has_value());
  EXPECT(ppt.AddSlide("Slide 4", "Closing").has_value());

  // 3. Round-trip PPTX save & reopen
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto* rp = reopened->AsPresentation();
  EXPECT(rp != nullptr && rp->slides.size() == 4);
  EXPECT(rp->master.elements.size() == 1);
  EXPECT(rp->master.elements[0].fill_rgb == "0F172A");
  EXPECT(rp->slides[1].transition == SlideTransitionEffect::Morph);
  bool found_motion = false, found_audio = false;
  for (const auto& el : rp->slides[0].elements) {
    if (el.entrance_animation == EntranceAnimation::MotionPath &&
        Near(el.motion_dx_pt, 180.0) && Near(el.motion_dy_pt, -60.0)) {
      found_motion = true;
    }
    if (el.kind == SlideElementKind::Audio && el.audio &&
        el.audio->title == "Keynote Theme" && el.audio->loop &&
        el.audio->play_across_slides && el.audio->auto_play) {
      found_audio = true;
    }
  }
  EXPECT(found_motion && found_audio);

  // 4. PNG Slide Export via stb_image_write (verify valid PNG signature 89 50 4E 47 0D 0A 1A 0A)
  auto png = OfficeExporter::SlideToPng(*ctrl.Document(), 0, 640, 360);
  EXPECT(png.Succeeded() && png->size() > 100);
  EXPECT(static_cast<unsigned char>(png.Value()[0]) == 0x89 &&
         static_cast<unsigned char>(png.Value()[1]) == 'P' &&
         static_cast<unsigned char>(png.Value()[2]) == 'N' &&
         static_cast<unsigned char>(png.Value()[3]) == 'G');

  // 5. Handout PDF Export (4 slides per page -> 1 portrait PDF page for 4 slides!)
  PdfExportOptions hopt;
  hopt.handout_slides_per_page = 4;
  auto hpdf = OfficeExporter::ToPdf(*ctrl.Document(), hopt);
  EXPECT(hpdf.Succeeded());
  const std::string hpdf_str(reinterpret_cast<const char*>(hpdf->data()), hpdf->size());
  EXPECT(hpdf_str.find("/Count 1") != std::string::npos);

  EXPECT(ppt.DeleteMasterElement(0));
  EXPECT(ctrl.Document()->AsPresentation()->master.elements.empty());
}

void TestPresentationSafetyAndAddImageRegressions() {
  std::printf("Running TestPresentationSafetyAndAddImageRegressions...\n");
  OfficeDocument doc = OfficeDocument::CreatePresentation("SafetyDeck");
  OfficeController ctrl(std::move(doc));
  auto ppt = ctrl.Presentation();

  // 1. AddImage preserves element name (no use-after-move on asset.alt_text)
  Bytes fake_png = {std::byte{0x89}, std::byte{0x50}, std::byte{0x4E}, std::byte{0x47}};
  EXPECT(ppt.AddImage(fake_png, "hero.png", "Hero Banner"));
  const auto& els = ctrl.Document()->AsPresentation()->slides[0].elements;
  EXPECT(!els.empty() && els.back().name == "Hero Banner");

  // 2. OOB MoveElementsBy rolls back undo cleanly
  const bool can_undo_before = ctrl.CanUndo();
  EXPECT(!ppt.MoveElementsBy({999}, 10.0, 10.0));
  EXPECT(ctrl.CanUndo() == can_undo_before);

  // 3. SlideToPng handles NaN / extreme element coordinates safely
  OfficeDocument nan_deck = OfficeDocument::CreatePresentation("NaNDeck");
  SlideElement bad;
  bad.kind = SlideElementKind::Shape;
  bad.x_pt = std::numeric_limits<double>::quiet_NaN();
  bad.y_pt = 1e12;
  bad.width_pt = 1e12;
  bad.height_pt = -50.0;
  bad.fill_rgb = "2563EB";
  nan_deck.AsPresentation()->slides[0].elements.push_back(std::move(bad));
  auto png = OfficeExporter::SlideToPng(nan_deck, 0, 320, 180);
  EXPECT(png.Succeeded() && png->size() > 64);
}

void TestAnimationTimelinePlaybackPreview() {
  std::printf("Running TestAnimationTimelinePlaybackPreview...\n");
  OfficeDocument doc = OfficeDocument::CreatePresentation("AnimPreviewDeck");
  OfficeController ctrl(std::move(doc));
  auto ppt = ctrl.Presentation();

  // No animations -> preview cannot start
  EXPECT(!ppt.StartAnimationPreview());
  EXPECT(Near(ppt.AnimationTimelineTotalMs(), 0.0));

  EXPECT(ppt.AddShape(SlideShapeKind::RoundedRect, "Step 1"));
  EXPECT(ppt.AddShape(SlideShapeKind::RoundedRect, "Step 1B"));
  EXPECT(ppt.AddShape(SlideShapeKind::RoundedRect, "Step 2"));
  const auto& els = ctrl.Document()->AsPresentation()->slides[0].elements;
  const std::size_t i1 = els.size() - 3;
  const std::size_t i2 = els.size() - 2;
  const std::size_t i3 = els.size() - 1;

  // Step 1: Fade (400ms, OnClick) + Step 1B: FlyIn (300ms, AfterPrevious, +100ms delay) -> step1 = 800ms
  // Step 2: MotionPath (500ms, OnClick) -> +250ms inter-step gap + 500ms = 1550ms total
  ppt.SelectElement(i1);
  EXPECT(ppt.SetSelectedElementAnimation(EntranceAnimation::Fade));
  EXPECT(ppt.SetSelectedElementAnimationTiming(AnimationTrigger::OnClick, 400, 0));

  ppt.SelectElement(i2);
  EXPECT(ppt.SetSelectedElementAnimation(EntranceAnimation::FlyIn));
  EXPECT(ppt.SetSelectedElementAnimationTiming(AnimationTrigger::AfterPrevious, 300, 100));

  ppt.SelectElement(i3);
  EXPECT(ppt.SetSelectedElementMotionPath(120.0, 0.0));
  EXPECT(ppt.SetSelectedElementAnimationTiming(AnimationTrigger::OnClick, 500, 0));

  EXPECT(Near(ppt.AnimationTimelineTotalMs(), 1550.0));
  EXPECT(ppt.StartAnimationPreview());
  EXPECT(ppt.IsAnimationPreviewPlaying());
  EXPECT(Near(ppt.AnimationPreviewElapsedMs(), 0.0));

  // Step halfway through timeline
  EXPECT(ppt.StepAnimationPreview(600.0));
  EXPECT(ppt.IsAnimationPreviewPlaying());
  EXPECT(Near(ppt.AnimationPreviewElapsedMs(), 600.0));

  // Seek near end, then step past completion -> auto-stops cleanly
  EXPECT(ppt.SeekAnimationPreview(1400.0));
  EXPECT(Near(ppt.AnimationPreviewElapsedMs(), 1400.0));
  EXPECT(!ppt.StepAnimationPreview(300.0));
  EXPECT(!ppt.IsAnimationPreviewPlaying());
  EXPECT(Near(ppt.AnimationPreviewElapsedMs(), 0.0));

  // Switching slide auto-stops active preview
  EXPECT(ppt.AddSlide("Slide 2").has_value());
  ppt.SetActiveSlide(0);
  EXPECT(ppt.StartAnimationPreview());
  ppt.SetActiveSlide(1);
  EXPECT(!ppt.IsAnimationPreviewPlaying());
}

void TestSlideMasterPlaceholderInheritanceAndReset() {
  std::printf("Running TestSlideMasterPlaceholderInheritanceAndReset...\n");
  OfficeDocument doc = OfficeDocument::CreatePresentation("MasterDeck");
  OfficeController ctrl(std::move(doc));
  auto ppt = ctrl.Presentation();
  EXPECT(ppt.AddSlide("Hero Title", "Body Line").has_value());

  SlideMaster m;
  m.logo_text = "ACME";
  m.footer_text = "Confidential 2026";
  m.background_rgb = "F8FAFC";
  m.accent_rgb = "1D4ED8";
  m.font_family = "Segoe UI";
  m.title_font_size_pt = 36.0;
  m.body_font_size_pt = 18.0;
  m.title_color_rgb = "0F172A";
  m.body_color_rgb = "334155";
  SlideElement title_ph;
  title_ph.kind = SlideElementKind::Title;
  title_ph.placeholder_type = "title";
  title_ph.x_pt = 48.0;
  title_ph.y_pt = 28.0;
  title_ph.width_pt = 864.0;
  title_ph.height_pt = 72.0;
  m.placeholders.push_back(title_ph);
  EXPECT(ppt.UpdateSlideMaster(m));

  // Override slide background & title formatting, then ResetSlidePlaceholdersToMaster()
  EXPECT(ppt.SetActiveSlideBackground("FEF3C7"));
  EXPECT(ppt.StyleElement(0, SlideElementStyle{.text_rgb = "DC2626", .font_size_pt = 14.0}));
  EXPECT(ppt.ResetSlidePlaceholdersToMaster());
  {
    const auto& sl = ctrl.Document()->AsPresentation()->slides[1];
    EXPECT(!sl.elements.empty());
    EXPECT(sl.background_rgb.empty());
    EXPECT(!sl.elements[0].font_size_pt.has_value());
    EXPECT(sl.elements[0].text_rgb.empty());
    EXPECT(Near(sl.elements[0].x_pt, 48.0));
    EXPECT(Near(sl.elements[0].width_pt, 864.0));
  }

  // Round-trip save & reopen verifies <p:txStyles> + master placeholders survive OOXML serialization
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  auto mpart = pkg->ReadPart("ppt/slideMasters/slideMaster1.xml");
  EXPECT(mpart.Succeeded());
  const std::string mxml(reinterpret_cast<const char*>(mpart->data()), mpart->size());
  EXPECT(mxml.find("<p:txStyles>") != std::string::npos);
  EXPECT(mxml.find("<p:titleStyle>") != std::string::npos);
  EXPECT(mxml.find("<p:bodyStyle>") != std::string::npos);
  EXPECT(mxml.find("type=\"title\"") != std::string::npos);

  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  const auto& rm = reopened->AsPresentation()->master;
  EXPECT(rm.title_font_size_pt.has_value() && Near(*rm.title_font_size_pt, 36.0));
  EXPECT(rm.body_font_size_pt.has_value() && Near(*rm.body_font_size_pt, 18.0));
  EXPECT(rm.title_color_rgb == "0F172A");
  EXPECT(rm.body_color_rgb == "334155");
  EXPECT(rm.font_family == "Segoe UI");
  const SlideElement* rtitle_ph = rm.FindPlaceholder("title");
  EXPECT(rtitle_ph != nullptr);
  if (rtitle_ph) EXPECT(Near(rtitle_ph->width_pt, 864.0));
}

void TestEditableSmartArtLayoutsNodesAndRoundTrip() {
  std::printf("Running TestEditableSmartArtLayoutsNodesAndRoundTrip...\n");
  OfficeDocument doc = OfficeDocument::CreatePresentation("SmartArtDeck");
  OfficeController ctrl(std::move(doc));
  auto ppt = ctrl.Presentation();

  auto idx = ppt.AddSmartArt(SmartArtLayout::Process, {"Research", "Design", "Ship"});
  EXPECT(idx.has_value());
  {
    const auto& el = ctrl.Document()->AsPresentation()->slides[0].elements[*idx];
    EXPECT(el.kind == SlideElementKind::Diagram);
    EXPECT(el.smart_art.has_value());
    EXPECT(el.smart_art->layout == SmartArtLayout::Process);
    EXPECT(el.smart_art->nodes.size() == 3);
    // Process layout has 3 nodes + 2 arrow connectors = 5 children
    EXPECT(el.children.size() == 5);
  }

  // Add, Edit, Move, Remove nodes and cycle all 5 layouts
  EXPECT(ppt.AddSmartArtNode(*idx, "Scale", "059669"));
  EXPECT(ppt.EditSmartArtNode(*idx, 1, "Prototype", std::string("7C3AED")));
  EXPECT(ppt.MoveSmartArtNode(*idx, 3, -1));
  {
    const auto& sa = *ctrl.Document()->AsPresentation()->slides[0].elements[*idx].smart_art;
    EXPECT(sa.nodes.size() == 4);
    EXPECT(sa.nodes[1].text == "Prototype" && sa.nodes[1].fill_rgb == "7C3AED");
    EXPECT(sa.nodes[2].text == "Scale" && sa.nodes[2].fill_rgb == "059669");
    EXPECT(sa.nodes[3].text == "Ship");
  }

  EXPECT(ppt.SetSmartArtLayout(*idx, SmartArtLayout::List));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[*idx].children.size() == 4);
  EXPECT(ppt.SetSmartArtLayout(*idx, SmartArtLayout::Cycle));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[*idx].children.size() == 4);
  EXPECT(ppt.SetSmartArtLayout(*idx, SmartArtLayout::Pyramid));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[*idx].children.size() == 4);
  EXPECT(ppt.SetSmartArtLayout(*idx, SmartArtLayout::Hierarchy));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[*idx].children.size() >= 4);

  EXPECT(ppt.RemoveSmartArtNode(*idx, 3));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[*idx].smart_art->nodes.size() == 3);

  // Multi-line EditElementText updates SmartArt nodes & reflows
  EXPECT(ppt.EditElementText(*idx, "Alpha\nBeta"));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[*idx].smart_art->nodes.size() == 2);
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].elements[*idx].smart_art->nodes[0].text == "Alpha");
  // Cannot delete down to 0 nodes
  EXPECT(ppt.RemoveSmartArtNode(*idx, 1));
  EXPECT(!ppt.RemoveSmartArtNode(*idx, 0));
  EXPECT(ctrl.Undo()); // restores Beta

  // Round-trip save & reopen preserves Diagram kind, SmartArtLayout::Hierarchy, and all editable nodes
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rels = reopened->AsPresentation()->slides[0].elements;
  const SlideElement* rdiag = nullptr;
  for (const auto& el : rels) {
    if (el.kind == SlideElementKind::Diagram) {
      rdiag = &el;
      break;
    }
  }
  EXPECT(rdiag != nullptr);
  if (rdiag != nullptr) {
    EXPECT(rdiag->smart_art.has_value());
    if (rdiag->smart_art.has_value()) {
      EXPECT(rdiag->smart_art->layout == SmartArtLayout::Hierarchy);
      EXPECT(rdiag->smart_art->nodes.size() == 2);
      if (rdiag->smart_art->nodes.size() >= 2) {
        EXPECT(rdiag->smart_art->nodes[0].text == "Alpha");
        EXPECT(rdiag->smart_art->nodes[1].text == "Beta");
      }
    }
  }

  // Export to PDF & Markdown both include SmartArt node text cleanly
  const std::string md = OfficeExporter::ToMarkdown(reopened.Value());
  EXPECT(md.find("Alpha") != std::string::npos && md.find("Beta") != std::string::npos);
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 800);
}

void TestPptGradientAngleConnectorSnappingAndMediaRoundTrip() {
  std::printf("Running TestPptGradientAngleConnectorSnappingAndMediaRoundTrip...\n");
  OfficeDocument doc = OfficeDocument::CreatePresentation("GradCxnDeck");
  OfficeController ctrl(std::move(doc));
  auto ppt = ctrl.Presentation();

  // 1. Add two shapes and apply an angled two-stop linear gradient to the first shape
  EXPECT(ppt.AddShape(SlideShapeKind::Rectangle, "Source Node"));
  const std::size_t idx_a = ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;
  EXPECT(ppt.SetElementBounds(idx_a, {80.0, 120.0, 180.0, 90.0}));
  EXPECT(ppt.SetElementGradient(idx_a, "1D4ED8", "9333EA", 135.0));

  EXPECT(ppt.AddShape(SlideShapeKind::RoundedRect, "Target Node"));
  const std::size_t idx_b = ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;
  EXPECT(ppt.SetElementBounds(idx_b, {440.0, 260.0, 200.0, 100.0}));

  // 2. Snap a connector from Source right site (1) to Target left site (3)
  auto conn_idx = ppt.ConnectElements(idx_a, idx_b, 1, 3, "D24726");
  EXPECT(conn_idx.has_value());
  if (!conn_idx) return;
  {
    const auto& conn = ctrl.Document()->AsPresentation()->slides[0].elements[*conn_idx];
    // Source right = (260, 165), Target left = (440, 310)
    EXPECT(Near(conn.x_pt, 260.0));
    EXPECT(Near(conn.y_pt, 165.0));
    EXPECT(Near(conn.width_pt, 180.0));
    EXPECT(Near(conn.height_pt, 145.0));
    EXPECT(!conn.flip_horizontal && !conn.flip_vertical);
  }

  // 3. Move Target shape above-left of Source -> connector auto-reroutes and sets flip flags!
  EXPECT(ppt.SetElementBounds(idx_b, {40.0, 40.0, 120.0, 60.0}));
  {
    const auto& conn = ctrl.Document()->AsPresentation()->slides[0].elements[*conn_idx];
    // Source right = (260, 165), Target left = (40, 70)
    EXPECT(Near(conn.x_pt, 40.0));
    EXPECT(Near(conn.y_pt, 70.0));
    EXPECT(Near(conn.width_pt, 220.0));
    EXPECT(Near(conn.height_pt, 95.0));
    EXPECT(conn.flip_horizontal && conn.flip_vertical);
  }

  // Move Target back to bottom-right via MoveElementsBy and verify reflow again
  EXPECT(ppt.MoveElementsBy({idx_b}, 400.0, 220.0));
  {
    const auto& conn = ctrl.Document()->AsPresentation()->slides[0].elements[*conn_idx];
    // Target is now at (440, 260), left site = (440, 290)
    EXPECT(Near(conn.x_pt, 260.0));
    EXPECT(Near(conn.y_pt, 165.0));
    EXPECT(Near(conn.width_pt, 180.0));
    EXPECT(Near(conn.height_pt, 125.0));
    EXPECT(!conn.flip_horizontal && !conn.flip_vertical);
  }

  // 4. Add a video element on the same slide so PDF & round-trip exercise all three features together
  EXPECT(ppt.AddVideo("Product Demo", "demo.mp4", "01:45"));

  // 5. Save to PPTX, inspect native XML (<a:lin ang="8100000"/> and <p:cxnSp>/<a:stCxn>/<a:endCxn>), and reopen
  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  auto slide_part = pkg->ReadPart("ppt/slides/slide1.xml");
  EXPECT(slide_part.Succeeded());
  const std::string sxml(reinterpret_cast<const char*>(slide_part->data()), slide_part->size());
  EXPECT(sxml.find("<a:gradFill>") != std::string::npos);
  EXPECT(sxml.find("ang=\"8100000\"") != std::string::npos);
  EXPECT(sxml.find("<p:cxnSp>") != std::string::npos);
  EXPECT(sxml.find("<a:stCxn ") != std::string::npos);
  EXPECT(sxml.find("<a:endCxn ") != std::string::npos);

  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rels = reopened->AsPresentation()->slides[0].elements;
  bool found_grad = false;
  bool found_cxn = false;
  for (const auto& el : rels) {
    if (el.fill_rgb == "1D4ED8" && el.gradient_end_rgb == "9333EA" && Near(el.gradient_angle_deg, 135.0)) {
      found_grad = true;
    }
    if (el.shape_kind == SlideShapeKind::Connector &&
        el.connect_start_element.has_value() && el.connect_end_element.has_value() &&
        el.connect_start_site == 1 && el.connect_end_site == 3) {
      found_cxn = true;
    }
  }
  EXPECT(found_grad);
  EXPECT(found_cxn);

  // 6. Export to PDF (exercises angled gradient bands + flipped elbow connector)
  auto pdf = OfficeExporter::ToPdf(reopened.Value());
  EXPECT(pdf.Succeeded() && pdf->size() > 1000);

  // 7. Deleting a connected shape safely detaches the connector endpoint without dangling indices
  EXPECT(ppt.RemoveElement(idx_a));
  const auto& after_del = ctrl.Document()->AsPresentation()->slides[0].elements;
  bool conn_detached_cleanly = false;
  for (const auto& el : after_del) {
    if (el.shape_kind == SlideShapeKind::Connector) {
      EXPECT(!el.connect_start_element.has_value());
      EXPECT(el.connect_end_element.has_value() && *el.connect_end_element < after_del.size());
      conn_detached_cleanly = true;
    }
  }
  EXPECT(conn_detached_cleanly);
}

void TestPptMorphInterpolationAndMultiLayoutMasterRoundTrip() {
  std::printf("Running TestPptMorphInterpolationAndMultiLayoutMasterRoundTrip...\n");
  // 1. Slide::InterpolateMorph unit tests: geometry, shortest-arc rotation, RGB colors, enter/exit fades
  Slide s_from;
  s_from.background_rgb = "000000";
  SlideElement hero_from;
  hero_from.kind = SlideElementKind::Shape;
  hero_from.shape_kind = SlideShapeKind::RoundedRect;
  hero_from.name = "!!HeroCard";
  hero_from.x_pt = 100.0;
  hero_from.y_pt = 100.0;
  hero_from.width_pt = 200.0;
  hero_from.height_pt = 100.0;
  hero_from.rotation_deg = 350.0;
  hero_from.opacity = 1.0;
  hero_from.fill_rgb = "000000";
  hero_from.font_size_pt = 20.0;
  s_from.elements.push_back(hero_from);

  SlideElement exiting;
  exiting.kind = SlideElementKind::TextBox;
  exiting.name = "OldBadge";
  exiting.opacity = 1.0;
  s_from.elements.push_back(exiting);

  Slide s_to;
  s_to.background_rgb = "FFFFFF";
  SlideElement hero_to = hero_from;
  hero_to.x_pt = 500.0;
  hero_to.y_pt = 200.0;
  hero_to.width_pt = 300.0;
  hero_to.height_pt = 200.0;
  hero_to.rotation_deg = 10.0;
  hero_to.opacity = 0.6;
  hero_to.fill_rgb = "FFFFFF";
  hero_to.font_size_pt = 40.0;
  s_to.elements.push_back(hero_to);

  SlideElement entering;
  entering.kind = SlideElementKind::TextBox;
  entering.name = "NewBadge";
  entering.opacity = 1.0;
  s_to.elements.push_back(entering);

  const Slide mid = Slide::InterpolateMorph(s_from, s_to, 0.5);
  EXPECT(mid.background_rgb == "808080");
  EXPECT(mid.elements.size() == 3);
  bool checked_hero = false, checked_exit = false, checked_enter = false;
  for (const auto& el : mid.elements) {
    if (el.name == "!!HeroCard") {
      EXPECT(Near(el.x_pt, 300.0));
      EXPECT(Near(el.y_pt, 150.0));
      EXPECT(Near(el.width_pt, 250.0));
      EXPECT(Near(el.height_pt, 150.0));
      // Shortest arc from 350 deg to 10 deg at t=0.5 is 0 deg (not 180 deg!)
      EXPECT(Near(el.rotation_deg, 0.0) || Near(el.rotation_deg, 360.0));
      EXPECT(Near(el.opacity, 0.8));
      EXPECT(el.fill_rgb == "808080");
      EXPECT(el.font_size_pt.has_value() && Near(*el.font_size_pt, 30.0));
      checked_hero = true;
    } else if (el.name == "OldBadge") {
      EXPECT(Near(el.opacity, 0.5));
      checked_exit = true;
    } else if (el.name == "NewBadge") {
      EXPECT(Near(el.opacity, 0.5));
      checked_enter = true;
    }
  }
  EXPECT(checked_hero && checked_exit && checked_enter);

  // 2. Multi-Layout Slide Master (UpsertMasterLayout + ApplyMasterLayoutToActiveSlide + PPTX round-trip)
  OfficeDocument doc = OfficeDocument::CreatePresentation("MultiLayoutDeck");
  OfficeController ctrl(std::move(doc));
  auto ppt = ctrl.Presentation();

  SlideLayoutTemplate l1;
  l1.name = "Executive Cover";
  l1.kind = SlideLayout::TitleSlide;
  l1.background_rgb = "0F172A";
  l1.elements.push_back(SlideElement{
      .kind = SlideElementKind::Shape,
      .shape_kind = SlideShapeKind::Rectangle,
      .name = "AccentStripe",
      .x_pt = 0.0,
      .y_pt = 0.0,
      .width_pt = 24.0,
      .height_pt = 540.0,
      .fill_rgb = "3B82F6",
  });
  SlideLayoutTemplate l2;
  l2.name = "Two Column Metrics";
  l2.kind = SlideLayout::TwoColumn;
  l2.background_rgb = "F8FAFC";
  l2.elements.push_back(SlideElement{
      .kind = SlideElementKind::Shape,
      .shape_kind = SlideShapeKind::Rectangle,
      .name = "HeaderBar",
      .x_pt = 0.0,
      .y_pt = 0.0,
      .width_pt = 960.0,
      .height_pt = 48.0,
      .fill_rgb = "1E3A8A",
  });

  auto idx1 = ppt.UpsertMasterLayout(l1);
  auto idx2 = ppt.UpsertMasterLayout(l2);
  EXPECT(idx1.has_value() && *idx1 == 0);
  EXPECT(idx2.has_value() && *idx2 == 1);
  EXPECT(ppt.ApplyMasterLayoutToActiveSlide(*idx1));
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].layout_name == "Executive Cover");
  EXPECT(ctrl.Document()->AsPresentation()->slides[0].inherited_background_rgb == "0F172A");

  EXPECT(ppt.AddSlide("Slide 2").has_value());
  EXPECT(ppt.ApplyMasterLayoutToActiveSlide(*idx2));
  EXPECT(ppt.SetTransition(SlideTransitionEffect::Morph));

  auto bytes = ctrl.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto pkg = OfficePackage::Open(bytes.Value());
  EXPECT(pkg.Succeeded());
  EXPECT(pkg->ReadPart("ppt/slideLayouts/slideLayout1.xml").Succeeded());
  EXPECT(pkg->ReadPart("ppt/slideLayouts/slideLayout2.xml").Succeeded());

  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto* rp = reopened->AsPresentation();
  EXPECT(rp != nullptr);
  EXPECT(rp->master.layouts.size() == 2);
  if (rp->master.layouts.size() == 2) {
    EXPECT(rp->master.layouts[0].name == "Executive Cover");
    EXPECT(rp->master.layouts[0].kind == SlideLayout::TitleSlide);
    EXPECT(rp->master.layouts[0].background_rgb == "0F172A");
    EXPECT(!rp->master.layouts[0].elements.empty());
    EXPECT(rp->master.layouts[1].name == "Two Column Metrics");
    EXPECT(rp->master.layouts[1].kind == SlideLayout::TwoColumn);
    EXPECT(rp->master.layouts[1].background_rgb == "F8FAFC");
  }
}

void TestPptMorphAlternateContentNotesAndConnectorZOrderRegressions() {
  std::cout << "Running TestPptMorphAlternateContentNotesAndConnectorZOrderRegressions...\n";
  OfficeController ctrl;
  ctrl.Load(OfficeDocument::CreatePresentation("MorphAndNotes"));
  auto ppt = ctrl.Presentation();
  EXPECT(ppt.SetTransition(SlideTransitionEffect::Morph));
  EXPECT(ppt.EditActiveSlideNotes("Speaker note line 1"));
  EXPECT(ppt.AddShape(SlideShapeKind::RoundedRect));
  const std::size_t s1 = ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;
  EXPECT(ppt.AddShape(SlideShapeKind::Ellipse));
  const std::size_t s2 = ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;
  auto cxn = ppt.ConnectElements(s1, s2, 1, 3);
  EXPECT(cxn.has_value());
  // Reordering s1 to front must remap connector's start element index cleanly
  EXPECT(ppt.ReorderElementZ(s1, true));
  const auto& els = ctrl.Document()->AsPresentation()->slides[0].elements;
  const std::size_t new_s1 = els.size() - 1;
  bool found_remapped_cxn = false;
  for (const auto& el : els) {
    if (el.shape_kind == SlideShapeKind::Connector && el.connect_start_element == new_s1) {
      found_remapped_cxn = true;
    }
  }
  EXPECT(found_remapped_cxn);

  // Verify Morph emits ECMA-376 mc:AlternateContent + p159:morph, notesSlide has nvGrpSpPr/grpSpPr, and Morph round-trips
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto pkg = OfficePackage::Open(saved.Value());
  EXPECT(pkg.Succeeded());
  auto s1xml = pkg->ReadPart("ppt/slides/slide1.xml");
  EXPECT(s1xml.Succeeded());
  const std::string s1s(reinterpret_cast<const char*>(s1xml->data()), s1xml->size());
  EXPECT(s1s.find("mc:AlternateContent") != std::string::npos);
  EXPECT(s1s.find("p159:morph") != std::string::npos);
  auto n1xml = pkg->ReadPart("ppt/notesSlides/notesSlide1.xml");
  EXPECT(n1xml.Succeeded());
  const std::string n1s(reinterpret_cast<const char*>(n1xml->data()), n1xml->size());
  EXPECT(n1s.find("<p:nvGrpSpPr>") != std::string::npos && n1s.find("<p:grpSpPr/>") != std::string::npos);

  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  EXPECT(reopened->AsPresentation()->slides[0].transition == SlideTransitionEffect::Morph);
}

void TestPptPictureCropControllerClampingAndRoundTrip() {
  std::cout << "Running TestPptPictureCropControllerClampingAndRoundTrip...\n";
  OfficeController ctrl(OfficeDocument::CreatePresentation("CropDeck"));
  auto ppt = ctrl.Presentation();
  // Non-picture element cannot be cropped
  EXPECT(!ppt.SetElementCrop(0, {0.1, 0.1, 0.1, 0.1}));

  // Add 1x1 PNG picture
  const std::vector<std::byte> png_stub = {
      std::byte{0x89}, std::byte{0x50}, std::byte{0x4E}, std::byte{0x47},
      std::byte{0x0D}, std::byte{0x0A}, std::byte{0x1A}, std::byte{0x0A},
  };
  EXPECT(ppt.AddImage(png_stub, "sample.png", "Hero Image"));
  const std::size_t img_idx = ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;

  // Apply crop + verify clamping when left + right > 0.90
  EXPECT(ppt.SetElementCrop(img_idx, {.left = 0.6, .right = 0.6, .top = 0.15, .bottom = 0.15}));
  const auto& clamped = ctrl.Document()->AsPresentation()->slides[0].elements[img_idx].crop;
  EXPECT(clamped.left + clamped.right <= 0.901);
  EXPECT(std::fabs(clamped.top - 0.15) < 0.001);

  // Apply clean 10%x12% crop + Undo/Redo + PPTX round-trip
  EXPECT(ppt.SetElementCrop(img_idx, {.left = 0.10, .right = 0.10, .top = 0.12, .bottom = 0.12}));
  EXPECT(ctrl.Undo());
  EXPECT(ctrl.Redo());
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value());
  EXPECT(reopened.Succeeded());
  bool found_cropped_pic = false;
  for (const auto& el : reopened->AsPresentation()->slides[0].elements) {
    if (el.kind == SlideElementKind::Picture && std::fabs(el.crop.left - 0.10) < 0.01 &&
        std::fabs(el.crop.top - 0.12) < 0.01) {
      found_cropped_pic = true;
    }
  }
  EXPECT(found_cropped_pic);
}

void TestPptxRoundTripFidelity() {
  std::cout << "Running TestPptxRoundTripFidelity...\n";
  OfficeDocument doc = OfficeDocument::CreatePresentation("RoundTripFidelity");
  auto* pres = doc.AsPresentation();
  EXPECT(pres != nullptr && !pres->slides.empty());
  pres->theme = SlideTheme::Midnight;

  // Multi-layout master: dark Hero Cover + light Title & Content
  SlideLayoutTemplate cover;
  cover.name = "Hero Cover";
  cover.kind = SlideLayout::TitleSlide;
  cover.background_rgb = "0F172A";
  SlideLayoutTemplate content;
  content.name = "Title and Content";
  content.kind = SlideLayout::TitleAndContent;
  content.background_rgb = "FFFFFF";
  pres->master.layouts = {cover, content};
  pres->master.footer_text = "Original Footer";
  pres->master.show_slide_number = true;

  auto& s0 = pres->slides[0];
  s0.layout_name = "Hero Cover";
  s0.elements.clear();

  // 1. Badge shape with NO explicit text_frame + shape hyperlink
  SlideElement badge;
  badge.kind = SlideElementKind::Shape;
  badge.shape_kind = SlideShapeKind::Badge;
  badge.name = "Badge1";
  badge.x_pt = 40.0;
  badge.y_pt = 40.0;
  badge.width_pt = 160.0;
  badge.height_pt = 36.0;
  badge.fill_rgb = "2563EB";
  badge.text_rgb = "FFFFFF";
  badge.hyperlink = "https://clearoffice.example/badge";
  badge.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "RELEASE 2.0", .bold = true}}});
  s0.elements.push_back(badge);

  // 2. Mixed-run textbox (must NOT hoist run 0 color/size over run 1)
  SlideElement mixed;
  mixed.kind = SlideElementKind::TextBox;
  mixed.name = "MixedText";
  mixed.x_pt = 40.0;
  mixed.y_pt = 100.0;
  mixed.width_pt = 400.0;
  mixed.height_pt = 60.0;
  mixed.paragraphs.push_back(OfficeParagraph{
      .runs = {
          OfficeRun{.text = "Alert: ", .bold = true, .font_size_pt = 18.0, .color_rgb = "DC2626"},
          OfficeRun{.text = "nominal status", .font_size_pt = 12.0},
      }});
  s0.elements.push_back(mixed);

  // 3. Picture with hyperlink
  const Bytes png_stub = {
      std::byte{0x89}, std::byte{0x50}, std::byte{0x4E}, std::byte{0x47},
      std::byte{0x0D}, std::byte{0x0A}, std::byte{0x1A}, std::byte{0x0A},
  };
  doc.Media().push_back(MediaAsset{.id = "pic_hl", .content_type = "image/png", .bytes = png_stub});
  SlideElement pic;
  pic.kind = SlideElementKind::Picture;
  pic.name = "LinkedPic";
  pic.x_pt = 460.0;
  pic.y_pt = 40.0;
  pic.width_pt = 140.0;
  pic.height_pt = 80.0;
  pic.image_id = "pic_hl";
  pic.hyperlink = "https://clearoffice.example/pic";
  s0.elements.push_back(pic);

  // 4. Audio with embedded media_id payload
  const Bytes mp3_stub = {std::byte{0x49}, std::byte{0x44}, std::byte{0x33}, std::byte{0x03}, std::byte{0x00}};
  doc.Media().push_back(MediaAsset{.id = "aud_clip", .content_type = "audio/mpeg", .bytes = mp3_stub});
  SlideElement aud;
  aud.kind = SlideElementKind::Audio;
  aud.name = "Voiceover";
  aud.x_pt = 460.0;
  aud.y_pt = 140.0;
  aud.width_pt = 180.0;
  aud.height_pt = 48.0;
  auto& audio_meta = aud.audio.emplace();
  audio_meta.title = "Intro Track";
  audio_meta.duration_text = "00:30";
  audio_meta.mime_type = "audio/mpeg";
  audio_meta.media_id = "aud_clip";
  audio_meta.loop = true;
  s0.elements.push_back(aud);

  // 5. Empty omitted textbox right before an animated shape (must NOT shift animation)
  SlideElement empty_tb;
  empty_tb.kind = SlideElementKind::TextBox;
  empty_tb.name = "EmptyOmitted";
  empty_tb.entrance_animation = EntranceAnimation::Fade;
  s0.elements.push_back(empty_tb);

  SlideElement anim_card;
  anim_card.kind = SlideElementKind::Shape;
  anim_card.shape_kind = SlideShapeKind::RoundedRect;
  anim_card.name = "AnimCard";
  anim_card.x_pt = 40.0;
  anim_card.y_pt = 200.0;
  anim_card.width_pt = 220.0;
  anim_card.height_pt = 70.0;
  anim_card.fill_rgb = "10B981";
  anim_card.entrance_animation = EntranceAnimation::FlyIn;
  anim_card.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Animated"}}});
  s0.elements.push_back(anim_card);

  // 6. Unpositioned title placeholder (must NOT get fabricated 320x80 xfrm)
  SlideElement unpos_ph;
  unpos_ph.kind = SlideElementKind::Title;
  unpos_ph.placeholder_type = "title";
  unpos_ph.name = "UnposTitle";
  unpos_ph.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Inherited Title"}}});
  s0.elements.push_back(unpos_ph);

  // 7. Table without explicit margins + centered cell align + transparent cell
  SlideElement tbl_el;
  tbl_el.kind = SlideElementKind::Table;
  tbl_el.name = "CleanTable";
  tbl_el.x_pt = 40.0;
  tbl_el.y_pt = 300.0;
  tbl_el.width_pt = 420.0;
  tbl_el.height_pt = 120.0;
  OfficeTable tbl;
  tbl.rows.resize(1);
  tbl.rows[0].cells.resize(2);
  tbl.rows[0].cells[0].align = ParagraphAlign::Center;
  tbl.rows[0].cells[0].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Centered"}}});
  tbl.rows[0].cells[1].paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Transparent"}}});
  tbl_el.table = std::move(tbl);
  s0.elements.push_back(tbl_el);

  // Slide 2 with NO explicit layout_name (must link to Title and Content, NOT dark Hero Cover)
  doc.AddSlide("Agenda", "Second slide body");

  auto saved = doc.SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value(), ParseOptions{.extract_media_bytes = true});
  EXPECT(reopened.Succeeded());
  if (!reopened.Succeeded()) return;

  const auto* rp = reopened->AsPresentation();
  EXPECT(rp != nullptr && rp->slides.size() == 2);
  EXPECT(rp->theme == SlideTheme::Midnight);
  EXPECT(!rp->master.title_font_size_pt.has_value());
  EXPECT(!rp->master.body_font_size_pt.has_value());
  EXPECT(rp->slides[0].layout_name == "Hero Cover");
  EXPECT(rp->slides[1].layout_name == "Title and Content");

  bool checked_badge = false, checked_mixed = false, checked_pic = false, checked_aud = false;
  bool checked_anim = false, checked_unpos = false, checked_tbl = false;
  std::size_t badge_idx = 0;
  for (std::size_t i = 0; i < rp->slides[0].elements.size(); ++i) {
    const auto& el = rp->slides[0].elements[i];
    if (el.name == "Badge1") {
      checked_badge = true;
      badge_idx = i;
      EXPECT(!el.text_frame.has_value());
      EXPECT(el.hyperlink == "https://clearoffice.example/badge");
      EXPECT(el.text_rgb == "FFFFFF");
    } else if (el.name == "MixedText") {
      checked_mixed = true;
      EXPECT(el.text_rgb.empty());
      EXPECT(!el.font_size_pt.has_value());
      EXPECT(el.paragraphs[0].runs.size() == 2);
      if (el.paragraphs[0].runs.size() == 2) {
        EXPECT(el.paragraphs[0].runs[0].color_rgb == "DC2626");
        EXPECT(el.paragraphs[0].runs[1].color_rgb.empty());
      }
    } else if (el.name == "LinkedPic") {
      checked_pic = true;
      EXPECT(el.hyperlink == "https://clearoffice.example/pic");
    } else if (el.name == "Voiceover") {
      checked_aud = true;
      EXPECT(el.audio.has_value() && !el.audio->media_id.empty());
      if (el.audio && !el.audio->media_id.empty()) {
        const auto* asset = reopened->FindMedia(el.audio->media_id);
        EXPECT(asset != nullptr && asset->bytes == mp3_stub);
      }
    } else if (el.name == "AnimCard") {
      checked_anim = true;
      EXPECT(el.entrance_animation == EntranceAnimation::FlyIn);
    } else if (el.name == "UnposTitle") {
      checked_unpos = true;
      EXPECT(Near(el.width_pt, 0.0) && Near(el.height_pt, 0.0));
    } else if (el.name == "CleanTable") {
      checked_tbl = true;
      EXPECT(el.table.has_value() && !el.table->rows.empty());
      if (el.table && !el.table->rows.empty()) {
        EXPECT(!el.table->rows[0].cells[0].margins.has_value());
        EXPECT(el.table->rows[0].cells[0].align == ParagraphAlign::Center);
        EXPECT(el.table->rows[0].cells[1].background_rgb.empty());
      }
    }
  }
  EXPECT(checked_badge && checked_mixed && checked_pic && checked_aud && checked_anim && checked_unpos && checked_tbl);

  // Verify StyleElement works on reopened slide & master footer/slideNum updates survive resave even with placeholders
  OfficeController ctrl(std::move(reopened.Value()));
  EXPECT(ctrl.Presentation().StyleElement(badge_idx, SlideElementStyle{.text_rgb = "FACC15", .font_size_pt = 16.0}));
  {
    const auto& styled = ctrl.Document()->AsPresentation()->slides[0].elements[badge_idx];
    EXPECT(styled.text_rgb == "FACC15");
    EXPECT(styled.font_size_pt.has_value() && Near(*styled.font_size_pt, 16.0));
    EXPECT(styled.paragraphs[0].runs[0].color_rgb.empty());
    EXPECT(!styled.paragraphs[0].runs[0].font_size_pt.has_value());
  }
  SlideMaster updated_master = ctrl.Document()->AsPresentation()->master;
  updated_master.footer_text = "Updated Footer";
  updated_master.show_slide_number = false;
  EXPECT(ctrl.Presentation().UpdateSlideMaster(updated_master));
  auto resaved = ctrl.Document()->SaveToBytes();
  EXPECT(resaved.Succeeded());
  auto pkg = OfficePackage::Open(resaved.Value());
  EXPECT(pkg.Succeeded());
  auto mpart = pkg->ReadPart("ppt/slideMasters/slideMaster1.xml");
  EXPECT(mpart.Succeeded());
  const std::string mxml(reinterpret_cast<const char*>(mpart->data()), mpart->size());
  EXPECT(mxml.find("Updated Footer") != std::string::npos);
  EXPECT(mxml.find("type=\"sldNum\"") == std::string::npos);
}

} // namespace

TEST_CASE("Presentation: Slide drawing styles", "[presentation]") { TestSlideDrawingStyles(); }
TEST_CASE("Presentation: Nested slide groups", "[presentation]") { TestNestedSlideGroups(); }
TEST_CASE("Presentation: Printed slide charts", "[presentation]") { TestPrintedSlideCharts(); }
TEST_CASE("Presentation: Mixed run styles", "[presentation]") { TestMixedRunStyles(); }
TEST_CASE("Presentation: Hyperlink, EastAsia, and comment authors round-trip", "[presentation]") { TestSlideHyperlinkEastAsiaAndCommentAuthorsRoundTrip(); }
TEST_CASE("Presentation: Expanded shapes, rich text, grid, and timing round-trip", "[presentation]") { TestPhase4ExpandedShapesRichTextGridAndTimingRoundTrip(); }
TEST_CASE("Presentation: Animation timeline and timing round-trip", "[presentation]") { TestStage8AnimationTimelineAndTimingRoundTrip(); }
TEST_CASE("Presentation: Custom geometry and SmartArt round-trip", "[presentation]") { TestCustomGeometryAndSmartArtRoundTrip(); }
TEST_CASE("Slide background and accents respect theme, master, layout and slide overrides", "[presentation][theme]") {
  Presentation pres;
  pres.theme = SlideTheme::Midnight;
  Slide slide;
  auto palette = internal::ResolveSlidePalette(pres, slide);
  CHECK(palette.slide_bg == Color::Rgb(18, 25, 41));
  CHECK(palette.stripe == Color::Rgb(96, 165, 250));
  pres.master.background_rgb = "010203";
  pres.master.accent_rgb = "123456";
  palette = internal::ResolveSlidePalette(pres, slide);
  CHECK(palette.slide_bg == Color::Rgb(1, 2, 3));
  CHECK(palette.stripe == Color::Rgb(18, 52, 86));
  slide.inherited_background_rgb = "040506";
  CHECK(internal::ResolveSlidePalette(pres, slide).slide_bg == Color::Rgb(4, 5, 6));
  slide.background_rgb = "070809";
  CHECK(internal::ResolveSlidePalette(pres, slide).slide_bg == Color::Rgb(7, 8, 9));
}

TEST_CASE("Presentation: Master, Morph, MotionPath, Audio, PNG, and Handout PDF", "[presentation]") { TestSlideMasterMorphMotionPathAudioAndPngHandoutExport(); }
TEST_CASE("Presentation: Safety and AddImage regressions", "[presentation][regression]") { TestPresentationSafetyAndAddImageRegressions(); }
TEST_CASE("Presentation: Rich text, shapes, groups, tables, and charts round-trip", "[presentation]") { TestSlideRichTextShapesGroupTableChartsAndRoundTrip(); }
TEST_CASE("Presentation: Animations, master, and presenter round-trip", "[presentation]") { TestSlideAnimationsMasterPresenterAndRoundTrip(); }
TEST_CASE("Presentation: Animation timeline playback preview", "[presentation][animation]") { TestAnimationTimelinePlaybackPreview(); }
TEST_CASE("Presentation: Slide master placeholder inheritance and reset", "[presentation][master]") { TestSlideMasterPlaceholderInheritanceAndReset(); }
TEST_CASE("Presentation: Editable SmartArt layouts, nodes, and OOXML round-trip", "[presentation][smartart]") { TestEditableSmartArtLayoutsNodesAndRoundTrip(); }
TEST_CASE("Presentation: Gradient angle, snapping connectors, and media round-trip", "[presentation][gradient][connector]") { TestPptGradientAngleConnectorSnappingAndMediaRoundTrip(); }
TEST_CASE("Presentation: Morph interpolation and multi-layout Slide Master round-trip", "[presentation][morph][master]") { TestPptMorphInterpolationAndMultiLayoutMasterRoundTrip(); }
TEST_CASE("Presentation: Morph AlternateContent, notesSlide schema, and connector Z-order regressions", "[presentation][regression]") { TestPptMorphAlternateContentNotesAndConnectorZOrderRegressions(); }
TEST_CASE("Presentation: Picture crop controller clamping, undo, and PPTX round-trip", "[presentation][crop]") { TestPptPictureCropControllerClampingAndRoundTrip(); }
TEST_CASE("Presentation: PPTX round-trip fidelity (text_frame, theme, layouts, audio, hyperlinks, tables)", "[presentation][ooxml]") { TestPptxRoundTripFidelity(); }

} // namespace office_test
