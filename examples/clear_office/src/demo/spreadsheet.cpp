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

constexpr std::uint32_t kLedgerLastRow = 5001;

std::string LedgerRange() {
  return "A1:F" + std::to_string(kLedgerLastRow);
}

void SetRowHeight(Worksheet& sh, std::uint32_t row_idx, double h_pt) {
  for (auto& sr : sh.rows) {
    if (sr.row_index == row_idx) { sr.height_pt = h_pt; return; }
  }
}

void BuildSummary(Worksheet& s1, const Resources& res, const std::string& pnl_name, const std::string& ledger_name) {
  s1.name = res.GetString(app::strings::demo_sheet_tab_revenue);
  s1.tab_color_rgb = "217346";
  s1.frozen_rows = 3;
  s1.col_widths_pt[1] = 162.0;
  s1.col_widths_pt[2] = 94.0;
  s1.col_widths_pt[3] = 94.0;
  s1.col_widths_pt[4] = 94.0;
  s1.col_widths_pt[5] = 98.0;
  s1.col_widths_pt[6] = 108.0;
  s1.col_widths_pt[7] = 88.0;
  s1.col_widths_pt[8] = 88.0;
  s1.col_widths_pt[9] = 104.0;
  s1.col_widths_pt[10] = 100.0;

  // Banner row (merged A1:J1) + subtitle row (A2:J2)
  s1.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_banner));
  s1.merged_ranges.push_back(MergedRange{.start_row = 1, .start_col = 1, .end_row = 1, .end_col = 10});
  if (OfficeCell* b = s1.MutableCellAt(1, 1)) {
    b->bold = true;
    b->font_size_pt = 13.0;
    b->fill_rgb = "1E3A5F";
    b->text_rgb = "FFFFFF";
    b->align = ParagraphAlign::Left;
  }
  s1.SetCellInput(2, 1, res.GetString(app::strings::demo_sheet_subtitle));
  s1.merged_ranges.push_back(MergedRange{.start_row = 2, .start_col = 1, .end_row = 2, .end_col = 10});
  if (OfficeCell* sb = s1.MutableCellAt(2, 1)) {
    sb->italic = true;
    sb->font_size_pt = 9.5;
    sb->fill_rgb = "F1F5F9";
    sb->text_rgb = "475569";
  }
  SetRowHeight(s1, 1, 28.0);
  SetRowHeight(s1, 2, 20.0);

  // Row 3: Structured Table Header
  s1.SetCellInput(3, 1, res.GetString(app::strings::demo_sheet_col_region));
  s1.SetCellInput(3, 2, res.GetString(app::strings::demo_sheet_col_q1));
  s1.SetCellInput(3, 3, res.GetString(app::strings::demo_sheet_col_q2));
  s1.SetCellInput(3, 4, res.GetString(app::strings::demo_sheet_col_q3));
  s1.SetCellInput(3, 5, res.GetString(app::strings::demo_sheet_col_q4));
  s1.SetCellInput(3, 6, res.GetString(app::strings::demo_sheet_col_fy));
  s1.SetCellInput(3, 7, res.GetString(app::strings::demo_sheet_col_growth));
  s1.SetCellInput(3, 8, res.GetString(app::strings::demo_sheet_col_margin));
  s1.SetCellInput(3, 9, res.GetString(app::strings::demo_sheet_col_trend));
  s1.SetCellInput(3, 10, res.GetString(app::strings::demo_sheet_col_status_hdr));

  struct RegionRow {
    std::string name;
    const char* q1;
    const char* q2;
    const char* q3;
    const char* q4;
    const char* margin;
    std::string status;
  };
  const RegionRow regions[10] = {
      {res.GetString(app::strings::demo_sheet_row_apac), "148000", "162500", "178000", "212000", "0.712", res.GetString(app::strings::demo_sheet_exceed)},
      {res.GetString(app::strings::demo_sheet_row_apac_jp), "92000", "98500", "104000", "118500", "0.684", res.GetString(app::strings::demo_sheet_on_track)},
      {res.GetString(app::strings::demo_sheet_row_apac_sea), "56000", "63500", "72000", "86500", "0.658", res.GetString(app::strings::demo_sheet_exceed)},
      {res.GetString(app::strings::demo_sheet_row_emea), "124000", "131000", "138500", "156000", "0.695", res.GetString(app::strings::demo_sheet_on_track)},
      {res.GetString(app::strings::demo_sheet_row_emea_n), "64000", "67500", "71000", "79500", "0.708", res.GetString(app::strings::demo_sheet_on_track)},
      {res.GetString(app::strings::demo_sheet_row_americas), "218000", "234000", "252000", "294500", "0.742", res.GetString(app::strings::demo_sheet_exceed)},
      {res.GetString(app::strings::demo_sheet_row_americas_ca), "52000", "55500", "58000", "63500", "0.665", res.GetString(app::strings::demo_sheet_watch)},
      {res.GetString(app::strings::demo_sheet_row_latam), "44000", "49500", "54500", "64000", "0.618", res.GetString(app::strings::demo_sheet_on_track)},
      {res.GetString(app::strings::demo_sheet_row_cloud), "165000", "189000", "216000", "258000", "0.815", res.GetString(app::strings::demo_sheet_exceed)},
      {res.GetString(app::strings::demo_sheet_row_oem), "78000", "82000", "89500", "104000", "0.848", res.GetString(app::strings::demo_sheet_exceed)},
  };
  for (std::uint32_t i = 0; i < 10; ++i) {
    const std::uint32_t r = 4 + i;
    const std::string rs = std::to_string(r);
    s1.SetCellInput(r, 1, regions[i].name);
    s1.SetCellInput(r, 2, regions[i].q1);
    s1.SetCellInput(r, 3, regions[i].q2);
    s1.SetCellInput(r, 4, regions[i].q3);
    s1.SetCellInput(r, 5, regions[i].q4);
    s1.SetCellInput(r, 6, "=SUM(B" + rs + ":E" + rs + ")");
    s1.SetCellInput(r, 7, "=(E" + rs + "-B" + rs + ")/B" + rs);
    s1.SetCellInput(r, 8, regions[i].margin);
    s1.SetCellInput(r, 10, regions[i].status);
    SparklineGroup sg;
    sg.kind = (i % 2 == 0) ? SparklineKind::Line : SparklineKind::Column;
    sg.data_range = "B" + rs + ":E" + rs;
    sg.target_cell = "I" + rs;
    sg.color_rgb = (i % 2 == 0) ? "2B579A" : "217346";
    sg.show_markers = true;
    s1.sparklines.push_back(std::move(sg));
  }

  // Summary Rows 14..17: Total, Average, Max, Min
  s1.SetCellInput(14, 1, res.GetString(app::strings::demo_sheet_row_total));
  s1.SetCellInput(14, 2, "=SUM(B4:B13)");
  s1.SetCellInput(14, 3, "=SUM(C4:C13)");
  s1.SetCellInput(14, 4, "=SUM(D4:D13)");
  s1.SetCellInput(14, 5, "=SUM(E4:E13)");
  s1.SetCellInput(14, 6, "=SUM(F4:F13)");
  s1.SetCellInput(14, 7, "=(E14-B14)/B14");
  s1.SetCellInput(14, 8, "=AVERAGE(H4:H13)");
  SparklineGroup total_sg;
  total_sg.kind = SparklineKind::Line;
  total_sg.data_range = "B14:E14";
  total_sg.target_cell = "I14";
  total_sg.color_rgb = "0F766E";
  total_sg.show_markers = true;
  s1.sparklines.push_back(std::move(total_sg));

  auto add_stat_row = [&](std::uint32_t row, std::string lbl, const char* fn) {
    s1.SetCellInput(row, 1, std::move(lbl));
    for (std::uint32_t c = 2; c <= 8; ++c) {
      const std::string col = CellAddress::ColumnToLetters(c);
      s1.SetCellInput(row, c, std::string("=") + fn + "(" + col + "4:" + col + "13)");
    }
    if (OfficeCell* lb = s1.MutableCellAt(row, 1)) { lb->bold = true; lb->text_rgb = "475569"; }
  };
  add_stat_row(15, res.GetString(app::strings::demo_sheet_row_average), "AVERAGE");
  add_stat_row(16, res.GetString(app::strings::demo_sheet_row_max), "MAX");
  add_stat_row(17, res.GetString(app::strings::demo_sheet_row_min), "MIN");

  // Structured SheetTable over A3:J14
  SheetTable stbl;
  stbl.name = "RegionalRevenue";
  stbl.display_name = "RegionalRevenue";
  stbl.range = CellRange{{3, 1}, {14, 10}};
  stbl.columns = {res.GetString(app::strings::demo_sheet_col_region),
                  res.GetString(app::strings::demo_sheet_col_q1),
                  res.GetString(app::strings::demo_sheet_col_q2),
                  res.GetString(app::strings::demo_sheet_col_q3),
                  res.GetString(app::strings::demo_sheet_col_q4),
                  res.GetString(app::strings::demo_sheet_col_fy),
                  res.GetString(app::strings::demo_sheet_col_growth),
                  res.GetString(app::strings::demo_sheet_col_margin),
                  res.GetString(app::strings::demo_sheet_col_trend),
                  res.GetString(app::strings::demo_sheet_col_status_hdr)};
  stbl.style_name = "TableStyleMedium9";
  stbl.accent_rgb = "217346";
  stbl.header = true;
  stbl.totals = true;
  stbl.banded_rows = true;
  s1.tables.push_back(std::move(stbl));
  s1.auto_filter_ref = "A3:J14";

  // Number formats & cell comments
  for (std::uint32_t r = 4; r <= 17; ++r) {
    for (std::uint32_t c = 2; c <= 6; ++c) {
      if (OfficeCell* cell = s1.MutableCellAt(r, c)) cell->number_format = "$#,##0";
    }
    if (OfficeCell* gc = s1.MutableCellAt(r, 7)) gc->number_format = "0.0%";
    if (OfficeCell* mc = s1.MutableCellAt(r, 8)) mc->number_format = "0.0%";
  }
  if (OfficeCell* c = s1.MutableCellAt(4, 5)) c->comment = res.GetString(app::strings::demo_sheet_comment_china);
  if (OfficeCell* c = s1.MutableCellAt(9, 6)) c->comment = res.GetString(app::strings::demo_sheet_comment_us);
  if (OfficeCell* c = s1.MutableCellAt(12, 8)) c->comment = res.GetString(app::strings::demo_sheet_comment_cloud);
  if (OfficeCell* c = s1.MutableCellAt(13, 8)) c->comment = res.GetString(app::strings::demo_sheet_comment_sdk);

  // Conditional Formatting: DataBar on FY Total, ColorScale on Growth %, IconSet on Q4, AboveAverage on Margin
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::DataBar, .start_row = 4, .start_col = 6, .end_row = 13, .end_col = 6,
      .fill_rgb = "217346"});
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::ColorScale, .start_row = 4, .start_col = 7, .end_row = 13, .end_col = 7});
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::IconSet, .start_row = 4, .start_col = 5, .end_row = 13, .end_col = 5});
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::AboveAverage, .start_row = 4, .start_col = 8, .end_row = 13, .end_col = 8,
      .fill_rgb = "E8F5E9", .text_rgb = "1B5E20", .bold = true});

  // Data Validation dropdown on Status column
  DataValidationRule status_dv;
  status_dv.start_row = 4; status_dv.end_row = 13; status_dv.start_col = 10; status_dv.end_col = 10;
  status_dv.kind = ValidationKind::List;
  status_dv.allowed_values = {res.GetString(app::strings::demo_sheet_exceed), res.GetString(app::strings::demo_sheet_on_track), res.GetString(app::strings::demo_sheet_watch), res.GetString(app::strings::demo_sheet_risk)};
  status_dv.input_title = res.GetString(app::strings::demo_sheet_target_status);
  status_dv.input_prompt = res.GetString(app::strings::demo_sheet_target_prompt);
  s1.validations.push_back(std::move(status_dv));

  // Executive KPI summary block (Rows 19..25) using live XLOOKUP, COUNTIF, STDEV & cross-sheet formulas
  s1.SetCellInput(19, 1, res.GetString(app::strings::demo_sheet_kpi_title));
  s1.merged_ranges.push_back(MergedRange{.start_row = 19, .start_col = 1, .end_row = 19, .end_col = 3});
  if (OfficeCell* kh = s1.MutableCellAt(19, 1)) {
    kh->bold = true; kh->fill_rgb = "E8F2EC"; kh->text_rgb = "1B5E20";
  }
  s1.SetCellInput(20, 1, res.GetString(app::strings::demo_sheet_kpi_top));
  s1.SetCellInput(20, 2, "=XLOOKUP(MAX(F4:F13),F4:F13,A4:A13)");
  s1.SetCellInput(20, 3, "=MAX(F4:F13)");
  if (OfficeCell* kc = s1.MutableCellAt(20, 3)) { kc->number_format = "$#,##0"; kc->bold = true; }
  s1.SetCellInput(21, 1, res.GetString(app::strings::demo_sheet_kpi_exceed));
  s1.SetCellInput(21, 2, "=COUNTIF(J4:J13,\"" + res.GetString(app::strings::demo_sheet_exceed) + "\")");
  s1.SetCellInput(22, 1, res.GetString(app::strings::demo_sheet_kpi_margin));
  s1.SetCellInput(22, 2, "=AVERAGE(H4:H13)");
  if (OfficeCell* mc = s1.MutableCellAt(22, 2)) { mc->number_format = "0.0%"; mc->bold = true; }
  s1.SetCellInput(23, 1, res.GetString(app::strings::demo_sheet_kpi_ledger));
  s1.SetCellInput(23, 2, "=SUM('" + ledger_name + "'!D2:D" + std::to_string(kLedgerLastRow) + ")");
  if (OfficeCell* lc = s1.MutableCellAt(23, 2)) { lc->number_format = "$#,##0"; lc->bold = true; lc->text_rgb = "2B579A"; }
  s1.SetCellInput(24, 1, res.GetString(app::strings::demo_sheet_kpi_netinc));
  s1.SetCellInput(24, 2, "='" + pnl_name + "'!N17");
  if (OfficeCell* nc = s1.MutableCellAt(24, 2)) { nc->number_format = "$#,##0"; nc->bold = true; nc->text_rgb = "217346"; }
  s1.SetCellInput(25, 1, res.GetString(app::strings::demo_sheet_kpi_stdev));
  s1.SetCellInput(25, 2, "=ROUND(STDEV(F4:F13),0)");
  if (OfficeCell* sc = s1.MutableCellAt(25, 2)) { sc->number_format = "$#,##0"; }

  // 3 Floating Charts on Sheet 1 positioned cleanly to the right of KPIs & below the table
  OfficeChart combo;
  combo.kind = ChartKind::Combo;
  combo.title = res.GetString(app::strings::demo_sheet_chart_combo);
  combo.categories = {"Q1", "Q2", "Q3", "Q4"};
  combo.series_name = res.GetString(app::strings::demo_sheet_revenue_unit);
  combo.values = {1041.0, 1133.0, 1233.5, 1436.5};
  combo.accent_rgb = "217346";
  combo.primary_axis_title = "$K";
  combo.secondary_axis_title = "%";
  combo.show_trendline = true;
  combo.show_legend = true;
  combo.anchor_x_pt = 24.0;
  combo.anchor_y_pt = 500.0;
  combo.width_pt = 340.0;
  combo.height_pt = 205.0;
  combo.extra_series.push_back(ChartSeries{
      .name = res.GetString(app::strings::demo_sheet_margin_percent),
      .values = {67.4, 69.2, 71.1, 73.8},
      .color_rgb = "D24726",
      .kind_override = ChartKind::Line,
      .secondary_axis = true});
  s1.charts.push_back(std::move(combo));

  OfficeChart donut;
  donut.kind = ChartKind::Doughnut;
  donut.title = res.GetString(app::strings::demo_sheet_chart_mix);
  donut.categories = {"APAC", "EMEA", res.GetString(app::strings::demo_sheet_americas), "Cloud SaaS", "OEM"};
  donut.series_name = res.GetString(app::strings::demo_sheet_fy_total);
  donut.values = {1391500.0, 831500.0, 1439500.0, 828000.0, 353500.0};
  donut.accent_rgb = "2B579A";
  donut.show_data_labels = true;
  donut.show_legend = true;
  donut.anchor_x_pt = 382.0;
  donut.anchor_y_pt = 500.0;
  donut.width_pt = 300.0;
  donut.height_pt = 205.0;
  s1.charts.push_back(std::move(donut));

  OfficeChart radar;
  radar.kind = ChartKind::Radar;
  radar.title = res.GetString(app::strings::demo_sheet_chart_radar);
  radar.categories = {res.GetString(app::strings::demo_sheet_china), "US", "EMEA", res.GetString(app::strings::demo_sheet_cloud), "OEM", "SEA"};
  radar.series_name = res.GetString(app::strings::demo_sheet_quota_percent);
  radar.values = {118.0, 122.0, 104.0, 131.0, 114.0, 109.0};
  radar.accent_rgb = "0F766E";
  radar.show_data_labels = true;
  radar.show_legend = false;
  radar.anchor_x_pt = 700.0;
  radar.anchor_y_pt = 500.0;
  radar.width_pt = 280.0;
  radar.height_pt = 205.0;
  s1.charts.push_back(std::move(radar));
}

void BuildIncome(Worksheet& sp, const Resources& res) {
  sp.tab_color_rgb = "2B579A";
  sp.frozen_rows = 3;
  sp.frozen_cols = 1;
  sp.col_widths_pt[1] = 178.0;
  for (std::uint32_t c = 2; c <= 13; ++c) sp.col_widths_pt[c] = 68.0;
  sp.col_widths_pt[14] = 88.0;
  sp.col_widths_pt[15] = 74.0;

  sp.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_pnl_banner));
  sp.merged_ranges.push_back(MergedRange{.start_row = 1, .start_col = 1, .end_row = 1, .end_col = 15});
  if (OfficeCell* pb = sp.MutableCellAt(1, 1)) {
    pb->bold = true; pb->font_size_pt = 12.5; pb->fill_rgb = "2B579A"; pb->text_rgb = "FFFFFF";
  }
  SetRowHeight(sp, 1, 26.0);
  const std::string months[] = {
      res.GetString(app::strings::demo_month_1),
      res.GetString(app::strings::demo_month_2),
      res.GetString(app::strings::demo_month_3),
      res.GetString(app::strings::demo_month_4),
      res.GetString(app::strings::demo_month_5),
      res.GetString(app::strings::demo_month_6),
      res.GetString(app::strings::demo_month_7),
      res.GetString(app::strings::demo_month_8),
      res.GetString(app::strings::demo_month_9),
      res.GetString(app::strings::demo_month_10),
      res.GetString(app::strings::demo_month_11),
      res.GetString(app::strings::demo_month_12),
      res.GetString(app::strings::demo_sheet_fy_total), res.GetString(app::strings::demo_sheet_revenue_percent)};
  sp.SetCellInput(3, 1, res.GetString(app::strings::demo_sheet_income_item));
  for (std::uint32_t i = 0; i < 14; ++i) sp.SetCellInput(3, 2 + i, months[i]);
  for (std::uint32_t c = 1; c <= 15; ++c) {
    if (OfficeCell* h = sp.MutableCellAt(3, c)) {
      h->bold = true; h->fill_rgb = "E8EEF7"; h->text_rgb = "1F3864";
      h->border_bottom_style = CellBorderStyle::Medium;
    }
  }
  auto set_monthly = [&](std::uint32_t r, const std::string& label, double base, double step) {
    sp.SetCellInput(r, 1, label);
    for (std::uint32_t m = 0; m < 12; ++m) {
      const double val = std::round(base + step * static_cast<double>(m) + ((m % 3 == 2) ? step * 1.4 : 0.0));
      sp.SetCellInput(r, 2 + m, std::to_string(static_cast<int>(val)));
    }
    const std::string rs = std::to_string(r);
    sp.SetCellInput(r, 14, "=SUM(B" + rs + ":M" + rs + ")");
    sp.SetCellInput(r, 15, "=N" + rs + "/N$7");
  };
  set_monthly(4, res.GetString(app::strings::demo_sheet_subscriptions), 190.0, 14.0);
  set_monthly(5, res.GetString(app::strings::demo_sheet_licenses), 115.0, 6.5);
  set_monthly(6, res.GetString(app::strings::demo_sheet_professional_services), 42.0, 2.2);
  sp.SetCellInput(7, 1, res.GetString(app::strings::demo_sheet_total_revenue));
  for (std::uint32_t c = 2; c <= 14; ++c) {
    const std::string col = CellAddress::ColumnToLetters(c);
    sp.SetCellInput(7, c, "=SUM(" + col + "4:" + col + "6)");
  }
  sp.SetCellInput(7, 15, "=N7/N$7");
  set_monthly(8, res.GetString(app::strings::demo_sheet_cogs), 98.0, 4.8);
  sp.SetCellInput(9, 1, res.GetString(app::strings::demo_sheet_profit));
  sp.SetCellInput(10, 1, res.GetString(app::strings::demo_sheet_margin_percent));
  for (std::uint32_t c = 2; c <= 14; ++c) {
    const std::string col = CellAddress::ColumnToLetters(c);
    sp.SetCellInput(9, c, "=" + col + "7-" + col + "8");
    sp.SetCellInput(10, c, "=" + col + "9/" + col + "7");
  }
  sp.SetCellInput(9, 15, "=N9/N$7");
  set_monthly(11, res.GetString(app::strings::demo_sheet_rd), 72.0, 2.5);
  set_monthly(12, res.GetString(app::strings::demo_sheet_marketing), 64.0, 3.1);
  set_monthly(13, res.GetString(app::strings::demo_sheet_administration), 31.0, 0.9);
  sp.SetCellInput(14, 1, res.GetString(app::strings::demo_sheet_opex));
  sp.SetCellInput(15, 1, res.GetString(app::strings::demo_sheet_ebitda));
  sp.SetCellInput(16, 1, res.GetString(app::strings::demo_sheet_tax));
  sp.SetCellInput(17, 1, res.GetString(app::strings::demo_sheet_net_income));
  sp.SetCellInput(18, 1, res.GetString(app::strings::demo_sheet_net_margin));
  for (std::uint32_t c = 2; c <= 14; ++c) {
    const std::string col = CellAddress::ColumnToLetters(c);
    sp.SetCellInput(14, c, "=SUM(" + col + "11:" + col + "13)");
    sp.SetCellInput(15, c, "=" + col + "9-" + col + "14");
    sp.SetCellInput(16, c, "=ROUND(" + col + "15*0.2,1)");
    sp.SetCellInput(17, c, "=" + col + "15-" + col + "16");
    sp.SetCellInput(18, c, "=" + col + "17/" + col + "7");
  }
  sp.SetCellInput(14, 15, "=N14/N$7");
  sp.SetCellInput(15, 15, "=N15/N$7");
  sp.SetCellInput(17, 15, "=N17/N$7");
  for (std::uint32_t r = 4; r <= 18; ++r) {
    const bool is_pct = (r == 10 || r == 18);
    const bool is_tot = (r == 7 || r == 9 || r == 14 || r == 15 || r == 17);
    for (std::uint32_t c = 1; c <= 15; ++c) {
      if (OfficeCell* cell = sp.MutableCellAt(r, c)) {
        if (is_tot) {
          cell->bold = true;
          cell->fill_rgb = (r == 17) ? "E8F2EC" : "F8FAFC";
          cell->border_top_style = CellBorderStyle::Thin;
          cell->border_bottom_style = (r == 17) ? CellBorderStyle::Double : CellBorderStyle::Thin;
        }
        if (c >= 2 && c <= 14) cell->number_format = is_pct ? "0.0%" : "$#,##0";
        else if (c == 15 && !is_pct) cell->number_format = "0.0%";
      }
    }
  }
  sp.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::ColorScale, .start_row = 17, .start_col = 2, .end_row = 17, .end_col = 13});
  OfficeChart pnl_ch;
  pnl_ch.kind = ChartKind::Line;
  pnl_ch.title = res.GetString(app::strings::demo_sheet_pnl_chart);
  pnl_ch.categories.assign(months, months + 12);
  pnl_ch.series_name = res.GetString(app::strings::demo_sheet_total_revenue_unit);
  pnl_ch.values = {347, 370, 424, 415, 438, 492, 483, 506, 560, 551, 574, 629};
  pnl_ch.accent_rgb = "2B579A";
  pnl_ch.show_legend = true;
  pnl_ch.anchor_x_pt = 24.0;
  pnl_ch.anchor_y_pt = 420.0;
  pnl_ch.width_pt = 560.0;
  pnl_ch.height_pt = 215.0;
  pnl_ch.extra_series.push_back(ChartSeries{
      .name = res.GetString(app::strings::demo_sheet_income_unit),
      .values = {66, 76, 106, 97, 108, 138, 129, 139, 169, 160, 171, 201},
      .color_rgb = "217346"});
  sp.charts.push_back(std::move(pnl_ch));
}

void BuildProjections(Worksheet& s2, const Resources& res) {
  s2.tab_color_rgb = "7C3AED";
  s2.frozen_rows = 1;
  s2.col_widths_pt[1] = 148.0;
  s2.col_widths_pt[2] = 94.0;
  s2.col_widths_pt[3] = 84.0;
  s2.col_widths_pt[4] = 84.0;
  s2.col_widths_pt[5] = 84.0;
  s2.col_widths_pt[6] = 100.0;
  s2.col_widths_pt[7] = 104.0;
  s2.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_initiative));
  s2.SetCellInput(1, 2, res.GetString(app::strings::demo_sheet_capex));
  s2.SetCellInput(1, 3, res.GetString(app::strings::demo_sheet_y1));
  s2.SetCellInput(1, 4, res.GetString(app::strings::demo_sheet_y2));
  s2.SetCellInput(1, 5, res.GetString(app::strings::demo_sheet_y3));
  s2.SetCellInput(1, 6, res.GetString(app::strings::demo_sheet_roi));
  s2.SetCellInput(1, 7, res.GetString(app::strings::demo_sheet_npv));
  for (std::uint32_t c = 1; c <= 7; ++c) {
    if (OfficeCell* h = s2.MutableCellAt(1, c)) {
      h->bold = true; h->fill_rgb = "1E3A5F"; h->text_rgb = "FFFFFF";
    }
  }
  const std::string projs[10][5] = {
      {res.GetString(app::strings::demo_sheet_project_pdf), "120", "65", "90", "130"},
      {res.GetString(app::strings::demo_sheet_project_sync), "200", "80", "140", "210"},
      {res.GetString(app::strings::demo_sheet_project_rag), "150", "95", "160", "240"},
      {res.GetString(app::strings::demo_sheet_project_mobile), "90", "40", "70", "95"},
      {res.GetString(app::strings::demo_sheet_project_cjk), "85", "48", "72", "92"},
      {res.GetString(app::strings::demo_sheet_project_crypto), "110", "55", "88", "118"},
      {res.GetString(app::strings::demo_sheet_project_wasm), "175", "72", "128", "195"},
      {res.GetString(app::strings::demo_sheet_project_bi), "130", "64", "105", "148"},
      {res.GetString(app::strings::demo_sheet_project_crdt), "240", "85", "165", "270"},
      {res.GetString(app::strings::demo_sheet_project_store), "95", "45", "78", "115"},
  };
  for (std::uint32_t i = 0; i < 10; ++i) {
    const std::uint32_t r = 2 + i;
    const std::string rs = std::to_string(r);
    for (std::uint32_t c = 0; c < 5; ++c) s2.SetCellInput(r, c + 1, projs[i][c]);
    s2.SetCellInput(r, 6, "=LET(cf,SUM(C" + rs + ":E" + rs + "),ROUND((cf-B" + rs + ")/B" + rs + "*100,1))");
    s2.SetCellInput(r, 7, "=ROUND(NPV(0.1,C" + rs + ":E" + rs + ")-B" + rs + ",1)");
  }
  s2.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::DataBar, .start_row = 2, .start_col = 7, .end_row = 11, .end_col = 7, .fill_rgb = "7C3AED"});
  s2.SetCellInput(13, 1, "CORREL(CapEx, Y3)");
  s2.SetCellInput(13, 2, "=ROUND(CORREL(B2:B11,E2:E11),3)");
  s2.SetCellInput(13, 4, res.GetString(app::strings::demo_sheet_monthly_pmt));
  s2.SetCellInput(13, 6, "=ROUND(ABS(PMT(0.06/12,60,500000)),2)");
  if (OfficeCell* pm = s2.MutableCellAt(13, 6)) { pm->number_format = "$#,##0.00"; pm->bold = true; }
  s2.SetCellInput(15, 1, "SEQUENCE(6,1,2026)");
  s2.SetCellInput(16, 1, "=SEQUENCE(6,1,2026,1)");
  s2.SetCellInput(15, 3, "TRANSPOSE(SEQUENCE(2,3))");
  s2.SetCellInput(16, 3, "=TRANSPOSE(SEQUENCE(2,3))");
  s2.SetCellInput(15, 6, "FILTER(CapEx >= 130)");
  s2.SetCellInput(16, 6, "=FILTER(A2:B11,B2:B11>=130)");
}

void BuildLedger(Worksheet& big, const Resources& res) {
  big.tab_color_rgb = "D97706";
  big.frozen_rows = 1;
  big.auto_filter_ref = LedgerRange();
  big.max_row = kLedgerLastRow;
  big.max_col = 6;
  big.rows.reserve(kLedgerLastRow);
  big.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_col_order_id));
  big.SetCellInput(1, 2, res.GetString(app::strings::demo_sheet_col_account));
  big.SetCellInput(1, 3, res.GetString(app::strings::demo_sheet_col_dept));
  big.SetCellInput(1, 4, res.GetString(app::strings::demo_sheet_col_amount));
  big.SetCellInput(1, 5, res.GetString(app::strings::demo_sheet_col_quarter));
  big.SetCellInput(1, 6, res.GetString(app::strings::demo_sheet_col_status));
  for (std::uint32_t c = 1; c <= 6; ++c) {
    if (OfficeCell* h = big.MutableCellAt(1, c)) {
      h->bold = true; h->fill_rgb = "E8F2EC"; h->text_rgb = "1B5E20";
    }
  }

  const std::string depts[5] = {
      res.GetString(app::strings::demo_sheet_dept_0),
      res.GetString(app::strings::demo_sheet_dept_1),
      res.GetString(app::strings::demo_sheet_dept_2),
      res.GetString(app::strings::demo_sheet_dept_3),
      res.GetString(app::strings::demo_sheet_dept_4),
  };
  const std::string statuses[3] = {
      res.GetString(app::strings::demo_sheet_status_0),
      res.GetString(app::strings::demo_sheet_status_1),
      res.GetString(app::strings::demo_sheet_status_2),
  };
  for (std::uint32_t r = 2; r <= kLedgerLastRow; ++r) {
    SheetRow sr;
    sr.row_index = r;
    sr.cells.reserve(6);
    sr.cells.push_back(OfficeCell{.row = r, .col = 1, .ref = CellAddress::Format(r, 1), .type = CellValueType::String,
                                  .raw_value = "INV-" + std::to_string(100000 + r),
                                  .formatted_value = "INV-" + std::to_string(100000 + r)});
    sr.cells.push_back(OfficeCell{.row = r, .col = 2, .ref = CellAddress::Format(r, 2), .type = CellValueType::String,
                                  .raw_value = "ACC-" + std::to_string(1000 + (r % 250)),
                                  .formatted_value = "ACC-" + std::to_string(1000 + (r % 250))});
    const std::string& dept = depts[r % 5];
    sr.cells.push_back(OfficeCell{.row = r, .col = 3, .ref = CellAddress::Format(r, 3), .type = CellValueType::String,
                                  .raw_value = dept, .formatted_value = dept});
    const double amt = 1250.0 + static_cast<double>((r * 37) % 9800);
    const std::string amt_s = std::to_string(static_cast<int>(amt));
    sr.cells.push_back(OfficeCell{.row = r, .col = 4, .ref = CellAddress::Format(r, 4), .type = CellValueType::Number,
                                  .raw_value = amt_s, .formatted_value = "$" + amt_s, .numeric_value = amt,
                                  .number_format = "$#,##0"});
    const std::string q = "Q" + std::to_string(1 + (r % 4));
    sr.cells.push_back(OfficeCell{.row = r, .col = 5, .ref = CellAddress::Format(r, 5), .type = CellValueType::String,
                                  .raw_value = q, .formatted_value = q});
    const std::string& st = statuses[r % 3];
    sr.cells.push_back(OfficeCell{.row = r, .col = 6, .ref = CellAddress::Format(r, 6), .type = CellValueType::String,
                                  .raw_value = st, .formatted_value = st});
    big.rows.push_back(std::move(sr));
  }
}

void BuildPivot(OfficeController& tmp, std::size_t big_idx, const Resources& res) {
  PivotTable pt;
  pt.name = "DeptQuarterPivot";
  pt.source_sheet_index = big_idx;
  pt.source_range = LedgerRange();
  pt.target_row = 2;
  pt.target_col = 1;
  pt.row_fields = {res.GetString(app::strings::demo_sheet_col_dept)};
  pt.col_fields = {res.GetString(app::strings::demo_sheet_col_quarter)};
  pt.value_fields = {PivotValueField{
      .field_name = res.GetString(app::strings::demo_sheet_col_amount),
      .aggregation = PivotAggregation::Sum,
      .display_name = res.GetString(app::strings::demo_sheet_amount_sum)}};
  pt.show_grand_totals = true;
  if (tmp.Spreadsheet().CreatePivotTable(std::move(pt), /*on_new_sheet=*/true).has_value()) {
    tmp.Spreadsheet().RenameActiveSheet(res.GetString(app::strings::demo_sheet_tab_pivot));
    tmp.Spreadsheet().SetActiveSheetTabColor("0F766E");
    tmp.Spreadsheet().SetActiveSheet(0);
  }
}

} // namespace

OfficeDocument BuildDemoWorkbook(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreateWorkbook(res.GetString(app::strings::demo_sheet_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_sheet_creator);
  auto& wb = *doc.AsWorkbook();

  const std::string pnl_name = res.GetString(app::strings::demo_sheet_tab_pnl);
  const std::string ledger_name = res.GetString(app::strings::demo_sheet_tab_ledger);

  BuildSummary(wb.sheets.front(), res, pnl_name, ledger_name);
  const auto income = doc.AddWorksheet(pnl_name).value();
  BuildIncome(wb.sheets[income], res);
  const auto projections = doc.AddWorksheet(res.GetString(app::strings::demo_sheet_tab_arrays)).value();
  BuildProjections(wb.sheets[projections], res);
  const auto ledger = doc.AddWorksheet(ledger_name).value();
  BuildLedger(wb.sheets[ledger], res);
  wb.RecalculateFormulas();

  OfficeController controller;
  controller.Load(std::move(doc));
  BuildPivot(controller, ledger, res);
  return *controller.Document();
}

} // namespace clear_office
