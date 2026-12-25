#include <huxerui/office/view.h>

#include "controller/controller_access.h"
#include "view/text_format_actions.h"
#include "core/document_text.h"
#include "render/paint.h"
#include "core/text_util.h"
#include "view/view_chrome.h"
#include "view/view_mobile.h"
#include "view/view_surfaces.h"

#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/color.h>
#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/huxerui.h>
#include <huxerui/markdown.h>
#include <huxerui/paint.h>
#include <huxerui/presentation.h>
#include <huxerui/resource.h>
#include <huxerui/scroll.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/transfer.h>
#include <huxerui/virtual_layout.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <functional>
#include <memory>
#include <optional>
#include <sstream>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

namespace huxerui::office {

using namespace huxerui;
using namespace huxerui::office::internal;
namespace strings = huxerui_office::strings;
#define Tr(k) UseString(k)

namespace {

View InspectorSection(const OfficePalette& pal, std::string heading, Views rows) {
  return Column {
    Text(std::move(heading))
        .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
    Column { std::move(rows) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(Spacing(6.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
         CornerRadius(6.0F), ClipChildren(), CrossAlign(CrossAxisAlignment::Stretch));
}

View InspectorSwatches(const OfficePalette& pal, std::function<void(std::string)> on_pick) {
  static constexpr const char* kSwatches[7] = {"1F2328", "2B579A", "217346", "D24726", "D97706", "7C3AED", "F3F4F6"};
  Views dots;
  for (const char* hex : kSwatches) {
    std::string h(hex);
    dots.Add(Column {}.With(
        Frame{.width = 22.0F, .height = 22.0F}, Background(internal::ParseHexColor(h, pal.accent)),
        Border(pal.hairline, 1.0F), CornerRadius(4.0F), PointerCursor(PointerCursorKind::Hand))
        .OnClick([on_pick, h] { on_pick(h); }));
  }
  dots.Add(MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                      [on_pick] { on_pick(""); }, 24.0F));
  return Row { std::move(dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
View BuildWordInspector(OfficeController controller, const OfficePalette& pal,
                        std::shared_ptr<const OfficeDocument> doc) {
  Views body;
  const auto* word = doc->AsWord();
  const auto wctrl = controller.Word();
  const auto blk_idx = wctrl.SelectedBlockIndex();
  const auto run = TextFormatActions(controller).ActiveRun();
  const OfficeParagraph* cur_p = (blk_idx < word->blocks.size() && word->blocks[blk_idx].kind == BlockKind::Paragraph)
                                     ? &word->blocks[blk_idx].paragraph
                                     : nullptr;
  const std::uint32_t cur_h = cur_p ? cur_p->heading_level : 0U;
  const std::string cur_sid = cur_p ? cur_p->style_id : std::string{};
  const ParagraphAlign cur_al = cur_p ? cur_p->align : ParagraphAlign::Default;
  const double cur_ls = cur_p ? cur_p->line_spacing : 1.15;
  Views style_rows;
  style_rows.Add(Row {
    MiniToggle("H1", pal, cur_h == 1, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(1); }, 36.0F),
    MiniToggle("H2", pal, cur_h == 2, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(2); }, 36.0F),
    MiniToggle("H3", pal, cur_h == 3, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(3); }, 36.0F),
    MiniToggle("P", pal, cur_h == 0 && cur_sid != "Quote" && cur_sid != "Code", true, FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(0); }, 34.0F),
    MiniToggle("Q", pal, cur_sid == "Quote", true, FontWeight::Medium, FontSlant::Italic, TextDecoration::None,
               [wctrl] { wctrl.SetQuoteStyle(); }, 34.0F),
    MiniToggle("</>", pal, cur_sid == "Code", true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetCodeStyle(); }, 40.0F),
  }.With(Spacing(4.0F)));
  style_rows.Add(Row {
    MiniToggle("B", pal, run.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [controller] { TextFormatActions(controller).Toggle(TextToggle::Bold); }, 32.0F),
    MiniToggle("I", pal, run.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
               [controller] { TextFormatActions(controller).Toggle(TextToggle::Italic); }, 32.0F),
    MiniToggle("U", pal, run.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
               [controller] { TextFormatActions(controller).Toggle(TextToggle::Underline); }, 32.0F),
    MiniToggle("S", pal, run.strikethrough, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
               [controller] { TextFormatActions(controller).Toggle(TextToggle::Strike); }, 32.0F),
    MiniToggle("A-", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [controller] { TextFormatActions(controller).AdjustFontSize(-1.0); }, 34.0F),
    MiniToggle("A+", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [controller] { TextFormatActions(controller).AdjustFontSize(1.0); }, 34.0F),
  }.With(Spacing(4.0F)));
  style_rows.Add(InspectorSwatches(pal, [controller](std::string rgb) { TextFormatActions(controller).SetColor(std::move(rgb)); }));
  style_rows.Add(Row {
    MiniIconToggle(IconKind::AlignLeft, pal, cur_al == ParagraphAlign::Left || cur_al == ParagraphAlign::Default, true,
                   [controller] { TextFormatActions(controller).SetAlign(ParagraphAlign::Left); }, 34.0F),
    MiniIconToggle(IconKind::AlignCenter, pal, cur_al == ParagraphAlign::Center, true,
                   [controller] { TextFormatActions(controller).SetAlign(ParagraphAlign::Center); }, 34.0F),
    MiniIconToggle(IconKind::AlignRight, pal, cur_al == ParagraphAlign::Right, true,
                   [controller] { TextFormatActions(controller).SetAlign(ParagraphAlign::Right); }, 34.0F),
    MiniIconToggle(IconKind::AlignJustify, pal, cur_al == ParagraphAlign::Justify, true,
                   [controller] { TextFormatActions(controller).SetAlign(ParagraphAlign::Justify); }, 34.0F),
    MiniToggle("1.0", pal, std::fabs(cur_ls - 1.0) < 0.05, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetLineSpacing(1.0); }, 34.0F),
    MiniToggle("1.5", pal, std::fabs(cur_ls - 1.5) < 0.05, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetLineSpacing(1.5); }, 34.0F),
  }.With(Spacing(4.0F)));
  body.Add(InspectorSection(pal, Tr(strings::pane_word_style), std::move(style_rows)));

  Views page_rows;
  page_rows.Add(Row {
    MiniToggle("1C", pal, word->columns <= 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetColumns(1); }, 36.0F),
    MiniToggle("2C", pal, word->columns == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetColumns(2); }, 36.0F),
    MiniToggle("3C", pal, word->columns == 3, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetColumns(3); }, 36.0F),
    MiniToggle(Tr(strings::btn_orientation), pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.TogglePageOrientation(); }, 96.0F),
  }.With(Spacing(4.0F)));
  body.Add(InspectorSection(pal, Tr(strings::tab_layout), std::move(page_rows)));

  if (blk_idx < word->blocks.size() && word->blocks[blk_idx].kind == BlockKind::Image) {
    Views img_rows;
    img_rows.Add(Row {
      MiniToggle("40%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 40.0); }, 50.0F),
      MiniToggle("65%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 65.0); }, 50.0F),
      MiniToggle("85%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 85.0); }, 50.0F),
      MiniToggle("100%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 100.0); }, 52.0F),
    }.With(Spacing(4.0F)));
    body.Add(InspectorSection(pal, Tr(strings::tab_picture_tools), std::move(img_rows)));
  }
  if (const auto* wd = doc->AsWord(); wd && (!wd->footnotes.empty() || !wd->endnotes.empty())) {
    Views note_rows;
    for (std::size_t fi = 0; fi < wd->footnotes.size(); ++fi) {
      const auto& fn = wd->footnotes[fi];
      std::string lbl = "[" + (fn.id.empty() ? std::to_string(fi + 1) : fn.id) + "] " + fn.PlainText();
      SafeTruncateUtf8(lbl, 28);
      note_rows.Add(Row {
        Text(std::move(lbl)).LineLimit(1)
            .Style(TextStyle{Font::System(11.0F), pal.ink}).With(Grow(), PointerCursor(PointerCursorKind::Hand))
            .OnClick([wctrl, ab = fn.anchor_block] { wctrl.SelectBlock(ab); }),
        MiniToggle("\xC3\x97", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl, fi] { wctrl.DeleteFootnote(fi); }, 22.0F),
      }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
    }
    for (std::size_t ei = 0; ei < wd->endnotes.size(); ++ei) {
      const auto& en = wd->endnotes[ei];
      std::string lbl = "E[" + (en.id.empty() ? std::to_string(ei + 1) : en.id) + "] " + en.PlainText();
      SafeTruncateUtf8(lbl, 28);
      note_rows.Add(Row {
        Text(std::move(lbl)).LineLimit(1)
            .Style(TextStyle{Font::System(11.0F), pal.accent_ink})
            .With(Grow(), PointerCursor(PointerCursorKind::Hand))
            .OnClick([wctrl, ab = en.anchor_block] { wctrl.SelectBlock(ab); }),
        MiniToggle("\xC3\x97", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl, ei] { wctrl.DeleteEndnote(ei); }, 22.0F),
      }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
    }
    body.Add(InspectorSection(pal, Tr(strings::pane_notes), std::move(note_rows)));
  }
  return Column { std::move(body) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View BuildSheetInspector(OfficeController controller, const OfficePalette& pal,
                         std::shared_ptr<const OfficeDocument> doc,
                         State<std::size_t> pivot_idx_st,
                         State<std::string> pivot_slicer_field_st) {
  Views body;
  const auto sctrl = controller.Spreadsheet();
  const auto sel = sctrl.ActiveCellSelection();
  const TextFormatActions actions(controller);
  const auto run = actions.ActiveRun();
  Views cell_rows;
  cell_rows.Add(Text(sel.Address()).Style(TextStyle{Font::Monospace(12.0F).WithWeight(FontWeight::SemiBold), pal.accent_ink}));
  cell_rows.Add(Row {
    MiniToggle("B", pal, run.bold, actions.CanFormat(), FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [controller] { TextFormatActions(controller).Toggle(TextToggle::Bold); }, 34.0F),
    MiniToggle("I", pal, run.italic, actions.CanFormat(), FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
               [controller] { TextFormatActions(controller).Toggle(TextToggle::Italic); }, 34.0F),
    MiniToggle("U", pal, run.underline, actions.CanFormat(), FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
               [controller] { TextFormatActions(controller).Toggle(TextToggle::Underline); }, 34.0F),
    MiniToggle("Wrap", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.ToggleActiveCellWrapText(); }, 52.0F),
    MiniToggle("Merge", pal, sctrl.IsActiveSelectionMerged(), true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.ToggleMergeAndCenterSelection(); }, 56.0F),
  }.With(Spacing(4.0F)));
  cell_rows.Add(Row {
    MiniToggle("Gen", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.FormatNumber(NumberFormatPreset::General); }, 42.0F),
    MiniToggle("$", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.FormatNumber(NumberFormatPreset::Currency); }, 34.0F),
    MiniToggle("¥", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.FormatNumber(NumberFormatPreset::Cny); }, 34.0F),
    MiniToggle("%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.FormatNumber(NumberFormatPreset::Percent); }, 34.0F),
    MiniToggle(".0+", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.AdjustActiveCellDecimals(1); }, 34.0F),
    MiniToggle(".0-", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.AdjustActiveCellDecimals(-1); }, 34.0F),
  }.With(Spacing(4.0F)));
  cell_rows.Add(InspectorSwatches(pal, [sctrl](std::string rgb) { sctrl.SetActiveCellFillColor(std::move(rgb)); }));
  cell_rows.Add(Row {
    MiniToggle("All", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.SetBorders(CellBorderPreset::All); }, 48.0F),
    MiniToggle("Outer", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.SetBorders(CellBorderPreset::Outer); }, 54.0F),
    MiniToggle("None", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.SetBorders(CellBorderPreset::None); }, 54.0F),
    MiniToggle("CF", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [sctrl] { sctrl.AddConditionalFormatRule(ConditionalRuleKind::DataBar); }, 48.0F),
  }.With(Spacing(4.0F)));
  const auto* wb = doc->AsWorkbook();
  const std::size_t active_si = sctrl.ActiveSheetIndex();
  const bool has_pivots = (wb && active_si < wb->sheets.size() && !wb->sheets[active_si].pivot_tables.empty());
  if (!has_pivots) {
    body.Add(InspectorSection(pal, Tr(strings::pane_sheet_cell), std::move(cell_rows)));
  }
  if (wb && active_si < wb->sheets.size()) {
    const auto& ws = wb->sheets[active_si];

    // Chart Series & Secondary Axis Quick Controls
    if (!ws.charts.empty()) {
      Views chart_rows;
      for (std::size_t ci = 0; ci < ws.charts.size(); ++ci) {
        const auto& ch = ws.charts[ci];
        std::string ctitle = ch.title.empty() ? ("Chart " + std::to_string(ci + 1)) : ch.title;
        SafeTruncateUtf8(ctitle, 22);
        chart_rows.Add(Row {
          Text(std::move(ctitle)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
              .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink}).With(Grow()),
          MiniToggle(Tr(strings::btn_combo_chart), pal, ch.kind == ChartKind::Combo, true, FontWeight::Medium,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, ci, cur = ch.kind] {
                       sctrl.SetSheetChartKind(ci, cur == ChartKind::Combo ? ChartKind::Bar : ChartKind::Combo);
                     }, 82.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
        chart_rows.Add(Row {
          MiniToggle(Tr(strings::btn_data_labels), pal, ch.show_data_labels, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, ci, cur = ch.show_data_labels, leg = ch.show_legend] {
                       sctrl.SetSheetChartDisplayOptions(ci, !cur, leg);
                     }, 54.0F),
          MiniToggle(Tr(strings::btn_trendline), pal, ch.show_trendline, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, ci, cur = ch.show_trendline] {
                       sctrl.SetSheetChartTrendline(ci, !cur);
                     }, 60.0F),
          MiniToggle(Tr(strings::btn_doughnut_chart), pal, ch.kind == ChartKind::Doughnut, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, ci] { sctrl.SetSheetChartKind(ci, ChartKind::Doughnut); }, 60.0F),
          MiniToggle(Tr(strings::btn_radar_chart), pal, ch.kind == ChartKind::Radar, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, ci] { sctrl.SetSheetChartKind(ci, ChartKind::Radar); }, 48.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
        for (std::size_t ei = 0; ei < ch.extra_series.size(); ++ei) {
          const auto& ser = ch.extra_series[ei];
          const ChartKind eff_k = ch.EffectiveExtraSeriesKind(ei);
          std::string sname = ser.name.empty() ? ("Series " + std::to_string(ei + 2)) : ser.name;
          SafeTruncateUtf8(sname, 12);
          chart_rows.Add(Row {
            Text(std::move(sname)).LineLimit(1).Style(TextStyle{Font::System(10.5F), pal.ink_secondary}).With(Grow()),
            MiniToggle(eff_k == ChartKind::Line ? "Line" : (eff_k == ChartKind::Area ? "Area" : "Bar"),
                       pal, eff_k == ChartKind::Line, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [sctrl, ci, ei, eff_k, sec = ser.secondary_axis] {
                         const ChartKind nxt = (eff_k == ChartKind::Bar) ? ChartKind::Line
                                             : (eff_k == ChartKind::Line) ? ChartKind::Area : ChartKind::Bar;
                         sctrl.SetSheetChartSeriesConfig(ci, ei, nxt, sec);
                       }, 40.0F),
            MiniToggle(Tr(strings::btn_secondary_axis), pal, ser.secondary_axis, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [sctrl, ci, ei, ov = ser.kind_override, sec = ser.secondary_axis] {
                         sctrl.SetSheetChartSeriesConfig(ci, ei, ov, !sec);
                       }, 58.0F),
          }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
        }
      }
      body.Add(InspectorSection(pal, Tr(strings::pane_chart_series), std::move(chart_rows)));
    }

    // Structured Excel Tables Controls (Totals Row & Convert to Range)
    if (!ws.tables.empty()) {
      Views tbl_rows;
      for (std::size_t ti = 0; ti < ws.tables.size(); ++ti) {
        const auto& tbl = ws.tables[ti];
        std::string tname = tbl.name.empty() ? ("Table" + std::to_string(ti + 1)) : tbl.name;
        SafeTruncateUtf8(tname, 14);
        tbl_rows.Add(Row {
          Text(std::move(tname)).LineLimit(1)
              .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink}).With(Grow()),
          MiniToggle(Tr(strings::btn_totals_row), pal, tbl.totals, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, ti, next = !tbl.totals] { sctrl.ToggleTableTotalsRow(ti, next); }, 52.0F),
          MiniToggle(Tr(strings::btn_convert_range), pal, false, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, ti] { sctrl.RemoveTable(ti); }, 64.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
      }
      body.Add(InspectorSection(pal, Tr(strings::pane_tables), std::move(tbl_rows)));
    }

    // Defined Names / Name Manager quick jump & delete
    if (!wb->defined_names.empty()) {
      Views dn_rows;
      for (const auto& dn : wb->defined_names) {
        std::string label = dn.name + " (" + dn.formula + ")";
        SafeTruncateUtf8(label, 24);
        dn_rows.Add(Row {
          Text(std::move(label)).LineLimit(1)
              .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Medium), pal.accent_ink})
              .With(Grow(), PointerCursor(PointerCursorKind::Hand))
              .OnClick([sctrl, nm = dn.name] { (void)sctrl.SelectCellByAddress(nm); }),
          MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [sctrl, nm = dn.name] { (void)sctrl.RemoveNamedRange(nm); }, 22.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
      }
      body.Add(InspectorSection(pal, Tr(strings::pane_defined_names), std::move(dn_rows)));
    }

    // Interactive PivotTable Fields & Slicer Panel
    Views pivot_rows;
    if (ws.pivot_tables.empty()) {
      pivot_rows.Add(Text(Tr(strings::pane_pivot_empty))
                         .Style(TextStyle{Font::System(11.0F), pal.ink_muted}));
      pivot_rows.Add(Row {
        MiniToggle(Tr(strings::pane_pivot_create), pal, true, true, FontWeight::SemiBold,
                   FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.CreatePivotTableFromSelection(true); }, 148.0F),
      });
    } else {
      const std::size_t raw_pidx = pivot_idx_st;
      const std::size_t pidx = std::min(raw_pidx, ws.pivot_tables.size() - 1);
      const auto& pt = ws.pivot_tables[pidx];

      if (ws.pivot_tables.size() > 1) {
        Views pt_tabs;
        for (std::size_t i = 0; i < ws.pivot_tables.size(); ++i) {
          std::string pname = ws.pivot_tables[i].name.empty() ? ("PT" + std::to_string(i + 1)) : ws.pivot_tables[i].name;
          SafeTruncateUtf8(pname, 12);
          pt_tabs.Add(MiniToggle(std::move(pname), pal, i == pidx, true, FontWeight::Medium,
                                 FontSlant::Normal, TextDecoration::None,
                                 [pivot_idx_st, i] { pivot_idx_st = i; }, 68.0F));
        }
        pivot_rows.Add(ScrollView(Row(std::move(pt_tabs)).With(Spacing(4.0F)))
                           .ScrollAxis(Axis::Horizontal)
                           .With(Frame{.height = 28.0F}, ClipChildren()));
      }

      // Top toolbar: name + Refresh + Totals + Delete
      std::string pt_title = pt.name.empty() ? "PivotTable" : pt.name;
      SafeTruncateUtf8(pt_title, 14);
      pivot_rows.Add(Row {
        Text(std::move(pt_title)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
            .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.accent_ink}).With(Grow()),
        MiniToggle(Tr(strings::btn_pivot_refresh), pal, false, true, FontWeight::Medium,
                   FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.RefreshAllPivotTables(); }, 54.0F),
        MiniToggle(Tr(strings::btn_pivot_totals), pal, pt.show_grand_totals, true, FontWeight::Medium,
                   FontSlant::Normal, TextDecoration::None,
                   [sctrl, pidx, cur = pt.show_grand_totals] { sctrl.SetPivotShowGrandTotals(pidx, !cur); }, 44.0F),
        MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [sctrl, pidx] { sctrl.DeletePivotTable(pidx); }, 22.0F),
      }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

      // Source Fields checklist with one-click R / C / Σ assignment toggles
      const auto avail_fields = sctrl.PivotTableAvailableFields(pidx);
      pivot_rows.Add(Text(Tr(strings::pane_pivot_source_fields))
                         .Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}));
      for (const auto& fname : avail_fields) {
        const bool in_row = std::find(pt.row_fields.begin(), pt.row_fields.end(), fname) != pt.row_fields.end();
        const bool in_col = std::find(pt.col_fields.begin(), pt.col_fields.end(), fname) != pt.col_fields.end();
        const bool in_val = std::any_of(pt.value_fields.begin(), pt.value_fields.end(),
                                        [&](const PivotValueField& vf) { return vf.field_name == fname; });
        std::string flbl = fname;
        SafeTruncateUtf8(flbl, 14);
        pivot_rows.Add(Row {
          Text(std::move(flbl)).LineLimit(1)
              .Style(TextStyle{Font::System(11.0F).WithWeight((in_row || in_col || in_val) ? FontWeight::SemiBold : FontWeight::Regular),
                               (in_row || in_col || in_val) ? pal.ink : pal.ink_secondary})
              .With(Grow()),
          MiniToggle("R", pal, in_row, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                     [sctrl, pidx, fname] { sctrl.TogglePivotField(pidx, fname, PivotFieldArea::Rows); }, 22.0F),
          MiniToggle("C", pal, in_col, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                     [sctrl, pidx, fname] { sctrl.TogglePivotField(pidx, fname, PivotFieldArea::Columns); }, 22.0F),
          MiniToggle("Σ", pal, in_val, !in_val || pt.value_fields.size() > 1, FontWeight::SemiBold,
                     FontSlant::Normal, TextDecoration::None,
                     [sctrl, pidx, fname] { sctrl.TogglePivotField(pidx, fname, PivotFieldArea::Values); }, 22.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
      }

      // Active Zones: Rows, Columns, Values (with aggregation cycler)
      pivot_rows.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
      auto zone_chips = [&](std::string label, const std::vector<std::string>& fields, PivotFieldArea area) {
        Views rows;
        rows.Add(Text(std::move(label))
                     .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted}));
        if (fields.empty()) {
          rows.Add(Text("-").Style(TextStyle{Font::System(10.5F), pal.ink_muted}));
        } else {
          for (const auto& f : fields) {
            std::string fclip = f;
            SafeTruncateUtf8(fclip, 18);
            rows.Add(Row {
              Text(std::move(fclip)).LineLimit(1).Style(TextStyle{Font::System(10.5F), pal.ink}).With(Grow()),
              MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [sctrl, pidx, f, area] { sctrl.TogglePivotField(pidx, f, area); }, 20.0F),
            }.With(Spacing(4.0F), Padding(EdgeInsets::Symmetric(6.0F, 2.0F)), Background(pal.accent_soft),
                   Border(pal.accent_border, 1.0F), CornerRadius(4.0F), CrossAlign(CrossAxisAlignment::Center)));
          }
        }
        return Column(std::move(rows)).With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Stretch));
      };
      pivot_rows.Add(zone_chips(Tr(strings::pane_pivot_rows), pt.row_fields, PivotFieldArea::Rows));
      pivot_rows.Add(zone_chips(Tr(strings::pane_pivot_cols), pt.col_fields, PivotFieldArea::Columns));

      // Values zone with interactive aggregation cycler (SUM / CNT / AVG / MIN / MAX)
      Views val_zone_rows;
      val_zone_rows.Add(Text(Tr(strings::pane_pivot_values))
                            .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted}));
      auto agg_short = [](PivotAggregation a) -> const char* {
        switch (a) {
          case PivotAggregation::Sum: return "SUM";
          case PivotAggregation::Count: return "CNT";
          case PivotAggregation::Average: return "AVG";
          case PivotAggregation::Min: return "MIN";
          case PivotAggregation::Max: return "MAX";
        }
        return "SUM";
      };
      for (std::size_t vi = 0; vi < pt.value_fields.size(); ++vi) {
        const auto& vf = pt.value_fields[vi];
        std::string vclip = vf.field_name;
        SafeTruncateUtf8(vclip, 13);
        val_zone_rows.Add(Row {
          MiniToggle(agg_short(vf.aggregation), pal, true, true, FontWeight::Bold, FontSlant::Normal,
                     TextDecoration::None,
                     [sctrl, pidx, vi] { sctrl.CyclePivotValueAggregation(pidx, vi); }, 36.0F),
          Text(std::move(vclip)).LineLimit(1).Style(TextStyle{Font::System(10.5F), pal.ink}).With(Grow()),
          MiniToggle("×", pal, false, pt.value_fields.size() > 1, FontWeight::Bold, FontSlant::Normal,
                     TextDecoration::None,
                     [sctrl, pidx, fn = vf.field_name] { sctrl.TogglePivotField(pidx, fn, PivotFieldArea::Values); }, 20.0F),
        }.With(Spacing(4.0F), Padding(EdgeInsets::Symmetric(5.0F, 2.0F)), Background(pal.surface),
               Border(pal.hairline, 1.0F), CornerRadius(4.0F), CrossAlign(CrossAxisAlignment::Center)));
      }
      pivot_rows.Add(Column(std::move(val_zone_rows)).With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Stretch)));

      // Interactive Slicer Filter zone
      if (!avail_fields.empty()) {
        pivot_rows.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
        std::string active_sf = pivot_slicer_field_st;
        if (active_sf.empty() ||
            std::find(avail_fields.begin(), avail_fields.end(), active_sf) == avail_fields.end()) {
          active_sf = avail_fields.front();
        }
        pivot_rows.Add(Row {
          Text(Tr(strings::pane_pivot_slicer))
              .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted}).With(Grow()),
          MiniToggle(Tr(strings::btn_pivot_all), pal, !pt.filter_selections.contains(active_sf), true,
                     FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                     [sctrl, pidx, active_sf] { sctrl.SetPivotSlicerFilter(pidx, active_sf, {}); }, 36.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));

        Views sf_pills;
        for (std::size_t fi = 0; fi < avail_fields.size() && fi < 4; ++fi) {
          std::string sl = avail_fields[fi];
          SafeTruncateUtf8(sl, 8);
          sf_pills.Add(MiniToggle(std::move(sl), pal, avail_fields[fi] == active_sf, true, FontWeight::Medium,
                                  FontSlant::Normal, TextDecoration::None,
                                  [pivot_slicer_field_st, f = avail_fields[fi]] { pivot_slicer_field_st = f; }, 52.0F));
        }
        pivot_rows.Add(Row(std::move(sf_pills)).With(Spacing(3.0F)));

        const auto vals = sctrl.PivotTableFieldValues(pidx, active_sf);
        const auto fit = pt.filter_selections.find(active_sf);
        const bool filtered = (fit != pt.filter_selections.end() && !fit->second.empty());
        Views val_pills;
        for (std::size_t i = 0; i < vals.size() && i < 8; ++i) {
          const std::string& v = vals[i];
          const bool on = !filtered || std::find(fit->second.begin(), fit->second.end(), v) != fit->second.end();
          std::string vl = v;
          SafeTruncateUtf8(vl, 14);
          val_pills.Add(MiniToggle(
              std::move(vl), pal, on, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
              [sctrl, pidx, active_sf, vals, v, filtered, cur = filtered ? fit->second : std::vector<std::string>{}] {
                std::vector<std::string> next = filtered ? cur : vals;
                const auto it = std::find(next.begin(), next.end(), v);
                if (it != next.end()) next.erase(it);
                else next.push_back(v);
                if (next.empty() || next.size() >= vals.size()) next.clear();
                sctrl.SetPivotSlicerFilter(pidx, active_sf, std::move(next));
              }, 102.0F));
        }
        if (!vals.empty()) {
          pivot_rows.Add(Column(std::move(val_pills)).With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Stretch)));
        }
      }
    }
    body.Add(InspectorSection(pal, Tr(strings::pane_pivot_fields), std::move(pivot_rows)));
    if (has_pivots) {
      body.Add(InspectorSection(pal, Tr(strings::pane_sheet_cell), std::move(cell_rows)));
    }
  }
  return Column { std::move(body) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View BuildSlideInspector(OfficeController controller, const OfficePalette& pal,
                         std::shared_ptr<const OfficeDocument> doc,
                         State<std::optional<std::size_t>> smartart_edit_idx,
                         State<TextEditingValue> smartart_edit_val) {
  Views body;
  const auto* pres = doc->AsPresentation();
  const auto pctrl = controller.Presentation();
  const std::size_t sidx = pctrl.ActiveSlideIndex();
  if (sidx < pres->slides.size()) {
    const auto& slide = pres->slides[sidx];
    const auto sel_el = pctrl.SelectedElementIndex();
    Views prop_rows;
    if (sel_el && *sel_el < slide.elements.size()) {
      const auto& el = slide.elements[*sel_el];
      const std::size_t ei = *sel_el;
      const auto text_style = ControllerAccess::ActiveSlideStyle(controller);
      prop_rows.Add(Row {
        MiniToggle("B", pal, text_style.run.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { TextFormatActions(controller).Toggle(TextToggle::Bold); }, 32.0F).With(PreventFocusChange{}),
        MiniToggle("I", pal, text_style.run.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [controller] { TextFormatActions(controller).Toggle(TextToggle::Italic); }, 32.0F).With(PreventFocusChange{}),
        MiniToggle("U", pal, text_style.run.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [controller] { TextFormatActions(controller).Toggle(TextToggle::Underline); }, 32.0F).With(PreventFocusChange{}),
        MiniToggle("-15°", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.RotateSelectedElementsBy(-15.0); }, 42.0F),
        MiniToggle("+15°", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.RotateSelectedElementsBy(15.0); }, 42.0F),
        MiniToggle("0°", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.RotateElement(ei, 0.0); }, 32.0F),
      }.With(Spacing(4.0F)));
      prop_rows.Add(InspectorSwatches(pal, [pctrl, ei](std::string rgb) {
        pctrl.StyleElement(ei, SlideElementStyle{.fill_rgb = std::move(rgb)});
      }));
      prop_rows.Add(Row {
        MiniToggle("100%", pal, el.opacity > 0.9, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAppearance({.opacity = 1.0}); }, 46.0F),
        MiniToggle("70%", pal, el.opacity <= 0.9 && el.opacity > 0.55, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAppearance({.opacity = 0.7}); }, 44.0F),
        MiniToggle("Shdw", pal, el.has_shadow, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl, sh = !el.has_shadow] { pctrl.SetSelectedElementAppearance({.has_shadow = sh}); }, 48.0F),
        MiniToggle("Dash", pal, el.dashed_stroke, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ds = !el.dashed_stroke] { pctrl.SetSelectedElementAppearance({.dashed_stroke = ds}); }, 48.0F),
      }.With(Spacing(4.0F)));
      prop_rows.Add(Row {
        MiniToggle("None", pal, el.entrance_animation == EntranceAnimation::None, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::None); }, 56.0F),
        MiniToggle("Appear", pal, el.entrance_animation == EntranceAnimation::Appear, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::Appear); }, 58.0F),
        MiniToggle("Fade", pal, el.entrance_animation == EntranceAnimation::Fade, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::Fade); }, 56.0F),
      }.With(Spacing(4.0F)));
      prop_rows.Add(Row {
        MiniToggle("FlyIn", pal, el.entrance_animation == EntranceAnimation::FlyIn, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::FlyIn); }, 42.0F),
        MiniToggle("Pulse", pal, el.entrance_animation == EntranceAnimation::Pulse, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::Pulse); }, 42.0F),
        MiniToggle(Tr(strings::btn_motion_path), pal, el.entrance_animation == EntranceAnimation::MotionPath, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { (void)pctrl.SetSelectedElementMotionPath(120.0, 0.0); }, 42.0F),
        MiniToggle("Exit", pal, el.entrance_animation == EntranceAnimation::FadeOut, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::FadeOut); }, 38.0F),
        MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.RemoveElement(ei); }, 26.0F),
      }.With(Spacing(3.0F)));
      if (el.entrance_animation != EntranceAnimation::None) {
        prop_rows.Add(Row {
          MiniToggle(Tr(strings::anim_trig_click), pal, el.animation_trigger == AnimationTrigger::OnClick, true,
                     FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                     [pctrl, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                       pctrl.SetSelectedElementAnimationTiming(AnimationTrigger::OnClick, d, dl);
                     }, 56.0F),
          MiniToggle(Tr(strings::anim_trig_with), pal, el.animation_trigger == AnimationTrigger::WithPrevious, true,
                     FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                     [pctrl, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                       pctrl.SetSelectedElementAnimationTiming(AnimationTrigger::WithPrevious, d, dl);
                     }, 64.0F),
          MiniToggle(Tr(strings::anim_trig_after), pal, el.animation_trigger == AnimationTrigger::AfterPrevious, true,
                     FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                     [pctrl, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                       pctrl.SetSelectedElementAnimationTiming(AnimationTrigger::AfterPrevious, d, dl);
                     }, 64.0F),
        }.With(Spacing(4.0F)));
        prop_rows.Add(Row {
          MiniToggle("0.25s", pal, el.animation_duration_ms <= 300, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, tr = el.animation_trigger, dl = el.animation_delay_ms] {
                       pctrl.SetSelectedElementAnimationTiming(tr, 250, dl);
                     }, 44.0F),
          MiniToggle("0.5s", pal, el.animation_duration_ms > 300 && el.animation_duration_ms <= 750, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, tr = el.animation_trigger, dl = el.animation_delay_ms] {
                       pctrl.SetSelectedElementAnimationTiming(tr, 500, dl);
                     }, 42.0F),
          MiniToggle("1.0s", pal, el.animation_duration_ms > 750, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, tr = el.animation_trigger, dl = el.animation_delay_ms] {
                       pctrl.SetSelectedElementAnimationTiming(tr, 1000, dl);
                     }, 42.0F),
          MiniToggle("+0.25s", pal, el.animation_delay_ms > 0, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, tr = el.animation_trigger, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                       pctrl.SetSelectedElementAnimationTiming(tr, d, dl > 0 ? 0 : 250);
                     }, 54.0F),
        }.With(Spacing(4.0F)));
      }
      prop_rows.Add(Row {
        Text(Tr(strings::btn_gradient)).Style(TextStyle{Font::System(10.5F), pal.ink_secondary}).With(Grow()),
        MiniToggle("0\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg) < 22.0, true,
                   FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei = *sel_el, f = el.fill_rgb] {
                     pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 0.0);
                   }, 30.0F),
        MiniToggle("45\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg - 45.0) < 22.0, true,
                   FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei = *sel_el, f = el.fill_rgb] {
                     pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 45.0);
                   }, 34.0F),
        MiniToggle("90\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg - 90.0) < 22.0, true,
                   FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei = *sel_el, f = el.fill_rgb] {
                     pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 90.0);
                   }, 34.0F),
        MiniToggle("135\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg - 135.0) < 22.0, true,
                   FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei = *sel_el, f = el.fill_rgb] {
                     pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 135.0);
                   }, 38.0F),
      }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
      if (el.kind == SlideElementKind::Picture) {
        const bool cropped = (el.crop.left > 0.001 || el.crop.right > 0.001 || el.crop.top > 0.001 || el.crop.bottom > 0.001);
        prop_rows.Add(Row {
          Text(Tr(strings::pane_crop)).Style(TextStyle{Font::System(10.5F), pal.ink_secondary}).With(Grow()),
          MiniToggle("10%", pal, std::fabs(el.crop.left - 0.10) < 0.01 && std::fabs(el.crop.top - 0.10) < 0.01, true,
                     FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, ei = *sel_el] {
                       pctrl.SetElementCrop(ei, {.left = 0.10, .right = 0.10, .top = 0.10, .bottom = 0.10});
                     }, 36.0F),
          MiniToggle("20%", pal, std::fabs(el.crop.left - 0.20) < 0.01 && std::fabs(el.crop.top - 0.20) < 0.01, true,
                     FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, ei = *sel_el] {
                       pctrl.SetElementCrop(ei, {.left = 0.20, .right = 0.20, .top = 0.20, .bottom = 0.20});
                     }, 36.0F),
          MiniToggle("16:9", pal, std::fabs(el.crop.top - 0.12) < 0.01 && el.crop.left < 0.01, true,
                     FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, ei = *sel_el] {
                       pctrl.SetElementCrop(ei, {.left = 0.0, .right = 0.0, .top = 0.12, .bottom = 0.12});
                     }, 36.0F),
          MiniToggle(Tr(strings::btn_crop_reset), pal, false, cropped,
                     FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [pctrl, ei = *sel_el] { pctrl.SetElementCrop(ei, {}); }, 44.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
      }
    } else {
      prop_rows.Add(Text(Tr(strings::pane_no_selection)).Style(TextStyle{Font::System(11.5F), pal.ink_muted}));
    }
    body.Add(InspectorSection(pal, Tr(strings::pane_element_props), std::move(prop_rows)));

    // Interactive SmartArt Node Editor when a SmartArt diagram is selected
    if (sel_el && *sel_el < slide.elements.size() && slide.elements[*sel_el].smart_art.has_value()) {
      const std::size_t ei = *sel_el;
      const auto& sa = *slide.elements[ei].smart_art;
      Views sa_rows;
      sa_rows.Add(Row {
        MiniToggle(Tr(strings::smartart_process), pal, sa.layout == SmartArtLayout::Process, true, FontWeight::Medium,
                   FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Process); }, 56.0F),
        MiniToggle(Tr(strings::smartart_list), pal, sa.layout == SmartArtLayout::List, true, FontWeight::Medium,
                   FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::List); }, 44.0F),
        MiniToggle(Tr(strings::smartart_cycle), pal, sa.layout == SmartArtLayout::Cycle, true, FontWeight::Medium,
                   FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Cycle); }, 48.0F),
      }.With(Spacing(4.0F)));
      sa_rows.Add(Row {
        MiniToggle(Tr(strings::smartart_hierarchy), pal, sa.layout == SmartArtLayout::Hierarchy, true, FontWeight::Medium,
                   FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Hierarchy); }, 68.0F),
        MiniToggle(Tr(strings::smartart_pyramid), pal, sa.layout == SmartArtLayout::Pyramid, true, FontWeight::Medium,
                   FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Pyramid); }, 60.0F),
        MiniToggle(Tr(strings::btn_smartart_add_node), pal, true, true, FontWeight::SemiBold,
                   FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei, n = sa.nodes.size()] { pctrl.AddSmartArtNode(ei, "Step " + std::to_string(n + 1)); }, 84.0F),
      }.With(Spacing(4.0F)));

      const std::optional<std::size_t> cur_edit_ni = smartart_edit_idx;
      auto sa_theme = CompactInputTheme(pal.accent, false, 11.0F, FontWeight::Regular, pal.ink, 22.0F, {}, pal.surface);
      for (std::size_t ni = 0; ni < sa.nodes.size(); ++ni) {
        const auto& node = sa.nodes[ni];
        const bool editing_this = (cur_edit_ni.has_value() && *cur_edit_ni == ni);
        if (editing_this) {
          sa_rows.Add(Row {
            Theme(sa_theme,
                  TextField(smartart_edit_val)
                      .OnChanged([smartart_edit_val](const TextEditingValue& v) { smartart_edit_val = v; })
                      .OnSubmitted([pctrl, ei, ni, smartart_edit_val, smartart_edit_idx] {
                        pctrl.EditSmartArtNode(ei, ni, smartart_edit_val->text);
                        smartart_edit_idx = std::nullopt;
                      })
                      .With(Grow())),
            MiniToggle("OK", pal, true, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei, ni, smartart_edit_val, smartart_edit_idx] {
                         pctrl.EditSmartArtNode(ei, ni, smartart_edit_val->text);
                         smartart_edit_idx = std::nullopt;
                       }, 30.0F),
          }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
        } else {
          std::string nlbl = node.text;
          SafeTruncateUtf8(nlbl, 16);
          sa_rows.Add(Row {
            Text(std::move(nlbl)).LineLimit(1)
                .Style(TextStyle{Font::System(11.0F), pal.ink})
                .With(Grow(), PointerCursor(PointerCursorKind::Hand))
                .OnClick([smartart_edit_idx, smartart_edit_val, ni, txt = node.text] {
                  smartart_edit_idx = ni;
                  smartart_edit_val = TextEditingValue::FromText(txt);
                }),
            MiniToggle("↑", pal, false, ni > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei, ni] { pctrl.MoveSmartArtNode(ei, ni, -1); }, 18.0F),
            MiniToggle("↓", pal, false, ni + 1 < sa.nodes.size(), FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei, ni] { pctrl.MoveSmartArtNode(ei, ni, +1); }, 18.0F),
            MiniToggle("×", pal, false, sa.nodes.size() > 1, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei, ni] { pctrl.RemoveSmartArtNode(ei, ni); }, 18.0F),
          }.With(Spacing(3.0F), Padding(EdgeInsets::Symmetric(6.0F, 3.0F)), Background(pal.surface),
                 Border(pal.hairline, 1.0F), CornerRadius(4.0F), CrossAlign(CrossAxisAlignment::Center)));
        }
      }
      body.Add(InspectorSection(pal, Tr(strings::pane_smartart), std::move(sa_rows)));
    }

    // Multi-Layout Slide Master Manager
    {
      Views layout_rows;
      layout_rows.Add(Row {
        MiniToggle(Tr(strings::btn_add_layout), pal, true, true, FontWeight::SemiBold,
                   FontSlant::Normal, TextDecoration::None,
                   [pctrl, cnt = pres->master.layouts.size()] {
                     SlideLayoutTemplate tpl;
                     tpl.name = "Layout " + std::to_string(cnt + 1);
                     tpl.kind = (cnt % 2 == 0) ? SlideLayout::TwoColumn : SlideLayout::TitleSlide;
                     tpl.background_rgb = (cnt % 2 == 0) ? "F8FAFC" : "0F172A";
                     (void)pctrl.UpsertMasterLayout(std::move(tpl));
                   }, 84.0F),
      }.With(Spacing(4.0F)));
      for (std::size_t li = 0; li < pres->master.layouts.size(); ++li) {
        const auto& lt = pres->master.layouts[li];
        std::string lname = lt.name.empty() ? ("Layout " + std::to_string(li + 1)) : lt.name;
        SafeTruncateUtf8(lname, 18);
        const bool is_cur = (slide.layout_name == lt.name && !lt.name.empty());
        layout_rows.Add(Row {
          Text(std::move(lname)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
              .Style(TextStyle{Font::System(11.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                               is_cur ? pal.accent_ink : pal.ink})
              .With(Grow()),
          MiniToggle(Tr(strings::btn_apply_layout), pal, is_cur, true, FontWeight::Medium,
                     FontSlant::Normal, TextDecoration::None,
                     [pctrl, li] { pctrl.ApplyMasterLayoutToActiveSlide(li); }, 52.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
      }
      body.Add(InspectorSection(pal, Tr(strings::pane_master_layouts), std::move(layout_rows)));
    }

    // Dedicated Animation Timeline Pane (PowerPoint/WPS category color-coding + proportional timeline bars + live playback preview)
    Views anim_rows;
    const bool preview_playing = pctrl.IsAnimationPreviewPlaying();
    const float preview_elapsed_ms = static_cast<float>(pctrl.AnimationPreviewElapsedMs());
    const float preview_total_ms = static_cast<float>(pctrl.AnimationTimelineTotalMs());
    std::vector<std::size_t> anim_order;
    for (std::size_t ei = 0; ei < slide.elements.size(); ++ei) {
      if (slide.elements[ei].entrance_animation != EntranceAnimation::None) anim_order.push_back(ei);
    }
    std::stable_sort(anim_order.begin(), anim_order.end(), [&](std::size_t a, std::size_t b) {
      const std::uint32_t oa = slide.elements[a].animation_order ? slide.elements[a].animation_order : 1000000u + static_cast<std::uint32_t>(a);
      const std::uint32_t ob = slide.elements[b].animation_order ? slide.elements[b].animation_order : 1000000u + static_cast<std::uint32_t>(b);
      return oa < ob;
    });
    if (!anim_order.empty()) {
      char tbuf[48];
      std::snprintf(tbuf, sizeof(tbuf), "%.1fs / %.1fs",
                    (preview_playing ? preview_elapsed_ms : 0.0F) / 1000.0F,
                    std::max(0.1F, preview_total_ms) / 1000.0F);
      anim_rows.Add(Row {
        MiniToggle(preview_playing ? Tr(strings::btn_anim_stop) : Tr(strings::btn_anim_preview), pal,
                   preview_playing, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                   [pctrl, preview_playing] {
                     if (preview_playing) pctrl.StopAnimationPreview();
                     else pctrl.StartAnimationPreview();
                   }, 86.0F),
        Text(std::string(tbuf)).Style(TextStyle{Font::Monospace(10.0F), pal.ink_muted}).With(Grow()),
      }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));
    }
    struct AnimTrackInfo {
      std::size_t ei = 0;
      std::size_t step_num = 1;
      float global_start_ms = 0.0F;
      float dur_ms = 400.0F;
    };
    std::vector<AnimTrackInfo> tracks;
    tracks.reserve(anim_order.size());
    constexpr float kStepGapMs = 250.0F;
    std::size_t click_step_num = 0;
    float step_base_ms = 0.0F;
    float step_max_end_ms = 0.0F;
    float prev_start_ms = 0.0F;
    float prev_end_ms = 0.0F;
    float max_track_end = 1000.0F;
    for (std::size_t pos = 0; pos < anim_order.size(); ++pos) {
      const std::size_t ei = anim_order[pos];
      const auto& el = slide.elements[ei];
      const float delay = static_cast<float>(el.animation_delay_ms);
      const float dur = static_cast<float>(std::max<std::uint32_t>(100u, el.animation_duration_ms));
      float st_ms = delay;
      if (click_step_num == 0 || el.animation_trigger == AnimationTrigger::OnClick) {
        if (click_step_num > 0) step_base_ms += step_max_end_ms + kStepGapMs;
        ++click_step_num;
        st_ms = delay;
        step_max_end_ms = st_ms + dur;
      } else if (el.animation_trigger == AnimationTrigger::WithPrevious) {
        st_ms = prev_start_ms + delay;
        step_max_end_ms = std::max(step_max_end_ms, st_ms + dur);
      } else {
        st_ms = prev_end_ms + delay;
        step_max_end_ms = std::max(step_max_end_ms, st_ms + dur);
      }
      prev_start_ms = st_ms;
      prev_end_ms = st_ms + dur;
      const float global_start = step_base_ms + st_ms;
      max_track_end = std::max(max_track_end, global_start + dur);
      tracks.push_back({ei, click_step_num, global_start, dur});
    }
    const float playhead_ratio = (preview_playing && max_track_end > 0.0F)
                                     ? std::clamp(preview_elapsed_ms / max_track_end, 0.0F, 1.0F)
                                     : -1.0F;
    auto anim_cat_color = [](EntranceAnimation a) -> Color {
      if (a == EntranceAnimation::Pulse) return Color::Rgb(217, 119, 6);
      if (a == EntranceAnimation::FadeOut) return Color::Rgb(220, 38, 38);
      if (a == EntranceAnimation::MotionPath) return Color::Rgb(37, 99, 235);
      return Color::Rgb(22, 138, 72);
    };
    for (std::size_t pos = 0; pos < tracks.size(); ++pos) {
      const auto& trk = tracks[pos];
      const std::size_t ei = trk.ei;
      const auto& el = slide.elements[ei];
      const bool selected = sel_el.has_value() && *sel_el == ei;
      const Color cat_col = anim_cat_color(el.entrance_animation);
      std::string ename = el.name.empty() ? ("Element " + std::to_string(ei + 1)) : el.name;
      SafeTruncateUtf8(ename, 14);
      const char* eff_lbl = (el.entrance_animation == EntranceAnimation::Appear) ? "Appear"
                          : (el.entrance_animation == EntranceAnimation::Fade) ? "Fade"
                          : (el.entrance_animation == EntranceAnimation::FlyIn) ? "FlyIn"
                          : (el.entrance_animation == EntranceAnimation::Pulse) ? "Pulse"
                          : (el.entrance_animation == EntranceAnimation::MotionPath) ? "Path" : "FadeOut";
      const std::string trig_lbl = (el.animation_trigger == AnimationTrigger::WithPrevious) ? Tr(strings::anim_trig_with)
                                 : (el.animation_trigger == AnimationTrigger::AfterPrevious) ? Tr(strings::anim_trig_after)
                                 : Tr(strings::anim_trig_click);
      std::string meta_sub = std::string(eff_lbl) + " · " + trig_lbl + " · " +
                             std::to_string(el.animation_duration_ms) + "ms";
      if (el.animation_delay_ms > 0) meta_sub += " +" + std::to_string(el.animation_delay_ms) + "ms";

      const float bar_start_ratio = std::clamp(trk.global_start_ms / max_track_end, 0.0F, 0.92F);
      const float bar_len_ratio = std::clamp(trk.dur_ms / max_track_end, 0.08F, std::max(0.08F, 1.0F - bar_start_ratio));
      View timeline_bar = Canvas([bar_start_ratio, bar_len_ratio, playhead_ratio, cat_col, track_bg = pal.hairline](PaintContext& p, Size sz) {
        p.DrawRect({0.0F, 1.0F, sz.width, std::max(3.0F, sz.height - 2.0F)}, track_bg, CornerRadii{2.0F});
        const float bx = sz.width * bar_start_ratio;
        const float bw = std::max(8.0F, sz.width * bar_len_ratio);
        p.DrawRect({bx, 0.5F, std::min(bw, sz.width - bx), std::max(4.0F, sz.height - 1.0F)}, cat_col, CornerRadii{2.5F});
        if (playhead_ratio >= 0.0F) {
          const float px = sz.width * playhead_ratio;
          p.DrawLine({px, 0.0F}, {px, sz.height}, Color::Rgb(220, 38, 38), StrokeStyle{.width = 1.6F});
        }
      }).With(Frame{.height = 8.0F}, CrossAlign(CrossAxisAlignment::Stretch));

      anim_rows.Add(Column {
        Row {
          Text(std::to_string(trk.step_num))
              .Style(TextStyle{Font::System(9.5F).WithWeight(FontWeight::Bold), Color::White()})
              .With(Padding(EdgeInsets::Symmetric(5.0F, 1.5F)), Background(cat_col), CornerRadius(8.0F)),
          Column {
            Text(std::move(ename)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{Font::System(11.0F).WithWeight(selected ? FontWeight::SemiBold : FontWeight::Medium),
                                 selected ? pal.accent_ink : pal.ink}),
            Text(std::move(meta_sub)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{Font::System(9.5F), pal.ink_muted}),
          }.With(Spacing(1.0F), Grow()),
          MiniToggle("↑", pal, false, pos > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [pctrl, ei] { pctrl.MoveElementAnimationOrder(ei, -1); }, 18.0F),
          MiniToggle("↓", pal, false, pos + 1 < tracks.size(), FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [pctrl, ei] { pctrl.MoveElementAnimationOrder(ei, +1); }, 18.0F),
          MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [pctrl, ei] {
                       pctrl.SelectElement(ei);
                       pctrl.SetSelectedElementAnimation(EntranceAnimation::None);
                     }, 18.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
        std::move(timeline_bar),
      }.With(
          Spacing(4.0F),
          Padding(EdgeInsets::Symmetric(6.0F, 5.0F)),
          Background(selected ? pal.accent_soft : Color::Transparent()),
          Border(selected ? pal.accent_border : pal.hairline, 1.0F),
          CornerRadius(4.0F),
          CrossAlign(CrossAxisAlignment::Stretch),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([pctrl, ei] { pctrl.SelectElement(ei); }));
    }
    if (anim_order.empty()) {
      anim_rows.Add(Text(Tr(strings::pane_anim_empty)).Style(TextStyle{Font::System(11.0F), pal.ink_muted}));
    }
    body.Add(InspectorSection(pal, Tr(strings::pane_anim_timeline), std::move(anim_rows)));

    // Selection & Layer Pane (topmost element first)
    Views layer_rows;
    for (std::size_t rev = slide.elements.size(); rev > 0; --rev) {
      const std::size_t ei = rev - 1;
      const auto& el = slide.elements[ei];
      const bool selected = sel_el.has_value() && *sel_el == ei;
      std::string lbl = el.name.empty() ? ("Element " + std::to_string(ei + 1)) : el.name;
      if (const std::string txt = el.PlainText(); !txt.empty()) {
        std::string clip = txt;
        SafeTruncateUtf8(clip, 18);
        lbl += ": " + clip;
      }
      layer_rows.Add(Row {
        Text(std::move(lbl)).LineLimit(1)
            .Style(TextStyle{Font::System(11.5F).WithWeight(selected ? FontWeight::SemiBold : FontWeight::Regular),
                             selected ? pal.accent_ink : pal.ink})
            .With(Grow()),
        MiniToggle("↑", pal, false, ei + 1 < slide.elements.size(), FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.StepElementZ(ei, true); }, 22.0F),
        MiniToggle("↓", pal, false, ei > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [pctrl, ei] { pctrl.StepElementZ(ei, false); }, 22.0F),
      }.With(
          Spacing(4.0F),
          Padding(EdgeInsets::Symmetric(6.0F, 4.0F)),
          Background(selected ? pal.accent_soft : Color::Transparent()),
          Border(selected ? pal.accent_border : Color::Transparent(), 1.0F),
          CornerRadius(4.0F),
          CrossAlign(CrossAxisAlignment::Center),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([pctrl, ei] { pctrl.SelectElement(ei); }));
    }
    if (slide.elements.empty()) {
      layer_rows.Add(Text("-").Style(TextStyle{Font::System(11.5F), pal.ink_muted}));
    }
    body.Add(InspectorSection(pal, Tr(strings::pane_layers), std::move(layer_rows)));
  }
  return Column { std::move(body) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View BuildPropertiesInspector(OfficeController controller, const OfficePalette& pal,
                              std::shared_ptr<const OfficeDocument> doc,
                              State<TextEditingValue> new_comment_val,
                              State<std::optional<std::size_t>> reply_open_idx,
                              State<TextEditingValue> reply_val) {
  Views body;
  const auto& meta = doc->Metadata();
  auto prop_row = [&](std::string k, const std::string& v) {
    return Row {
      Text(std::move(k)).Style(TextStyle{Font::System(11.5F), pal.ink_muted}).With(Frame{.width = 68.0F}),
      Text(v.empty() ? "-" : v).Style(TextStyle{Font::System(11.5F), pal.ink}).With(Grow()),
    }.With(Spacing(6.0F));
  };

  body.Add(Text(Tr(strings::insp_props))
               .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
  body.Add(Column {
    prop_row(Tr(strings::insp_title), meta.title),
    prop_row(Tr(strings::insp_author), meta.creator),
    prop_row(Tr(strings::insp_format), FormatExtName(doc->Format())),
    prop_row(Tr(strings::insp_producer), meta.application.empty() ? "HuxerUI Lib-Office" : meta.application),
  }.With(Spacing(6.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F),
         CrossAlign(CrossAxisAlignment::Stretch)));

  if (const WordDocument* w = doc->AsWord()) {
    if (!w->tracked_changes.empty()) {
      body.Add(Text(Tr(strings::insp_tracked) + " (" + std::to_string(w->tracked_changes.size()) + ")")
                   .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
                   .With(Padding(EdgeInsets{.top = 6.0F})));
      body.Add(
          Row {
            MiniToggle(Tr(strings::btn_accept_all), pal, true, true, FontWeight::SemiBold, FontSlant::Normal,
                       TextDecoration::None, [controller] { controller.Word().AcceptAllTrackedChanges(); }, 86.0F),
            MiniToggle(Tr(strings::btn_reject_all), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                       TextDecoration::None, [controller] { controller.Word().RejectAllTrackedChanges(); }, 86.0F),
          }.With(Spacing(6.0F)));
      for (std::size_t ti = 0; ti < w->tracked_changes.size(); ++ti) {
        const auto& tc = w->tracked_changes[ti];
        const bool is_del = (tc.kind == TrackedChange::Kind::Deletion);
        const std::string author = tc.author.empty() ? Tr(strings::insp_author) : tc.author;
        const std::string action_hdr = UseString(StringVariant::Format(
            is_del ? strings::insp_deleted_by : strings::insp_inserted_by, author));
        body.Add(
            Row {
              Column {}.With(Frame{.width = 3.0F}, Background(is_del ? pal.danger : pal.accent)),
              Column {
                Text(action_hdr)
                    .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold),
                                     is_del ? pal.danger : pal.accent_ink}),
                Text(tc.text).Style(TextStyle{
                    Font::System(11.5F), pal.ink,
                    is_del ? TextDecoration::StrikeThrough : TextDecoration::Underline}),
                Row {
                  MiniToggle(Tr(strings::btn_accept_one), pal, false, true, FontWeight::Medium,
                             FontSlant::Normal, TextDecoration::None,
                             [controller, ti] { controller.Word().AcceptTrackedChange(ti); }, 46.0F),
                  MiniToggle(Tr(strings::btn_reject_one), pal, false, true, FontWeight::Regular,
                             FontSlant::Normal, TextDecoration::None,
                             [controller, ti] { controller.Word().RejectTrackedChange(ti); }, 46.0F),
                }.With(Spacing(4.0F), Padding(EdgeInsets{.top = 3.0F})),
              }.With(Grow(), Spacing(2.0F), Padding(EdgeInsets::Symmetric(8.0F, 6.0F))),
            }.With(Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(5.0F),
                   ClipChildren(), CrossAlign(CrossAxisAlignment::Stretch)));
      }
    }

    body.Add(Text(Tr(strings::insp_comments) + " (" + std::to_string(w->comments.size()) + ")")
                 .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
                 .With(Padding(EdgeInsets{.top = 6.0F})));

    auto c_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F, {}, pal.surface);
    body.Add(
        Row {
          Theme(c_theme,
                TextField(new_comment_val)
                    .Placeholder(Tr(strings::insp_comment_hint))
                    .OnChanged([new_comment_val](const TextEditingValue& v) { new_comment_val = v; })
                    .OnSubmitted([controller, new_comment_val] {
                      if (!new_comment_val->text.empty()) {
                        controller.Word().AddComment(ActionText(strings::author_you), new_comment_val->text);
                        new_comment_val = TextEditingValue::FromText("");
                      }
                    })
                    .With(Grow())),
          MiniToggle(Tr(strings::insp_add), pal, !new_comment_val->text.empty(), !new_comment_val->text.empty(),
                     FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                     [controller, new_comment_val] {
                       if (!new_comment_val->text.empty()) {
                         controller.Word().AddComment(ActionText(strings::author_you), new_comment_val->text);
                         new_comment_val = TextEditingValue::FromText("");
                       }
                     }, 44.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));

    for (std::size_t ci = 0; ci < w->comments.size(); ++ci) {
      const auto& c = w->comments[ci];
      const std::string author = c.author.empty() ? Tr(strings::reviewer) : c.author;
      const std::string initial = SafeFirstUtf8CodePoint(author, "?");
      Views c_items;
      c_items.Add(
          Row {
            Row {
              Text(initial).Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Bold), Color::White()}),
            }.With(
                Frame{.width = 20.0F, .height = 20.0F},
                MainAlign(MainAxisAlignment::Center),
                CrossAlign(CrossAxisAlignment::Center),
                Background(c.resolved ? pal.ink_muted : pal.accent),
                CornerRadius(10.0F)),
            Text(author)
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink})
                .With(Grow()),
            MiniToggle(c.resolved ? Tr(strings::btn_resolved) : Tr(strings::btn_resolve), pal, c.resolved, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller, ci] { controller.Word().ToggleCommentResolved(ci); }, 60.0F),
            MiniIconToggle(IconKind::Close, pal, false, true,
                           [controller, ci, reply_open_idx, reply_val] {
                             reply_open_idx = std::nullopt;
                             reply_val = TextEditingValue::FromText("");
                             controller.Word().DeleteComment(ci);
                           }, 20.0F),
          }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)));
      c_items.Add(Text(c.text).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}));
      for (const auto& rep : c.replies) {
        c_items.Add(Text(rep)
                        .Style(TextStyle{Font::System(10.5F), pal.ink_muted})
                        .With(Padding(EdgeInsets{.left = 10.0F})));
      }
      const std::optional<std::size_t> cur_reply_idx = reply_open_idx;
      if (cur_reply_idx.has_value() && *cur_reply_idx == ci) {
        c_items.Add(
            Row {
              Theme(c_theme,
                    TextField(reply_val)
                        .Placeholder(Tr(strings::insp_reply_placeholder))
                        .OnChanged([reply_val](const TextEditingValue& v) { reply_val = v; })
                        .OnSubmitted([controller, ci, reply_val, reply_open_idx] {
                          if (!reply_val->text.empty()) {
                            controller.Word().ReplyToComment(ci, ActionText(strings::author_you), reply_val->text);
                            reply_val = TextEditingValue::FromText("");
                            reply_open_idx = std::nullopt;
                          }
                        })
                        .With(Grow())),
              MiniToggle(Tr(strings::btn_reply), pal, true, !reply_val->text.empty(), FontWeight::SemiBold,
                         FontSlant::Normal, TextDecoration::None,
                         [controller, ci, reply_val, reply_open_idx] {
                           if (!reply_val->text.empty()) {
                             controller.Word().ReplyToComment(ci, ActionText(strings::author_you), reply_val->text);
                             reply_val = TextEditingValue::FromText("");
                             reply_open_idx = std::nullopt;
                           }
                         }, 44.0F),
            }.With(Spacing(4.0F), Padding(EdgeInsets{.top = 2.0F}), CrossAlign(CrossAxisAlignment::Center)));
      } else {
        c_items.Add(
            Row {
              Spacer(),
              MiniToggle(Tr(strings::btn_reply), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                         TextDecoration::None,
                         [reply_open_idx, reply_val, ci] {
                           reply_open_idx = ci;
                           reply_val = TextEditingValue::FromText("");
                         }, 48.0F),
            }.With(CrossAlign(CrossAxisAlignment::Center)));
      }
      const bool dark_theme = (controller.ThemeMode() == OfficeThemeMode::Dark);
      const Color open_bg = dark_theme ? Color::Rgb(54, 46, 28) : Color::Rgb(255, 252, 240);
      const Color open_br = dark_theme ? Color::Rgb(132, 102, 42) : Color::Rgb(235, 218, 168);
      body.Add(
          Column { std::move(c_items) }.With(
              Spacing(5.0F),
              Padding(10.0F),
              Background(c.resolved ? pal.surface_alt : open_bg),
              Border(c.resolved ? pal.hairline : open_br, 1.0F),
              CornerRadius(6.0F),
              CrossAlign(CrossAxisAlignment::Stretch)));
    }
  }
  return Column { std::move(body) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace

[[huxerui::composable]]
View OfficeInspectorView(OfficeController controller) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const ThemeSpec theme = UseTheme();
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  auto tab = UseState<std::size_t>(0);
  auto cached_meta_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));
  auto cached_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));
  auto cached_tab = UseState<std::size_t>(static_cast<std::size_t>(-1));
  auto cached_truncation = UseState<std::string>("");
  const auto truncation = Tr(strings::insp_truncated);
  auto cached_text = UseState<std::string>("");
  auto new_comment_val = UseState(TextEditingValue::FromText(""));
  auto pivot_idx_st = UseState<std::size_t>(0);
  auto pivot_slicer_field_st = UseState<std::string>("");
  auto smartart_edit_idx = UseState<std::optional<std::size_t>>(std::nullopt);
  auto smartart_edit_val = UseState(TextEditingValue::FromText(""));
  auto reply_open_idx = UseState<std::optional<std::size_t>>(std::nullopt);
  auto reply_val = UseState(TextEditingValue::FromText(""));
  auto reply_meta_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));

  const OfficeDocument* doc = controller.Document();
  const std::uint64_t meta_rev = internal::ControllerAccess::MetaRevision(controller);
  const std::uint64_t doc_rev = internal::ControllerAccess::DocRevision(controller);
  const std::size_t cur_tab = tab;
  if (reply_meta_rev != meta_rev) {
    reply_meta_rev = meta_rev;
    reply_open_idx = std::nullopt;
    reply_val = TextEditingValue::FromText("");
  } else if (const std::optional<std::size_t> open_r = reply_open_idx;
             open_r.has_value() && (!doc || !doc->AsWord() || *open_r >= doc->AsWord()->comments.size())) {
    reply_open_idx = std::nullopt;
    reply_val = TextEditingValue::FromText("");
  }

  if (doc && cur_tab >= 2 && (cached_meta_rev != meta_rev || cached_rev != doc_rev || cached_tab != cur_tab ||
                              cached_truncation->compare(truncation) != 0)) {
    std::string rendered;
    if (cur_tab == 2) {
      rendered = controller.ExportMarkdown({.include_frontmatter = true, .max_rows_per_sheet = 60});
    } else if (cur_tab == 3) {
      std::vector<DocumentChunk> chunks;
      if (const Workbook* wb = doc->AsWorkbook()) {
        OfficeDocument preview_doc = OfficeDocument::CreateWorkbook(doc->Metadata().title);
        preview_doc.Metadata() = doc->Metadata();
        auto& pwb = *preview_doc.AsWorkbook();
        pwb.sheets.clear();
        for (const auto& sh : wb->sheets) {
          Worksheet ps = sh;
          if (ps.rows.size() > 40) ps.rows.resize(40);
          pwb.sheets.push_back(std::move(ps));
        }
        DocumentChunker chunker({.max_chars = 1200});
        chunks = chunker.Chunk(preview_doc);
      } else {
        chunks = controller.BuildLlmChunks({.max_chars = 1200});
      }
      if (chunks.size() > 8) chunks.resize(8);
      rendered = DocumentChunker::ToJson(chunks, true);
    } else {
      rendered = controller.ExportJson({.pretty = true, .max_rows_per_sheet = 60});
    }
    constexpr std::size_t kMaxPreviewBytes = 8000;
    if (rendered.size() > kMaxPreviewBytes) {
      SafeTruncateUtf8(rendered, kMaxPreviewBytes);
      rendered += "\n" + truncation;
    }
    cached_text = std::move(rendered);
    cached_meta_rev = meta_rev;
    cached_rev = doc_rev;
    cached_tab = cur_tab;
    cached_truncation = truncation;
  }

  Views body;
  if (!doc) {
    body.Add(Text(strings::insp_empty).Style(TextStyle{Font::System(12.0F), pal.ink_muted}));
  } else if (cur_tab == 0) {
    if (doc->AsWord()) {
      body.Add(BuildWordInspector(controller, pal, ControllerAccess::SharedDoc(controller)));
    } else if (doc->AsWorkbook()) {
      body.Add(BuildSheetInspector(controller, pal, ControllerAccess::SharedDoc(controller), pivot_idx_st, pivot_slicer_field_st));
    } else if (doc->AsPresentation()) {
      body.Add(BuildSlideInspector(controller, pal, ControllerAccess::SharedDoc(controller), smartart_edit_idx, smartart_edit_val));
    }
  } else if (cur_tab == 1) {
    body.Add(BuildPropertiesInspector(controller, pal, ControllerAccess::SharedDoc(controller), new_comment_val, reply_open_idx, reply_val));
  } else if (cur_tab == 2) {
    const std::string& text = cached_text;
    markdown::MarkdownStyle md_style = markdown::MarkdownStyle::CompactFromTheme(theme);
    md_style.body.font = Font::System(12.0F);
    md_style.body.foreground = pal.ink;
    md_style.code.font = Font::Monospace(11.0F);
    md_style.code.foreground = pal.ink;
    md_style.link = pal.accent;
    md_style.muted = pal.ink_muted;
    md_style.code_background = pal.surface_alt;
    md_style.inline_code_foreground = pal.ink;
    md_style.quote_background = pal.surface_alt;
    md_style.quote_bar = pal.accent;
    md_style.table_header_background = pal.accent_soft;
    md_style.border = pal.hairline;
    md_style.heading_sizes = {18.0F, 15.5F, 14.0F, 13.0F, 12.0F, 11.5F};
    md_style.block_spacing = 8.0F;
    md_style.list_spacing = 3.0F;
    md_style.indent = 16.0F;
    md_style.code_padding = 8.0F;
    md_style.table_cell_width = 110.0F;
    try {
      body.Add(Column {
        markdown::Markdown(text, markdown::MarkdownOptions{.style = md_style, .selectable = true}),
      }.With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F),
             CrossAlign(CrossAxisAlignment::Stretch)));
    } catch (...) {
      body.Add(
          Text(text)
              .Style(TextStyle{Font::Monospace(11.0F), pal.ink})
              .With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F)));
    }
  } else {
    const std::string& text = cached_text;
    body.Add(
        Text(text)
            .Style(TextStyle{Font::Monospace(11.0F), pal.ink})
            .With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F)));
  }

  const std::array<std::string, 5> tab_labels = {
      Tr(strings::tab_format_pane), Tr(strings::insp_info), Tr(strings::insp_markdown),
      Tr(strings::insp_llm), Tr(strings::insp_json),
  };
  Views tab_bar;
  for (std::size_t i = 0; i < 5; ++i) {
    const bool active = (cur_tab == i);
    tab_bar.Add(
        Column {
          Text(tab_labels[i])
              .LineLimit(1)
              .Align(TextAlign::Center)
              .Style(TextStyle{
                  Font::System(11.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                  active ? pal.accent_ink : pal.ink_secondary})
              .With(Padding(EdgeInsets::Symmetric(6.0F, 8.0F))),
          Column {}.With(Frame{.height = 2.0F}, Background(active ? pal.accent : Color::Transparent())),
        }.With(CrossAlign(CrossAxisAlignment::Stretch), PointerCursor(PointerCursorKind::Hand))
            .OnClick([tab, i] { tab = i; }));
  }

  return Column {
    ScrollView(Row { std::move(tab_bar) }.With(Padding(EdgeInsets::Symmetric(6.0F, 0.0F))))
        .ScrollAxis(Axis::Horizontal)
        .With(Background(pal.surface), Border(pal.hairline, 1.0F), ClipChildren()),
    ScrollView(Column { std::move(body) }.With(
        Spacing(8.0F), Padding(12.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), ScrollBar()),
  }.Key("office.inspector").With(
      Frame{.width = 284.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      ClipChildren(),
      CrossAlign(CrossAxisAlignment::Stretch));
}

#undef Tr
} // namespace huxerui::office
