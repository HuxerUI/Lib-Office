#include <huxerui/office/view.h>

#include "internal/controller_access.h"
#include "internal/document_text.h"
#include "internal/paint.h"
#include "internal/video.h"
#include "internal/view_chrome.h"
#include "internal/view_mobile.h"
#include "internal/view_surfaces.h"

#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/clipboard.h>
#include <huxerui/color.h>
#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/huxerui.h>
#include <huxerui/paint.h>
#include <huxerui/presentation.h>
#include <huxerui/resource.h>
#include <huxerui/scroll.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/virtual_layout.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <filesystem>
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

struct ExpandedRibbonSnapshot {
  bool valid = false;
  DocumentFormat fmt = DocumentFormat::Unknown;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  bool use_cn_sizes = false;
  std::string locale_probe;
  std::size_t cur_tab = 0;

  bool word_hf_active = false;
  bool word_table_selected = false;
  bool word_image_selected = false;
  bool word_chart_selected = false;

  bool can_undo = false;
  bool can_redo = false;
  bool has_fmt_copied = false;
  bool collapsed = false;
  bool fp_locked = false;
  bool print_preview_open = false;

  // Word contextual (Tab 6)
  std::size_t sel_block = 0;
  HeaderFooterEditTarget hf_mode = HeaderFooterEditTarget::None;
  bool hf_dfp = false;
  bool hf_doe = false;
  PageNumberFormat hf_pnf = PageNumberFormat::SlashTotal;
  ParagraphAlign hf_ha = ParagraphAlign::Default;
  ParagraphAlign hf_fa = ParagraphAlign::Default;
  ParagraphAlign hf_pna = ParagraphAlign::Default;

  double img_width_pct = 100.0;
  ImageWrapMode img_wrap = ImageWrapMode::Inline;
  ChartKind chart_kind = ChartKind::Bar;

  std::size_t tbl_row = 0;
  std::size_t tbl_col = 0;
  bool tbl_has_hdr = false;
  bool tbl_banded = false;
  TableBorderPreset tbl_border_preset = TableBorderPreset::All;
  std::string tbl_cell_fill;
  ParagraphAlign tbl_cell_align = ParagraphAlign::Left;
  TableVerticalAlign tbl_cell_valign = TableVerticalAlign::Top;
  bool tbl_can_merge = false;
  bool tbl_can_del_row = false;
  bool tbl_can_del_col = false;

  // Word Home (Tab 0)
  bool w_bold = false;
  bool w_italic = false;
  bool w_under = false;
  bool w_strike = false;
  bool w_sup = false;
  bool w_sub = false;
  bool w_ul = false;
  bool w_ol = false;
  bool w_chk = false;
  bool w_first_indent = false;
  std::uint32_t w_heading = 0;
  ParagraphAlign w_align = ParagraphAlign::Left;
  std::string w_color;
  std::string w_hl;
  std::string w_shade;
  std::string w_font;
  std::string w_style;
  double w_size = 12.0;
  double w_ls = 1.15;

  // Word Layout / References / Review / View
  double w_ml = 90.0;
  double w_pw = 595.3;
  bool w_land = false;
  std::string w_wm;
  std::string w_pc;
  std::uint32_t w_cols = 1;
  bool w_col_sep = false;
  double w_col_sp = 18.0;
  bool w_col_left = false;
  bool w_col_right = false;
  double w_printable_w = 415.0;
  std::optional<std::size_t> w_toc_block;
  bool w_track_rec = false;
  bool w_show_tracked = true;
  bool w_is_page = true;
  WordPageViewMode w_pvm = WordPageViewMode::SinglePage;
  bool w_show_ruler = true;
  bool w_show_fmt_marks = false;
  bool w_split_view = false;

  // Excel Home / Formulas / Data / View
  bool x_bold = false;
  bool x_italic = false;
  bool x_under = false;
  bool x_wrap = false;
  std::string x_fill;
  std::string x_text_col;
  std::string x_font;
  double x_size = 12.0;
  ParagraphAlign x_align = ParagraphAlign::Default;
  TableVerticalAlign x_valign = TableVerticalAlign::Center;
  bool x_merged = false;
  bool x_show_formulas = false;
  bool x_has_trace = false;
  bool x_tracing_active = false;
  bool x_autofilter = false;
  bool x_top_frozen = false;
  bool x_first_col_frozen = false;
  bool x_sheet_prot = false;
  bool x_pbp_on = false;
  bool x_show_gridlines = true;
  bool x_show_formula_bar = true;

  // PPT Home / Design / Transitions / SlideShow / View
  std::string p_layout;
  bool p_has_el = false;
  std::size_t p_el_idx = 0;
  std::string p_el_fill;
  std::string p_el_text_rgb;
  bool p_el_bold = false;
  bool p_el_italic = false;
  bool p_el_bullets = false;
  bool p_el_shadow = false;
  bool p_el_dashed = false;
  std::string p_el_grad_end;
  double p_el_grad_angle = 90.0;
  ParagraphAlign p_el_align = ParagraphAlign::Left;
  double p_el_font_size = 15.0;
  bool p_el_grouped = false;
  bool p_show_notes = true;
  bool p_presenting = false;
  bool p_presenter_view = false;
  SlideTheme p_theme = SlideTheme::WpsCoral;
  std::string p_slide_bg;
  bool p_is_wide = true;
  SlideTransitionEffect p_transition = SlideTransitionEffect::None;
  EntranceAnimation p_el_anim = EntranceAnimation::None;
  bool p_preview_on = false;
  bool p_has_anims = false;
  bool p_sorter = false;
  bool p_master_mode = false;
  bool p_show_grid = false;

  bool zoom_is_100 = true;

  bool operator==(const ExpandedRibbonSnapshot&) const = default;
};

ExpandedRibbonSnapshot ComputeExpandedRibbonSnapshot(
    const OfficeController& controller, State<std::size_t> active_tab,
    State<int> last_fmt, State<bool> was_ctx_sel,
    bool use_cn_sizes, const std::string& locale_probe) {
  ControllerAccess::SuppressObserveScope no_obs(controller);
  ExpandedRibbonSnapshot s;
  s.valid = true;
  s.fmt = controller.Format();
  s.theme_mode = controller.ThemeMode();
  s.use_cn_sizes = use_cn_sizes;
  s.locale_probe = locale_probe;

  if (last_fmt != static_cast<int>(s.fmt)) {
    last_fmt = static_cast<int>(s.fmt);
    active_tab = 0;
  }

  const OfficeDocument* doc = controller.Document();
  const std::size_t sel_block = (s.fmt == DocumentFormat::Docx) ? controller.Word().SelectedBlockIndex() : 0;
  const WordSelection word_sel = (s.fmt == DocumentFormat::Docx) ? controller.Word().Selection() : WordSelection{};
  const bool cross_block_sel = (word_sel.anchor_block != word_sel.focus_block);
  s.word_table_selected = (s.fmt == DocumentFormat::Docx && doc && doc->AsWord() && !cross_block_sel &&
                           sel_block < doc->AsWord()->blocks.size() &&
                           doc->AsWord()->blocks[sel_block].kind == BlockKind::Table);
  s.word_image_selected = (s.fmt == DocumentFormat::Docx && doc && doc->AsWord() && !cross_block_sel &&
                           sel_block < doc->AsWord()->blocks.size() &&
                           doc->AsWord()->blocks[sel_block].kind == BlockKind::Image);
  s.word_chart_selected = (s.fmt == DocumentFormat::Docx && doc && doc->AsWord() && !cross_block_sel &&
                           sel_block < doc->AsWord()->blocks.size() &&
                           doc->AsWord()->blocks[sel_block].kind == BlockKind::Chart);
  s.hf_mode = (s.fmt == DocumentFormat::Docx) ? controller.Word().HeaderFooterEditMode() : HeaderFooterEditTarget::None;
  s.word_hf_active = (s.fmt == DocumentFormat::Docx && s.hf_mode != HeaderFooterEditTarget::None);
  const bool has_word_contextual = (s.word_hf_active || s.word_table_selected || s.word_image_selected || s.word_chart_selected);

  if (has_word_contextual && !was_ctx_sel) {
    was_ctx_sel = true;
  } else if (!has_word_contextual && was_ctx_sel) {
    was_ctx_sel = false;
    if (active_tab == 6) active_tab = 0;
  }

  std::size_t tab_count = 6;
  if (s.fmt == DocumentFormat::Xlsx) tab_count = 5;
  else if (s.fmt == DocumentFormat::Pptx) tab_count = 6;
  else tab_count = has_word_contextual ? 7 : 6;

  s.cur_tab = s.word_hf_active ? (tab_count - 1) : std::min<std::size_t>(active_tab, tab_count - 1);
  s.can_undo = controller.CanUndo();
  s.can_redo = controller.CanRedo();
  s.has_fmt_copied = controller.HasCopiedFormat();
  s.collapsed = controller.RibbonCollapsed();
  s.fp_locked = controller.FormatPainterLocked();
  s.print_preview_open = controller.PrintPreviewOpen();

  if (!s.collapsed) {
    if (s.fmt == DocumentFormat::Docx && s.cur_tab == 6 && s.word_hf_active && doc && doc->AsWord()) {
      const auto& w = *doc->AsWord();
      s.hf_dfp = w.different_first_page;
      s.hf_doe = w.different_odd_even;
      s.hf_pnf = w.page_number_format;
      s.hf_ha = w.header_align;
      s.hf_fa = w.footer_align;
      s.hf_pna = w.page_number_align;
    } else if (s.fmt == DocumentFormat::Docx && s.cur_tab == 6 && s.word_image_selected && doc && doc->AsWord()) {
      s.sel_block = sel_block;
      const auto& ib = doc->AsWord()->blocks[sel_block];
      s.img_width_pct = ib.image_width_percent;
      s.img_wrap = ib.image_wrap;
    } else if (s.fmt == DocumentFormat::Docx && s.cur_tab == 6 && s.word_chart_selected && doc && doc->AsWord()) {
      s.sel_block = sel_block;
      s.chart_kind = doc->AsWord()->blocks[sel_block].chart.kind;
    } else if (s.fmt == DocumentFormat::Docx && s.cur_tab == 6 && s.word_table_selected && doc && doc->AsWord()) {
      s.sel_block = sel_block;
      const auto& tbl = doc->AsWord()->blocks[sel_block].table;
      const auto [cr, cc] = controller.Word().SelectedTableCell();
      s.tbl_row = cr;
      s.tbl_col = cc;
      s.tbl_has_hdr = !tbl.rows.empty() && tbl.rows[0].is_header_row;
      s.tbl_banded = tbl.banded_rows;
      s.tbl_border_preset = tbl.border_preset;
      if (cr < tbl.rows.size() && cc < tbl.rows[cr].cells.size()) {
        s.tbl_cell_fill = tbl.rows[cr].cells[cc].background_rgb;
        s.tbl_cell_align = tbl.rows[cr].cells[cc].align;
        s.tbl_cell_valign = tbl.rows[cr].cells[cc].vertical_align;
      }
      s.tbl_can_merge = (word_sel.in_table_cell && word_sel.anchor_block == sel_block &&
                         word_sel.focus_block == sel_block &&
                         (word_sel.anchor_row != word_sel.focus_row || word_sel.anchor_col != word_sel.focus_col));
      s.tbl_can_del_row = tbl.rows.size() > 1;
      s.tbl_can_del_col = tbl.ColCount() > 1;
    } else if (s.cur_tab == 0) {
      if (s.fmt == DocumentFormat::Docx) {
        if (doc && doc->AsWord() && sel_block < doc->AsWord()->blocks.size() &&
            doc->AsWord()->blocks[sel_block].kind == BlockKind::Paragraph) {
          const auto& p = doc->AsWord()->blocks[sel_block].paragraph;
          s.w_heading = p.heading_level;
          s.w_align = p.align;
          s.w_ls = p.line_spacing;
          s.w_shade = p.shading_rgb;
          s.w_style = p.style_id;
          s.w_first_indent = (p.first_line_indent_pt > 1.0);
          if (p.list) {
            s.w_chk = (p.list->marker == "[ ]" || p.list->marker == "[x]");
            s.w_ol = p.list->is_ordered;
            s.w_ul = !p.list->is_ordered && !s.w_chk;
          }
          const OfficeRun r0 = controller.Word().ActiveRunStyle();
          s.w_bold = r0.bold;
          s.w_italic = r0.italic;
          s.w_under = r0.underline;
          s.w_strike = r0.strikethrough;
          s.w_sup = r0.superscript;
          s.w_sub = r0.subscript;
          s.w_color = r0.color_rgb;
          s.w_hl = r0.highlight;
          s.w_font = r0.font_family;
          if (r0.font_size_pt.has_value()) s.w_size = *r0.font_size_pt;
        }
      } else if (s.fmt == DocumentFormat::Xlsx) {
        if (doc && doc->AsWorkbook() && controller.Spreadsheet().ActiveSheetIndex() < doc->AsWorkbook()->sheets.size()) {
          const auto sel = controller.Spreadsheet().ActiveCellSelection();
          if (const OfficeCell* c = doc->AsWorkbook()->sheets[controller.Spreadsheet().ActiveSheetIndex()].CellAt(sel.anchor_row, sel.anchor_col)) {
            s.x_bold = c->bold;
            s.x_italic = c->italic;
            s.x_under = c->underline;
            s.x_wrap = c->wrap_text;
            s.x_fill = c->fill_rgb;
            s.x_text_col = c->text_rgb;
            s.x_align = c->align;
            s.x_valign = c->vertical_align;
            s.x_font = c->font_family;
            if (c->font_size_pt.has_value()) s.x_size = *c->font_size_pt;
          }
        }
        s.x_merged = controller.Spreadsheet().IsActiveSelectionMerged();
      } else if (s.fmt == DocumentFormat::Pptx) {
        if (doc && doc->AsPresentation() && controller.Presentation().ActiveSlideIndex() < doc->AsPresentation()->slides.size()) {
          const auto& sl = doc->AsPresentation()->slides[controller.Presentation().ActiveSlideIndex()];
          s.p_layout = sl.layout_name;
          if (auto sel_el = controller.Presentation().SelectedElementIndex();
              sel_el.has_value() && *sel_el < sl.elements.size()) {
            const auto& el = sl.elements[*sel_el];
            s.p_has_el = true;
            s.p_el_idx = *sel_el;
            s.p_el_fill = el.fill_rgb;
            s.p_el_text_rgb = el.text_rgb;
            s.p_el_bold = !el.paragraphs.empty() && !el.paragraphs.front().runs.empty() && el.paragraphs.front().runs.front().bold;
            s.p_el_italic = !el.paragraphs.empty() && !el.paragraphs.front().runs.empty() && el.paragraphs.front().runs.front().italic;
            s.p_el_bullets = !el.paragraphs.empty() && el.paragraphs.front().list.has_value();
            s.p_el_shadow = el.has_shadow;
            s.p_el_dashed = el.dashed_stroke;
            s.p_el_grad_end = el.gradient_end_rgb;
            s.p_el_grad_angle = el.gradient_angle_deg;
            s.p_el_align = el.align;
            s.p_el_font_size = el.font_size_pt.value_or(15.0);
            s.p_el_grouped = !el.group_id.empty();
          }
        }
        s.p_show_notes = controller.Presentation().ShowSpeakerNotes();
        s.p_presenting = controller.Presentation().IsPresenting();
      }
    } else if (s.cur_tab == 2) {
      if (s.fmt == DocumentFormat::Docx && doc && doc->AsWord()) {
        const auto& wd = *doc->AsWord();
        if (!wd.sections.empty()) {
          s.w_ml = wd.sections.front().margin_left_pt;
          s.w_pw = wd.sections.front().width_pt;
          s.w_land = wd.sections.front().landscape;
        }
        s.w_wm = wd.watermark_text;
        s.w_pc = wd.page_color_rgb;
        std::size_t asec = 0;
        for (std::size_t bi = 0; bi < wd.blocks.size() && bi <= sel_block; ++bi) {
          if (wd.blocks[bi].kind == BlockKind::SectionBreak) asec = wd.blocks[bi].section_index;
        }
        if (!wd.sections.empty()) {
          const auto& sec = wd.sections[std::min(asec, wd.sections.size() - 1)];
          s.w_cols = std::clamp<std::uint32_t>((asec == 0 && wd.sections.size() <= 1 && sec.columns <= 1)
                                                   ? std::max(sec.columns, wd.columns)
                                                   : sec.columns, 1, 4);
          s.w_col_sep = sec.column_separator;
          s.w_col_sp = sec.column_spacing_pt;
          s.w_printable_w = std::max(200.0, sec.width_pt - sec.margin_left_pt - sec.margin_right_pt);
          if (s.w_cols == 2 && sec.column_widths_pt.size() == 2) {
            s.w_col_left = sec.column_widths_pt[0] < sec.column_widths_pt[1] * 0.75;
            s.w_col_right = sec.column_widths_pt[1] < sec.column_widths_pt[0] * 0.75;
          }
        } else {
          s.w_cols = std::clamp<std::uint32_t>(wd.columns, 1, 4);
        }
      } else if (s.fmt == DocumentFormat::Xlsx) {
        s.x_show_formulas = controller.Spreadsheet().ShowFormulas();
        const auto active_trace = controller.Spreadsheet().FormulaTraceCell();
        s.x_has_trace = active_trace.has_value();
        if (active_trace.has_value()) {
          const auto active_sel_cell = controller.Spreadsheet().ActiveCellSelection();
          s.x_tracing_active = (active_trace->row == active_sel_cell.anchor_row &&
                                active_trace->col == active_sel_cell.anchor_col);
        }
      } else if (s.fmt == DocumentFormat::Pptx) {
        s.p_theme = controller.Presentation().Theme();
        if (doc && doc->AsPresentation()) {
          if (controller.Presentation().ActiveSlideIndex() < doc->AsPresentation()->slides.size()) {
            s.p_slide_bg = doc->AsPresentation()->slides[controller.Presentation().ActiveSlideIndex()].background_rgb;
          }
          s.p_is_wide = doc->AsPresentation()->slide_width_pt > 800.0;
        }
      }
    } else if (s.fmt == DocumentFormat::Docx && s.cur_tab == 3) {
      if (doc && doc->AsWord()) {
        for (std::size_t bi = 0; bi < doc->AsWord()->blocks.size(); ++bi) {
          if (doc->AsWord()->blocks[bi].kind == BlockKind::Toc) {
            s.w_toc_block = bi;
            break;
          }
        }
      }
    } else if ((s.fmt == DocumentFormat::Docx && s.cur_tab == 4) ||
               (s.fmt != DocumentFormat::Docx && s.cur_tab == 3)) {
      if (s.fmt == DocumentFormat::Docx) {
        s.w_track_rec = controller.Word().TrackChangesRecording();
        s.w_show_tracked = controller.Word().ShowTrackedChanges();
      } else if (s.fmt == DocumentFormat::Xlsx) {
        s.x_autofilter = controller.Spreadsheet().IsAutoFilterEnabled();
        s.x_top_frozen = controller.Spreadsheet().IsTopRowFrozen();
      } else if (s.fmt == DocumentFormat::Pptx) {
        if (doc && doc->AsPresentation() && controller.Presentation().ActiveSlideIndex() < doc->AsPresentation()->slides.size()) {
          const auto& sl = doc->AsPresentation()->slides[controller.Presentation().ActiveSlideIndex()];
          s.p_transition = sl.transition;
          if (auto sel_el = controller.Presentation().SelectedElementIndex();
              sel_el.has_value() && *sel_el < sl.elements.size()) {
            s.p_has_el = true;
            s.p_el_anim = sl.elements[*sel_el].entrance_animation;
          }
        }
        s.p_preview_on = controller.Presentation().IsAnimationPreviewPlaying();
        s.p_has_anims = controller.Presentation().AnimationTimelineTotalMs() > 0.0;
      }
    } else if (s.fmt == DocumentFormat::Pptx && s.cur_tab == 4) {
      s.p_presenting = controller.Presentation().IsPresenting();
      s.p_presenter_view = controller.Presentation().PresenterViewMode();
    } else if (s.cur_tab != 1) {
      // View tab
      s.zoom_is_100 = std::fabs(controller.Zoom() - 1.0F) < 0.02F;
      if (s.fmt == DocumentFormat::Docx) {
        s.w_is_page = (controller.Word().LayoutMode() == WordLayoutMode::PageLayout);
        s.w_pvm = controller.Word().PageView();
        s.w_show_ruler = controller.Word().ShowRuler();
        s.w_show_fmt_marks = controller.Word().ShowFormattingMarks();
        s.w_split_view = controller.Word().SplitView();
      } else if (s.fmt == DocumentFormat::Xlsx) {
        s.x_sheet_prot = controller.Spreadsheet().IsActiveSheetProtected();
        s.x_pbp_on = controller.Spreadsheet().PageBreakPreviewMode();
        s.x_show_gridlines = controller.Spreadsheet().ShowGridLines();
        s.x_show_formula_bar = controller.Spreadsheet().ShowFormulaBar();
        s.x_top_frozen = controller.Spreadsheet().IsTopRowFrozen();
        s.x_first_col_frozen = controller.Spreadsheet().IsFirstColumnFrozen();
      } else if (s.fmt == DocumentFormat::Pptx) {
        s.p_sorter = controller.Presentation().SlideSorterMode();
        s.p_master_mode = controller.Presentation().SlideMasterEditMode();
        s.p_show_notes = controller.Presentation().ShowSpeakerNotes();
        s.p_show_grid = controller.Presentation().ShowSlideGrid();
      }
    }
  }

  return s;
}

[[huxerui::composable]]
View BuildExpandedRibbonBody(OfficeController controller,
                             std::shared_ptr<OfficeRibbonCallbacks> cb_box,
                             State<std::size_t> active_tab,
                             State<ExpandedRibbonSnapshot> snap_state) {
  const ExpandedRibbonSnapshot snap = snap_state;
  const DocumentFormat fmt = snap.fmt;
  const OfficeThemeMode theme_mode = snap.theme_mode;
  const OfficePalette pal = PaletteFor(fmt, theme_mode);
  const bool use_cn_sizes = snap.use_cn_sizes;
  auto clipboard_buf = UseState<std::string>("");
  auto popup = UsePopup();
  auto file_picker = UseService<FilePicker>();
  auto tasks = UseTaskScope();
  auto app_handle = UseApplication();
  auto owner_win = UseWindow();
  std::shared_ptr<print::PrintService> print_service;
  try {
    print_service = UseService<print::PrintService>();
  } catch (...) {
  }

  auto file_anchor = UseViewHandle();
  auto paste_anchor = UseViewHandle();
  auto font_anchor = UseViewHandle();
  auto size_anchor = UseViewHandle();
  auto text_color_anchor = UseViewHandle();
  auto highlight_anchor = UseViewHandle();
  auto shading_anchor = UseViewHandle();
  auto spacing_anchor = UseViewHandle();
  auto case_anchor = UseViewHandle();
  auto table_anchor = UseViewHandle();
  auto picture_anchor = UseViewHandle();
  auto video_anchor = UseViewHandle();
  auto chart_anchor = UseViewHandle();
  auto footnote_anchor = UseViewHandle();
  auto equation_anchor = UseViewHandle();
  auto link_anchor = UseViewHandle();
  auto hf_anchor = UseViewHandle();
  auto endnote_anchor = UseViewHandle();
  auto margin_anchor = UseViewHandle();
  auto page_size_anchor = UseViewHandle();
  auto columns_anchor = UseViewHandle();
  auto orient_anchor = UseViewHandle();
  auto watermark_anchor = UseViewHandle();
  auto page_color_anchor = UseViewHandle();
  auto num_fmt_anchor = UseViewHandle();
  auto cell_style_anchor = UseViewHandle();
  auto autosum_anchor = UseViewHandle();
  auto cell_fill_anchor = UseViewHandle();
  auto cell_text_anchor = UseViewHandle();
  auto cell_border_anchor = UseViewHandle();
  auto cf_anchor = UseViewHandle();
  auto slide_layout_anchor = UseViewHandle();
  auto slide_bg_anchor = UseViewHandle();
  auto shape_anchor = UseViewHandle();
  auto smartart_anchor = UseViewHandle();
  auto shape_fill_anchor = UseViewHandle();
  auto shape_stroke_anchor = UseViewHandle();
  auto tbl_fill_anchor = UseViewHandle();
  auto sec_break_anchor = UseViewHandle();
  auto multi_sort_anchor = UseViewHandle();
  auto freeze_anchor = UseViewHandle();
  auto filter_val_anchor = UseViewHandle();
  auto outline_grp_anchor = UseViewHandle();
  auto outline_ungrp_anchor = UseViewHandle();
  auto list_style_anchor = UseViewHandle();
  auto cc_anchor = UseViewHandle();
  auto word_shape_anchor = UseViewHandle();
  auto fields_anchor = UseViewHandle();
  auto sparkline_anchor = UseViewHandle();
  auto audio_anchor = UseViewHandle();

  const std::size_t sel_block = snap.sel_block;
  const bool word_table_selected = snap.word_table_selected;
  const bool word_image_selected = snap.word_image_selected;
  const bool word_chart_selected = snap.word_chart_selected;
  const bool word_hf_active = snap.word_hf_active;

  std::vector<std::string> tabs;
  if (fmt == DocumentFormat::Xlsx) {
    tabs = {Tr(strings::tab_home), Tr(strings::tab_insert), Tr(strings::tab_formulas),
            Tr(strings::tab_data), Tr(strings::tab_view)};
  } else if (fmt == DocumentFormat::Pptx) {
    tabs = {Tr(strings::tab_home), Tr(strings::tab_insert), Tr(strings::tab_design),
            Tr(strings::tab_transitions), Tr(strings::tab_slideshow), Tr(strings::tab_view)};
  } else {
    tabs = {Tr(strings::tab_home), Tr(strings::tab_insert), Tr(strings::tab_layout),
            Tr(strings::tab_references), Tr(strings::tab_review), Tr(strings::tab_view)};
    if (word_hf_active) {
      tabs.push_back(Tr(strings::tab_header_footer));
    } else if (word_table_selected) {
      tabs.push_back(Tr(strings::tab_table_tools));
    } else if (word_image_selected) {
      tabs.push_back(Tr(strings::tab_picture_tools));
    } else if (word_chart_selected) {
      tabs.push_back(Tr(strings::tab_chart_tools));
    }
  }
  const std::size_t cur_tab = std::min<std::size_t>(snap.cur_tab, tabs.size() - 1);

  const bool can_undo = snap.can_undo;
  const bool can_redo = snap.can_redo;
  const bool has_fmt_copied = snap.has_fmt_copied;

  auto do_copy = [controller, clipboard_buf, app_handle] {
    const std::string t = controller.CopySelectionText();
    if (!t.empty()) {
      clipboard_buf = t;
      if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
        (void)cb->WriteText(t);
      }
    }
  };
  auto do_paste = [controller, clipboard_buf, app_handle] {
    std::string text;
    if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
      if (auto sys = cb->ReadText(); sys && !sys->empty()) text = *sys;
    }
    if (text.empty()) text = clipboard_buf;
    if (!text.empty() || controller.HasRichClipboard()) controller.PasteRichAtSelection(text);
  };

  auto open_picture_popup = [popup, picture_anchor, pal, file_picker, tasks, controller, fmt,
                             lbl_pick = Tr(strings::menu_pick_image),
                             lbl_sample = Tr(strings::menu_sample_image)] {
    ShowOfficeMenuPopup(popup, picture_anchor, pal, {
        {.label = lbl_pick, .icon = IconKind::Picture, .on_select = [file_picker, tasks, controller, fmt] {
          if (!file_picker || !file_picker->CanOpenFiles()) return;
          tasks.Launch([file_picker, controller, fmt]() -> Task<void> {
            FilePickerFilter f{.name = ActionText(strings::filter_images), .extensions = {"png", "jpg", "jpeg"}};
            auto picked = co_await file_picker->OpenFileAsync(f);
            if (!picked) co_return;
            auto bytes = co_await picked->ReadBytesAsync();
            if (!bytes.Succeeded() || bytes.Value().empty()) co_return;
            const std::string name = picked->Name();
            if (fmt == DocumentFormat::Pptx) controller.Presentation().AddImage(std::move(bytes.Value()), name, name);
            else controller.Word().InsertImage(std::move(bytes.Value()), name, name);
          });
        }},
        {.label = lbl_sample, .icon = IconKind::Chart, .on_select = [tasks, controller, fmt] {
          tasks.Launch([controller, fmt]() -> Task<void> {
            Bitmap bmp = BuildSampleInfographicBitmap();
            Bytes encoded = co_await bmp.EncodeAsync({.format = ImageFormat::Png});
            if (fmt == DocumentFormat::Pptx) controller.Presentation().AddImage(std::move(encoded), "analytics.png", ActionText(strings::doc_analytics));
            else controller.Word().InsertImage(std::move(encoded), "analytics.png", ActionText(strings::doc_analytics));
          });
        }},
    }, 228.0F);
  };

  auto open_video_popup = [popup, video_anchor, pal, file_picker, tasks, controller, fmt,
                           lbl_pick = Tr(strings::menu_pick_video),
                           lbl_sample = Tr(strings::menu_sample_video)] {
    ShowOfficeMenuPopup(popup, video_anchor, pal, {
        {.label = lbl_pick, .icon = IconKind::Video, .on_select = [file_picker, tasks, controller, fmt] {
          if (!file_picker || !file_picker->CanOpenFiles()) return;
          tasks.Launch([file_picker, controller, fmt]() -> Task<void> {
            FilePickerFilter f{.name = ActionText(strings::filter_videos), .extensions = {"mp4", "mov", "webm", "mkv"}};
            auto picked = co_await file_picker->OpenFileAsync(f);
            if (!picked) co_return;
            auto bytes = co_await picked->ReadBytesAsync();
            if (!bytes.Succeeded() || bytes.Value().empty() || controller.Format() != fmt) co_return;
            OfficeVideo video{.title = picked->Name(), .duration_text = {}};
            if (auto mime = VideoAccess::MimeForFilename(video.title); !mime.empty()) video.mime_type = mime;
            if (fmt == DocumentFormat::Pptx) controller.Presentation().AddVideo(std::move(video), std::move(bytes.Value()));
            else controller.Word().InsertVideo(std::move(video), std::move(bytes.Value()));
          });
        }},
        {.label = lbl_sample, .icon = IconKind::Play, .on_select = [controller, fmt] {
          if (fmt == DocumentFormat::Pptx) controller.Presentation().AddVideo("HuxerUI Demo.mp4", "media/demo.mp4", "01:45");
          else controller.Word().InsertVideo("HuxerUI Demo.mp4", "media/demo.mp4", "01:45");
        }},
    }, 238.0F);
  };

  // Unified Fluent Ribbon Tab Strip: File button & Tabs share exact 28px height and vertical centerline
  auto trigger_print = [cb_box, print_service, tasks, owner_win, controller] {
    if (cb_box && cb_box->on_print) {
      cb_box->on_print();
      return;
    }
    if (!print_service) return;
    tasks.Launch([print_service, owner_win, controller]() -> Task<void> {
      try {
        (void)co_await print_service->ShowDialogAsync(
            owner_win, controller.BuildPrintableDocument(), controller.DefaultPrintOptions());
      } catch (...) {
      }
    });
  };

  auto trigger_export_pdf = [cb_box, file_picker, tasks, controller] {
    if (cb_box && cb_box->on_export_pdf) {
      cb_box->on_export_pdf();
      return;
    }
    if (!file_picker || !file_picker->CanSaveFiles()) return;
    tasks.Launch([file_picker, controller]() -> Task<void> {
      std::string base = controller.DisplayName().empty() ? std::string("document") : controller.DisplayName();
      if (const std::size_t dot = base.find_last_of('.'); dot != std::string::npos) base = base.substr(0, dot);
      const std::string pdf_name = base + ".pdf";
      std::error_code ec;
      const auto tmp_path = std::filesystem::temp_directory_path(ec) / ("huxerui_office_pdf_" + pdf_name);
      File tmp_file(tmp_path.string());
      if (!controller.ExportPdf(tmp_file).Succeeded()) co_return;
      SaveFileOptions opts{
          .suggested_name = pdf_name,
          .filter = FilePickerFilter{.name = "PDF", .extensions = {"pdf"}},
      };
      (void)co_await file_picker->SaveFileAsync(tmp_file, opts);
    });
  };

  Views tab_row;
  tab_row.Add(
      Row {
        OfficeIcon(IconKind::FileMenu, Color::White(), 12.0F),
        Text(Tr(strings::tab_file)).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        OfficeIcon(IconKind::ChevronDown, Color::White(), 9.0F),
      }.With(
          file_anchor,
          Frame{.height = 28.0F},
          Spacing(5.0F),
          Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
          CrossAlign(CrossAxisAlignment::Center),
          Background(pal.accent),
          CornerRadius(5.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([popup, file_anchor, pal, controller, fmt, cb_box, trigger_print, trigger_export_pdf,
                    l_new_w = Tr(strings::menu_file_new_word), l_new_x = Tr(strings::menu_file_new_sheet),
                    l_new_p = Tr(strings::menu_file_new_slide), l_open = Tr(strings::menu_file_open),
                    l_save = Tr(strings::menu_file_save_as), l_print = Tr(strings::menu_file_print),
                    l_pp = Tr(strings::menu_print_preview), l_pdf = Tr(strings::btn_export_pdf),
                    l_para = Tr(strings::menu_file_new_para), l_clr = Tr(strings::menu_file_clear_fmt),
                    l_recalc = Tr(strings::menu_file_recalc), l_pres = Tr(strings::menu_file_present),
                    l_zoom = Tr(strings::menu_file_reset_zoom), l_bs_new = Tr(strings::bs_new)] {
            const OfficeRibbonCallbacks callbacks = cb_box ? *cb_box : OfficeRibbonCallbacks{};
            std::vector<OfficeMenuOption> items;
            if (callbacks.on_new_document) {
              items.push_back({.label = l_new_w, .icon = IconKind::PageLayout, .on_select = [cb = callbacks.on_new_document] {
                cb(DocumentFormat::Docx);
              }});
              items.push_back({.label = l_new_x, .icon = IconKind::Grid, .on_select = [cb = callbacks.on_new_document] {
                cb(DocumentFormat::Xlsx);
              }});
              items.push_back({.label = l_new_p, .icon = IconKind::SlidePlus, .on_select = [cb = callbacks.on_new_document] {
                cb(DocumentFormat::Pptx);
              }});
              items.push_back({.is_divider = true});
            }
            if (callbacks.on_open) {
              items.push_back({.label = l_open, .shortcut = "Ctrl+O", .icon = IconKind::FileMenu, .on_select = callbacks.on_open});
            }
            items.push_back({.label = l_bs_new, .icon = IconKind::FileMenu, .on_select = [controller] {
              controller.SetBackstageOpen(true);
            }});
            items.push_back({.is_divider = true});
            if (callbacks.on_save_as) {
              items.push_back({.label = l_save, .shortcut = "Ctrl+S", .icon = IconKind::Paste, .on_select = callbacks.on_save_as});
            }
            items.push_back({.label = l_pp, .icon = IconKind::PageLayout, .on_select = [controller] {
              controller.SetPrintPreviewOpen(true);
            }});
            items.push_back({.label = l_pdf, .icon = IconKind::FileMenu, .on_select = trigger_export_pdf});
            items.push_back({.label = l_print, .shortcut = "Ctrl+P", .icon = IconKind::Printer, .on_select = trigger_print});
            items.push_back({.is_divider = true});
            if (fmt == DocumentFormat::Docx) {
              items.push_back({.label = l_para, .icon = IconKind::ParaPlus, .on_select = [controller] {
                controller.Word().InsertParagraphAfter(controller.Word().SelectedBlockIndex());
              }});
              items.push_back({.label = l_clr, .icon = IconKind::Brush, .on_select = [controller] {
                controller.Word().ClearFormatting();
              }});
            } else if (fmt == DocumentFormat::Xlsx) {
              items.push_back({.label = l_recalc, .icon = IconKind::FormulaFx, .on_select = [controller] {
                controller.Spreadsheet().CommitFormulaBar(controller.Spreadsheet().ActiveFormulaBarText());
              }});
            } else if (fmt == DocumentFormat::Pptx) {
              items.push_back({.label = l_pres, .icon = IconKind::Play, .on_select = [controller] {
                controller.Presentation().SetPresenting(true);
              }});
            }
            items.push_back({.label = l_zoom, .icon = IconKind::PageLayout, .on_select = [controller] {
              controller.ResetZoom();
            }});
            ShowOfficeMenuPopup(popup, file_anchor, pal, std::move(items), 232.0F);
          }));

  for (std::size_t i = 0; i < tabs.size(); ++i) {
    const bool active = (i == cur_tab);
    const bool is_contextual = (fmt == DocumentFormat::Docx && i == 6);
    tab_row.Add(
        Column {
          Column {}.With(
              Frame{.height = 2.0F},
              Background(is_contextual ? pal.accent : Color::Transparent()),
              CornerRadius(1.0F)),
          Row {
            Text(tabs[i]).Style(TextStyle{
                Font::System(12.0F).WithWeight(active || is_contextual ? FontWeight::SemiBold : FontWeight::Regular),
                active ? pal.accent_ink : (is_contextual ? pal.accent : pal.ink_secondary)}),
          }.With(
              Frame{.height = 24.0F},
              Padding(EdgeInsets::Symmetric(13.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center)),
          Column {}.With(
              Frame{.height = 2.0F},
              Background(active ? pal.accent : Color::Transparent()),
              CornerRadius(1.0F)),
        }.With(
            Frame{.height = 28.0F},
            Background(active ? pal.surface : (is_contextual ? pal.accent_soft : Color::Transparent())),
            CornerRadius(5.0F),
            CrossAlign(CrossAxisAlignment::Stretch),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, active_tab, i, word_hf_active, is_contextual] {
              if (word_hf_active && !is_contextual) {
                controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::None);
              }
              if (controller.RibbonCollapsed()) controller.SetRibbonCollapsed(false);
              active_tab = i;
            }));
  }
  tab_row.Add(Spacer());

  // Elevated Floating Ribbon Card Content
  Views groups;
  if (snap.collapsed) {
  } else if (fmt == DocumentFormat::Docx && cur_tab == 6 && word_hf_active) {
    const bool dfp = snap.hf_dfp;
    const bool doe = snap.hf_doe;
    const PageNumberFormat pnf = snap.hf_pnf;
    const ParagraphAlign ha = snap.hf_ha;
    const ParagraphAlign fa = snap.hf_fa;
    const ParagraphAlign pna = snap.hf_pna;

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::HeaderFooter, pal.accent, 16.0F), Tr(strings::btn_edit_header), pal,
                      snap.hf_mode == HeaderFooterEditTarget::Header, true,
                      [controller] { controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Header); }),
          FlatToolBtn(OfficeIcon(IconKind::HeaderFooter, pal.ink, 16.0F), Tr(strings::btn_edit_footer), pal,
                      snap.hf_mode == HeaderFooterEditTarget::Footer, true,
                      [controller] { controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Footer); }),
        }.With(Spacing(3.0F)),
        Tr(strings::tab_header_footer), pal));

    groups.Add(RibbonGroup(
        Column {
          Row {
            MiniToggle(Tr(strings::hf_diff_first), pal, dfp, true, FontWeight::Regular, FontSlant::Normal,
                       TextDecoration::None,
                       [controller, dfp, doe, pnf, ha, fa, pna] {
                         controller.Word().SetHeaderFooterOptions({!dfp, doe, pnf, ha, fa, pna});
                       }, 126.0F),
          },
          Row {
            MiniToggle(Tr(strings::hf_diff_odd_even), pal, doe, true, FontWeight::Regular, FontSlant::Normal,
                       TextDecoration::None,
                       [controller, dfp, doe, pnf, ha, fa, pna] {
                         controller.Word().SetHeaderFooterOptions({dfp, !doe, pnf, ha, fa, pna});
                       }, 126.0F),
          },
        }.With(Spacing(4.0F)),
        Tr(strings::grp_hf_options), pal));

    groups.Add(RibbonGroup(
        Column {
          Row {
            MiniToggle(Tr(strings::pn_fmt_slash), pal, pnf == PageNumberFormat::SlashTotal, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None,
                       [controller, dfp, doe, ha, fa, pna] {
                         controller.Word().SetHeaderFooterOptions({dfp, doe, PageNumberFormat::SlashTotal, ha, fa, pna});
                       }, 48.0F),
            MiniToggle(Tr(strings::pn_fmt_simple), pal, pnf == PageNumberFormat::SimpleNumber, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None,
                       [controller, dfp, doe, ha, fa, pna] {
                         controller.Word().SetHeaderFooterOptions({dfp, doe, PageNumberFormat::SimpleNumber, ha, fa, pna});
                       }, 48.0F),
            MiniToggle(Tr(strings::pn_fmt_roman), pal, pnf == PageNumberFormat::RomanLower, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None,
                       [controller, dfp, doe, ha, fa, pna] {
                         controller.Word().SetHeaderFooterOptions({dfp, doe, PageNumberFormat::RomanLower, ha, fa, pna});
                       }, 54.0F),
          }.With(Spacing(3.0F)),
          Row {
            MiniToggle(Tr(strings::pn_fmt_page_of), pal, pnf == PageNumberFormat::PageOfTotal, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None,
                       [controller, dfp, doe, ha, fa, pna] {
                         controller.Word().SetHeaderFooterOptions({dfp, doe, PageNumberFormat::PageOfTotal, ha, fa, pna});
                       }, 76.0F),
            MiniToggle(Tr(strings::pn_fmt_cn), pal, pnf == PageNumberFormat::ChinesePageOf, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None,
                       [controller, dfp, doe, ha, fa, pna] {
                         controller.Word().SetHeaderFooterOptions({dfp, doe, PageNumberFormat::ChinesePageOf, ha, fa, pna});
                       }, 96.0F),
          }.With(Spacing(3.0F)),
        }.With(Spacing(4.0F)),
        Tr(strings::grp_hf_pagenum), pal));

    groups.Add(RibbonGroup(
        Row {
          MiniIconToggle(IconKind::AlignLeft, pal, ha == ParagraphAlign::Left, true,
                         [controller, dfp, doe, pnf, fa, pna] {
                           controller.Word().SetHeaderFooterOptions({dfp, doe, pnf, ParagraphAlign::Left, fa, pna});
                         }, 26.0F),
          MiniIconToggle(IconKind::AlignCenter, pal, ha == ParagraphAlign::Center, true,
                         [controller, dfp, doe, pnf, fa, pna] {
                           controller.Word().SetHeaderFooterOptions({dfp, doe, pnf, ParagraphAlign::Center, fa, pna});
                         }, 26.0F),
          MiniIconToggle(IconKind::AlignRight, pal, ha == ParagraphAlign::Right, true,
                         [controller, dfp, doe, pnf, fa, pna] {
                           controller.Word().SetHeaderFooterOptions({dfp, doe, pnf, ParagraphAlign::Right, fa, pna});
                         }, 26.0F),
        }.With(Spacing(2.0F)),
        Tr(strings::grp_alignment), pal));

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Close, pal.danger, 16.0F), Tr(strings::btn_close_hf), pal, false, true,
                      [controller] { controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::None); }),
        },
        Tr(strings::grp_hf_close), pal, false));
  } else if (fmt == DocumentFormat::Docx && cur_tab == 6 && word_image_selected) {
    groups.Add(RibbonGroup(
        Column {
          Row {
            MiniToggle("40%", pal, std::fabs(snap.img_width_pct - 40.0) < 6.0, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None, [controller, sel_block] { controller.Word().ResizeImageBlock(sel_block, 40.0); }, 40.0F),
            MiniToggle("65%", pal, std::fabs(snap.img_width_pct - 65.0) < 6.0, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None, [controller, sel_block] { controller.Word().ResizeImageBlock(sel_block, 65.0); }, 40.0F),
            MiniToggle("85%", pal, std::fabs(snap.img_width_pct - 85.0) < 6.0, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None, [controller, sel_block] { controller.Word().ResizeImageBlock(sel_block, 85.0); }, 40.0F),
            MiniToggle("100%", pal, snap.img_width_pct > 94.0, true, FontWeight::Regular,
                       FontSlant::Normal, TextDecoration::None, [controller, sel_block] { controller.Word().ResizeImageBlock(sel_block, 100.0); }, 44.0F),
          }.With(Spacing(3.0F)),
          Row {
            MiniIconToggle(IconKind::Picture, pal, snap.img_wrap == ImageWrapMode::Inline, true,
                           [controller, sel_block] { controller.Word().SetImageBlockWrapMode(sel_block, ImageWrapMode::Inline); }, 28.0F),
            MiniIconToggle(IconKind::AlignLeft, pal, snap.img_wrap == ImageWrapMode::SquareLeft, true,
                           [controller, sel_block] { controller.Word().SetImageBlockWrapMode(sel_block, ImageWrapMode::SquareLeft); }, 28.0F),
            MiniIconToggle(IconKind::AlignRight, pal, snap.img_wrap == ImageWrapMode::SquareRight, true,
                           [controller, sel_block] { controller.Word().SetImageBlockWrapMode(sel_block, ImageWrapMode::SquareRight); }, 28.0F),
            MiniToggle(Tr(strings::ctx_edit_image), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                       TextDecoration::None,
                       [popup, picture_anchor, pal, controller, sel_block] {
                         popup.Show(picture_anchor, [controller, pal, sel_block](PopupContext ctx) -> View {
                           return OfficePopoverShell(ImagePropsPopoverBody(controller, pal, ctx, sel_block), 278.0F, pal);
                         }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                       }, 96.0F).With(picture_anchor),
          }.With(Spacing(3.0F)),
        }.With(Spacing(4.0F)),
        Tr(strings::grp_picture_arrange), pal));
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 16.0F), Tr(strings::btn_delete), pal, false, true,
                      [controller] { controller.Word().DeleteSelectedBlock(); }),
        },
        Tr(strings::grp_editing), pal, false));
  } else if (fmt == DocumentFormat::Docx && cur_tab == 6 && word_chart_selected) {
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Chart, pal.accent, 16.0F), Tr(strings::btn_bar_chart), pal,
                      snap.chart_kind == ChartKind::Bar, true,
                      [controller, sel_block] { controller.Word().SetChartKind(sel_block, ChartKind::Bar); }),
          FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(33, 115, 70), 16.0F), Tr(strings::btn_line_chart), pal,
                      snap.chart_kind == ChartKind::Line, true,
                      [controller, sel_block] { controller.Word().SetChartKind(sel_block, ChartKind::Line); }),
          FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(14, 165, 233), 16.0F), Tr(strings::btn_area_chart), pal,
                      snap.chart_kind == ChartKind::Area, true,
                      [controller, sel_block] { controller.Word().SetChartKind(sel_block, ChartKind::Area); }),
          FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(124, 58, 237), 16.0F), Tr(strings::btn_scatter_chart), pal,
                      snap.chart_kind == ChartKind::Scatter, true,
                      [controller, sel_block] { controller.Word().SetChartKind(sel_block, ChartKind::Scatter); }),
          FlatToolBtn(OfficeIcon(IconKind::Palette, Color::Rgb(210, 71, 38), 16.0F), Tr(strings::btn_pie_chart), pal,
                      snap.chart_kind == ChartKind::Pie, true,
                      [controller, sel_block] { controller.Word().SetChartKind(sel_block, ChartKind::Pie); }),
          FlatToolBtn(OfficeIcon(IconKind::Palette, Color::Rgb(16, 185, 129), 16.0F), Tr(strings::btn_doughnut_chart), pal,
                      snap.chart_kind == ChartKind::Doughnut, true,
                      [controller, sel_block] { controller.Word().SetChartKind(sel_block, ChartKind::Doughnut); }),
          FlatToolBtn(OfficeIcon(IconKind::Sparkle, Color::Rgb(99, 102, 241), 16.0F), Tr(strings::btn_radar_chart), pal,
                      snap.chart_kind == ChartKind::Radar, true,
                      [controller, sel_block] { controller.Word().SetChartKind(sel_block, ChartKind::Radar); }),
          FlatToolBtn(OfficeIcon(IconKind::TrackEdit, pal.accent, 16.0F), Tr(strings::ctx_edit_chart_data), pal,
                      false, true,
                      [popup, chart_anchor, pal, controller, sel_block] {
                        popup.Show(chart_anchor, [controller, pal, sel_block](PopupContext ctx) -> View {
                          return OfficePopoverShell(ChartDataPopoverBody(controller, pal, ctx, sel_block), 296.0F, pal);
                        }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                      }).With(chart_anchor),
        }.With(Spacing(3.0F)),
        Tr(strings::grp_chart_design), pal));
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 16.0F), Tr(strings::btn_delete), pal, false, true,
                      [controller] { controller.Word().DeleteSelectedBlock(); }),
        },
        Tr(strings::grp_editing), pal, false));
  } else if (fmt == DocumentFormat::Docx && cur_tab == 6 && word_table_selected) {
    // Contextual Word Table Tools Ribbon Tab (replaces in-page ugly blue pill bar!)
    const std::size_t cr = snap.tbl_row;
    const std::size_t cc = snap.tbl_col;
    const bool has_hdr = snap.tbl_has_hdr;
    const std::string& cur_cell_fill = snap.tbl_cell_fill;
    const ParagraphAlign cur_cell_align = snap.tbl_cell_align;
    const TableVerticalAlign cur_cell_valign = snap.tbl_cell_valign;
    const bool can_merge_cells = snap.tbl_can_merge;

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 16.0F), Tr(strings::tbl_row_above), pal, false, true,
                      [controller, sel_block, cr] { controller.Word().InsertTableRow(sel_block, cr, false); }),
          FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 16.0F), Tr(strings::tbl_row_below), pal, false, true,
                      [controller, sel_block, cr] { controller.Word().InsertTableRow(sel_block, cr, true); }),
          FlatToolBtn(OfficeIcon(IconKind::ColPlus, pal.accent, 16.0F), Tr(strings::tbl_col_left), pal, false, true,
                      [controller, sel_block, cc] { controller.Word().InsertTableColumn(sel_block, cc, false); }),
          FlatToolBtn(OfficeIcon(IconKind::ColPlus, pal.accent, 16.0F), Tr(strings::tbl_col_right), pal, false, true,
                      [controller, sel_block, cc] { controller.Word().InsertTableColumn(sel_block, cc, true); }),
          FlatToolBtn(OfficeIcon(IconKind::Table, can_merge_cells ? pal.accent : pal.ink_disabled, 15.0F),
                      Tr(strings::tbl_merge), pal, false, can_merge_cells,
                      [controller, sel_block] { controller.Word().MergeSelectedTableCells(sel_block); }),
          FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 15.0F), Tr(strings::tbl_split), pal, false, true,
                      [controller, sel_block, cr, cc] { controller.Word().SplitTableCell(sel_block, cr, cc); }),
          FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 15.0F), Tr(strings::btn_nested_table), pal, false, true,
                      [controller, sel_block, cr, cc] { controller.Word().InsertNestedTable(sel_block, cr, cc, 2, 2); }),
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::tbl_del_row), pal, false, snap.tbl_can_del_row,
                      [controller, sel_block, cr] { controller.Word().DeleteTableRow(sel_block, cr); }),
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::tbl_del_col), pal, false, snap.tbl_can_del_col,
                      [controller, sel_block, cc] { controller.Word().DeleteTableColumn(sel_block, cc); }),
        }.With(Spacing(2.0F)),
        Tr(strings::grp_tbl_rows_cols), pal));

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::tbl_header), pal, has_hdr, true,
                      [controller, sel_block] { controller.Word().ToggleTableHeaderRow(sel_block); }),
          FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 16.0F), Tr(strings::tbl_banded), pal, snap.tbl_banded, true,
                      [controller, sel_block] { controller.Word().ToggleTableBandedRows(sel_block); }),
          FlatToolBtn(OfficeIcon(IconKind::Borders, pal.accent, 16.0F), Tr(strings::tbl_borders), pal,
                      snap.tbl_border_preset == TableBorderPreset::All, true,
                      [controller, sel_block] { controller.Word().SetTableBorderPreset(sel_block, TableBorderPreset::All); }),
          FlatToolBtn(OfficeIcon(IconKind::Borders, pal.ink_secondary, 15.0F), Tr(strings::tbl_border_threeline), pal,
                      snap.tbl_border_preset == TableBorderPreset::ThreeLine, true,
                      [controller, sel_block] { controller.Word().SetTableBorderPreset(sel_block, TableBorderPreset::ThreeLine); }),
          FlatToolBtn(OfficeIcon(IconKind::Borders, pal.ink_muted, 15.0F), Tr(strings::tbl_border_outer), pal,
                      snap.tbl_border_preset == TableBorderPreset::OuterBox, true,
                      [controller, sel_block] { controller.Word().SetTableBorderPreset(sel_block, TableBorderPreset::OuterBox); }),
          FlatToolBtn(OfficeIcon(IconKind::Close, pal.ink_muted, 14.0F), Tr(strings::tbl_border_none), pal,
                      snap.tbl_border_preset == TableBorderPreset::None, true,
                      [controller, sel_block] { controller.Word().SetTableBorderPreset(sel_block, TableBorderPreset::None); }),
        }.With(Spacing(2.0F)),
        Tr(strings::grp_tbl_options), pal));

    groups.Add(RibbonGroup(
        Column {
          Row {
            IconColorSplitBtn(
                IconKind::FillBucket,
                cur_cell_fill.empty() ? Color::Rgb(224, 240, 255) : ParseHexColor(cur_cell_fill, Color::Rgb(224, 240, 255)),
                pal, tbl_fill_anchor,
                [popup, tbl_fill_anchor, pal, cur_cell_fill, controller, sel_block, cr, cc,
                 clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                  ShowOfficeColorPopup(popup, tbl_fill_anchor, pal, cur_cell_fill, clr, th, st,
                                       [controller, sel_block, cr, cc](std::string hex) {
                                         controller.Word().SetTableCellFill(sel_block, cr, cc, std::move(hex));
                                       });
                }),
            MiniIconToggle(IconKind::AlignLeft, pal, cur_cell_align == ParagraphAlign::Left || cur_cell_align == ParagraphAlign::Default,
                           true, [controller, sel_block, cr, cc] { controller.Word().SetTableCellAlign(sel_block, cr, cc, ParagraphAlign::Left); }),
            MiniIconToggle(IconKind::AlignCenter, pal, cur_cell_align == ParagraphAlign::Center,
                           true, [controller, sel_block, cr, cc] { controller.Word().SetTableCellAlign(sel_block, cr, cc, ParagraphAlign::Center); }),
            MiniIconToggle(IconKind::AlignRight, pal, cur_cell_align == ParagraphAlign::Right,
                           true, [controller, sel_block, cr, cc] { controller.Word().SetTableCellAlign(sel_block, cr, cc, ParagraphAlign::Right); }),
          }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
          Row {
            MiniToggle(Tr(strings::tbl_valign_top), pal, cur_cell_valign == TableVerticalAlign::Top, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller, sel_block, cr, cc] {
                         controller.Word().SetTableCellVerticalAlign(sel_block, cr, cc, TableVerticalAlign::Top);
                       }, 44.0F),
            MiniToggle(Tr(strings::tbl_valign_mid), pal, cur_cell_valign == TableVerticalAlign::Center, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller, sel_block, cr, cc] {
                         controller.Word().SetTableCellVerticalAlign(sel_block, cr, cc, TableVerticalAlign::Center);
                       }, 54.0F),
            MiniToggle(Tr(strings::tbl_valign_bot), pal, cur_cell_valign == TableVerticalAlign::Bottom, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller, sel_block, cr, cc] {
                         controller.Word().SetTableCellVerticalAlign(sel_block, cr, cc, TableVerticalAlign::Bottom);
                       }, 44.0F),
          }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(4.0F)),
        Tr(strings::grp_tbl_cell), pal));

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 16.0F), Tr(strings::tbl_del_table), pal, false, true,
                      [controller, sel_block] {
                        controller.Word().SelectBlock(sel_block);
                        controller.Word().DeleteSelectedBlock();
                      }),
        },
        Tr(strings::grp_editing), pal, false));
  } else if (cur_tab == 0) {
    // Home Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Undo, can_undo ? pal.ink : pal.ink_disabled, 16.0F),
                      Tr(strings::btn_undo), pal, false, can_undo, [controller] { controller.Undo(); }),
          FlatToolBtn(OfficeIcon(IconKind::Redo, can_redo ? pal.ink : pal.ink_disabled, 16.0F),
                      Tr(strings::btn_redo), pal, false, can_redo, [controller] { controller.Redo(); }),
          FlatToolBtn(OfficeIcon(IconKind::Copy, pal.ink, 15.0F), Tr(strings::btn_copy), pal, false, true, do_copy),
          fmt == DocumentFormat::Xlsx
              ? FlatToolBtn(OfficeIcon(IconKind::Paste, pal.ink, 15.0F), Tr(strings::btn_paste), pal, false, true,
                            [popup, paste_anchor, pal, controller, clipboard_buf, app_handle, do_paste,
                             l_all = Tr(strings::btn_paste), l_val = Tr(strings::paste_values),
                             l_fml = Tr(strings::paste_formulas), l_fmt = Tr(strings::paste_formats),
                             l_tr = Tr(strings::paste_transpose)] {
                              auto read_cb = [clipboard_buf, app_handle]() {
                                std::string t;
                                if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
                                  if (auto sys = cb->ReadText(); sys && !sys->empty()) t = *sys;
                                }
                                if (t.empty()) t = clipboard_buf;
                                return t;
                              };
                              ShowOfficeMenuPopup(popup, paste_anchor, pal, {
                                  {.label = l_all, .icon = IconKind::Paste, .on_select = do_paste},
                                  {.is_divider = true},
                                  {.label = l_val, .icon = IconKind::Paste, .on_select = [controller, read_cb] {
                                    controller.Spreadsheet().PasteSpecial(read_cb(), PasteMode::Values);
                                  }},
                                  {.label = l_fml, .icon = IconKind::FormulaFx, .on_select = [controller, read_cb] {
                                    controller.Spreadsheet().PasteSpecial(read_cb(), PasteMode::Formulas);
                                  }},
                                  {.label = l_fmt, .icon = IconKind::Brush, .on_select = [controller] {
                                    controller.Spreadsheet().PasteSpecial({}, PasteMode::Format);
                                  }},
                                  {.label = l_tr, .icon = IconKind::Grid, .on_select = [controller, read_cb] {
                                    controller.Spreadsheet().PasteSpecial(read_cb(), PasteMode::Transpose);
                                  }},
                              }, 204.0F);
                            }, true).With(paste_anchor)
              : FlatToolBtn(OfficeIcon(IconKind::Paste, pal.ink, 15.0F), Tr(strings::btn_paste), pal, false, true, do_paste),
          FlatToolBtn(OfficeIcon(IconKind::Brush, has_fmt_copied ? pal.accent : pal.ink, 15.0F),
                      has_fmt_copied ? Tr(strings::btn_apply_format) : Tr(strings::btn_format_painter),
                      pal, has_fmt_copied, true,
                      [controller, has_fmt_copied] {
                        if (has_fmt_copied) controller.ApplyCopiedFormatToSelection();
                        else controller.CopyFormatFromSelection();
                      }),
        }.With(Spacing(1.0F)),
        Tr(strings::grp_clipboard), pal));

    if (fmt == DocumentFormat::Docx) {
      const bool is_bold = snap.w_bold;
      const bool is_italic = snap.w_italic;
      const bool is_under = snap.w_under;
      const bool is_strike = snap.w_strike;
      const bool is_sup = snap.w_sup;
      const bool is_sub = snap.w_sub;
      const bool is_ul = snap.w_ul;
      const bool is_ol = snap.w_ol;
      const bool is_chk = snap.w_chk;
      const std::uint32_t heading = snap.w_heading;
      const ParagraphAlign p_align = snap.w_align;
      const std::string& cur_color = snap.w_color;
      const std::string& cur_hl = snap.w_hl;
      const std::string& cur_shade = snap.w_shade;
      const std::string& cur_font = snap.w_font;
      const std::string& cur_style = snap.w_style;
      const double cur_size = snap.w_size;
      const double cur_ls = snap.w_ls;
      char ls_buf[16];
      std::snprintf(ls_buf, sizeof(ls_buf), "%.2f", cur_ls);

      groups.Add(RibbonGroup(
          Column {
            Row {
              ComboBoxTrigger(FontDisplayName(cur_font), 114.0F, pal, font_anchor,
                              [popup, font_anchor, pal, cur_font, controller,
                               gs = Tr(strings::font_group_system), gc = Tr(strings::font_group_cjk),
                               gl = Tr(strings::font_group_latin)] {
                                ShowFontFamilyPopup(popup, font_anchor, pal, cur_font, gs, gc, gl,
                                                    [controller](std::string fam) {
                                                      controller.Word().SetFontFamily(std::move(fam));
                                                    });
                              }),
              ComboBoxTrigger(FormatFontSizeLabel(cur_size, use_cn_sizes), 56.0F, pal, size_anchor,
                              [popup, size_anchor, pal, cur_size, controller,
                               hc = Tr(strings::size_group_cn), hp = Tr(strings::size_group_pt)] {
                                ShowFontSizePopup(popup, size_anchor, pal, cur_size, hc, hp,
                                                  [controller](double pt) { controller.Word().SetFontSize(pt); });
                              }),
              MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Word().AdjustFontSize(2.0); }, 25.0F),
              MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Word().AdjustFontSize(-2.0); }, 25.0F),
              MiniIconToggle(IconKind::TextCase, pal, false, true,
                             [popup, case_anchor, pal, controller,
                              lu = Tr(strings::menu_case_upper), ll = Tr(strings::menu_case_lower),
                              lt = Tr(strings::menu_case_title)] {
                               ShowOfficeMenuPopup(popup, case_anchor, pal, {
                                   {.label = lu, .on_select = [controller] { controller.Word().TransformCase(TextCase::Upper); }},
                                   {.label = ll, .on_select = [controller] { controller.Word().TransformCase(TextCase::Lower); }},
                                   {.label = lt, .on_select = [controller] { controller.Word().TransformCase(TextCase::Title); }},
                               }, 168.0F);
                             }, 24.0F).With(case_anchor),
              MiniToggle("Tx", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Word().ClearFormatting(); }, 23.0F),
            }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
            Row {
              MiniToggle("B", pal, is_bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Word().ToggleBold(); }),
              MiniToggle("I", pal, is_italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                         [controller] { controller.Word().ToggleItalic(); }),
              MiniToggle("U", pal, is_under, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                         [controller] { controller.Word().ToggleUnderline(); }),
              MiniToggle("S", pal, is_strike, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                         [controller] { controller.Word().ToggleStrike(); }),
              MiniToggle("x\xC2\xB2", pal, is_sup, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Word().ToggleSuperscript(); }, 24.0F),
              MiniToggle("x\xE2\x82\x82", pal, is_sub, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Word().ToggleSubscript(); }, 24.0F),
              FontColorSplitBtn(
                  cur_color.empty() ? Color::Rgb(196, 43, 28) : ParseHexColor(cur_color, pal.ink),
                  pal, text_color_anchor,
                  [popup, text_color_anchor, pal, cur_color, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, text_color_anchor, pal, cur_color, clr, th, st,
                                         [controller](std::string hex) { controller.Word().SetColor(std::move(hex)); });
                  }),
              IconColorSplitBtn(
                  IconKind::Highlighter,
                  cur_hl.empty() ? Color::Rgb(255, 235, 59) : ParseHexColor(cur_hl, Color::Rgb(255, 235, 59)),
                  pal, highlight_anchor,
                  [popup, highlight_anchor, pal, cur_hl, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, highlight_anchor, pal, cur_hl, clr, th, st,
                                         [controller](std::string hex) { controller.Word().SetHighlight(std::move(hex)); });
                  }),
              MiniToggle("\xE2\x86\x98", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [popup, font_anchor, pal, controller] {
                           popup.Show(font_anchor, [controller, pal](PopupContext ctx) -> View {
                             return OfficePopoverShell(FontSettingsPopoverBody(controller, pal, ctx), 320.0F, pal);
                           }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                         }, 22.0F),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_font), pal));

      groups.Add(RibbonGroup(
          Column {
            Row {
              MiniIconToggle(IconKind::BulletList, pal, is_ul, true, [controller] { controller.Word().ToggleList(false); }),
              MiniIconToggle(IconKind::NumberList, pal, is_ol, true, [controller] { controller.Word().ToggleList(true); }),
              MiniToggle(Tr(strings::btn_list_style), pal, is_ol, true, FontWeight::Medium, FontSlant::Normal,
                         TextDecoration::None,
                         [popup, list_style_anchor, pal, controller,
                          l_dec = Tr(strings::menu_list_decimal), l_cn = Tr(strings::menu_list_chinese),
                          l_rom = Tr(strings::menu_list_roman), l_alp = Tr(strings::menu_list_alpha),
                          l_ml = Tr(strings::menu_list_multilevel)] {
                           ShowOfficeMenuPopup(popup, list_style_anchor, pal, {
                               {.label = l_dec, .icon = IconKind::NumberList, .on_select = [controller] {
                                 controller.Word().SetListNumberFormat("decimal", "%1.");
                               }},
                               {.label = l_cn, .icon = IconKind::NumberList, .on_select = [controller] {
                                 controller.Word().SetListNumberFormat("chineseCounting", "%1\xE3\x80\x81");
                               }},
                               {.label = l_rom, .icon = IconKind::NumberList, .on_select = [controller] {
                                 controller.Word().SetListNumberFormat("upperRoman", "%1.");
                               }},
                               {.label = l_alp, .icon = IconKind::NumberList, .on_select = [controller] {
                                 controller.Word().SetListNumberFormat("lowerLetter", "%1)");
                               }},
                               {.label = l_ml, .icon = IconKind::NumberList, .on_select = [controller] {
                                 controller.Word().SetListNumberFormat("decimal", "%1.%2.%3.");
                               }},
                           }, 216.0F);
                         }, 34.0F).With(list_style_anchor),
              MiniIconToggle(IconKind::CheckList, pal, is_chk, true, [controller] { controller.Word().ToggleChecklist(); }),
              MiniIconToggle(IconKind::IndentDec, pal, false, true, [controller] { controller.Word().AdjustIndent(-24.0); }),
              MiniIconToggle(IconKind::IndentInc, pal, false, true, [controller] { controller.Word().AdjustIndent(24.0); }),
              MiniToggle(Tr(strings::btn_first_indent), pal,
                         snap.w_first_indent,
                         true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] {
                           const OfficeDocument* cur_doc = controller.Document();
                           const std::size_t cur_blk = controller.Word().SelectedBlockIndex();
                           if (cur_doc && cur_doc->AsWord() && cur_blk < cur_doc->AsWord()->blocks.size() &&
                               cur_doc->AsWord()->blocks[cur_blk].kind == BlockKind::Paragraph) {
                             const auto& p = cur_doc->AsWord()->blocks[cur_blk].paragraph;
                             controller.Word().SetIndent(
                                 p.indent_left_pt, p.first_line_indent_pt > 1.0 ? 0.0 : 24.0);
                           }
                         }, 54.0F),
            }.With(Spacing(2.0F)),
            Row {
              MiniIconToggle(IconKind::AlignLeft, pal, p_align == ParagraphAlign::Left || p_align == ParagraphAlign::Default,
                             true, [controller] { controller.Word().SetAlign(ParagraphAlign::Left); }),
              MiniIconToggle(IconKind::AlignCenter, pal, p_align == ParagraphAlign::Center, true,
                             [controller] { controller.Word().SetAlign(ParagraphAlign::Center); }),
              MiniIconToggle(IconKind::AlignRight, pal, p_align == ParagraphAlign::Right, true,
                             [controller] { controller.Word().SetAlign(ParagraphAlign::Right); }),
              MiniIconToggle(IconKind::AlignJustify, pal, p_align == ParagraphAlign::Justify, true,
                             [controller] { controller.Word().SetAlign(ParagraphAlign::Justify); }),
              ComboBoxTrigger(ls_buf, 54.0F, pal, spacing_anchor,
                              [popup, spacing_anchor, pal, cur_ls, controller,
                               l_opts = Tr(strings::menu_line_spacing_opts)] {
                                std::vector<OfficeMenuOption> items;
                                for (double sp : {1.0, 1.15, 1.5, 2.0, 2.5}) {
                                  char lb[16];
                                  std::snprintf(lb, sizeof(lb), "%.2f", sp);
                                  items.push_back({.label = lb, .icon = IconKind::LineSpacing, .checked = std::fabs(cur_ls - sp) < 0.03,
                                                   .on_select = [controller, sp] { controller.Word().SetLineSpacing(sp); }});
                                }
                                items.push_back({.is_divider = true});
                                items.push_back({.label = l_opts, .icon = IconKind::LineSpacing, .on_select = [popup, spacing_anchor, pal, controller] {
                                  popup.Show(spacing_anchor, [controller, pal](PopupContext ctx) -> View {
                                    return OfficePopoverShell(ParagraphSettingsPopoverBody(controller, pal, ctx), 352.0F, pal);
                                  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                                }});
                                ShowOfficeMenuPopup(popup, spacing_anchor, pal, std::move(items), 184.0F);
                              }),
              IconColorSplitBtn(
                  IconKind::FillBucket,
                  cur_shade.empty() ? Color::Rgb(224, 240, 255) : ParseHexColor(cur_shade, Color::Rgb(224, 240, 255)),
                  pal, shading_anchor,
                  [popup, shading_anchor, pal, cur_shade, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, shading_anchor, pal, cur_shade, clr, th, st,
                                         [controller](std::string hex) { controller.Word().SetShading(std::move(hex)); });
                  }),
              MiniToggle("\xC2\xB6", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [popup, spacing_anchor, pal, controller] {
                           popup.Show(spacing_anchor, [controller, pal](PopupContext ctx) -> View {
                             return OfficePopoverShell(ParagraphSettingsPopoverBody(controller, pal, ctx), 352.0F, pal);
                           }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                         }, 24.0F),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_paragraph), pal));

      // Sunken Office Style Gallery Well
      groups.Add(RibbonGroup(
          Row {
            StyleCard("AaBb", Tr(strings::style_normal), 12.0F, FontWeight::Regular, FontSlant::Normal, pal.ink,
                      heading == 0 && cur_style != "Quote" && cur_style != "Code", pal,
                      [controller] { controller.Word().SetHeading(0); }),
            StyleCard("AaBb", Tr(strings::style_h1), 15.5F, FontWeight::Bold, FontSlant::Normal, pal.accent_ink,
                      heading == 1, pal, [controller] { controller.Word().SetHeading(1); }),
            StyleCard("AaBb", Tr(strings::style_h2), 13.5F, FontWeight::SemiBold, FontSlant::Normal, pal.accent_ink,
                      heading == 2, pal, [controller] { controller.Word().SetHeading(2); }),
            StyleCard("AaBb", Tr(strings::style_h3), 12.0F, FontWeight::SemiBold, FontSlant::Normal, pal.ink_secondary,
                      heading == 3, pal, [controller] { controller.Word().SetHeading(3); }),
            StyleCard("\"Aa\"", Tr(strings::style_quote), 12.0F, FontWeight::Regular, FontSlant::Italic, pal.ink_secondary,
                      cur_style == "Quote", pal, [controller] { controller.Word().SetQuoteStyle(); }),
            StyleCard("</>", Tr(strings::style_code), 11.5F, FontWeight::Medium, FontSlant::Normal, pal.accent,
                      cur_style == "Code", pal, [controller] { controller.Word().SetCodeStyle(); }, true),
          }.With(Spacing(3.0F), Padding(3.0F), Background(pal.surface_alt), Border(pal.hairline, 1.0F), CornerRadius(6.0F)),
          Tr(strings::grp_styles), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::ParaPlus, pal.accent, 16.0F), Tr(strings::btn_para), pal, false, true,
                        [controller] { controller.Word().InsertParagraphAfter(controller.Word().SelectedBlockIndex()); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_delete), pal, false, true,
                        [controller] { controller.Word().DeleteSelectedBlock(); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_editing), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      const bool cell_bold = snap.x_bold;
      const bool cell_italic = snap.x_italic;
      const bool cell_under = snap.x_under;
      const bool cell_wrap = snap.x_wrap;
      const std::string& cell_fill = snap.x_fill;
      const std::string& cell_text_col = snap.x_text_col;
      const std::string& cell_font = snap.x_font;
      const double cell_size = snap.x_size;
      const ParagraphAlign cell_align = snap.x_align;
      const TableVerticalAlign cell_valign = snap.x_valign;
      const bool cell_merged = snap.x_merged;

      groups.Add(RibbonGroup(
          Column {
            Row {
              ComboBoxTrigger(FontDisplayName(cell_font), 110.0F, pal, font_anchor,
                              [popup, font_anchor, pal, cell_font, controller,
                               gs = Tr(strings::font_group_system), gc = Tr(strings::font_group_cjk),
                               gl = Tr(strings::font_group_latin)] {
                                ShowFontFamilyPopup(popup, font_anchor, pal, cell_font, gs, gc, gl,
                                                    [controller](std::string fam) {
                                                      controller.Spreadsheet().SetActiveCellFontFamily(std::move(fam));
                                                    });
                              }),
              ComboBoxTrigger(FormatFontSizeLabel(cell_size, use_cn_sizes), 54.0F, pal, size_anchor,
                              [popup, size_anchor, pal, cell_size, controller,
                               hc = Tr(strings::size_group_cn), hp = Tr(strings::size_group_pt)] {
                                ShowFontSizePopup(popup, size_anchor, pal, cell_size, hc, hp,
                                                  [controller](double pt) { controller.Spreadsheet().SetActiveCellFontSize(pt); });
                              }),
              MiniIconToggle(IconKind::Borders, pal, false, true,
                             [popup, cell_border_anchor, pal, controller,
                              l_all = Tr(strings::tbl_border_all), l_out = Tr(strings::tbl_border_outer),
                              l_bot = Tr(strings::menu_border_bottom), l_none = Tr(strings::tbl_border_none)] {
                               ShowOfficeMenuPopup(popup, cell_border_anchor, pal, {
                                   {.label = l_all, .icon = IconKind::Borders, .on_select = [controller] { controller.Spreadsheet().SetBorders(CellBorderPreset::All); }},
                                   {.label = l_out, .icon = IconKind::Borders, .on_select = [controller] { controller.Spreadsheet().SetBorders(CellBorderPreset::Outer); }},
                                   {.label = l_bot, .icon = IconKind::Borders, .on_select = [controller] { controller.Spreadsheet().SetBorders(CellBorderPreset::Bottom); }},
                                   {.is_divider = true},
                                   {.label = l_none, .icon = IconKind::Close, .on_select = [controller] { controller.Spreadsheet().SetBorders(CellBorderPreset::None); }},
                               }, 156.0F);
                             }, 25.0F).With(cell_border_anchor),
            }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
            Row {
              MiniToggle("B", pal, cell_bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().ToggleActiveCellBold(); }),
              MiniToggle("I", pal, cell_italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                         [controller] { controller.Spreadsheet().ToggleActiveCellItalic(); }),
              MiniToggle("U", pal, cell_under, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                         [controller] { controller.Spreadsheet().ToggleActiveCellUnderline(); }),
              IconColorSplitBtn(
                  IconKind::FillBucket,
                  cell_fill.empty() ? Color::Rgb(220, 244, 229) : ParseHexColor(cell_fill, Color::White()),
                  pal, cell_fill_anchor,
                  [popup, cell_fill_anchor, pal, cell_fill, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, cell_fill_anchor, pal, cell_fill, clr, th, st,
                                         [controller](std::string hex) { controller.Spreadsheet().SetActiveCellFillColor(std::move(hex)); });
                  }),
              FontColorSplitBtn(
                  cell_text_col.empty() ? pal.accent : ParseHexColor(cell_text_col, pal.ink),
                  pal, cell_text_anchor,
                  [popup, cell_text_anchor, pal, cell_text_col, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, cell_text_anchor, pal, cell_text_col, clr, th, st,
                                         [controller](std::string hex) { controller.Spreadsheet().SetActiveCellTextColor(std::move(hex)); });
                  }),
              MiniIconToggle(IconKind::AlignLeft, pal, cell_align == ParagraphAlign::Left, true,
                             [controller] { controller.Spreadsheet().SetActiveCellAlign(ParagraphAlign::Left); }, 22.0F),
              MiniIconToggle(IconKind::AlignCenter, pal, cell_align == ParagraphAlign::Center, true,
                             [controller] { controller.Spreadsheet().SetActiveCellAlign(ParagraphAlign::Center); }, 22.0F),
              MiniIconToggle(IconKind::AlignRight, pal, cell_align == ParagraphAlign::Right, true,
                             [controller] { controller.Spreadsheet().SetActiveCellAlign(ParagraphAlign::Right); }, 22.0F),
              MiniToggle("T", pal, cell_valign == TableVerticalAlign::Top, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().SetActiveCellVerticalAlign(TableVerticalAlign::Top); }, 20.0F),
              MiniToggle("M", pal, cell_valign == TableVerticalAlign::Center, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().SetActiveCellVerticalAlign(TableVerticalAlign::Center); }, 20.0F),
              MiniToggle("B", pal, cell_valign == TableVerticalAlign::Bottom, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().SetActiveCellVerticalAlign(TableVerticalAlign::Bottom); }, 20.0F),
              MiniIconToggle(IconKind::WrapText, pal, cell_wrap, true,
                             [controller] { controller.Spreadsheet().ToggleActiveCellWrapText(); }, 22.0F),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_font_fill), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_merge_center), pal,
                        cell_merged, true,
                        [controller] { controller.Spreadsheet().ToggleMergeAndCenterSelection(); }),
          },
          Tr(strings::grp_alignment), pal));

      groups.Add(RibbonGroup(
          Column {
            ComboBoxTrigger(Tr(strings::menu_num_general), 124.0F, pal, num_fmt_anchor,
                            [popup, num_fmt_anchor, pal, controller,
                             l_gen = Tr(strings::menu_num_general), l_usd = Tr(strings::menu_num_usd),
                             l_cny = Tr(strings::menu_num_cny), l_pct = Tr(strings::menu_num_percent),
                             l_com = Tr(strings::menu_num_comma), l_f2 = Tr(strings::menu_num_fixed2)] {
                              ShowOfficeMenuPopup(popup, num_fmt_anchor, pal, {
                                  {.label = l_gen, .on_select = [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::General); }},
                                  {.label = l_usd, .on_select = [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Currency); }},
                                  {.label = l_cny, .on_select = [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Cny); }},
                                  {.label = l_pct, .on_select = [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Percent); }},
                                  {.label = l_com, .on_select = [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Comma); }},
                                  {.label = l_f2, .on_select = [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Fixed2); }},
                              }, 148.0F);
                            }),
            Row {
              MiniToggle("$", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Currency); }, 22.0F),
              MiniToggle("\xC2\xA5", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Cny); }, 22.0F),
              MiniToggle("%", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Percent); }, 22.0F),
              MiniToggle(",", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Comma); }, 20.0F),
              MiniToggle(".00", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().AdjustActiveCellDecimals(1); }, 26.0F),
              MiniToggle(".0", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.Spreadsheet().AdjustActiveCellDecimals(-1); }, 22.0F),
            }.With(Spacing(2.0F)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_number), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::CellStyles, pal.accent, 16.0F), Tr(strings::btn_cell_styles), pal, false, true,
                        [popup, cell_style_anchor, pal, controller,
                         l0 = Tr(strings::cell_style_normal), l1 = Tr(strings::cell_style_good),
                         l2 = Tr(strings::cell_style_bad), l3 = Tr(strings::cell_style_neutral),
                         l4 = Tr(strings::cell_style_accent), l5 = Tr(strings::cell_style_total),
                         l6 = Tr(strings::cell_style_heading)] {
                          ShowCellStylePopup(popup, cell_style_anchor, pal, {l0, l1, l2, l3, l4, l5, l6},
                                             [controller](CellStylePreset pr) { controller.Spreadsheet().ApplyStyle(pr); });
                        }, true).With(cell_style_anchor),
          },
          Tr(strings::grp_cell_styles), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 16.0F), Tr(strings::btn_ins_row), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertRowAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::ColPlus, pal.accent, 16.0F), Tr(strings::btn_ins_col), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertColumnAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_del_row), pal, false, true,
                        [controller] { controller.Spreadsheet().DeleteRowAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_del_col), pal, false, true,
                        [controller] { controller.Spreadsheet().DeleteColumnAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::Close, pal.ink_secondary, 15.0F), Tr(strings::btn_clear), pal, false, true,
                        [controller] { controller.Spreadsheet().ClearActiveCell(); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_cells), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.accent, 16.0F), Tr(strings::btn_autosum), pal, false, true,
                        [popup, autosum_anchor, pal, controller] {
                          ShowOfficeMenuPopup(popup, autosum_anchor, pal, {
                              {.label = "SUM", .icon = IconKind::AutoSum, .on_select = [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("SUM"); }},
                              {.label = "AVERAGE", .icon = IconKind::AutoSum, .on_select = [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("AVERAGE"); }},
                              {.label = "COUNT", .icon = IconKind::AutoSum, .on_select = [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("COUNT"); }},
                              {.label = "MIN", .icon = IconKind::AutoSum, .on_select = [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("MIN"); }},
                              {.label = "MAX", .icon = IconKind::AutoSum, .on_select = [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("MAX"); }},
                          }, 136.0F);
                        }, true).With(autosum_anchor),
            FlatToolBtn(OfficeIcon(IconKind::SortAsc, pal.ink, 16.0F), Tr(strings::btn_sort_az), pal, false, true,
                        [controller] { controller.Spreadsheet().SortActiveSheetByColumn(true); }),
            FlatToolBtn(OfficeIcon(IconKind::SortDesc, pal.ink, 16.0F), Tr(strings::btn_sort_za), pal, false, true,
                        [controller] { controller.Spreadsheet().SortActiveSheetByColumn(false); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_editing), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      const std::string& cur_layout = snap.p_layout;
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SlidePlus, pal.accent, 16.0F), Tr(strings::btn_new_slide), pal, false, true,
                        [controller] { AddDefaultSlide(controller); }),
            FlatToolBtn(OfficeIcon(IconKind::Duplicate, pal.ink_secondary, 15.0F), Tr(strings::btn_duplicate), pal, false, true,
                        [controller] { controller.Presentation().DuplicateActiveSlide(); }),
            FlatToolBtn(OfficeIcon(IconKind::ArrowUp, pal.ink, 15.0F), Tr(strings::btn_move_up), pal, false, true,
                        [controller] { controller.Presentation().MoveActiveSlide(-1); }),
            FlatToolBtn(OfficeIcon(IconKind::ArrowDown, pal.ink, 15.0F), Tr(strings::btn_move_down), pal, false, true,
                        [controller] { controller.Presentation().MoveActiveSlide(1); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_delete), pal, false, true,
                        [controller] { controller.Presentation().DeleteActiveSlide(); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_slides), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), Tr(strings::grp_slide_layout), pal, false, true,
                        [popup, slide_layout_anchor, pal, cur_layout, controller,
                         l0 = Tr(strings::layout_title), l1 = Tr(strings::layout_content),
                         l2 = Tr(strings::layout_two_col), l3 = Tr(strings::layout_section),
                         l4 = Tr(strings::layout_media), l5 = Tr(strings::layout_blank)] {
                          ShowSlideLayoutPopup(popup, slide_layout_anchor, pal, cur_layout, {l0, l1, l2, l3, l4, l5},
                                               [controller](SlideLayout layout) { controller.Presentation().SetLayout(layout); });
                        }, true).With(slide_layout_anchor),
          },
          Tr(strings::grp_slide_layout), pal));

      auto open_shapes_popup = [popup, shape_anchor, pal, controller,
                                s0 = Tr(strings::shape_rect), s1 = Tr(strings::shape_round_rect),
                                s2 = Tr(strings::shape_ellipse), s3 = Tr(strings::shape_arrow),
                                s4 = Tr(strings::shape_badge), s5 = Tr(strings::shape_line),
                                s6 = Tr(strings::shape_double_arrow), s7 = Tr(strings::shape_connector)] {
        ShowOfficeMenuPopup(popup, shape_anchor, pal, {
            {.label = s0, .icon = IconKind::Borders, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Rectangle); }},
            {.label = s1, .icon = IconKind::TextBox, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::RoundedRect); }},
            {.label = s2, .icon = IconKind::Palette, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Ellipse); }},
            {.label = s3, .icon = IconKind::ChevronRight, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::ArrowRight); }},
            {.label = s4, .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Badge); }},
            {.label = s5, .icon = IconKind::Borders, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Line); }},
            {.label = s6, .icon = IconKind::ChevronRight, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::DoubleArrow); }},
            {.label = s7, .icon = IconKind::Link, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Connector); }},
        }, 186.0F);
      };

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.accent, 16.0F), Tr(strings::btn_textbox), pal, false, true,
                        [controller] { controller.Presentation().AddTextBox(ActionText(strings::ppt_key_callout)); }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, pal.accent, 16.0F), Tr(strings::btn_shapes), pal, false, true,
                        open_shapes_popup, true).With(shape_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Picture, pal.accent, 16.0F), Tr(strings::btn_picture), pal, false, true,
                        open_picture_popup, true).With(picture_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Video, pal.accent, 16.0F), Tr(strings::btn_video), pal, false, true,
                        open_video_popup, true).With(video_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_table), pal, false, true,
                        [popup, table_anchor, pal, controller] {
                          popup.Show(table_anchor, [pal, controller](PopupContext ctx) {
                            return TableGridPickerBody(ctx, pal, [controller](std::size_t r, std::size_t c) {
                              controller.Presentation().AddTable(r, c);
                            });
                          }, {.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(table_anchor),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_slide_insert), pal));

      if (snap.p_has_el) {
        const std::size_t ei = snap.p_el_idx;
        groups.Add(RibbonGroup(
            Column {
              Row {
                IconColorSplitBtn(
                    IconKind::FillBucket,
                    snap.p_el_fill.empty() ? pal.accent_soft : ParseHexColor(snap.p_el_fill, pal.accent_soft),
                    pal, shape_fill_anchor,
                    [popup, shape_fill_anchor, pal, cur = snap.p_el_fill, controller, ei,
                     clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                      ShowOfficeColorPopup(popup, shape_fill_anchor, pal, cur, clr, th, st,
                                           [controller, ei](std::string hex) {
                                             controller.Presentation().StyleElement(ei, {.fill_rgb = std::move(hex)});
                                           });
                    }),
                FontColorSplitBtn(
                    snap.p_el_text_rgb.empty() ? pal.ink : ParseHexColor(snap.p_el_text_rgb, pal.ink),
                    pal, shape_stroke_anchor,
                    [popup, shape_stroke_anchor, pal, cur = snap.p_el_text_rgb, controller, ei,
                     clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                      ShowOfficeColorPopup(popup, shape_stroke_anchor, pal, cur, clr, th, st,
                                           [controller, ei](std::string hex) {
                                             controller.Presentation().StyleElement(ei, {.text_rgb = std::move(hex)});
                                           });
                    }),
                MiniToggle("B", pal, snap.p_el_bold,
                           true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                           [controller] { controller.Presentation().ToggleSelectedElementBold(); }, 22.0F),
                MiniToggle("I", pal, snap.p_el_italic,
                           true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                           [controller] { controller.Presentation().ToggleSelectedElementItalic(); }, 22.0F),
                MiniIconToggle(IconKind::BulletList, pal, snap.p_el_bullets, true,
                               [controller] { controller.Presentation().ToggleSelectedElementBullets(false); }, 22.0F),
                MiniToggle(Tr(strings::btn_shadow), pal, snap.p_el_shadow, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                           [controller, next = !snap.p_el_shadow] { controller.Presentation().SetSelectedElementAppearance({.has_shadow = next}); }, 44.0F),
                MiniToggle(Tr(strings::btn_dashed), pal, snap.p_el_dashed, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                           [controller, next = !snap.p_el_dashed] { controller.Presentation().SetSelectedElementAppearance({.dashed_stroke = next}); }, 44.0F),
                MiniToggle(Tr(strings::btn_gradient), pal, !snap.p_el_grad_end.empty(), true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                           [controller, ei, has_g = !snap.p_el_grad_end.empty(), f = snap.p_el_fill, ang = snap.p_el_grad_angle] {
                             if (!has_g) {
                               controller.Presentation().SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 90.0);
                             } else if (ang < 130.0) {
                               controller.Presentation().SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", ang + 45.0);
                             } else {
                               controller.Presentation().SetElementGradient(ei, f.empty() ? "2563EB" : f, "", 90.0);
                             }
                           }, 54.0F),
              }.With(Spacing(3.0F)),
              Row {
                MiniIconToggle(IconKind::AlignLeft, pal, snap.p_el_align == ParagraphAlign::Left, true,
                               [controller, ei] { controller.Presentation().StyleElement(ei, {.align = ParagraphAlign::Left}); }, 22.0F),
                MiniIconToggle(IconKind::AlignCenter, pal, snap.p_el_align == ParagraphAlign::Center, true,
                               [controller, ei] { controller.Presentation().StyleElement(ei, {.align = ParagraphAlign::Center}); }, 22.0F),
                MiniIconToggle(IconKind::AlignRight, pal, snap.p_el_align == ParagraphAlign::Right, true,
                               [controller, ei] { controller.Presentation().StyleElement(ei, {.align = ParagraphAlign::Right}); }, 22.0F),
                MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                           [controller, ei, cur_fs = snap.p_el_font_size] {
                             controller.Presentation().StyleElement(ei, {.font_size_pt = cur_fs + 2.0});
                           }, 24.0F),
                MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                           [controller, ei, cur_fs = snap.p_el_font_size] {
                             controller.Presentation().StyleElement(ei, {.font_size_pt = cur_fs - 2.0});
                           }, 24.0F),
              }.With(Spacing(2.0F)),
            }.With(Spacing(4.0F)),
            Tr(strings::btn_shapes), pal));

        groups.Add(RibbonGroup(
            Column {
              Row {
                MiniIconToggle(IconKind::AlignLeft, pal, false, true,
                               [controller] { controller.Presentation().AlignElements(SlideAlignment::Left); }, 24.0F),
                MiniIconToggle(IconKind::AlignCenter, pal, false, true,
                               [controller] { controller.Presentation().AlignElements(SlideAlignment::Center); }, 24.0F),
                MiniIconToggle(IconKind::AlignRight, pal, false, true,
                               [controller] { controller.Presentation().AlignElements(SlideAlignment::Right); }, 24.0F),
                MiniIconToggle(IconKind::ArrowUp, pal, false, true,
                               [controller, ei] { controller.Presentation().StepElementZ(ei, true); }, 24.0F),
                MiniIconToggle(IconKind::ArrowDown, pal, false, true,
                               [controller, ei] { controller.Presentation().StepElementZ(ei, false); }, 24.0F),
              }.With(Spacing(2.0F)),
              Row {
                MiniToggle("90\xC2\xB0", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                           [controller] { controller.Presentation().RotateSelectedElementsBy(90.0); }, 34.0F),
                MiniToggle("0\xC2\xB0", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                           [controller, ei] { controller.Presentation().RotateElement(ei, 0.0); }, 28.0F),
                MiniToggle(Tr(strings::btn_group), pal, snap.p_el_grouped, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                           [controller, grouped = snap.p_el_grouped] {
                             if (grouped) controller.Presentation().UngroupSelectedElements();
                             else controller.Presentation().GroupSelectedElements();
                           }, 44.0F),
                MiniToggle(Tr(strings::btn_connect), pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                           [controller] {
                             const auto sel = controller.Presentation().SelectedElements();
                             if (sel.size() >= 2) {
                               controller.Presentation().ConnectElements(sel[0], sel[1], 1, 3);
                             } else {
                               controller.Presentation().AddShape(SlideShapeKind::Connector);
                             }
                           }, 54.0F),
                MiniIconToggle(IconKind::Duplicate, pal, false, true,
                               [controller, ei] { controller.Presentation().DuplicateElement(ei); }, 24.0F),
                MiniIconToggle(IconKind::Trash, pal, false, true,
                               [controller] { controller.Presentation().RemoveSelectedElements(); }, 24.0F),
              }.With(Spacing(2.0F)),
            }.With(Spacing(4.0F)),
            Tr(strings::grp_arrange), pal));
      }

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Notes, pal.accent, 16.0F), Tr(strings::btn_notes), pal,
                        snap.p_show_notes, true,
                        [controller] { controller.Presentation().SetShowSpeakerNotes(!controller.Presentation().ShowSpeakerNotes()); }),
            FlatToolBtn(OfficeIcon(IconKind::Play, pal.accent, 16.0F), Tr(strings::btn_present), pal,
                        snap.p_presenting, true,
                        [controller] { controller.Presentation().SetPresenting(!controller.Presentation().IsPresenting()); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_slide_show), pal, false));
    }
  } else if (cur_tab == 1) {
    // Insert Tab
    if (fmt == DocumentFormat::Docx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::ParaPlus, pal.accent, 16.0F), Tr(strings::btn_para), pal, false, true,
                        [controller] { controller.Word().InsertParagraphAfter(controller.Word().SelectedBlockIndex()); }),
            FlatToolBtn(OfficeIcon(IconKind::PageBreak, pal.ink, 16.0F), Tr(strings::btn_page_break), pal, false, true,
                        [controller] { controller.Word().InsertPageBreak(); }),
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), Tr(strings::btn_section_break), pal, false, true,
                        [popup, sec_break_anchor, pal, controller,
                         s_np = Tr(strings::menu_sec_next_page), s_land = Tr(strings::menu_sec_landscape),
                         s_2c = Tr(strings::menu_sec_two_col), s_cont = Tr(strings::menu_sec_continuous)] {
                          ShowOfficeMenuPopup(popup, sec_break_anchor, pal, {
                              {.label = s_np, .icon = IconKind::PageBreak, .on_select = [controller] { controller.Word().InsertSectionBreak(true, false, 1); }},
                              {.label = s_land, .icon = IconKind::Orient, .on_select = [controller] { controller.Word().InsertSectionBreak(true, true, 1); }},
                              {.label = s_2c, .icon = IconKind::PageLayout, .on_select = [controller] { controller.Word().InsertSectionBreak(true, false, 2); }},
                              {.label = s_cont, .icon = IconKind::Divider, .on_select = [controller] { controller.Word().InsertSectionBreak(false, false, 1); }},
                          }, 216.0F);
                        }, true).With(sec_break_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Divider, pal.ink, 16.0F), Tr(strings::btn_hr), pal, false, true,
                        [controller] { controller.Word().InsertHorizontalRule(); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_pages), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_table), pal, false, true,
                        [popup, table_anchor, pal, controller] {
                          popup.Show(table_anchor, [pal, controller](PopupContext ctx) {
                            return TableGridPickerBody(ctx, pal, [controller](std::size_t r, std::size_t c) {
                              controller.Word().InsertTable(r, c);
                            });
                          }, {.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(table_anchor),
          },
          Tr(strings::grp_tables), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Picture, pal.accent, 16.0F), Tr(strings::btn_picture), pal, false, true,
                        open_picture_popup, true).With(picture_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Video, pal.accent, 16.0F), Tr(strings::btn_video), pal, false, true,
                        open_video_popup, true).With(video_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Chart, pal.accent, 16.0F), Tr(strings::btn_chart), pal, false, true,
                        [popup, chart_anchor, pal, controller,
                         l_bar = Tr(strings::btn_bar_chart), l_line = Tr(strings::btn_line_chart),
                         l_area = Tr(strings::btn_area_chart), l_scatter = Tr(strings::btn_scatter_chart),
                         l_pie = Tr(strings::btn_pie_chart), l_doughnut = Tr(strings::btn_doughnut_chart),
                         l_radar = Tr(strings::btn_radar_chart)] {
                          ShowOfficeMenuPopup(popup, chart_anchor, pal, {
                              {.label = l_bar, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Word().InsertChart(ChartKind::Bar, ActionText(strings::doc_quarters),
                                                              {"Q1", "Q2", "Q3", "Q4"}, {128, 156, 184, 248});
                              }},
                              {.label = l_line, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Word().InsertChart(ChartKind::Line, ActionText(strings::doc_trend),
                                    {ActionText(strings::doc_jan), ActionText(strings::doc_feb), ActionText(strings::doc_mar),
                                     ActionText(strings::doc_apr), ActionText(strings::doc_may)}, {42, 55, 63, 78, 95});
                              }},
                              {.label = l_area, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Word().InsertChart(ChartKind::Area, ActionText(strings::doc_trend),
                                    {ActionText(strings::doc_jan), ActionText(strings::doc_feb), ActionText(strings::doc_mar),
                                     ActionText(strings::doc_apr), ActionText(strings::doc_may)}, {36, 52, 68, 84, 102});
                              }},
                              {.label = l_scatter, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Word().InsertChart(ChartKind::Scatter, ActionText(strings::doc_trend),
                                                              {"1", "2", "3", "4", "5"}, {24, 48, 39, 72, 91});
                              }},
                              {.label = l_pie, .icon = IconKind::Palette, .on_select = [controller] {
                                controller.Word().InsertChart(ChartKind::Pie, ActionText(strings::doc_mix),
                                    {ActionText(strings::doc_apac), ActionText(strings::doc_emea), ActionText(strings::doc_americas)},
                                    {156, 112, 248});
                              }},
                              {.label = l_doughnut, .icon = IconKind::Palette, .on_select = [controller] {
                                controller.Word().InsertChart(ChartKind::Doughnut, ActionText(strings::doc_mix),
                                    {ActionText(strings::doc_apac), ActionText(strings::doc_emea), ActionText(strings::doc_americas)},
                                    {156, 112, 248});
                              }},
                              {.label = l_radar, .icon = IconKind::Sparkle, .on_select = [controller] {
                                controller.Word().InsertChart(ChartKind::Radar, ActionText(strings::doc_metrics),
                                    {"Speed", "Quality", "Scale", "UX", "Security"}, {88, 92, 79, 95, 90});
                              }},
                          }, 168.0F);
                        }, true).With(chart_anchor),
            FlatToolBtn(OfficeIcon(IconKind::CheckList, pal.accent, 16.0F), Tr(strings::btn_content_control), pal, false, true,
                        [popup, cc_anchor, pal, controller,
                         l_cb = Tr(strings::menu_cc_checkbox), l_dd = Tr(strings::menu_cc_dropdown),
                         l_dt = Tr(strings::menu_cc_date), l_tx = Tr(strings::menu_cc_text)] {
                          ShowOfficeMenuPopup(popup, cc_anchor, pal, {
                              {.label = l_cb, .icon = IconKind::CheckList, .on_select = [controller] {
                                controller.Word().InsertContentControl(WordContentControl{
                                    .kind = ContentControlKind::CheckBox, .tag = "approved", .alias = "Approval", .checked = false});
                              }},
                              {.label = l_dd, .icon = IconKind::ChevronDown, .on_select = [controller] {
                                controller.Word().InsertContentControl(WordContentControl{
                                    .kind = ContentControlKind::DropDownList, .tag = "status", .alias = "Status",
                                    .value = "Draft", .options = {"Draft", "In Review", "Approved"}});
                              }},
                              {.label = l_dt, .icon = IconKind::ParaPlus, .on_select = [controller] {
                                controller.Word().InsertContentControl(WordContentControl{
                                    .kind = ContentControlKind::DatePicker, .tag = "date", .alias = "Target Date",
                                    .value = "2026-12-15", .date_format = "yyyy-MM-dd"});
                              }},
                              {.label = l_tx, .icon = IconKind::TextBox, .on_select = [controller] {
                                controller.Word().InsertContentControl(WordContentControl{
                                    .kind = ContentControlKind::PlainText, .tag = "owner", .alias = "Owner",
                                    .value = "Enter owner name"});
                              }},
                          }, 196.0F);
                        }, true).With(cc_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Borders, pal.accent, 16.0F), Tr(strings::btn_word_shape), pal, false, true,
                        [popup, word_shape_anchor, pal, controller,
                         l_r = Tr(strings::menu_shape_rect), l_c = Tr(strings::menu_shape_callout),
                         l_a = Tr(strings::menu_shape_arrow)] {
                          ShowOfficeMenuPopup(popup, word_shape_anchor, pal, {
                              {.label = l_r, .icon = IconKind::Borders, .on_select = [controller] {
                                controller.Word().InsertShape("roundRect", "Key Note", 190.0, 68.0, "DBEAFE", "2563EB");
                              }},
                              {.label = l_c, .icon = IconKind::Comment, .on_select = [controller] {
                                if (auto idx = controller.Word().InsertShape("callout", "Floating Callout", 180.0, 74.0, "FEF3C7", "D97706")) {
                                  controller.Word().SetShapeWrap(*idx, ImageWrapMode::SquareRight, 12.0, 8.0);
                                }
                              }},
                              {.label = l_a, .icon = IconKind::ChevronRight, .on_select = [controller] {
                                controller.Word().InsertShape("rightArrow", "Next Step", 170.0, 56.0, "DCFCE7", "16A34A");
                              }},
                          }, 188.0F);
                        }, true).With(word_shape_anchor),
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.accent, 16.0F), Tr(strings::btn_textbox), pal, false, true,
                        [controller] { controller.Word().InsertTextBox(ActionText(strings::doc_callout)); }),
            FlatToolBtn(OfficeIcon(IconKind::NumberList, pal.accent, 16.0F), Tr(strings::btn_toc), pal, false, true,
                        [controller] { controller.Word().InsertTableOfContents(); }),
            FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_footnote), pal, false, true,
                        [popup, footnote_anchor, pal, controller] {
                          popup.Show(footnote_anchor, [controller, pal](PopupContext ctx) -> View {
                            return OfficePopoverShell(FootnotePopoverBody(controller, pal, ctx), 272.0F, pal);
                          }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }).With(footnote_anchor),
            FlatToolBtn(OfficeIcon(IconKind::FormulaFx, pal.accent, 16.0F), Tr(strings::btn_equation), pal, false, true,
                        [popup, equation_anchor, pal, controller] {
                          popup.Show(equation_anchor, [controller, pal](PopupContext ctx) -> View {
                            return OfficePopoverShell(EquationPopoverBody(controller, pal, ctx), 300.0F, pal);
                          }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }).With(equation_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, pal.accent, 16.0F), Tr(strings::btn_fields), pal, false, true,
                        [popup, fields_anchor, pal, controller,
                         l_mf = Tr(strings::menu_merge_field), l_dt = Tr(strings::menu_field_date),
                         l_tt = Tr(strings::menu_field_title), l_au = Tr(strings::menu_field_author),
                         l_wc = Tr(strings::menu_field_words), l_cap = Tr(strings::menu_caption),
                         l_xref = Tr(strings::menu_cross_ref), l_upd = Tr(strings::menu_update_fields)] {
                          ShowOfficeMenuPopup(popup, fields_anchor, pal, {
                              {.label = l_mf, .icon = IconKind::Sparkle, .on_select = [controller] {
                                controller.Word().InsertMergeField("CustomerName");
                              }},
                              {.label = l_cap, .icon = IconKind::NumberList, .on_select = [controller] {
                                controller.Word().InsertCaption("Figure", "Key Illustration");
                              }},
                              {.label = l_xref, .icon = IconKind::Link, .on_select = [controller] {
                                controller.Word().InsertCrossReference("_Ref_Figure_1");
                              }},
                              {.is_divider = true},
                              {.label = l_dt, .icon = IconKind::ParaPlus, .on_select = [controller] {
                                controller.Word().InsertDynamicField("DATE");
                              }},
                              {.label = l_tt, .icon = IconKind::ParaPlus, .on_select = [controller] {
                                controller.Word().InsertDynamicField("TITLE");
                              }},
                              {.label = l_au, .icon = IconKind::ParaPlus, .on_select = [controller] {
                                controller.Word().InsertDynamicField("AUTHOR");
                              }},
                              {.label = l_wc, .icon = IconKind::ParaPlus, .on_select = [controller] {
                                controller.Word().InsertDynamicField("NUMWORDS");
                              }},
                              {.is_divider = true},
                              {.label = l_upd, .icon = IconKind::AutoSum, .on_select = [controller] {
                                (void)controller.Word().UpdateAllFields();
                              }},
                          }, 256.0F);
                        }, true).With(fields_anchor),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_media), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Link, pal.accent, 16.0F), Tr(strings::btn_hyperlink), pal, false, true,
                        [popup, link_anchor, pal, controller] {
                          const OfficeRun run_st = controller.Word().ActiveRunStyle();
                          const std::string cur_txt = controller.Word().Selection().HasRange()
                                                          ? controller.CopySelectionText() : std::string{};
                          popup.Show(link_anchor, [controller, pal, u = run_st.hyperlink, l = cur_txt](PopupContext ctx) -> View {
                            return OfficePopoverShell(HyperlinkPopoverBody(controller, pal, ctx, u, l), 276.0F, pal);
                          }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(link_anchor),
            FlatToolBtn(OfficeIcon(IconKind::HeaderFooter, pal.ink, 16.0F), Tr(strings::btn_header_footer), pal, false, true,
                        [popup, hf_anchor, pal, controller,
                         l_eh = Tr(strings::btn_edit_header), l_ef = Tr(strings::btn_edit_footer),
                         l_hdr = Tr(strings::menu_toggle_header), l_ftr = Tr(strings::menu_toggle_footer),
                         l_pg = Tr(strings::menu_toggle_pagenum)] {
                          const OfficeDocument* cur_doc = controller.Document();
                          const std::string cur_h = (cur_doc && cur_doc->AsWord()) ? cur_doc->AsWord()->header_text : "";
                          const std::string cur_f = (cur_doc && cur_doc->AsWord()) ? cur_doc->AsWord()->footer_text : "";
                          const bool cur_p = (cur_doc && cur_doc->AsWord()) ? cur_doc->AsWord()->show_page_numbers : true;
                          ShowOfficeMenuPopup(popup, hf_anchor, pal, {
                              {.label = l_eh, .icon = IconKind::HeaderFooter, .on_select = [controller] {
                                controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Header);
                              }},
                              {.label = l_ef, .icon = IconKind::HeaderFooter, .on_select = [controller] {
                                controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Footer);
                              }},
                              {.is_divider = true},
                              {.label = l_hdr, .icon = IconKind::HeaderFooter, .checked = !cur_h.empty(), .on_select = [controller, cur_h, cur_f, cur_p] {
                                controller.Word().SetHeaderFooter(cur_h.empty() ? ActionText(strings::document_header) : "", cur_f, cur_p);
                              }},
                              {.label = l_ftr, .icon = IconKind::HeaderFooter, .checked = !cur_f.empty(), .on_select = [controller, cur_h, cur_f, cur_p] {
                                controller.Word().SetHeaderFooter(cur_h, cur_f.empty() ? ActionText(strings::document_footer) : "", cur_p);
                              }},
                              {.label = l_pg, .checked = cur_p, .on_select = [controller, cur_h, cur_f, cur_p] {
                                controller.Word().SetHeaderFooter(cur_h, cur_f, !cur_p);
                              }},
                          }, 208.0F);
                        }, true).With(hf_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_comment), pal, false, true,
                        [controller] { controller.Word().AddComment(ActionText(strings::reviewer), ActionText(strings::comment_review)); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_links_header), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SheetPlus, pal.accent, 16.0F), Tr(strings::btn_new_sheet), pal, false, true,
                        [controller] { controller.Spreadsheet().AddSheet({}); }),
            FlatToolBtn(OfficeIcon(IconKind::Duplicate, pal.ink, 15.0F), Tr(strings::btn_dup_sheet), pal, false, true,
                        [controller] { controller.Spreadsheet().DuplicateActiveSheet(); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_del_sheet), pal, false, true,
                        [controller] { controller.Spreadsheet().DeleteActiveSheet(); }),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_table), pal, false, true,
                        [controller] { controller.Spreadsheet().CreateTableFromSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_pivot_table), pal, false, true,
                        [controller] { controller.Spreadsheet().CreatePivotTableFromSelection(true); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_sheets), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Chart, pal.accent, 16.0F), Tr(strings::btn_bar_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Bar); }),
            FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(43, 87, 154), 16.0F), Tr(strings::btn_line_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Line); }),
            FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(14, 165, 233), 16.0F), Tr(strings::btn_area_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Area); }),
            FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(124, 58, 237), 16.0F), Tr(strings::btn_scatter_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Scatter); }),
            FlatToolBtn(OfficeIcon(IconKind::Palette, Color::Rgb(210, 71, 38), 16.0F), Tr(strings::btn_pie_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Pie); }),
            FlatToolBtn(OfficeIcon(IconKind::Palette, Color::Rgb(16, 185, 129), 16.0F), Tr(strings::btn_doughnut_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Doughnut); }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, Color::Rgb(99, 102, 241), 16.0F), Tr(strings::btn_radar_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Radar); }),
            FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(217, 119, 6), 16.0F), Tr(strings::btn_combo_chart), pal, false, true,
                        [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Combo); }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, pal.accent, 16.0F), Tr(strings::btn_sparkline), pal, false, true,
                        [popup, sparkline_anchor, pal, controller,
                         l_ln = Tr(strings::menu_spark_line), l_cl = Tr(strings::menu_spark_col),
                         l_wl = Tr(strings::menu_spark_winloss)] {
                          auto add_sp = [controller](SparklineKind kind) {
                            const auto sel = controller.Spreadsheet().ActiveCellSelection();
                            const std::uint32_t r0 = std::min(sel.anchor_row, sel.end_row);
                            const std::uint32_t r1 = std::max(sel.anchor_row, sel.end_row);
                            const std::uint32_t c0 = std::min(sel.anchor_col, sel.end_col);
                            const std::uint32_t c1 = std::max(sel.anchor_col, sel.end_col);
                            const std::string data_rng = CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1);
                            const std::string target = CellAddress::Format(r0, c1 + 1);
                            (void)controller.Spreadsheet().AddSparkline(kind, data_rng, target);
                          };
                          ShowOfficeMenuPopup(popup, sparkline_anchor, pal, {
                              {.label = l_ln, .icon = IconKind::Chart, .on_select = [add_sp] { add_sp(SparklineKind::Line); }},
                              {.label = l_cl, .icon = IconKind::Chart, .on_select = [add_sp] { add_sp(SparklineKind::Column); }},
                              {.label = l_wl, .icon = IconKind::Sparkle, .on_select = [add_sp] { add_sp(SparklineKind::WinLoss); }},
                          }, 188.0F);
                        }, true).With(sparkline_anchor),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_charts), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SlidePlus, pal.accent, 16.0F), Tr(strings::btn_new_slide), pal, false, true,
                        [controller] { AddDefaultSlide(controller); }),
            FlatToolBtn(OfficeIcon(IconKind::Picture, pal.accent, 16.0F), Tr(strings::btn_picture), pal, false, true,
                        open_picture_popup, true).With(picture_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Video, pal.accent, 16.0F), Tr(strings::btn_video), pal, false, true,
                        open_video_popup, true).With(video_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, Color::Rgb(79, 70, 229), 16.0F), Tr(strings::btn_audio), pal, false, true,
                        [popup, audio_anchor, pal, controller,
                         l_s = Tr(strings::menu_audio_slide), l_bg = Tr(strings::menu_audio_bg)] {
                          ShowOfficeMenuPopup(popup, audio_anchor, pal, {
                              {.label = l_s, .icon = IconKind::Video, .on_select = [controller] {
                                OfficeAudio a;
                                a.title = "Slide Narration";
                                a.duration_text = "00:45";
                                (void)controller.Presentation().AddAudio(std::move(a));
                              }},
                              {.label = l_bg, .icon = IconKind::Sparkle, .on_select = [controller] {
                                OfficeAudio a;
                                a.title = "Background Theme";
                                a.duration_text = "03:00";
                                a.auto_play = true;
                                a.play_across_slides = true;
                                a.loop = true;
                                (void)controller.Presentation().AddAudio(std::move(a));
                              }},
                          }, 256.0F);
                        }, true).With(audio_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Chart, pal.accent, 16.0F), Tr(strings::btn_chart), pal, false, true,
                        [popup, chart_anchor, pal, controller,
                         l_bar = Tr(strings::btn_bar_chart), l_line = Tr(strings::btn_line_chart),
                         l_area = Tr(strings::btn_area_chart), l_scatter = Tr(strings::btn_scatter_chart),
                         l_pie = Tr(strings::btn_pie_chart), l_combo = Tr(strings::btn_combo_chart)] {
                          ShowOfficeMenuPopup(popup, chart_anchor, pal, {
                              {.label = l_bar, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Presentation().AddChart(ChartKind::Bar, ActionText(strings::doc_growth));
                              }},
                              {.label = l_line, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Presentation().AddChart(ChartKind::Line, ActionText(strings::doc_trend));
                              }},
                              {.label = l_area, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Presentation().AddChart(ChartKind::Area, ActionText(strings::doc_trend));
                              }},
                              {.label = l_scatter, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Presentation().AddChart(ChartKind::Scatter, ActionText(strings::doc_trend));
                              }},
                              {.label = l_pie, .icon = IconKind::Palette, .on_select = [controller] {
                                controller.Presentation().AddChart(ChartKind::Pie, ActionText(strings::doc_share));
                              }},
                              {.label = l_combo, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Presentation().AddChart(ChartKind::Combo, ActionText(strings::doc_growth));
                              }},
                          }, 156.0F);
                        }, true).With(chart_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Grid, Color::Rgb(14, 165, 233), 16.0F), Tr(strings::btn_smartart), pal, false, true,
                        [popup, smartart_anchor, pal, controller,
                         l_proc = Tr(strings::smartart_process), l_list = Tr(strings::smartart_list),
                         l_cyc = Tr(strings::smartart_cycle), l_hier = Tr(strings::smartart_hierarchy),
                         l_pyr = Tr(strings::smartart_pyramid)] {
                          ShowOfficeMenuPopup(popup, smartart_anchor, pal, {
                              {.label = l_proc, .icon = IconKind::ChevronRight, .on_select = [controller] {
                                controller.Presentation().AddSmartArt(SmartArtLayout::Process);
                              }},
                              {.label = l_list, .icon = IconKind::BulletList, .on_select = [controller] {
                                controller.Presentation().AddSmartArt(SmartArtLayout::List);
                              }},
                              {.label = l_cyc, .icon = IconKind::Sparkle, .on_select = [controller] {
                                controller.Presentation().AddSmartArt(SmartArtLayout::Cycle);
                              }},
                              {.label = l_hier, .icon = IconKind::Sorter, .on_select = [controller] {
                                controller.Presentation().AddSmartArt(SmartArtLayout::Hierarchy);
                              }},
                              {.label = l_pyr, .icon = IconKind::ArrowUp, .on_select = [controller] {
                                controller.Presentation().AddSmartArt(SmartArtLayout::Pyramid);
                              }},
                          }, 156.0F);
                        }, true).With(smartart_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_table), pal, false, true,
                        [popup, table_anchor, pal, controller] {
                          popup.Show(table_anchor, [pal, controller](PopupContext ctx) {
                            return TableGridPickerBody(ctx, pal, [controller](std::size_t r, std::size_t c) {
                              controller.Presentation().AddTable(r, c);
                            });
                          }, {.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(table_anchor),
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.ink, 16.0F), Tr(strings::btn_textbox), pal, false, true,
                        [controller] { controller.Presentation().AddTextBox(ActionText(strings::ppt_annotation)); }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, pal.accent, 16.0F), Tr(strings::btn_shapes), pal, false, true,
                        [popup, shape_anchor, pal, controller,
                         s0 = Tr(strings::shape_rect), s1 = Tr(strings::shape_round_rect),
                         s2 = Tr(strings::shape_ellipse), s3 = Tr(strings::shape_arrow),
                         s4 = Tr(strings::shape_badge), s5 = Tr(strings::shape_line),
                         s6 = Tr(strings::shape_double_arrow), s7 = Tr(strings::shape_connector)] {
                          ShowOfficeMenuPopup(popup, shape_anchor, pal, {
                              {.label = s0, .icon = IconKind::Borders, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Rectangle); }},
                              {.label = s1, .icon = IconKind::TextBox, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::RoundedRect); }},
                              {.label = s2, .icon = IconKind::Palette, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Ellipse); }},
                              {.label = s3, .icon = IconKind::ChevronRight, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::ArrowRight); }},
                              {.label = s4, .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Badge); }},
                              {.label = s5, .icon = IconKind::Borders, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Line); }},
                              {.label = s6, .icon = IconKind::ChevronRight, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::DoubleArrow); }},
                              {.label = s7, .icon = IconKind::Link, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Connector); }},
                              {.is_divider = true},
                              {.label = "Triangle", .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Triangle); }},
                              {.label = "Diamond", .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Diamond); }},
                              {.label = "Pentagon", .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Pentagon); }},
                              {.label = "Hexagon", .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Hexagon); }},
                              {.label = "5-Point Star", .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Star5); }},
                              {.label = "Callout", .icon = IconKind::Comment, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::CalloutRect); }},
                              {.label = "Left / Up / Down Arrow", .icon = IconKind::ArrowUp, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::ArrowUp); }},
                              {.label = "Cloud", .icon = IconKind::Sparkle, .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::Cloud); }},
                          }, 212.0F);
                        }, true).With(shape_anchor),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_slide_insert), pal, false));
    }
  } else if (cur_tab == 2) {
    // Tab 2: Word=Layout, Excel=Formulas, PPT=Design
    if (fmt == DocumentFormat::Docx) {
      const double cur_ml = snap.w_ml;
      const double cur_pw = snap.w_pw;
      const bool cur_land = snap.w_land;
      const std::string& cur_wm = snap.w_wm;
      const std::string& cur_pc = snap.w_pc;

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Margins, pal.accent, 16.0F), Tr(strings::btn_margins), pal, false, true,
                        [popup, margin_anchor, pal, cur_ml, controller,
                         l_n = Tr(strings::menu_margin_normal), s_n = Tr(strings::menu_margin_normal_sub),
                         l_nar = Tr(strings::menu_margin_narrow), s_nar = Tr(strings::menu_margin_narrow_sub),
                         l_w = Tr(strings::menu_margin_wide), s_w = Tr(strings::menu_margin_wide_sub),
                         l_cust = Tr(strings::menu_custom_margins)] {
                          ShowOfficeMenuPopup(popup, margin_anchor, pal, {
                              {.label = l_n, .subtitle = s_n, .icon = IconKind::Margins, .checked = std::fabs(cur_ml - 90.0) < 5.0,
                               .on_select = [controller] { controller.Word().SetPageMargins(90.0, 72.0); }},
                              {.label = l_nar, .subtitle = s_nar, .icon = IconKind::Margins, .checked = cur_ml < 50.0,
                               .on_select = [controller] { controller.Word().SetPageMargins(36.0, 36.0); }},
                              {.label = l_w, .subtitle = s_w, .icon = IconKind::Margins, .checked = cur_ml > 105.0,
                               .on_select = [controller] { controller.Word().SetPageMargins(120.0, 84.0); }},
                              {.is_divider = true},
                              {.label = l_cust, .icon = IconKind::Margins, .on_select = [popup, margin_anchor, pal, controller] {
                                popup.Show(margin_anchor, [controller, pal](PopupContext ctx) -> View {
                                  return OfficePopoverShell(CustomMarginsPopoverBody(controller, pal, ctx), 268.0F, pal);
                                }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                              }},
                          }, 244.0F);
                        }, true).With(margin_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Orient, pal.accent, 16.0F), Tr(strings::btn_orientation), pal, false, true,
                        [popup, orient_anchor, pal, cur_land, controller,
                         l_p = Tr(strings::menu_portrait), l_l = Tr(strings::menu_landscape)] {
                          ShowOfficeMenuPopup(popup, orient_anchor, pal, {
                              {.label = l_p, .icon = IconKind::PageLayout, .checked = !cur_land,
                               .on_select = [controller, cur_land] { if (cur_land) controller.Word().TogglePageOrientation(); }},
                              {.label = l_l, .icon = IconKind::Orient, .checked = cur_land,
                               .on_select = [controller, cur_land] { if (!cur_land) controller.Word().TogglePageOrientation(); }},
                          }, 148.0F);
                        }, true).With(orient_anchor),
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.ink, 16.0F), Tr(strings::btn_size), pal, false, true,
                        [popup, page_size_anchor, pal, cur_pw, controller,
                         l_a4 = Tr(strings::menu_size_a4), s_a4 = Tr(strings::menu_size_a4_sub),
                         l_lt = Tr(strings::menu_size_letter), s_lt = Tr(strings::menu_size_letter_sub),
                         l_a3 = Tr(strings::menu_size_a3), s_a3 = Tr(strings::menu_size_a3_sub)] {
                          ShowOfficeMenuPopup(popup, page_size_anchor, pal, {
                              {.label = l_a4, .subtitle = s_a4, .icon = IconKind::PageLayout, .checked = std::fabs(cur_pw - 595.3) < 6.0,
                               .on_select = [controller] { controller.Word().SetPageSize(595.3, 841.9); }},
                              {.label = l_lt, .subtitle = s_lt, .icon = IconKind::PageLayout, .checked = std::fabs(cur_pw - 612.0) < 6.0,
                               .on_select = [controller] { controller.Word().SetPageSize(612.0, 792.0); }},
                              {.label = l_a3, .subtitle = s_a3, .icon = IconKind::PageLayout, .checked = cur_pw > 800.0,
                               .on_select = [controller] { controller.Word().SetPageSize(841.9, 1190.6); }},
                          }, 200.0F);
                        }, true).With(page_size_anchor),
            [&]() -> View {
              const std::uint32_t cur_cols = snap.w_cols;
              const bool cur_sep = snap.w_col_sep;
              const double cur_sp = snap.w_col_sp;
              const bool is_left_preset = snap.w_col_left;
              const bool is_right_preset = snap.w_col_right;
              const double printable_w = snap.w_printable_w;
              return FlatToolBtn(
                  OfficeIcon(IconKind::Grid, cur_cols > 1 ? pal.accent : pal.ink, 16.0F), Tr(strings::btn_columns),
                  pal, cur_cols > 1, true,
                  [popup, columns_anchor, pal, controller, cur_cols, cur_sep, cur_sp, is_left_preset,
                   is_right_preset, printable_w,
                   l_one = Tr(strings::col_one), l_two = Tr(strings::col_two), l_three = Tr(strings::col_three),
                   l_left = Tr(strings::col_left), l_right = Tr(strings::col_right),
                   l_sep = Tr(strings::col_separator_line), l_cb = Tr(strings::btn_column_break)] {
                    const double avail = std::max(160.0, printable_w - cur_sp);
                    ShowOfficeMenuPopup(popup, columns_anchor, pal, {
                        {.label = l_one, .icon = IconKind::PageLayout, .checked = cur_cols <= 1,
                         .on_select = [controller] { controller.Word().SetColumnLayout(1, 18.0, false, {}); }},
                        {.label = l_two, .icon = IconKind::Grid,
                         .checked = cur_cols == 2 && !is_left_preset && !is_right_preset,
                         .on_select = [controller, cur_sp, cur_sep] {
                           controller.Word().SetColumnLayout(2, cur_sp, cur_sep, {});
                         }},
                        {.label = l_three, .icon = IconKind::Grid, .checked = cur_cols == 3,
                         .on_select = [controller, cur_sp, cur_sep] {
                           controller.Word().SetColumnLayout(3, cur_sp, cur_sep, {});
                         }},
                        {.label = l_left, .icon = IconKind::Grid, .checked = is_left_preset,
                         .on_select = [controller, cur_sp, cur_sep, avail] {
                           controller.Word().SetColumnLayout(2, cur_sp, cur_sep, {avail * 0.33, avail * 0.67});
                         }},
                        {.label = l_right, .icon = IconKind::Grid, .checked = is_right_preset,
                         .on_select = [controller, cur_sp, cur_sep, avail] {
                           controller.Word().SetColumnLayout(2, cur_sp, cur_sep, {avail * 0.67, avail * 0.33});
                         }},
                        {.is_divider = true},
                        {.label = l_sep, .checked = cur_sep,
                         .on_select = [controller, cur_cols, cur_sp, cur_sep, is_left_preset, is_right_preset, avail] {
                           const std::uint32_t target_cols = (cur_cols <= 1 && !cur_sep) ? 2 : cur_cols;
                           std::vector<double> ws;
                           if (is_left_preset) ws = {avail * 0.33, avail * 0.67};
                           else if (is_right_preset) ws = {avail * 0.67, avail * 0.33};
                           controller.Word().SetColumnLayout(target_cols, cur_sp, !cur_sep, std::move(ws));
                         }},
                        {.label = l_cb, .icon = IconKind::PageBreak,
                         .on_select = [controller] { controller.Word().InsertColumnBreak(); }},
                    }, 206.0F);
                  }, true).With(columns_anchor);
            }(),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_page_setup), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Watermark, pal.accent, 16.0F), Tr(strings::btn_watermark), pal,
                        !cur_wm.empty(), true,
                        [popup, watermark_anchor, pal, cur_wm, controller,
                         l_none = Tr(strings::menu_no_watermark), l_conf = Tr(strings::menu_wm_confidential),
                         l_draft = Tr(strings::menu_wm_draft), l_samp = Tr(strings::menu_wm_sample),
                         l_cust = Tr(strings::menu_custom_watermark)] {
                          ShowOfficeMenuPopup(popup, watermark_anchor, pal, {
                              {.label = l_none, .checked = cur_wm.empty(), .on_select = [controller] { controller.Word().SetWatermark(""); }},
                              {.is_divider = true},
                              {.label = l_conf, .icon = IconKind::Watermark, .checked = cur_wm == l_conf,
                               .on_select = [controller, l_conf] { controller.Word().SetWatermark(l_conf); }},
                              {.label = l_draft, .icon = IconKind::Watermark, .checked = cur_wm == l_draft,
                               .on_select = [controller, l_draft] { controller.Word().SetWatermark(l_draft); }},
                              {.label = l_samp, .icon = IconKind::Watermark, .checked = cur_wm == l_samp,
                               .on_select = [controller, l_samp] { controller.Word().SetWatermark(l_samp); }},
                              {.is_divider = true},
                              {.label = l_cust, .icon = IconKind::TrackEdit, .on_select = [popup, watermark_anchor, pal, controller] {
                                popup.Show(watermark_anchor, [controller, pal](PopupContext ctx) -> View {
                                  return OfficePopoverShell(CustomWatermarkPopoverBody(controller, pal, ctx), 274.0F, pal);
                                }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                              }},
                          }, 186.0F);
                        }, true).With(watermark_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Palette, pal.accent, 16.0F), Tr(strings::btn_page_color), pal,
                        !cur_pc.empty(), true,
                        [popup, page_color_anchor, pal, cur_pc, controller,
                         clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                          ShowOfficeColorPopup(popup, page_color_anchor, pal, cur_pc, clr, th, st,
                                               [controller](std::string hex) { controller.Word().SetPageColor(std::move(hex)); });
                        }, true).With(page_color_anchor),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_page_bg), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.accent, 16.0F), "SUM", pal, false, true,
                        [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("SUM"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "AVERAGE", pal, false, true,
                        [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("AVERAGE"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "COUNT", pal, false, true,
                        [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("COUNT"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "MIN", pal, false, true,
                        [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("MIN"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "MAX", pal, false, true,
                        [controller] { controller.Spreadsheet().InsertFunctionAtActiveCell("MAX"); }),
            FlatToolBtn(OfficeIcon(IconKind::FormulaFx, pal.accent, 15.0F), "IF", pal, false, true,
                        [controller] { controller.Spreadsheet().CommitFormulaBar(
                            "=IF(A1>0,\"" + ActionText(strings::doc_yes) + "\",\"" + ActionText(strings::doc_no) + "\")"); }),
            FlatToolBtn(OfficeIcon(IconKind::FormulaFx, pal.ink, 15.0F), "SUMIF", pal, false, true,
                        [controller] { controller.Spreadsheet().CommitFormulaBar("=SUMIF(A2:A10,\">0\",B2:B10)"); }),
            FlatToolBtn(OfficeIcon(IconKind::FormulaFx, pal.ink, 15.0F), "VLOOKUP", pal, false, true,
                        [controller] { controller.Spreadsheet().CommitFormulaBar("=VLOOKUP(A2,A2:C10,2,FALSE)"); }),
            FlatToolBtn(OfficeIcon(IconKind::FormulaFx, pal.ink, 15.0F), "CONCAT", pal, false, true,
                        [controller] { controller.Spreadsheet().CommitFormulaBar("=CONCAT(A1,\" \",B1)"); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_function_lib), pal));
      const bool tracing_active = snap.x_tracing_active;
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::FormulaFx, pal.accent, 16.0F), Tr(strings::btn_show_formulas), pal,
                        snap.x_show_formulas, true,
                        [controller] { controller.Spreadsheet().SetShowFormulas(!controller.Spreadsheet().ShowFormulas()); }),
            FlatToolBtn(OfficeIcon(IconKind::Search, tracing_active ? pal.accent : pal.ink, 15.0F),
                        Tr(strings::btn_trace_formula), pal, tracing_active, true,
                        [controller, tracing_active] {
                          if (tracing_active) {
                            controller.Spreadsheet().ClearFormulaTrace();
                          } else {
                            const auto sel = controller.Spreadsheet().ActiveCellSelection();
                            controller.Spreadsheet().SetFormulaTraceCell(sel.anchor_row, sel.anchor_col);
                          }
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Close, pal.ink, 15.0F), Tr(strings::btn_clear_arrows), pal, false,
                        snap.x_has_trace,
                        [controller] { controller.Spreadsheet().ClearFormulaTrace(); }),
            FlatToolBtn(OfficeIcon(IconKind::Link, pal.accent, 15.0F), Tr(strings::btn_define_name), pal, false, true,
                        [controller] {
                          const auto active_sel_cell = controller.Spreadsheet().ActiveCellSelection();
                          const std::uint32_t r0 = std::min(active_sel_cell.anchor_row, active_sel_cell.end_row);
                          const std::uint32_t r1 = std::max(active_sel_cell.anchor_row, active_sel_cell.end_row);
                          const std::uint32_t c0 = std::min(active_sel_cell.anchor_col, active_sel_cell.end_col);
                          const std::uint32_t c1 = std::max(active_sel_cell.anchor_col, active_sel_cell.end_col);
                          const std::string ref = (r0 == r1 && c0 == c1)
                                                      ? CellAddress::Format(r0, c0)
                                                      : (CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1));
                          std::size_t n = 1;
                          if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
                            n = d->AsWorkbook()->defined_names.size() + 1;
                          }
                          (void)controller.Spreadsheet().DefineNamedRange("Range_" + std::to_string(n), ref);
                        }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_formula_audit), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      const auto cur_theme = snap.p_theme;
      const std::string& cur_sbg = snap.p_slide_bg;
      Views theme_cards;
      for (auto tid : {SlideTheme::WpsCoral, SlideTheme::OfficeBlue, SlideTheme::Emerald, SlideTheme::Midnight, SlideTheme::Royal, SlideTheme::Minimal}) {
        const SlideVisualTheme t = ResolveSlideTheme(tid);
        const bool sel = (cur_theme == t.id);
        theme_cards.Add(
            Column {
              Column {
                Column {}.With(Frame{.height = 5.0F}, Background(t.stripe)),
                Text("Aa").Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Bold), t.title_ink})
                    .With(Padding(EdgeInsets::Symmetric(6.0F, 3.0F))),
              }.With(
                  Frame{.width = 66.0F, .height = 36.0F},
                  Background(t.slide_bg),
                  Border(sel ? pal.accent : pal.border_strong, sel ? 2.0F : 1.0F),
                  CornerRadius(4.0F),
                  CrossAlign(CrossAxisAlignment::Stretch)),
              Text(Tr(t.name))
                  .Style(TextStyle{Font::System(9.5F), sel ? pal.accent_ink : pal.ink_secondary}),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
                .OnClick([controller, id = t.id] { controller.Presentation().SetTheme(id); }));
      }
      groups.Add(RibbonGroup(Row { std::move(theme_cards) }.With(Spacing(6.0F)), Tr(strings::grp_themes), pal));

      const bool is_wide = snap.p_is_wide;
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Orient, pal.accent, 16.0F), Tr(strings::btn_widescreen), pal, is_wide, true,
                        [controller] { controller.Presentation().SetAspectRatio(true); }),
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.ink, 16.0F), Tr(strings::btn_standard), pal, !is_wide, true,
                        [controller] { controller.Presentation().SetAspectRatio(false); }),
            FlatToolBtn(OfficeIcon(IconKind::Palette, pal.accent, 16.0F), Tr(strings::btn_slide_bg), pal, !cur_sbg.empty(), true,
                        [popup, slide_bg_anchor, pal, cur_sbg, controller,
                         clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                          ShowOfficeColorPopup(popup, slide_bg_anchor, pal, cur_sbg, clr, th, st,
                                               [controller](std::string hex) { controller.Presentation().SetActiveSlideBackground(std::move(hex)); });
                        }, true).With(slide_bg_anchor),
            FlatToolBtn(OfficeIcon(IconKind::HeaderFooter, pal.accent, 16.0F), Tr(strings::btn_slide_master), pal, false, true,
                        [popup, hf_anchor, pal, controller] {
                          popup.Show(hf_anchor, [controller, pal](PopupContext ctx) -> View {
                            return OfficePopoverShell(SlideMasterPopoverBody(controller, pal, ctx), 310.0F, pal);
                          }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }).With(hf_anchor),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_slide_setup), pal, false));
    }
  } else if (fmt == DocumentFormat::Docx && cur_tab == 3) {
    // Word References Tab: TOC (Insert / Update / Configure), Footnotes, Breaks
    const std::optional<std::size_t> toc_block = snap.w_toc_block;
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::NumberList, pal.accent, 16.0F), Tr(strings::btn_toc), pal, false, true,
                      [controller] { controller.Word().InsertTableOfContents(); }),
          FlatToolBtn(OfficeIcon(IconKind::Check, pal.accent, 16.0F), Tr(strings::btn_update_toc), pal, false,
                      toc_block.has_value(), [controller] { controller.Word().UpdateTableOfContents(); }),
          FlatToolBtn(OfficeIcon(IconKind::TrackEdit, pal.ink, 16.0F), Tr(strings::ctx_edit_toc), pal, false,
                      toc_block.has_value(),
                      [popup, link_anchor, pal, controller, toc_block] {
                        if (!toc_block.has_value()) return;
                        popup.Show(link_anchor, [controller, pal, bi = *toc_block](PopupContext ctx) -> View {
                          return OfficePopoverShell(TocSettingsPopoverBody(controller, pal, ctx, bi), 282.0F, pal);
                        }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                      }).With(link_anchor),
        }.With(Spacing(3.0F)),
        Tr(strings::grp_toc), pal));
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_footnote), pal, false, true,
                      [popup, hf_anchor, pal, controller] {
                        popup.Show(hf_anchor, [controller, pal](PopupContext ctx) -> View {
                          return OfficePopoverShell(FootnotePopoverBody(controller, pal, ctx, false), 272.0F, pal);
                        }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                      }).With(hf_anchor),
          FlatToolBtn(OfficeIcon(IconKind::Notes, Color::Rgb(109, 40, 217), 16.0F), Tr(strings::btn_endnote), pal, false, true,
                      [popup, endnote_anchor, pal, controller] {
                        popup.Show(endnote_anchor, [controller, pal](PopupContext ctx) -> View {
                          return OfficePopoverShell(FootnotePopoverBody(controller, pal, ctx, true), 272.0F, pal);
                        }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                      }).With(endnote_anchor),
          FlatToolBtn(OfficeIcon(IconKind::HeaderFooter, pal.ink, 16.0F), Tr(strings::btn_edit_header), pal, false, true,
                      [controller] { controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Header); }),
        }.With(Spacing(3.0F)),
        Tr(strings::grp_footnotes), pal, false));
  } else if ((fmt == DocumentFormat::Docx && cur_tab == 4) ||
             (fmt != DocumentFormat::Docx && cur_tab == 3)) {
    // Word=Review (tab 4), Excel=Data (tab 3), PPT=Transitions (tab 3)
    if (fmt == DocumentFormat::Docx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::TrackEdit, pal.accent, 16.0F), Tr(strings::btn_track_changes), pal,
                        snap.w_track_rec, true,
                        [controller] { controller.Word().SetTrackChangesRecording(!controller.Word().TrackChangesRecording()); }),
            FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_show_markup), pal,
                        snap.w_show_tracked, true,
                        [controller] { controller.Word().SetShowTrackedChanges(!controller.Word().ShowTrackedChanges()); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_tracking), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Check, Color::Rgb(33, 115, 70), 16.0F), Tr(strings::btn_accept_all), pal,
                        false, true, [controller] { controller.Word().AcceptAllTrackedChanges(); }),
            FlatToolBtn(OfficeIcon(IconKind::Close, pal.danger, 16.0F), Tr(strings::btn_reject_all), pal,
                        false, true, [controller] { controller.Word().RejectAllTrackedChanges(); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_changes), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_comment), pal,
                        false, true, [controller] { controller.Word().AddComment(ActionText(strings::reviewer), ActionText(strings::comment_approved)); }),
          },
          Tr(strings::grp_comments), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SortAsc, pal.accent, 16.0F), Tr(strings::btn_sort_az), pal, false, true,
                        [controller] { controller.Spreadsheet().SortActiveSheetByColumn(true); }),
            FlatToolBtn(OfficeIcon(IconKind::SortDesc, pal.accent, 16.0F), Tr(strings::btn_sort_za), pal, false, true,
                        [controller] { controller.Spreadsheet().SortActiveSheetByColumn(false); }),
            FlatToolBtn(OfficeIcon(IconKind::SortAsc, pal.ink, 16.0F), Tr(strings::ctx_multi_sort), pal, false, true,
                        [popup, multi_sort_anchor, pal, controller] {
                          popup.Show(multi_sort_anchor, [controller, pal](PopupContext ctx) -> View {
                            return OfficePopoverShell(MultiSortPopoverBody(controller, pal, ctx), 292.0F, pal);
                          }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(multi_sort_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 16.0F), Tr(strings::btn_autofilter), pal,
                        snap.x_autofilter, true,
                        [controller] { controller.Spreadsheet().ToggleAutoFilter(); }),
            FlatToolBtn(OfficeIcon(IconKind::CheckList, pal.accent, 16.0F), Tr(strings::btn_filter_values), pal,
                        false, true,
                        [popup, filter_val_anchor, pal, controller] {
                          const std::uint32_t c = std::max<std::uint32_t>(1, controller.Spreadsheet().ActiveCellSelection().anchor_col);
                          popup.Show(filter_val_anchor, [controller, pal, c](PopupContext ctx) -> View {
                            return OfficePopoverShell(ColumnFilterPopoverBody(controller, pal, ctx, c), 248.0F, pal);
                          }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(filter_val_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Palette, pal.accent, 16.0F), Tr(strings::btn_cond_fmt), pal, false, true,
                        [popup, cf_anchor, pal, controller,
                         l_bar = Tr(strings::menu_cf_databars), l_gt = Tr(strings::menu_cf_gt_avg),
                         l_lt = Tr(strings::menu_cf_lt_zero), l_scale = Tr(strings::menu_cf_scale),
                         l_dups = Tr(strings::menu_cf_dups), l_top = Tr(strings::menu_cf_top),
                         l_bot = Tr(strings::menu_cf_bottom), l_avg = Tr(strings::menu_cf_above_avg),
                         l_txt = Tr(strings::menu_cf_text), l_clr = Tr(strings::menu_cf_clear)] {
                          auto add_sel_rule = [controller](ConditionalRule r) {
                            const auto sel = controller.Spreadsheet().ActiveCellSelection();
                            r.start_row = std::min(sel.anchor_row, sel.end_row);
                            r.end_row = std::max(sel.anchor_row, sel.end_row);
                            r.start_col = std::min(sel.anchor_col, sel.end_col);
                            r.end_col = std::max(sel.anchor_col, sel.end_col);
                            controller.Spreadsheet().AddConditionalRule(std::move(r));
                          };
                          ShowOfficeMenuPopup(popup, cf_anchor, pal, {
                              {.label = l_bar, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::DataBar, 0.0, "63C384");
                              }},
                              {.label = l_gt, .icon = IconKind::Sparkle, .on_select = [controller] {
                                const auto met = controller.Spreadsheet().ActiveSelectionMetrics();
                                controller.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::GreaterThan, met.average, "C6EFCE", "006100");
                              }},
                              {.label = l_lt, .icon = IconKind::Sparkle, .on_select = [controller] {
                                controller.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::LessThan, 0.0, "FFC7CE", "9C0006");
                              }},
                              {.label = l_scale, .icon = IconKind::Palette, .on_select = [controller] {
                                controller.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::ColorScale, 0.0, "");
                              }},
                              {.label = l_dups, .icon = IconKind::Sparkle, .on_select = [controller] {
                                controller.Spreadsheet().AddConditionalFormatRule(ConditionalRuleKind::DuplicateValues, 0.0, "FFDDE0", "9C0006");
                              }},
                              {.is_divider = true},
                              {.label = l_top, .icon = IconKind::Sparkle, .on_select = [add_sel_rule] {
                                add_sel_rule(ConditionalRule{.kind = ConditionalRuleKind::TopN, .threshold = 3.0,
                                                             .fill_rgb = "DCFCE7", .text_rgb = "166534", .bold = true});
                              }},
                              {.label = l_bot, .icon = IconKind::Sparkle, .on_select = [add_sel_rule] {
                                add_sel_rule(ConditionalRule{.kind = ConditionalRuleKind::BottomN, .threshold = 3.0,
                                                             .fill_rgb = "FEE2E2", .text_rgb = "991B1B"});
                              }},
                              {.label = l_avg, .icon = IconKind::Sparkle, .on_select = [add_sel_rule] {
                                add_sel_rule(ConditionalRule{.kind = ConditionalRuleKind::AboveAverage,
                                                             .fill_rgb = "DBEAFE", .text_rgb = "1E40AF"});
                              }},
                              {.label = l_txt, .icon = IconKind::Search, .on_select = [add_sel_rule] {
                                add_sel_rule(ConditionalRule{.kind = ConditionalRuleKind::TextContains,
                                                             .fill_rgb = "FEF3C7", .text_rgb = "92400E", .text_match = "Priority"});
                              }},
                              {.is_divider = true},
                              {.label = l_clr, .icon = IconKind::Close, .on_select = [controller] {
                                controller.Spreadsheet().ClearConditionalFormatRules();
                              }},
                          }, 228.0F);
                        }, true).With(cf_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Dedup, pal.ink, 16.0F), Tr(strings::btn_dedup), pal, false, true,
                        [controller] { controller.Spreadsheet().RemoveDuplicateRows(); }),
            FlatToolBtn(OfficeIcon(IconKind::ColPlus, pal.ink, 16.0F), Tr(strings::btn_text_to_cols), pal, false, true,
                        [controller] { controller.Spreadsheet().SplitSelectionTextToColumns(","); }),
            FlatToolBtn(OfficeIcon(IconKind::CheckList, pal.accent, 16.0F), Tr(strings::btn_validation), pal, false, true,
                        [controller] {
                          controller.Spreadsheet().SetSelectionDataValidation({
                              ActionText(strings::validation_planned), ActionText(strings::validation_progress),
                              ActionText(strings::validation_done), ActionText(strings::validation_blocked)});
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Freeze, pal.accent, 16.0F), Tr(strings::btn_freeze), pal,
                        snap.x_top_frozen, true,
                        [popup, freeze_anchor, pal, controller, l_frz = Tr(strings::btn_freeze)] {
                          ShowOfficeMenuPopup(popup, freeze_anchor, pal, {
                              {.label = l_frz + " (Row 1)", .icon = IconKind::Freeze, .on_select = [controller] {
                                controller.Spreadsheet().ToggleFreezeTopRow();
                              }},
                              {.label = "Freeze at Active Cell", .icon = IconKind::Freeze, .on_select = [controller] {
                                controller.Spreadsheet().FreezeAtActiveCell();
                              }},
                              {.label = "Unfreeze Panes", .icon = IconKind::Close, .on_select = [controller] {
                                controller.Spreadsheet().UnfreezePanes();
                              }},
                          }, 188.0F);
                        }, true).With(freeze_anchor),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_sort_data), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 16.0F), Tr(strings::btn_group), pal, false, true,
                        [popup, outline_grp_anchor, pal, controller,
                         l_gr = Tr(strings::menu_group_rows), l_gc = Tr(strings::menu_group_cols)] {
                          const auto sel = controller.Spreadsheet().ActiveCellSelection();
                          const std::uint32_t r1 = std::min(sel.anchor_row, sel.end_row);
                          const std::uint32_t r2 = std::max(sel.anchor_row, sel.end_row);
                          const std::uint32_t c1 = std::min(sel.anchor_col, sel.end_col);
                          const std::uint32_t c2 = std::max(sel.anchor_col, sel.end_col);
                          ShowOfficeMenuPopup(popup, outline_grp_anchor, pal, {
                              {.label = l_gr, .icon = IconKind::RowPlus, .on_select = [controller, r1, r2] {
                                controller.Spreadsheet().GroupRows(r1, r2);
                              }},
                              {.label = l_gc, .icon = IconKind::ColPlus, .on_select = [controller, c1, c2] {
                                controller.Spreadsheet().GroupColumns(c1, c2);
                              }},
                          }, 200.0F);
                        }, true).With(outline_grp_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Close, pal.ink, 16.0F), Tr(strings::btn_ungroup), pal, false, true,
                        [popup, outline_ungrp_anchor, pal, controller,
                         l_ur = Tr(strings::menu_ungroup_rows), l_uc = Tr(strings::menu_ungroup_cols),
                         l_tr = Tr(strings::menu_toggle_rows), l_tc = Tr(strings::menu_toggle_cols)] {
                          const auto sel = controller.Spreadsheet().ActiveCellSelection();
                          const std::uint32_t r1 = std::min(sel.anchor_row, sel.end_row);
                          const std::uint32_t r2 = std::max(sel.anchor_row, sel.end_row);
                          const std::uint32_t c1 = std::min(sel.anchor_col, sel.end_col);
                          const std::uint32_t c2 = std::max(sel.anchor_col, sel.end_col);
                          ShowOfficeMenuPopup(popup, outline_ungrp_anchor, pal, {
                              {.label = l_tr, .icon = IconKind::ChevronDown, .on_select = [controller, r1, r2] {
                                controller.Spreadsheet().ToggleRowGroupCollapsed(r1, r2);
                              }},
                              {.label = l_tc, .icon = IconKind::ChevronRight, .on_select = [controller, c1, c2] {
                                controller.Spreadsheet().ToggleColGroupCollapsed(c1, c2);
                              }},
                              {.is_divider = true},
                              {.label = l_ur, .icon = IconKind::Close, .on_select = [controller, r1, r2] {
                                controller.Spreadsheet().UngroupRows(r1, r2);
                              }},
                              {.label = l_uc, .icon = IconKind::Close, .on_select = [controller, c1, c2] {
                                controller.Spreadsheet().UngroupColumns(c1, c2);
                              }},
                          }, 212.0F);
                        }, true).With(outline_ungrp_anchor),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_outline), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      const auto cur_tr = snap.p_transition;
      Views tr_btns;
      for (const auto id : {SlideTransitionEffect::None, SlideTransitionEffect::Fade, SlideTransitionEffect::Push,
                            SlideTransitionEffect::Wipe, SlideTransitionEffect::Zoom, SlideTransitionEffect::Morph}) {
        tr_btns.Add(FlatToolBtn(OfficeIcon(IconKind::Sparkle, cur_tr == id ? pal.accent : pal.ink_secondary, 16.0F),
                                Tr(SlideTransitionLabel(id)), pal, cur_tr == id, true,
                                [controller, id] { controller.Presentation().SetTransition(id); }));
      }
      groups.Add(RibbonGroup(Row { std::move(tr_btns) }.With(Spacing(4.0F)), Tr(strings::grp_transition), pal));

      const EntranceAnimation cur_anim = snap.p_el_anim;
      const bool has_el = snap.p_has_el;
      const bool preview_on = snap.p_preview_on;
      const bool has_anims = snap.p_has_anims;
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Play, preview_on ? pal.danger : pal.accent, 15.0F),
                        preview_on ? Tr(strings::btn_anim_stop) : Tr(strings::btn_anim_preview), pal, preview_on, has_anims,
                        [controller, preview_on] {
                          if (preview_on) controller.Presentation().StopAnimationPreview();
                          else controller.Presentation().StartAnimationPreview();
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, cur_anim == EntranceAnimation::None ? pal.accent : pal.ink_secondary, 15.0F),
                        Tr(strings::anim_none), pal, has_el && cur_anim == EntranceAnimation::None, has_el,
                        [controller] { controller.Presentation().SetSelectedElementAnimation(EntranceAnimation::None); }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, cur_anim == EntranceAnimation::Appear ? pal.accent : pal.ink_secondary, 15.0F),
                        Tr(strings::anim_appear), pal, has_el && cur_anim == EntranceAnimation::Appear, has_el,
                        [controller] { controller.Presentation().SetSelectedElementAnimation(EntranceAnimation::Appear); }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, cur_anim == EntranceAnimation::Fade ? pal.accent : pal.ink_secondary, 15.0F),
                        Tr(strings::anim_fade), pal, has_el && cur_anim == EntranceAnimation::Fade, has_el,
                        [controller] { controller.Presentation().SetSelectedElementAnimation(EntranceAnimation::Fade); }),
            FlatToolBtn(OfficeIcon(IconKind::ArrowUp, cur_anim == EntranceAnimation::FlyIn ? pal.accent : pal.ink_secondary, 15.0F),
                        Tr(strings::anim_fly_in), pal, has_el && cur_anim == EntranceAnimation::FlyIn, has_el,
                        [controller] { controller.Presentation().SetSelectedElementAnimation(EntranceAnimation::FlyIn); }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, cur_anim == EntranceAnimation::Pulse ? pal.accent : pal.ink_secondary, 15.0F),
                        "Pulse", pal, has_el && cur_anim == EntranceAnimation::Pulse, has_el,
                        [controller] { controller.Presentation().SetSelectedElementAnimation(EntranceAnimation::Pulse); }),
            FlatToolBtn(OfficeIcon(IconKind::Close, cur_anim == EntranceAnimation::FadeOut ? pal.danger : pal.ink_secondary, 15.0F),
                        "Fade Out", pal, has_el && cur_anim == EntranceAnimation::FadeOut, has_el,
                        [controller] { controller.Presentation().SetSelectedElementAnimation(EntranceAnimation::FadeOut); }),
            FlatToolBtn(OfficeIcon(IconKind::ChevronRight, cur_anim == EntranceAnimation::MotionPath ? pal.accent : pal.ink_secondary, 15.0F),
                        "Motion Path", pal, has_el && cur_anim == EntranceAnimation::MotionPath, has_el,
                        [controller] { controller.Presentation().SetSelectedElementAnimation(EntranceAnimation::MotionPath); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_animations), pal, false));
    }
  } else if (fmt == DocumentFormat::Pptx && cur_tab == 4) {
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Play, pal.accent, 17.0F), Tr(strings::btn_from_start), pal,
                      snap.p_presenting, true,
                      [controller] {
                        controller.Presentation().SetActiveSlide(0);
                        controller.Presentation().SetPresenting(true);
                      }),
          FlatToolBtn(OfficeIcon(IconKind::Play, pal.ink, 17.0F), Tr(strings::btn_from_current), pal,
                      snap.p_presenting, true,
                      [controller] { controller.Presentation().SetPresenting(true); }),
          FlatToolBtn(OfficeIcon(IconKind::Notes, pal.accent, 16.0F), Tr(strings::btn_presenter_view), pal,
                      snap.p_presenter_view, true,
                      [controller] {
                        controller.Presentation().SetPresenterViewMode(true);
                        controller.Presentation().SetPresenting(true);
                      }),
        }.With(Spacing(6.0F)),
        Tr(strings::grp_slide_show), pal, false));
  } else {
    // View Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::ZoomMinus, pal.ink, 16.0F), Tr(strings::btn_zoom_out), pal, false, true,
                      [controller] { controller.ZoomOut(); }),
          FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), "100%", pal,
                      snap.zoom_is_100, true,
                      [controller] { controller.ResetZoom(); }),
          FlatToolBtn(OfficeIcon(IconKind::ZoomPlus, pal.ink, 16.0F), Tr(strings::btn_zoom_in), pal, false, true,
                      [controller] { controller.ZoomIn(); }),
        }.With(Spacing(3.0F)),
        Tr(strings::grp_zoom), pal));
    if (fmt == DocumentFormat::Docx) {
      const bool is_page = snap.w_is_page;
      const WordPageViewMode pvm = snap.w_pvm;
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), Tr(strings::btn_page_view), pal,
                        is_page && pvm == WordPageViewMode::SinglePage, true,
                        [controller] {
                          controller.Word().SetLayoutMode(WordLayoutMode::PageLayout);
                          controller.Word().SetPageView(WordPageViewMode::SinglePage);
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Orient, pal.accent, 16.0F), Tr(strings::btn_fit_width), pal,
                        is_page && pvm == WordPageViewMode::FitWidth, true,
                        [controller] {
                          controller.Word().SetLayoutMode(WordLayoutMode::PageLayout);
                          controller.Word().SetPageView(WordPageViewMode::FitWidth);
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Sorter, pal.accent, 16.0F), Tr(strings::btn_dual_page), pal,
                        is_page && pvm == WordPageViewMode::DualPage, true,
                        [controller] {
                          controller.Word().SetLayoutMode(WordLayoutMode::PageLayout);
                          controller.Word().SetPageView(WordPageViewMode::DualPage);
                        }),
            FlatToolBtn(OfficeIcon(IconKind::WebLayout, pal.accent, 16.0F), Tr(strings::btn_web_view), pal, !is_page, true,
                        [controller] { controller.Word().SetLayoutMode(WordLayoutMode::WebFlow); }),
            FlatToolBtn(OfficeIcon(IconKind::Ruler, pal.accent, 16.0F), Tr(strings::btn_ruler), pal, snap.w_show_ruler, true,
                        [controller] { controller.Word().SetShowRuler(!controller.Word().ShowRuler()); }),
            FlatToolBtn(OfficeIcon(IconKind::LineSpacing, pal.accent, 16.0F), Tr(strings::btn_fmt_marks), pal,
                        snap.w_show_fmt_marks, true,
                        [controller] { controller.Word().SetShowFormattingMarks(!controller.Word().ShowFormattingMarks()); }),
            FlatToolBtn(OfficeIcon(IconKind::Sorter, pal.accent, 16.0F), "Split", pal,
                        snap.w_split_view, true,
                        [controller] { controller.Word().SetSplitView(!controller.Word().SplitView()); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_doc_views), pal));
    } else if (fmt == DocumentFormat::Xlsx) {
      const bool sheet_prot = snap.x_sheet_prot;
      const bool pbp_on = snap.x_pbp_on;
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 16.0F), Tr(strings::btn_gridlines), pal, snap.x_show_gridlines, true,
                        [controller] { controller.Spreadsheet().SetShowGridLines(!controller.Spreadsheet().ShowGridLines()); }),
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.accent, 16.0F), Tr(strings::btn_formula_bar), pal, snap.x_show_formula_bar, true,
                        [controller] { controller.Spreadsheet().SetShowFormulaBar(!controller.Spreadsheet().ShowFormulaBar()); }),
            FlatToolBtn(OfficeIcon(IconKind::Freeze, pal.accent, 16.0F), Tr(strings::btn_freeze), pal, snap.x_top_frozen, true,
                        [controller] { controller.Spreadsheet().ToggleFreezeTopRow(); }),
            FlatToolBtn(OfficeIcon(IconKind::Freeze, pal.accent, 16.0F), Tr(strings::ctx_freeze_col), pal, snap.x_first_col_frozen, true,
                        [controller] { controller.Spreadsheet().ToggleFreezeFirstColumn(); }),
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), "Page Break", pal, pbp_on, true,
                        [controller, pbp_on] { controller.Spreadsheet().SetPageBreakPreviewMode(!pbp_on); }),
            FlatToolBtn(OfficeIcon(IconKind::CheckList, sheet_prot ? pal.danger : pal.accent, 16.0F),
                        sheet_prot ? "Unprotect" : "Protect Sheet", pal, sheet_prot, true,
                        [controller, sheet_prot] {
                          if (sheet_prot) controller.Spreadsheet().UnprotectActiveSheet({});
                          else controller.Spreadsheet().ProtectActiveSheet({});
                        }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_window), pal));
    } else if (fmt == DocumentFormat::Pptx) {
      const bool sorter = snap.p_sorter;
      const bool master_mode = snap.p_master_mode;
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), Tr(strings::btn_normal_view), pal, !sorter && !master_mode, true,
                        [controller] {
                          controller.Presentation().SetSlideSorterMode(false);
                          controller.Presentation().SetSlideMasterEditMode(false);
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Sorter, pal.accent, 16.0F), Tr(strings::btn_slide_sorter), pal, sorter, true,
                        [controller] {
                          controller.Presentation().SetSlideMasterEditMode(false);
                          controller.Presentation().SetSlideSorterMode(true);
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Sparkle, pal.accent, 16.0F), Tr(strings::btn_slide_master), pal, master_mode, true,
                        [controller, master_mode] {
                          controller.Presentation().SetSlideSorterMode(false);
                          controller.Presentation().SetSlideMasterEditMode(!master_mode);
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Notes, pal.accent, 16.0F), Tr(strings::btn_notes), pal, snap.p_show_notes, true,
                        [controller] { controller.Presentation().SetShowSpeakerNotes(!controller.Presentation().ShowSpeakerNotes()); }),
            FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 16.0F), Tr(strings::btn_gridlines), pal, snap.p_show_grid, true,
                        [controller] { controller.Presentation().SetShowSlideGrid(!controller.Presentation().ShowSlideGrid()); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_presentation_views), pal));
    }
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Palette, pal.accent, 16.0F), Tr(strings::theme_light), pal,
                      theme_mode == OfficeThemeMode::Light, true,
                      [controller] { controller.SetThemeMode(OfficeThemeMode::Light); }),
          FlatToolBtn(OfficeIcon(IconKind::Palette, pal.ink, 16.0F), Tr(strings::theme_dark), pal,
                      theme_mode == OfficeThemeMode::Dark, true,
                      [controller] { controller.SetThemeMode(OfficeThemeMode::Dark); }),
          FlatToolBtn(OfficeIcon(IconKind::Palette, Color::Rgb(33, 115, 70), 16.0F), Tr(strings::theme_eyecare), pal,
                      theme_mode == OfficeThemeMode::EyeCare, true,
                      [controller] { controller.SetThemeMode(OfficeThemeMode::EyeCare); }),
        }.With(Spacing(3.0F)),
        Tr(strings::bs_theme), pal, false));
  }

  const bool collapsed = snap.collapsed;
  const bool fp_locked = snap.fp_locked;
  // Quick Access Toolbar (QAT) & Ribbon Collapse Toggle
  tab_row.Add(Row {
    MiniIconToggle(IconKind::Undo, pal, false, can_undo, [controller] { controller.Undo(); }),
    MiniIconToggle(IconKind::Redo, pal, false, can_redo, [controller] { controller.Redo(); }),
    MiniIconToggle(IconKind::Brush, pal, fp_locked || has_fmt_copied, true,
                   [controller, fp_locked, has_fmt_copied] {
                     if (!has_fmt_copied) {
                       controller.CopyFormatFromSelection();
                       controller.SetFormatPainterLocked(true);
                     } else {
                       controller.SetFormatPainterLocked(!fp_locked);
                     }
                   }),
    MiniIconToggle(IconKind::Printer, pal, snap.print_preview_open, true,
                   [controller] { controller.SetPrintPreviewOpen(!controller.PrintPreviewOpen()); }),
    MiniIconToggle(collapsed ? IconKind::ChevronDown : IconKind::ChevronUp, pal, collapsed, true,
                   [controller, collapsed] { controller.SetRibbonCollapsed(!collapsed); }, 24.0F),
  }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

  Views ribbon_col;
  ribbon_col.Add(Row { std::move(tab_row) }.With(
      Frame{.height = 36.0F},
      Spacing(4.0F),
      Padding(EdgeInsets::Symmetric(10.0F, 4.0F)),
      Background(pal.tab_strip),
      CrossAlign(CrossAxisAlignment::Center)));
  if (!collapsed) {
    ribbon_col.Add(Column {
      ScrollView(
          Row { std::move(groups) }.With(
              Frame{.height = 78.0F},
              Padding(EdgeInsets::Symmetric(6.0F, 2.0F)),
              CrossAlign(CrossAxisAlignment::Center)))
          .ScrollAxis(Axis::Horizontal)
          .With(
              Frame{.height = 80.0F},
              Background(pal.surface),
              Border(pal.border_strong, 1.0F),
              CornerRadius(8.0F),
              Shadow{.color = Color::Rgb(15, 23, 42, 0.06F), .blur_radius = 4.0F}),
    }.With(
        Padding(EdgeInsets{.top = 0.0F, .right = 8.0F, .bottom = 7.0F, .left = 8.0F}),
        Background(pal.ribbon_tray),
        CrossAlign(CrossAxisAlignment::Stretch)));
  }
  return Column { std::move(ribbon_col) }.With(CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View BuildExpandedRibbonView(OfficeController controller, OfficeRibbonCallbacks callbacks) {
  auto cb_box_state = UseState(std::make_shared<OfficeRibbonCallbacks>());
  std::shared_ptr<OfficeRibbonCallbacks> cb_box = cb_box_state;
  *cb_box = std::move(callbacks);
  auto active_tab = UseState<std::size_t>(0);
  auto last_fmt = UseState<int>(-1);
  auto was_ctx_sel = UseState(false);
  auto snap_state = UseState<ExpandedRibbonSnapshot>({});
  const bool use_cn_sizes = (Tr(strings::use_cn_sizes) == "1");
  const std::string locale_probe = Tr(strings::tab_home);
  const std::size_t cur_active_tab = active_tab;
  (void)cur_active_tab;

  snap_state = ComputeExpandedRibbonSnapshot(controller, active_tab, last_fmt, was_ctx_sel, use_cn_sizes, locale_probe);

  Lifecycle([controller, active_tab, last_fmt, was_ctx_sel, snap_state, use_cn_sizes, locale_probe] {
    auto sync = [controller, active_tab, last_fmt, was_ctx_sel, snap_state, use_cn_sizes, locale_probe]() mutable {
      snap_state = ComputeExpandedRibbonSnapshot(controller, active_tab, last_fmt, was_ctx_sel, use_cn_sizes, locale_probe);
    };
    sync();
    return ControllerAccess::SubscribeChanges(controller, std::move(sync));
  }, controller, use_cn_sizes, locale_probe);

  return BuildExpandedRibbonBody(controller, cb_box, active_tab, snap_state);
}

} // namespace

[[huxerui::composable]]
View OfficeRibbonView(OfficeController controller, OfficeRibbonCallbacks callbacks) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const ViewportClass vp = ResolveOfficeViewport(controller);
  if (vp == ViewportClass::Compact) {
    return BuildCompactTopBarView(std::move(controller), std::move(callbacks));
  }
  if (vp == ViewportClass::Medium) {
    return BuildMediumRibbonView(std::move(controller), std::move(callbacks));
  }
  return BuildExpandedRibbonView(std::move(controller), std::move(callbacks));
}


#undef Tr
} // namespace huxerui::office
