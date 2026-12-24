#include "editor/cell_text_editor.h"
#include "spreadsheet/cell_value.h"
#include "spreadsheet/worksheet_geometry.h"
#include "view/view_surfaces.h"
#include "controller/controller_access.h"
#include "render/paint.h"
#include "ooxml/opc.h"
#include "core/text_util.h"

#include <huxerui_office_resources.h>

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include <huxerui/app.h>
#include <huxerui/event.h>
#include <huxerui/huxerui.h>
#include <huxerui/paint.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/transfer.h>

namespace huxerui::office::internal {

namespace strings = huxerui_office::strings;

namespace {

TextVerticalAlign ToTextVerticalAlign(TableVerticalAlign va) {
  switch (va) {
    case TableVerticalAlign::Top: return TextVerticalAlign::Top;
    case TableVerticalAlign::Bottom: return TextVerticalAlign::Bottom;
    default: return TextVerticalAlign::Center;
  }
}

const MergedRange* FindMergedRange(const Worksheet& ws, std::uint32_t r, std::uint32_t c) {
  for (const auto& mr : ws.merged_ranges) {
    if (r >= mr.start_row && r <= mr.end_row && c >= mr.start_col && c <= mr.end_col) {
      return &mr;
    }
  }
  return nullptr;
}

struct GridDimensions {
  float row_height;
  float column_width;
  float row_header_width;
};

GridDimensions BaseGridDimensions(const SpreadsheetViewOptions& options, float zoom) {
  return {std::max(1.0F, options.row_height * zoom),
          std::max(1.0F, options.default_col_width * zoom),
          std::max(1.0F, options.row_header_width * zoom)};
}

struct CellEditorGeometry {
  Rect cell;
  Rect clip;
};

struct SpreadsheetSharedState {
  OfficeController controller;
  SpreadsheetViewOptions options;
  SpreadsheetSurfaceCallbacks callbacks;
  std::shared_ptr<Clipboard> clipboard;
  ViewHandle grid_handle;
  State<std::uint64_t> edit_revision;
  State<Size> viewport_size;
  State<float> scroll_x;
  State<float> scroll_y;
  State<PointerCursorKind> cursor_kind;
  Size scroll_extent{};
  SpreadsheetContextTarget last_ctx_target = SpreadsheetContextTarget::Cell;
  std::uint32_t last_ctx_row = 1;
  std::uint32_t last_ctx_col = 1;
  const OfficeDocument* drawing_cache_doc = nullptr;
  std::unordered_map<std::string, ImageAsset> drawing_image_cache;

  // A standalone OfficeController has no reactive UI revision.
  void RefreshEdit() {
    edit_revision.Update([](std::uint64_t& revision) { ++revision; });
  }

  void BeginEdit(std::string seed, CellEditSource source = CellEditSource::Grid) {
    ControllerAccess::UpdateCellEdit(controller, TextEditingValue::FromText(std::move(seed)), source);
    RefreshEdit();
  }

  bool FinishEdit(bool commit) {
    if (!ControllerAccess::CellEdit(controller)) return true;
    if (commit) {
      if (!ControllerAccess::CommitCellEdit(controller)) return false;
    } else {
      ControllerAccess::CancelCellEdit(controller);
    }
    RefreshEdit();
    return true;
  }
};

struct SheetChartLabels {
  std::string chart, edit, line, area, scatter, pie, bar, combo, series;
  bool operator==(const SheetChartLabels&) const = default;
};

struct GridTextKey {
  std::string text;
  std::string family;
  int size_q = 0;
  int width_q = 0;
  std::uint8_t weight = 0;
  std::uint8_t slant = 0;
  std::uint8_t deco = 0;
  std::uint8_t align = 0;
  std::uint8_t wrap = 0;
  std::uint32_t rgba = 0;
  std::vector<OfficeRun> runs;
  float zoom = 1;

  bool operator==(const GridTextKey&) const = default;
};

struct GridTextKeyHash {
  std::size_t operator()(const GridTextKey& k) const noexcept {
    std::uint64_t h = 14695981039346656037ULL;
    auto mix = [&](std::uint64_t v) {
      h ^= v;
      h *= 1099511628211ULL;
    };
    for (unsigned char ch : k.text) mix(ch);
    mix(0xFFULL);
    for (unsigned char ch : k.family) mix(ch);
    mix(static_cast<std::uint32_t>(k.size_q));
    mix(static_cast<std::uint32_t>(k.width_q));
    mix((static_cast<std::uint64_t>(k.weight) << 32) |
        (static_cast<std::uint64_t>(k.slant) << 24) |
        (static_cast<std::uint64_t>(k.deco) << 16) |
        (static_cast<std::uint64_t>(k.align) << 8) |
        static_cast<std::uint64_t>(k.wrap));
    mix(k.rgba);
    mix(k.runs.size());
    return static_cast<std::size_t>(h);
  }
};

std::uint32_t PackColorRgba(Color c) noexcept {
  auto ch = [](float v) -> std::uint32_t {
    return static_cast<std::uint32_t>(std::clamp(static_cast<int>(std::lround(v * 255.0F)), 0, 255));
  };
  return (ch(c.red) << 24) | (ch(c.green) << 16) | (ch(c.blue) << 8) | ch(c.alpha);
}

GridTextKey MakeGridTextKey(std::string_view text, std::string_view family, float size_px, float width,
                            FontWeight weight, FontSlant slant, TextDecoration deco, Color color,
                            TextAlign align, TextWrap wrap) {
  return GridTextKey{
      .text = std::string(text),
      .family = std::string(family),
      .size_q = static_cast<int>(std::lround(size_px * 20.0F)),
      .width_q = static_cast<int>(std::lround(width * 2.0F)),
      .weight = static_cast<std::uint8_t>(weight),
      .slant = static_cast<std::uint8_t>(slant),
      .deco = static_cast<std::uint8_t>(deco),
      .align = static_cast<std::uint8_t>(align),
      .wrap = static_cast<std::uint8_t>(wrap),
      .rgba = PackColorRgba(color),
  };
}

struct CachedGridText {
  TextLayout layout;
  float min_x = 0.0F;
  float max_x = 0.0F;
  float height = 0.0F;
  std::uint64_t last_gen = 0;
};

struct SheetCfPrecomp {
  const OfficeDocument* doc_ptr = nullptr;
  std::size_t sheet_idx = static_cast<std::size_t>(-1);
  std::uint64_t doc_rev = static_cast<std::uint64_t>(-1);
  std::vector<std::pair<double, double>> rule_minmax;
  std::vector<double> rule_stat_cutoff;
  std::vector<bool> rule_stat_valid;
  std::vector<std::unordered_map<std::string, std::size_t>> rule_dups;
};

void EnsureCfPrecomp(SheetCfPrecomp& pre, const OfficeDocument* doc_ptr, std::size_t sheet_idx,
                     std::uint64_t d_rev, const Worksheet& ws) {
  if (pre.doc_ptr == doc_ptr && pre.sheet_idx == sheet_idx && pre.doc_rev == d_rev) return;
  pre.doc_ptr = doc_ptr;
  pre.sheet_idx = sheet_idx;
  pre.doc_rev = d_rev;
  pre.rule_minmax.assign(ws.conditional_rules.size(), {0.0, 1.0});
  pre.rule_stat_cutoff.assign(ws.conditional_rules.size(), 0.0);
  pre.rule_stat_valid.assign(ws.conditional_rules.size(), false);
  pre.rule_dups.assign(ws.conditional_rules.size(), {});
  for (std::size_t ri = 0; ri < ws.conditional_rules.size(); ++ri) {
    const auto& rule = ws.conditional_rules[ri];
    if (rule.kind == ConditionalRuleKind::DuplicateValues) {
      for (const auto& sr : ws.rows) {
        if (sr.row_index < rule.start_row || sr.row_index > rule.end_row) continue;
        for (const auto& cc : sr.cells) {
          if (cc.col < rule.start_col || cc.col > rule.end_col) continue;
          const std::string_view dt = cc.DisplayText();
          if (!dt.empty()) ++pre.rule_dups[ri][std::string(dt)];
        }
      }
      continue;
    }
    if (rule.kind == ConditionalRuleKind::TopN || rule.kind == ConditionalRuleKind::BottomN ||
        rule.kind == ConditionalRuleKind::AboveAverage) {
      std::vector<double> vals;
      for (const auto& sr : ws.rows) {
        if (sr.row_index < rule.start_row || sr.row_index > rule.end_row) continue;
        for (const auto& cc : sr.cells) {
          if (cc.col < rule.start_col || cc.col > rule.end_col || !cc.numeric_value.has_value()) continue;
          vals.push_back(*cc.numeric_value);
        }
      }
      if (!vals.empty()) {
        pre.rule_stat_valid[ri] = true;
        if (rule.kind == ConditionalRuleKind::AboveAverage) {
          double sum = 0.0;
          for (double v : vals) sum += v;
          pre.rule_stat_cutoff[ri] = sum / static_cast<double>(vals.size());
        } else {
          const std::size_t k = static_cast<std::size_t>(std::max(1, static_cast<int>(std::llround(rule.threshold > 0.0 ? rule.threshold : 10.0))));
          std::sort(vals.begin(), vals.end());
          if (rule.kind == ConditionalRuleKind::TopN) {
            pre.rule_stat_cutoff[ri] = vals[vals.size() > k ? (vals.size() - k) : 0];
          } else {
            pre.rule_stat_cutoff[ri] = vals[std::min(k - 1, vals.size() - 1)];
          }
        }
      }
      continue;
    }
    if (rule.kind != ConditionalRuleKind::DataBar && rule.kind != ConditionalRuleKind::ColorScale &&
        rule.kind != ConditionalRuleKind::IconSet) continue;
    double mn = 0.0;
    double mx = 0.0;
    bool any = false;
    for (const auto& sr : ws.rows) {
      if (sr.row_index < rule.start_row || sr.row_index > rule.end_row) continue;
      for (const auto& cc : sr.cells) {
        if (cc.col < rule.start_col || cc.col > rule.end_col || !cc.numeric_value.has_value()) continue;
        const double v = *cc.numeric_value;
        if (!any) { mn = mx = v; any = true; }
        else { mn = std::min(mn, v); mx = std::max(mx, v); }
      }
    }
    if (any) pre.rule_minmax[ri] = {
        ((rule.kind == ConditionalRuleKind::ColorScale || rule.kind == ConditionalRuleKind::IconSet) ? mn : std::min(0.0, mn)),
        std::max(mx, mn + 1e-6)};
  }
}

struct GridPalette {
  bool is_dark = false;
  bool is_eye = false;
  Color surface_bg{};
  Color accent{};
  Color accent_soft{};
  Color accent_ink{};
  Color hdr_bg{};
  Color border_strong{};
  Color cell_border_default{};
  Color grid_col{};
  Color ink{};
  Color ink_sec{};
  Color danger{};
};

GridPalette ResolveGridPalette(OfficeThemeMode theme_mode, bool show_gridlines) {
  const bool is_dark = (theme_mode == OfficeThemeMode::Dark);
  const bool is_eye = (theme_mode == OfficeThemeMode::EyeCare);
  return GridPalette{
      .is_dark = is_dark,
      .is_eye = is_eye,
      .surface_bg = is_dark ? Color::Rgb(24, 28, 34)
                            : (is_eye ? Color::Rgb(244, 248, 240) : Color::White()),
      .accent = is_dark ? Color::Rgb(52, 168, 108) : Color::Rgb(33, 115, 70),
      .accent_soft = is_dark ? Color::Rgb(28, 56, 42)
                             : (is_eye ? Color::Rgb(220, 236, 224) : Color::Rgb(232, 244, 238)),
      .accent_ink = is_dark ? Color::Rgb(134, 239, 172) : Color::Rgb(22, 86, 50),
      .hdr_bg = is_dark ? Color::Rgb(32, 37, 45)
                        : (is_eye ? Color::Rgb(233, 240, 228) : Color::Rgb(245, 247, 250)),
      .border_strong = is_dark ? Color::Rgb(62, 70, 82) : Color::Rgb(203, 210, 220),
      .cell_border_default = is_dark ? Color::Rgb(156, 166, 180) : Color::Rgb(55, 65, 81),
      .grid_col = show_gridlines ? (is_dark ? Color::Rgb(48, 54, 64) : Color::Rgb(218, 223, 229))
                                 : Color::Transparent(),
      .ink = is_dark ? Color::Rgb(229, 234, 242) : Color::Rgb(31, 35, 40),
      .ink_sec = is_dark ? Color::Rgb(156, 166, 182) : Color::Rgb(82, 91, 102),
      .danger = is_dark ? Color::Rgb(248, 113, 113) : Color::Rgb(196, 43, 28),
  };
}

const OfficeCell* LookupCell(const Worksheet& ws,
                             const std::unordered_map<std::uint32_t, std::size_t>* row_lookup,
                             std::uint32_t r, std::uint32_t c) {
  if (!row_lookup) return nullptr;
  if (auto it = row_lookup->find(r); it != row_lookup->end() && it->second < ws.rows.size()) {
    for (const auto& cc : ws.rows[it->second].cells) {
      if (cc.col == c) return &cc;
    }
  }
  return nullptr;
}

struct CellText {
  Rect rect{};
  Rect clip_rect{};
  TextStyle style;
  TextLayoutOptions options;
  GridTextKey key;
  int rotation_deg = 0;
};

struct AutoFilterHeader {
  bool active = false;
  std::uint32_t row = 1;
  std::uint32_t col_start = 1;
  std::uint32_t col_end = 1;

  bool Matches(std::uint32_t r, std::uint32_t c) const noexcept {
    return active && r == row && c >= col_start && c <= col_end;
  }
};

AutoFilterHeader ResolveAutoFilterHeader(const Worksheet& ws) {
  if (ws.auto_filter_ref.empty()) return {};
  if (auto rng = CellAddress::ParseRange(ws.auto_filter_ref)) {
    return AutoFilterHeader{
        .active = true,
        .row = std::min(rng->start.row, rng->end.row),
        .col_start = std::min(rng->start.col, rng->end.col),
        .col_end = std::max(rng->start.col, rng->end.col),
    };
  }
  return AutoFilterHeader{.active = true, .row = 1, .col_start = 1, .col_end = std::max<std::uint32_t>(ws.max_col, 1U)};
}

struct ResolvedCellVisual {
  Color bg_col{};
  bool show_af_btn = false;
  std::optional<Color> table_border;
  std::optional<std::pair<float, Color>> cf_databar;
  std::optional<Color> cf_icon_col;
  std::optional<CellText> text;
};

struct SpreadsheetGridModifier;

enum class DragMode { None, SelectRange, FillHandle, ResizeCol, ResizeRow, ScrollV, ScrollH, MoveChart, ResizeChartE, ResizeChartS, ResizeChartSE };

class SpreadsheetGridExtension final : public NodeExtension {
public:
  SpreadsheetGridExtension(ViewNode&, const SpreadsheetGridModifier& mod);

  void Update(ViewNode&, const SpreadsheetGridModifier& mod);

  bool HitTest(ViewNode& node, Point point) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(point);
  }

  bool HoverHitTest(ViewNode& node, Point point) const override {
    return HitTest(node, point);
  }

  PaintInvalidation PrepareGeometry(ViewNode& node, TextMeasurer& measurer) override {
    const Rect cb = node.ContentBounds();
    viewport_size_ = Size{cb.width, cb.height};
    const Size& previous_size = shared_->viewport_size;
    if (previous_size != viewport_size_) shared_->viewport_size = viewport_size_;
    const std::uint64_t d_rev = ControllerAccess::DocRevision(shared_->controller);
    const std::uint64_t u_rev = ControllerAccess::UiRevision(shared_->controller);
    const std::uint64_t m_rev = ControllerAccess::MetaRevision(shared_->controller);
    const float cur_zoom = shared_->controller.Zoom();
    const std::size_t cur_sheet = shared_->controller.Spreadsheet().ActiveSheetIndex();
    float sx = shared_->scroll_x;
    float sy = shared_->scroll_y;

    const bool same_session = (obs_controller_.has_value() && *obs_controller_ == shared_->controller);
    if (obs_zoom_ > 0.01F && std::fabs(cur_zoom - obs_zoom_) > 0.001F &&
        same_session && m_rev == obs_meta_rev_ && cur_sheet == obs_sheet_ &&
        cb.width > 1.0F && cb.height > 1.0F) {
      auto doc = ControllerAccess::SharedDoc(shared_->controller);
      if (doc && doc->AsWorkbook() && !doc->AsWorkbook()->sheets.empty()) {
        const auto& sheets = doc->AsWorkbook()->sheets;
        const Worksheet& ws = sheets[std::min(cur_sheet, sheets.size() - 1)];
        const GridMetrics old_m = ComputeMetrics(ws, viewport_size_, obs_zoom_);
        const GridMetrics new_m = ComputeMetrics(ws, viewport_size_, cur_zoom);
        const float old_vis_w = std::max(0.0F, cb.width - old_m.row_hdr_w - old_m.frozen_w);
        const float old_vis_h = std::max(0.0F, cb.height - old_m.col_hdr_h - old_m.frozen_h);
        const float new_vis_w = std::max(0.0F, cb.width - new_m.row_hdr_w - new_m.frozen_w);
        const float new_vis_h = std::max(0.0F, cb.height - new_m.col_hdr_h - new_m.frozen_h);
        const float old_sx = std::clamp<float>(sx, 0.0F, old_m.max_scroll_x);
        const float old_sy = std::clamp<float>(sy, 0.0F, old_m.max_scroll_y);

        const float center_doc_x = old_m.frozen_w + old_sx + old_vis_w * 0.5F;
        const float center_doc_y = old_m.frozen_h + old_sy + old_vis_h * 0.5F;
        const auto it_c = std::upper_bound(old_m.col_x.begin() + 1, old_m.col_x.end(), center_doc_x);
        const std::uint32_t c = static_cast<std::uint32_t>(
            std::clamp<std::size_t>(static_cast<std::size_t>(std::distance(old_m.col_x.begin(), it_c)), 1, old_m.total_cols));
        const float old_cw = old_m.ColWidth(c);
        const float frac_x = (old_cw > 0.01F) ? std::clamp((center_doc_x - old_m.ColOffset(c)) / old_cw, 0.0F, 1.0F) : 0.0F;

        const std::uint32_t r = RowAtY(old_m.col_hdr_h + old_m.frozen_h + old_vis_h * 0.5F, old_m, old_sy);
        const float old_rh = old_m.RowHeight(r);
        const float frac_y = (old_rh > 0.01F) ? std::clamp((center_doc_y - old_m.RowOffset(r)) / old_rh, 0.0F, 1.0F) : 0.0F;

        const float new_center_x = new_m.ColOffset(c) + frac_x * new_m.ColWidth(c) - new_m.frozen_w;
        const float new_center_y = new_m.RowOffset(r) + frac_y * new_m.RowHeight(r) - new_m.frozen_h;
        sx = std::clamp(new_center_x - new_vis_w * 0.5F, 0.0F, new_m.max_scroll_x);
        sy = std::clamp(new_center_y - new_vis_h * 0.5F, 0.0F, new_m.max_scroll_y);
        shared_->scroll_x = sx;
        shared_->scroll_y = sy;
        last_click_r_ = 0;
        last_click_c_ = 0;
        dirty_paint_ = true;
      }
    }
    obs_zoom_ = cur_zoom;
    obs_sheet_ = cur_sheet;
    obs_meta_rev_ = m_rev;
    obs_controller_ = shared_->controller;

    const bool size_changed = (std::fabs(cb.width - obs_vp_w_) > 0.5F || std::fabs(cb.height - obs_vp_h_) > 0.5F);
    const bool scroll_or_doc_changed = (d_rev != obs_doc_rev_ || u_rev != obs_ui_rev_ ||
                                        std::fabs(sx - obs_sx_) > 0.1F || std::fabs(sy - obs_sy_) > 0.1F);
    const bool changed = (scroll_or_doc_changed || dirty_paint_ || size_changed);
    obs_doc_rev_ = d_rev;
    obs_ui_rev_ = u_rev;
    obs_sx_ = sx;
    obs_sy_ = sy;
    obs_vp_w_ = cb.width;
    obs_vp_h_ = cb.height;
    dirty_paint_ = false;
    if ((changed || text_cache_.empty()) && cb.width > 1.0F && cb.height > 1.0F) {
      auto doc = ControllerAccess::SharedDoc(shared_->controller);
      if (doc && doc->AsWorkbook() && !doc->AsWorkbook()->sheets.empty()) {
        const auto& sheets = doc->AsWorkbook()->sheets;
        const std::size_t s_idx = std::min(cur_sheet, sheets.size() - 1);
        const Worksheet& ws = sheets[s_idx];
        const GridMetrics m = ComputeMetrics(ws, viewport_size_);
        const float clamped_sx = std::clamp<float>(sx, 0.0F, m.max_scroll_x);
        const float clamped_sy = std::clamp<float>(sy, 0.0F, m.max_scroll_y);
        if (scroll_or_doc_changed && last_hover_pos_.has_value() && !drag_pointer_id_) {
          SetCursor(ResolveHoverCursor(*last_hover_pos_, ws, m, clamped_sx, clamped_sy));
        }
        if (!ws.chart_sheet) {
          const auto row_lookup = ControllerAccess::SheetRowLookup(shared_->controller, s_idx);
          EnsureCfPrecomp(cf_precomp_, doc.get(), s_idx, d_rev, ws);
          WarmVisibleTextLayouts(measurer, ws, m, row_lookup, cb, clamped_sx, clamped_sy);
        }
      }
    }
    return changed ? PaintInvalidation::Foreground : PaintInvalidation::None;
  }

  void OnFocusChanged(ViewNode&, bool focused, bool) override {
    if (!focused) {
      touch_pending_.reset();
    }
    if (!focused && drag_pointer_id_) {
      drag_mode_ = DragMode::None;
      drag_pointer_id_.reset();
      SetCursor(PointerCursorKind::Default);
      dirty_paint_ = true;
      InvalidatePaint();
    }
  }

  void OnHover(ViewNode& node, const HoverEvent& event) override {
    if (event.type == HoverEventType::Leave) {
      last_hover_pos_.reset();
      if (!drag_pointer_id_) {
        SetCursor(PointerCursorKind::Default);
      }
      return;
    }
    last_hover_pos_ = event.position;
    if (drag_pointer_id_) {
      SetCursor(CursorForDragMode(drag_mode_));
      return;
    }
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsWorkbook() || doc->AsWorkbook()->sheets.empty()) {
      SetCursor(PointerCursorKind::Default);
      return;
    }
    const auto& sheets = doc->AsWorkbook()->sheets;
    const std::size_t s_idx = std::min(shared_->controller.Spreadsheet().ActiveSheetIndex(), sheets.size() - 1);
    const Worksheet& ws = sheets[s_idx];
    const Rect cb = node.ContentBounds();
    const GridMetrics m = ComputeMetrics(ws, Size{cb.width, cb.height});
    const float sx = std::clamp<float>(shared_->scroll_x, 0.0F, m.max_scroll_x);
    const float sy = std::clamp<float>(shared_->scroll_y, 0.0F, m.max_scroll_y);

    SetCursor(ResolveHoverCursor(event.position, ws, m, sx, sy));
  }

  PointerResult OnPointer(ViewNode& node, const PointerEvent& event) override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsWorkbook() || doc->AsWorkbook()->sheets.empty()) return PointerResult::Ignored;
    const auto& sheets = doc->AsWorkbook()->sheets;
    const std::size_t s_idx = std::min(shared_->controller.Spreadsheet().ActiveSheetIndex(), sheets.size() - 1);
    const Worksheet& ws = sheets[s_idx];
    if (ws.chart_sheet) return PointerResult::Ignored;

    const Rect cb = node.ContentBounds();
    const GridMetrics m = ComputeMetrics(ws, Size{cb.width, cb.height});
    const float sx = std::clamp<float>(shared_->scroll_x, 0.0F, m.max_scroll_x);
    const float sy = std::clamp<float>(shared_->scroll_y, 0.0F, m.max_scroll_y);

    const Rect chart_clip{m.row_hdr_w, m.col_hdr_h,
                          std::max(0.0F, cb.width - m.row_hdr_w - 12.0F),
                          std::max(0.0F, cb.height - m.col_hdr_h - 12.0F)};

    const GridViewport viewport{ws, m, sx, sy, cb, chart_clip};
    const bool is_touch = (event.device_kind == PointerDeviceKind::Touch);
    if (is_touch && event.type == PointerEventType::Down) {
      const bool second_finger =
          (touch_pending_.has_value() && touch_pending_->pointer_id != event.pointer_id) ||
          (drag_pointer_id_.has_value() && *drag_pointer_id_ != event.pointer_id);
      if (second_finger) {
        touch_pending_.reset();
        drag_mode_ = DragMode::None;
        drag_pointer_id_.reset();
        return PointerResult::Ignored;
      }
    }

    if (touch_pending_ &&
        (touch_pending_->pointer_id == event.pointer_id || event.type == PointerEventType::Cancel)) {
      if (event.type == PointerEventType::Cancel) {
        touch_pending_.reset();
        return PointerResult::Ignored;
      }
      const float slop_sq = touch_pending_->is_touch ? 64.0F : 36.0F;
      if (event.type == PointerEventType::Move) {
        if (!touch_pending_->panning) {
          const float dx = event.position.x - touch_pending_->down_pos.x;
          const float dy = event.position.y - touch_pending_->down_pos.y;
          if (dx * dx + dy * dy < slop_sq) {
            return PointerResult::Observe;
          }
          if (!touch_pending_->is_touch) {
            touch_pending_.reset();
            return PointerResult::Ignored;
          }
          if (touch_pending_->chart_idx.has_value() && *touch_pending_->chart_idx < ws.charts.size() &&
              shared_->options.editable && selected_chart_index_.has_value() &&
              *selected_chart_index_ == *touch_pending_->chart_idx) {
            const std::size_t ci = *touch_pending_->chart_idx;
            const Point start_pt = touch_pending_->down_pos;
            touch_pending_.reset();
            if (!shared_->FinishEdit(true)) return PointerResult::Handled;
            drag_mode_ = DragMode::MoveChart;
            drag_pointer_id_ = event.pointer_id;
            drag_chart_index_ = ci;
            drag_chart_start_pt_ = start_pt;
            drag_chart_orig_x_ = ws.charts[ci].anchor_x_pt;
            drag_chart_orig_y_ = ws.charts[ci].anchor_y_pt;
            drag_chart_live_x_ = drag_chart_orig_x_;
            drag_chart_live_y_ = drag_chart_orig_y_;
            SetCursor(PointerCursorKind::Move);
            dirty_paint_ = true;
            InvalidatePaint();
            return PointerResult::Capture;
          }
          touch_pending_->panning = true;
          touch_pending_->last_pos = event.position;
          return PointerResult::Capture;
        }
        const float dx = event.position.x - touch_pending_->last_pos.x;
        const float dy = event.position.y - touch_pending_->last_pos.y;
        touch_pending_->last_pos = event.position;
        shared_->scroll_x = std::clamp(static_cast<float>(shared_->scroll_x) - dx, 0.0F, m.max_scroll_x);
        shared_->scroll_y = std::clamp(static_cast<float>(shared_->scroll_y) - dy, 0.0F, m.max_scroll_y);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (event.type == PointerEventType::Up) {
        const TouchCellPending pending = *touch_pending_;
        touch_pending_.reset();
        if (!pending.panning) {
          const float dx = event.position.x - pending.down_pos.x;
          const float dy = event.position.y - pending.down_pos.y;
          if (dx * dx + dy * dy >= slop_sq) {
            return PointerResult::Ignored;
          }
          return DispatchGridTap(node, viewport, pending.down_pos, pending.shift, pending.ctrl_or_meta);
        }
        return PointerResult::Handled;
      }
    }

    if (event.type == PointerEventType::Down) return BeginGridGesture(event, viewport, is_touch);
    if (drag_pointer_id_ && (*drag_pointer_id_ == event.pointer_id || event.type == PointerEventType::Cancel)) {
      if (event.type == PointerEventType::Move) return MoveGridDrag(event, viewport);
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) {
        return FinishGridDrag(node, event, viewport);
      }
    }
    return PointerResult::Ignored;
  }

  FrameResult OnFrame(ViewNode& node, const FrameInfo& frame) override {
    if (!drag_pointer_id_ || (drag_mode_ != DragMode::SelectRange && drag_mode_ != DragMode::FillHandle)) {
      return {.needs_frame = false};
    }
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsWorkbook() || doc->AsWorkbook()->sheets.empty()) return {.needs_frame = false};
    const auto& sheets = doc->AsWorkbook()->sheets;
    const Worksheet& ws = sheets[std::min(shared_->controller.Spreadsheet().ActiveSheetIndex(), sheets.size() - 1)];
    const Rect cb = node.ContentBounds();
    const Size sz{cb.width, cb.height};
    const GridMetrics m = ComputeMetrics(ws, sz);

    float sx = shared_->scroll_x;
    float sy = shared_->scroll_y;
    bool moved = false;
    const float speed = 520.0F * static_cast<float>(frame.delta_time);
    if (drag_pos_.y > sz.height - 16.0F && sy < m.max_scroll_y) {
      sy = std::clamp(sy + speed, 0.0F, m.max_scroll_y);
      moved = true;
    } else if (drag_pos_.y < m.col_hdr_h + m.frozen_h + 8.0F && sy > 0.0F) {
      sy = std::max(0.0F, sy - speed);
      moved = true;
    }
    if (drag_pos_.x > sz.width - 16.0F && sx < m.max_scroll_x) {
      sx = std::clamp(sx + speed, 0.0F, m.max_scroll_x);
      moved = true;
    } else if (drag_pos_.x < m.row_hdr_w + m.frozen_w + 8.0F && sx > 0.0F) {
      sx = std::max(0.0F, sx - speed);
      moved = true;
    }
    if (moved) {
      shared_->scroll_x = sx;
      shared_->scroll_y = sy;
      const std::uint32_t r = RowAtY(drag_pos_.y, m, sy);
      const std::uint32_t c = ColAtX(drag_pos_.x, m, sx);
      last_drag_r_ = r;
      last_drag_c_ = c;
      if (drag_mode_ == DragMode::FillHandle) {
        UpdateFillTarget(r, c);
      } else {
        shared_->controller.Spreadsheet().SelectRange({{drag_anchor_r_, drag_anchor_c_}, {r, c}});
      }
      InvalidatePaint();
      return {.needs_frame = true};
    }
    return {.needs_frame = false};
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsWorkbook() || doc->AsWorkbook()->sheets.empty()) return;
    const auto& sheets = doc->AsWorkbook()->sheets;
    const std::size_t s_idx = std::min(shared_->controller.Spreadsheet().ActiveSheetIndex(), sheets.size() - 1);
    const Worksheet& ws = sheets[s_idx];

    const Rect bounds = node.ContentBounds();
    const GridMetrics m = ComputeMetrics(ws, Size{bounds.width, bounds.height});
    shared_->scroll_extent = {m.max_scroll_x, m.max_scroll_y};
    const float sx = std::clamp<float>(shared_->scroll_x, 0.0F, m.max_scroll_x);
    const float sy = std::clamp<float>(shared_->scroll_y, 0.0F, m.max_scroll_y);
    const auto row_lookup = ControllerAccess::SheetRowLookup(shared_->controller, s_idx);

    GridPainter{*this, paint, doc, ws, s_idx, m, bounds, sx, sy, row_lookup}.Paint();
  }

  void BuildSemantics(SemanticBuilder& builder) const override {
    if (!shared_) return;
    const auto sel = shared_->controller.Spreadsheet().ActiveCellSelection();
    const std::string formula = shared_->controller.Spreadsheet().ActiveFormulaBarText();
    builder.SetOwner(Semantics{
        .role = SemanticRole::Grid,
        .label = "Spreadsheet " + sel.Address(),
        .value = formula,
    });
  }

private:
  struct GridMetrics {
    float zoom = 1.0F;
    float default_row_h = 26.0F;
    float default_col_w = 112.0F;
    float row_hdr_w = 48.0F;
    float col_hdr_h = 26.0F;
    std::uint32_t total_rows = 100;
    std::uint32_t total_cols = 40;
    std::uint32_t frozen_rows = 0;
    std::uint32_t frozen_cols = 0;
    float frozen_w = 0.0F;
    float frozen_h = 0.0F;
    float max_scroll_x = 0.0F;
    float max_scroll_y = 0.0F;
    std::vector<float> col_x; // size total_cols + 1 (0-based cumulative)
    std::vector<std::pair<std::uint32_t, float>> custom_rows; // sorted by 1-based row_index

    float ColWidth(std::uint32_t col) const {
      if (col < 1 || col > total_cols) return default_col_w;
      return col_x[col] - col_x[col - 1];
    }

    float ColOffset(std::uint32_t col) const {
      if (col < 1) return 0.0F;
      if (col > total_cols) return col_x.back();
      return col_x[col - 1];
    }

    float RowHeight(std::uint32_t row) const {
      auto it = std::lower_bound(custom_rows.begin(), custom_rows.end(), row,
                                 [](const auto& p, std::uint32_t r) { return p.first < r; });
      if (it != custom_rows.end() && it->first == row) return it->second;
      return default_row_h;
    }

    float RowOffset(std::uint32_t row) const {
      if (row <= 1) return 0.0F;
      float y = static_cast<float>(row - 1) * default_row_h;
      for (const auto& [ri, rh] : custom_rows) {
        if (ri >= row) break;
        y += (rh - default_row_h);
      }
      return y;
    }
  };

  struct GridViewport {
    const Worksheet& ws;
    const GridMetrics& m;
    float sx;
    float sy;
    Rect cb;
    Rect chart_clip;
  };

  bool SelectOrEditCell(std::uint32_t target_r, std::uint32_t target_c, const MergedRange* mr, bool shift,
                        std::uint32_t* out_anchor_r = nullptr, std::uint32_t* out_anchor_c = nullptr) {
    const auto now = std::chrono::steady_clock::now();
    const double ms = std::chrono::duration<double, std::milli>(now - last_click_time_).count();
    const bool is_double = (ms < 420.0 && target_r == last_click_r_ && target_c == last_click_c_);
    last_click_time_ = now;
    last_click_r_ = target_r;
    last_click_c_ = target_c;
    if (is_double && shared_->options.editable) {
      shared_->controller.Spreadsheet().SelectCell(target_r, target_c);
      shared_->BeginEdit(shared_->controller.Spreadsheet().ActiveFormulaBarText());
      return true;
    }

    const CellSelection cur = shared_->controller.Spreadsheet().ActiveCellSelection();
    if (out_anchor_r) *out_anchor_r = shift ? cur.anchor_row : target_r;
    if (out_anchor_c) *out_anchor_c = shift ? cur.anchor_col : target_c;
    if (shift) {
      shared_->controller.Spreadsheet().SelectRange({{cur.anchor_row, cur.anchor_col}, {target_r, target_c}});
    } else if (mr) {
      shared_->controller.Spreadsheet().SelectRange({{mr->start_row, mr->start_col}, {mr->end_row, mr->end_col}});
    } else {
      shared_->controller.Spreadsheet().SelectCell(target_r, target_c);
    }
    return false;
  }

  bool TryStartChartResize(const Worksheet& ws, std::size_t ci, std::int64_t pointer_id,
                           Point pos, const Rect& cr, float edge_slop) {
    const bool near_r = (cr.x + cr.width - pos.x) <= edge_slop;
    const bool near_b = (cr.y + cr.height - pos.y) <= edge_slop;
    if (!near_r && !near_b) return false;
    drag_mode_ = (near_r && near_b) ? DragMode::ResizeChartSE
                                    : (near_r ? DragMode::ResizeChartE : DragMode::ResizeChartS);
    drag_pointer_id_ = pointer_id;
    drag_chart_index_ = ci;
    drag_chart_start_pt_ = pos;
    drag_chart_orig_w_ = ws.charts[ci].width_pt;
    drag_chart_orig_h_ = ws.charts[ci].height_pt;
    drag_chart_live_w_ = drag_chart_orig_w_;
    drag_chart_live_h_ = drag_chart_orig_h_;
    SetCursor(CursorForDragMode(drag_mode_));
    dirty_paint_ = true;
    InvalidatePaint();
    return true;
  }

  bool TryStartFillDrag(const GridViewport& viewport, std::int64_t pointer_id, Point pos, float fill_slop) {
    const auto& m = viewport.m;
    const auto& sx = viewport.sx;
    const auto& sy = viewport.sy;
    if (ControllerAccess::CellEdit(shared_->controller)) return false;
    const CellSelection cur = shared_->controller.Spreadsheet().ActiveCellSelection();
    const std::uint32_t r0 = std::min(cur.anchor_row, cur.end_row);
    const std::uint32_t r1 = std::max(cur.anchor_row, cur.end_row);
    const std::uint32_t c0 = std::min(cur.anchor_col, cur.end_col);
    const std::uint32_t c1 = std::max(cur.anchor_col, cur.end_col);
    const float hx = CellRightX(c1, m, sx, c1 <= m.frozen_cols);
    const float hy = CellBottomY(r1, m, sy, r1 <= m.frozen_rows);
    if (std::fabs(pos.x - hx) > fill_slop || std::fabs(pos.y - hy) > fill_slop) return false;
    drag_mode_ = DragMode::FillHandle;
    drag_pointer_id_ = pointer_id;
    fill_src_r0_ = fill_dst_r0_ = r0;
    fill_src_c0_ = fill_dst_c0_ = c0;
    fill_src_r1_ = fill_dst_r1_ = r1;
    fill_src_c1_ = fill_dst_c1_ = c1;
    last_drag_r_ = r1;
    last_drag_c_ = c1;
    drag_pos_ = pos;
    SetCursor(PointerCursorKind::Crosshair);
    dirty_paint_ = true;
    InvalidatePaint();
    return true;
  }

  PointerResult DispatchGridTap(ViewNode& node, const GridViewport& viewport, Point pos, bool shift, bool ctrl_or_meta) {
    const auto& ws = viewport.ws;
    const auto& m = viewport.m;
    const auto& sx = viewport.sx;
    const auto& sy = viewport.sy;
    const auto& chart_clip = viewport.chart_clip;
    // Floating embedded worksheet chart buttons / tap-select / double-tap edit
    if (!ws.charts.empty() && chart_clip.Contains(pos)) {
      for (std::size_t ci = ws.charts.size(); ci-- > 0;) {
        const Rect cr = ChartCardRect(ws.charts[ci], m, sx, sy);
        if (!cr.Contains(pos)) continue;
        if (!shared_->FinishEdit(true)) return PointerResult::Handled;
        const bool was_selected = selected_chart_index_.has_value() && *selected_chart_index_ == ci;
        selected_chart_index_ = ci;
        const bool show_full_btns = cr.width >= 128.0F;
        const Rect close_btn{cr.x + cr.width - 24.0F, cr.y + 5.0F, 18.0F, 18.0F};
        if (was_selected && shared_->options.editable && close_btn.Contains(pos)) {
          selected_chart_index_.reset();
          shared_->controller.Spreadsheet().RemoveSheetChart(ci);
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Handled;
        }
        const Rect kind_btn{cr.x + cr.width - 74.0F, cr.y + 5.0F, 46.0F, 18.0F};
        if (was_selected && show_full_btns && shared_->options.editable && kind_btn.Contains(pos)) {
          const ChartKind cur = ws.charts[ci].kind;
          ChartKind next = ChartKind::Bar;
          switch (cur) {
            case ChartKind::Bar: next = ChartKind::Line; break;
            case ChartKind::Line: next = ChartKind::Area; break;
            case ChartKind::Area: next = ChartKind::Scatter; break;
            case ChartKind::Scatter: next = ChartKind::Pie; break;
            case ChartKind::Pie: next = ChartKind::Doughnut; break;
            case ChartKind::Doughnut: next = ChartKind::Radar; break;
            case ChartKind::Radar: next = ChartKind::Combo; break;
            case ChartKind::Combo: next = ChartKind::Bar; break;
          }
          shared_->controller.Spreadsheet().SetSheetChartKind(ci, next);
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Handled;
        }
        const Rect edit_btn{cr.x + cr.width - 116.0F, cr.y + 5.0F, 38.0F, 18.0F};
        if (was_selected && show_full_btns && shared_->options.editable && edit_btn.Contains(pos)) {
          if (shared_->callbacks.on_edit_chart) {
            shared_->callbacks.on_edit_chart(
                ci, node.LocalToWindow(Point{std::max(m.row_hdr_w, cr.x), std::max(m.col_hdr_h, cr.y + 30.0F)}));
          }
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Handled;
        }
        if (shared_->options.editable) {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_chart_click_time_).count();
          const bool is_double = (ms < 420.0 && last_chart_click_idx_.has_value() && *last_chart_click_idx_ == ci);
          last_chart_click_time_ = now;
          last_chart_click_idx_ = ci;
          if (is_double && shared_->callbacks.on_edit_chart) {
            shared_->callbacks.on_edit_chart(
                ci, node.LocalToWindow(Point{std::max(m.row_hdr_w, cr.x), std::max(m.col_hdr_h, cr.y + 30.0F)}));
          }
        }
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }
    if (selected_chart_index_.has_value()) {
      selected_chart_index_.reset();
      dirty_paint_ = true;
    }

    // Formula Reference Pick mode
    if (shared_->options.editable && shared_->controller.Spreadsheet().IsFormulaReferencePickActive()) {
      if (auto cell = HitTestCell(pos, m, sx, sy)) {
        const std::string ref = CellAddress::Format(cell->first, cell->second);
        if (shared_->controller.Spreadsheet().AppendFormulaReference(ref)) shared_->RefreshEdit();
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }

    if (!shared_->FinishEdit(true)) return PointerResult::Handled;
    (void)shared_->grid_handle.RequestFocus(false);

    // Top-left select-all corner
    if (pos.x < m.row_hdr_w && pos.y < m.col_hdr_h) {
      shared_->controller.Spreadsheet().SelectRange(
          {{1, 1}, {std::max<std::uint32_t>(1, ws.max_row), std::max<std::uint32_t>(1, ws.max_col)}});
      dirty_paint_ = true;
      InvalidatePaint();
      return PointerResult::Handled;
    }

    // Column header select / divider double-tap auto-fit
    if (pos.y < m.col_hdr_h && pos.x >= m.row_hdr_w) {
      if (shared_->options.editable) {
        if (auto col_edge = HitTestColDivider(pos.x, m, sx)) {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_hdr_click_time_).count();
          const bool is_double = (ms < 420.0 && last_hdr_click_col_ == *col_edge);
          last_hdr_click_time_ = now;
          last_hdr_click_col_ = *col_edge;
          if (is_double) {
            shared_->controller.Spreadsheet().AutoFitSheetColumn(*col_edge);
            dirty_paint_ = true;
            InvalidatePaint();
            return PointerResult::Handled;
          }
        }
      }
      const std::uint32_t c = ColAtX(pos.x, m, sx);
      shared_->controller.Spreadsheet().SelectRange({{1, c}, {std::max<std::uint32_t>(ws.max_row, 50U), c}});
      dirty_paint_ = true;
      InvalidatePaint();
      return PointerResult::Handled;
    }

    // Row header select / divider double-tap auto-fit
    if (pos.x < m.row_hdr_w && pos.y >= m.col_hdr_h) {
      if (shared_->options.editable) {
        if (auto row_edge = HitTestRowDivider(pos.y, m, sy)) {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_row_hdr_click_time_).count();
          const bool is_double = (ms < 420.0 && last_row_hdr_click_row_ == *row_edge);
          last_row_hdr_click_time_ = now;
          last_row_hdr_click_row_ = *row_edge;
          if (is_double) {
            shared_->controller.Spreadsheet().AutoFitSheetRow(*row_edge);
            dirty_paint_ = true;
            InvalidatePaint();
            return PointerResult::Handled;
          }
        }
      }
      const std::uint32_t r = RowAtY(pos.y, m, sy);
      shared_->controller.Spreadsheet().SelectRange({{r, 1}, {r, std::max<std::uint32_t>(ws.max_col, 16U)}});
      dirty_paint_ = true;
      InvalidatePaint();
      return PointerResult::Handled;
    }

    // Sheet AutoFilter or Excel Table header filter dropdown badge
    if (shared_->callbacks.on_filter_column) {
      if (auto cell = HitTestCell(pos, m, sx, sy)) {
        const AutoFilterHeader af = ResolveAutoFilterHeader(ws);
        bool has_filter_btn = af.Matches(cell->first, cell->second);
        if (!has_filter_btn) {
          for (const auto& table : ws.tables) {
            if (table.header && cell->first == table.range.start.row &&
                cell->second >= table.range.start.col && cell->second <= table.range.end.col) {
              has_filter_btn = true;
              break;
            }
          }
        }
        if (has_filter_btn) {
          const float cx_r = CellRightX(cell->second, m, sx, cell->second <= m.frozen_cols);
          const float cy_b = CellBottomY(cell->first, m, sy, cell->first <= m.frozen_rows);
          const float hit_w = std::max(18.0F, 20.0F * m.zoom);
          if (pos.x >= cx_r - hit_w && pos.x <= cx_r) {
            shared_->controller.Spreadsheet().SelectCell(cell->first, cell->second);
            shared_->callbacks.on_filter_column(cell->second, node.LocalToWindow(Point{cx_r - hit_w, cy_b + 2.0F}));
            return PointerResult::Handled;
          }
        }
      }
    }

    // Cell click / double-click / hyperlink
    if (auto cell = HitTestCell(pos, m, sx, sy)) {
      std::uint32_t target_r = cell->first;
      std::uint32_t target_c = cell->second;
      const MergedRange* mr = FindMergedRange(ws, target_r, target_c);
      if (mr) {
        target_r = mr->start_row;
        target_c = mr->start_col;
      }
      if (ctrl_or_meta) {
        if (const auto* link = ws.CellAt(target_r, target_c); link && !link->hyperlink.empty()) {
          ControllerAccess::ActivateLink(shared_->controller, link->hyperlink);
          return PointerResult::Handled;
        }
      }
      (void)SelectOrEditCell(target_r, target_c, mr, shift);
      dirty_paint_ = true;
      InvalidatePaint();
      return PointerResult::Handled;
    }
    return PointerResult::Handled;
  }

  PointerResult BeginGridGesture(const PointerEvent& event, const GridViewport& viewport, bool is_touch) {
    const auto& ws = viewport.ws;
    const auto& m = viewport.m;
    const auto& sx = viewport.sx;
    const auto& sy = viewport.sy;
    const auto& cb = viewport.cb;
    const auto& chart_clip = viewport.chart_clip;
    drag_mode_ = DragMode::None;
    drag_pointer_id_.reset();
    touch_pending_.reset();
    if (event.changed_button == PointerButton::Secondary) {
      if (!shared_->FinishEdit(true)) return PointerResult::Handled;
      bool hit_chart = false;
      if (!ws.charts.empty() && chart_clip.Contains(event.position)) {
        for (std::size_t ci = ws.charts.size(); ci-- > 0;) {
          if (ChartCardRect(ws.charts[ci], m, sx, sy).Contains(event.position)) {
            selected_chart_index_ = ci;
            shared_->last_ctx_target = SpreadsheetContextTarget::Chart;
            shared_->last_ctx_row = static_cast<std::uint32_t>(ci);
            shared_->last_ctx_col = 0;
            hit_chart = true;
            break;
          }
        }
      }
      if (hit_chart) {
        InvalidatePaint();
        return PointerResult::Ignored;
      }
      if (event.position.y < m.col_hdr_h && event.position.x >= m.row_hdr_w) {
        const std::uint32_t col = ColAtX(event.position.x, m, sx);
        shared_->last_ctx_target = SpreadsheetContextTarget::ColHeader;
        shared_->last_ctx_row = 1;
        shared_->last_ctx_col = col;
        shared_->controller.Spreadsheet().SelectRange({{1, col}, {m.total_rows, col}});
      } else if (event.position.x < m.row_hdr_w && event.position.y >= m.col_hdr_h) {
        const std::uint32_t row = RowAtY(event.position.y, m, sy);
        shared_->last_ctx_target = SpreadsheetContextTarget::RowHeader;
        shared_->last_ctx_row = row;
        shared_->last_ctx_col = 1;
        shared_->controller.Spreadsheet().SelectRange({{row, 1}, {row, m.total_cols}});
      } else if (auto cell = HitTestCell(event.position, m, sx, sy)) {
        shared_->last_ctx_target = SpreadsheetContextTarget::Cell;
        shared_->last_ctx_row = cell->first;
        shared_->last_ctx_col = cell->second;
        const CellSelection sel = shared_->controller.Spreadsheet().ActiveCellSelection();
        const std::uint32_t r0 = std::min(sel.anchor_row, sel.end_row);
        const std::uint32_t r1 = std::max(sel.anchor_row, sel.end_row);
        const std::uint32_t c0 = std::min(sel.anchor_col, sel.end_col);
        const std::uint32_t c1 = std::max(sel.anchor_col, sel.end_col);
        if (!(cell->first >= r0 && cell->first <= r1 && cell->second >= c0 && cell->second <= c1)) {
          shared_->controller.Spreadsheet().SelectCell(cell->first, cell->second);
        }
      } else {
        const CellSelection sel = shared_->controller.Spreadsheet().ActiveCellSelection();
        shared_->last_ctx_target = SpreadsheetContextTarget::Cell;
        shared_->last_ctx_row = sel.anchor_row;
        shared_->last_ctx_col = sel.anchor_col;
      }
      InvalidatePaint();
      return PointerResult::Ignored;
    }

    if (event.changed_button == PointerButton::Primary || event.changed_button == PointerButton::None) {
      // Draggable Vertical & Horizontal Scrollbars (12px track)
      const Rect vbar = VScrollTrackRect(cb, m);
      if (m.max_scroll_y > 1.0F && vbar.Contains(event.position)) {
        const Rect vthumb = VScrollThumbRect(cb, m, sy);
        if (vthumb.Contains(event.position)) {
          scroll_drag_offset_ = event.position.y - vthumb.y;
        } else {
          scroll_drag_offset_ = vthumb.height * 0.5F;
          const float avail = std::max(1.0F, vbar.height - vthumb.height);
          const float ratio = std::clamp((event.position.y - vbar.y - scroll_drag_offset_) / avail, 0.0F, 1.0F);
          shared_->scroll_y = ratio * m.max_scroll_y;
        }
        drag_mode_ = DragMode::ScrollV;
        drag_pointer_id_ = event.pointer_id;
        SetCursor(PointerCursorKind::Hand);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Capture;
      }
      const Rect hbar = HScrollTrackRect(cb, m);
      if (m.max_scroll_x > 1.0F && hbar.Contains(event.position)) {
        const Rect hthumb = HScrollThumbRect(cb, m, sx);
        if (hthumb.Contains(event.position)) {
          scroll_drag_offset_ = event.position.x - hthumb.x;
        } else {
          scroll_drag_offset_ = hthumb.width * 0.5F;
          const float avail = std::max(1.0F, hbar.width - hthumb.width);
          const float ratio = std::clamp((event.position.x - hbar.x - scroll_drag_offset_) / avail, 0.0F, 1.0F);
          shared_->scroll_x = ratio * m.max_scroll_x;
        }
        drag_mode_ = DragMode::ScrollH;
        drag_pointer_id_ = event.pointer_id;
        SetCursor(PointerCursorKind::Hand);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Capture;
      }

      auto defer_click = [&](bool touch, std::optional<std::size_t> hit_chart = std::nullopt) -> PointerResult {
        touch_pending_ = TouchCellPending{
            .pointer_id = event.pointer_id,
            .down_pos = event.position,
            .last_pos = event.position,
            .shift = event.modifiers.shift,
            .ctrl_or_meta = event.modifiers.control || event.modifiers.meta,
            .is_touch = touch,
            .panning = false,
            .chart_idx = hit_chart,
        };
        return PointerResult::Observe;
      };

      // Floating embedded worksheet charts
      if (!ws.charts.empty() && chart_clip.Contains(event.position)) {
        for (std::size_t ci = ws.charts.size(); ci-- > 0;) {
          const Rect cr = ChartCardRect(ws.charts[ci], m, sx, sy);
          if (!cr.Contains(event.position)) continue;
          const bool is_sel = selected_chart_index_.has_value() && *selected_chart_index_ == ci;
          const bool show_full_btns = cr.width >= 128.0F;
          const Rect close_btn{cr.x + cr.width - 24.0F, cr.y + 5.0F, 18.0F, 18.0F};
          const Rect kind_btn{cr.x + cr.width - 74.0F, cr.y + 5.0F, 46.0F, 18.0F};
          const Rect edit_btn{cr.x + cr.width - 116.0F, cr.y + 5.0F, 38.0F, 18.0F};
          const bool on_btn = is_sel && (close_btn.Contains(event.position) ||
                                         (show_full_btns && (kind_btn.Contains(event.position) || edit_btn.Contains(event.position))));
          if (is_touch) {
            if (shared_->options.editable && !on_btn && selected_chart_index_.has_value() &&
                *selected_chart_index_ == ci &&
                TryStartChartResize(ws, ci, event.pointer_id, event.position, cr, 16.0F)) {
              return PointerResult::Capture;
            }
            return defer_click(true, ci);
          }
          if (!shared_->options.editable || on_btn) return defer_click(false, ci);
          if (!shared_->FinishEdit(true)) return PointerResult::Handled;
          selected_chart_index_ = ci;
          if (TryStartChartResize(ws, ci, event.pointer_id, event.position, cr, 9.0F)) {
            return PointerResult::Capture;
          }
          drag_mode_ = DragMode::MoveChart;
          drag_pointer_id_ = event.pointer_id;
          drag_chart_index_ = ci;
          drag_chart_start_pt_ = event.position;
          drag_chart_orig_x_ = ws.charts[ci].anchor_x_pt;
          drag_chart_orig_y_ = ws.charts[ci].anchor_y_pt;
          drag_chart_live_x_ = drag_chart_orig_x_;
          drag_chart_live_y_ = drag_chart_orig_y_;
          SetCursor(PointerCursorKind::Move);
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Capture;
        }
      }

      // Touch: only active FillHandle captures immediately; all other taps observe on Down
      // so SDK momentum cancel (Down -> Cancel), grid panning, and pinch zoom stay side-effect-free.
      if (is_touch) {
        if (shared_->options.editable && TryStartFillDrag(viewport, event.pointer_id, event.position, 16.0F)) {
          return PointerResult::Capture;
        }
        return defer_click(true);
      }

      if (selected_chart_index_.has_value()) {
        selected_chart_index_.reset();
        dirty_paint_ = true;
      }

      // Mouse non-drag clicks (Formula Reference Pick, select-all corner, AutoFilter badge) defer to Up.
      if ((shared_->options.editable && shared_->controller.Spreadsheet().IsFormulaReferencePickActive() &&
           HitTestCell(event.position, m, sx, sy)) ||
          (event.position.x < m.row_hdr_w && event.position.y < m.col_hdr_h)) {
        return defer_click(false);
      }
      if (shared_->callbacks.on_filter_column) {
        if (auto cell = HitTestCell(event.position, m, sx, sy)) {
          const AutoFilterHeader af = ResolveAutoFilterHeader(ws);
          bool has_filter_btn = af.Matches(cell->first, cell->second);
          if (!has_filter_btn) {
            for (const auto& table : ws.tables) {
              if (table.header && cell->first == table.range.start.row &&
                  cell->second >= table.range.start.col && cell->second <= table.range.end.col) {
                has_filter_btn = true;
                break;
              }
            }
          }
          if (has_filter_btn) {
            const float cx_r = CellRightX(cell->second, m, sx, cell->second <= m.frozen_cols);
            if (event.position.x >= cx_r - 20.0F && event.position.x <= cx_r) return defer_click(false);
          }
        }
      }

      if (!shared_->FinishEdit(true)) return PointerResult::Handled;

      // Mouse column/row headers: divider drags capture immediately (committing resize/auto-fit on Up);
      // header body clicks defer cleanly to Up.
      if (event.position.y < m.col_hdr_h && event.position.x >= m.row_hdr_w) {
        if (shared_->options.editable) {
          if (auto col_edge = HitTestColDivider(event.position.x, m, sx)) {
            drag_mode_ = DragMode::ResizeCol;
            drag_pointer_id_ = event.pointer_id;
            resize_index_ = *col_edge;
            resize_start_coord_ = event.position.x;
            resize_start_extent_ = m.ColWidth(*col_edge);
            live_resize_extent_ = resize_start_extent_;
            SetCursor(PointerCursorKind::ResizeHorizontal);
            dirty_paint_ = true;
            InvalidatePaint();
            return PointerResult::Capture;
          }
        }
        return defer_click(false);
      }
      if (event.position.x < m.row_hdr_w && event.position.y >= m.col_hdr_h) {
        if (shared_->options.editable) {
          if (auto row_edge = HitTestRowDivider(event.position.y, m, sy)) {
            drag_mode_ = DragMode::ResizeRow;
            drag_pointer_id_ = event.pointer_id;
            resize_index_ = *row_edge;
            resize_start_coord_ = event.position.y;
            resize_start_extent_ = m.RowHeight(*row_edge);
            live_resize_extent_ = resize_start_extent_;
            SetCursor(PointerCursorKind::ResizeVertical);
            dirty_paint_ = true;
            InvalidatePaint();
            return PointerResult::Capture;
          }
        }
        return defer_click(false);
      }

      (void)shared_->grid_handle.RequestFocus(false);
      if (shared_->options.editable && TryStartFillDrag(viewport, event.pointer_id, event.position, 7.0F)) {
        return PointerResult::Capture;
      }

      // Mouse cell click / double-click / drag-select
      if (auto cell = HitTestCell(event.position, m, sx, sy)) {
        std::uint32_t target_r = cell->first;
        std::uint32_t target_c = cell->second;
        const MergedRange* mr = FindMergedRange(ws, target_r, target_c);
        if (mr) {
          target_r = mr->start_row;
          target_c = mr->start_col;
        }
        if (event.modifiers.control || event.modifiers.meta) {
          if (const auto* link = ws.CellAt(target_r, target_c); link && !link->hyperlink.empty()) {
            return defer_click(false);
          }
        }
        if (SelectOrEditCell(target_r, target_c, mr, event.modifiers.shift, &drag_anchor_r_, &drag_anchor_c_)) {
          return PointerResult::Handled;
        }
        drag_mode_ = DragMode::SelectRange;
        drag_pointer_id_ = event.pointer_id;
        last_drag_r_ = target_r;
        last_drag_c_ = target_c;
        drag_pos_ = event.position;
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Capture;
      }
    }
    return PointerResult::Ignored;
  }

  PointerResult MoveGridDrag(const PointerEvent& event, const GridViewport& viewport) {
    const auto& m = viewport.m;
    const auto& sx = viewport.sx;
    const auto& sy = viewport.sy;
    const auto& cb = viewport.cb;
    drag_pos_ = event.position;
    switch (drag_mode_) {
      case DragMode::ScrollV: {
        const Rect vbar = VScrollTrackRect(cb, m);
        const Rect vthumb = VScrollThumbRect(cb, m, sy);
        const float avail = std::max(1.0F, vbar.height - vthumb.height);
        const float ratio = std::clamp((event.position.y - vbar.y - scroll_drag_offset_) / avail, 0.0F, 1.0F);
        shared_->scroll_y = ratio * m.max_scroll_y;
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      case DragMode::ScrollH: {
        const Rect hbar = HScrollTrackRect(cb, m);
        const Rect hthumb = HScrollThumbRect(cb, m, sx);
        const float avail = std::max(1.0F, hbar.width - hthumb.width);
        const float ratio = std::clamp((event.position.x - hbar.x - scroll_drag_offset_) / avail, 0.0F, 1.0F);
        shared_->scroll_x = ratio * m.max_scroll_x;
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      case DragMode::MoveChart: {
        const double dx = static_cast<double>(event.position.x - drag_chart_start_pt_.x) * 0.75 / m.zoom;
        const double dy = static_cast<double>(event.position.y - drag_chart_start_pt_.y) * 0.75 / m.zoom;
        drag_chart_live_x_ = std::max(4.0, drag_chart_orig_x_ + dx);
        drag_chart_live_y_ = std::max(4.0, drag_chart_orig_y_ + dy);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      case DragMode::ResizeChartE:
      case DragMode::ResizeChartS:
      case DragMode::ResizeChartSE: {
        const double dx = static_cast<double>(event.position.x - drag_chart_start_pt_.x) * 0.75 / m.zoom;
        const double dy = static_cast<double>(event.position.y - drag_chart_start_pt_.y) * 0.75 / m.zoom;
        if (drag_mode_ == DragMode::ResizeChartE || drag_mode_ == DragMode::ResizeChartSE) {
          drag_chart_live_w_ = std::clamp(drag_chart_orig_w_ + dx, 220.0, 960.0);
        }
        if (drag_mode_ == DragMode::ResizeChartS || drag_mode_ == DragMode::ResizeChartSE) {
          drag_chart_live_h_ = std::clamp(drag_chart_orig_h_ + dy, 150.0, 640.0);
        }
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      case DragMode::ResizeCol: {
        live_resize_extent_ = std::clamp(resize_start_extent_ + (event.position.x - resize_start_coord_),
                                         36.0F * m.zoom, 480.0F * m.zoom);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      case DragMode::ResizeRow: {
        live_resize_extent_ = std::clamp(resize_start_extent_ + (event.position.y - resize_start_coord_),
                                         24.0F * m.zoom, 320.0F * m.zoom);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      case DragMode::FillHandle: {
        const std::uint32_t r = RowAtY(event.position.y, m, sy);
        const std::uint32_t c = ColAtX(event.position.x, m, sx);
        if (r != last_drag_r_ || c != last_drag_c_) {
          last_drag_r_ = r;
          last_drag_c_ = c;
          UpdateFillTarget(r, c);
          dirty_paint_ = true;
          InvalidatePaint();
        }
        return PointerResult::Handled;
      }
      case DragMode::SelectRange: {
        const std::uint32_t r = RowAtY(event.position.y, m, sy);
        const std::uint32_t c = ColAtX(event.position.x, m, sx);
        if (r != last_drag_r_ || c != last_drag_c_) {
          last_drag_r_ = r;
          last_drag_c_ = c;
          shared_->controller.Spreadsheet().SelectRange({{drag_anchor_r_, drag_anchor_c_}, {r, c}});
          dirty_paint_ = true;
          InvalidatePaint();
        }
        return PointerResult::Handled;
      }
      case DragMode::None: break;
    }
    return PointerResult::Ignored;
  }

  PointerResult FinishGridDrag(ViewNode& node, const PointerEvent& event, const GridViewport& viewport) {
    const auto& ws = viewport.ws;
    const auto& m = viewport.m;
    const auto& sx = viewport.sx;
    const auto& sy = viewport.sy;
    const DragMode finished = drag_mode_;
    drag_mode_ = DragMode::None;
    drag_pointer_id_.reset();
    if (event.type == PointerEventType::Up) {
      if (finished == DragMode::ResizeCol && resize_index_ > 0) {
        if (std::fabs(live_resize_extent_ - resize_start_extent_) > 0.5F) {
          shared_->controller.Spreadsheet().ResizeSheetColumn(resize_index_, static_cast<double>(live_resize_extent_ / m.zoom));
        } else {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_hdr_click_time_).count();
          const bool is_double = (ms < 420.0 && last_hdr_click_col_ == resize_index_);
          last_hdr_click_time_ = now;
          last_hdr_click_col_ = resize_index_;
          if (is_double) shared_->controller.Spreadsheet().AutoFitSheetColumn(resize_index_);
        }
      } else if (finished == DragMode::ResizeRow && resize_index_ > 0) {
        if (std::fabs(live_resize_extent_ - resize_start_extent_) > 0.5F) {
          shared_->controller.Spreadsheet().ResizeSheetRow(resize_index_, live_resize_extent_ * 0.75 / m.zoom);
        } else {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_row_hdr_click_time_).count();
          const bool is_double = (ms < 420.0 && last_row_hdr_click_row_ == resize_index_);
          last_row_hdr_click_time_ = now;
          last_row_hdr_click_row_ = resize_index_;
          if (is_double) shared_->controller.Spreadsheet().AutoFitSheetRow(resize_index_);
        }
      } else if (finished == DragMode::MoveChart) {
        if (std::fabs(drag_chart_live_x_ - drag_chart_orig_x_) > 1.0 ||
            std::fabs(drag_chart_live_y_ - drag_chart_orig_y_) > 1.0) {
          shared_->controller.Spreadsheet().MoveSheetChart(drag_chart_index_, drag_chart_live_x_, drag_chart_live_y_);
        } else if (drag_chart_index_ < ws.charts.size()) {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_chart_click_time_).count();
          const bool is_double = (ms < 420.0 && last_chart_click_idx_.has_value() && *last_chart_click_idx_ == drag_chart_index_);
          last_chart_click_time_ = now;
          last_chart_click_idx_ = drag_chart_index_;
          if (is_double && shared_->callbacks.on_edit_chart) {
            const Rect cr = ChartCardRect(ws.charts[drag_chart_index_], m, sx, sy);
            shared_->callbacks.on_edit_chart(
                drag_chart_index_,
                node.LocalToWindow(Point{std::max(m.row_hdr_w, cr.x), std::max(m.col_hdr_h, cr.y + 30.0F)}));
          }
        }
      } else if (finished == DragMode::ResizeChartE || finished == DragMode::ResizeChartS ||
                 finished == DragMode::ResizeChartSE) {
        if (std::fabs(drag_chart_live_w_ - drag_chart_orig_w_) > 1.0 ||
            std::fabs(drag_chart_live_h_ - drag_chart_orig_h_) > 1.0) {
          shared_->controller.Spreadsheet().ResizeSheetChart(drag_chart_index_, drag_chart_live_w_, drag_chart_live_h_);
        }
      } else if (finished == DragMode::FillHandle) {
        if (fill_dst_r0_ != fill_src_r0_ || fill_dst_r1_ != fill_src_r1_ ||
            fill_dst_c0_ != fill_src_c0_ || fill_dst_c1_ != fill_src_c1_) {
          shared_->controller.Spreadsheet().AutoFill({{fill_src_r0_, fill_src_c0_}, {fill_src_r1_, fill_src_c1_}}, {{fill_dst_r0_, fill_dst_c0_}, {fill_dst_r1_, fill_dst_c1_}});
        }
      }
    }
    if (event.type == PointerEventType::Cancel) {
      SetCursor(PointerCursorKind::Default);
    } else {
      last_hover_pos_ = event.position;
      SetCursor(ResolveHoverCursor(event.position, ws, m, sx, sy));
    }
    dirty_paint_ = true;
    InvalidatePaint();
    return PointerResult::Handled;
  }

  struct GridPainter {
    const SpreadsheetGridExtension& grid;
    PaintContext& paint;
    const std::shared_ptr<const OfficeDocument>& doc;
    const Worksheet& ws;
    std::size_t s_idx;
    const GridMetrics& m;
    Rect bounds;
    float sx;
    float sy;
    const std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>& row_lookup;
    const GridPalette pal = ResolveGridPalette(grid.shared_->controller.ThemeMode(),
                                               grid.shared_->controller.Spreadsheet().ShowGridLines());
    const bool is_dark = pal.is_dark;
    const Color surface_bg = pal.surface_bg;
    const Color accent = pal.accent;
    const Color accent_soft = pal.accent_soft;
    const Color accent_ink = pal.accent_ink;
    const Color hdr_bg = pal.hdr_bg;
    const Color border_strong = pal.border_strong;
    const Color cell_border_default = pal.cell_border_default;
    const Color grid_col = pal.grid_col;
    const Color ink = pal.ink;
    const Color ink_sec = pal.ink_sec;
    const bool show_formulas = grid.shared_->controller.Spreadsheet().ShowFormulas();

    const CellSelection sel = grid.shared_->controller.Spreadsheet().ActiveCellSelection();
    const std::uint32_t sel_r0 = std::min(sel.anchor_row, sel.end_row);
    const std::uint32_t sel_r1 = std::max(sel.anchor_row, sel.end_row);
    const std::uint32_t sel_c0 = std::min(sel.anchor_col, sel.end_col);
    const std::uint32_t sel_c1 = std::max(sel.anchor_col, sel.end_col);
    const StrokeStyle line1{.width = 1.0F};
    const StrokeStyle line2{.width = 2.0F};

    std::unordered_map<std::uint64_t, const SparklineGroup*> sparkline_map;
    std::unordered_map<std::uint32_t, std::uint8_t> row_outline_map;
    const bool has_cf_precomp = (grid.cf_precomp_.doc_ptr == doc.get() && grid.cf_precomp_.sheet_idx == s_idx &&
                                 grid.cf_precomp_.rule_minmax.size() == ws.conditional_rules.size());
    const AutoFilterHeader af_hdr = ResolveAutoFilterHeader(ws);
    const bool has_autofilter = af_hdr.active;

    std::vector<CellText> cell_text;
    const float body_x = m.row_hdr_w + m.frozen_w;
    const float body_y = m.col_hdr_h + m.frozen_h;
    const std::uint32_t first_vis_r = grid.RowAtY(body_y, m, sy);
    const std::uint32_t last_vis_r = std::min(m.total_rows, grid.RowAtY(bounds.height + 40.0F, m, sy) + 1);
    const std::uint32_t first_vis_c = grid.ColAtX(body_x, m, sx);
    const std::uint32_t last_vis_c = std::min(m.total_cols, grid.ColAtX(bounds.width + 60.0F, m, sx) + 1);

    void BuildIndexes() {
      for (const auto& sg : ws.sparklines) {
        if (auto tgt = CellAddress::Parse(sg.target_cell)) {
          const std::uint64_t key = (static_cast<std::uint64_t>(tgt->row) << 32) | tgt->col;
          sparkline_map[key] = &sg;
        }
      }
      for (const auto& sr : ws.rows) {
        if (sr.outline_level > 0) row_outline_map[sr.row_index] = sr.outline_level;
      }
    }

    const OfficeCell* Lookup(std::uint32_t r, std::uint32_t c) {
      return LookupCell(ws, row_lookup.get(), r, c);
    }

    static void DrawStyledBorder(PaintContext& pc, Point a, Point b, CellBorderStyle st, Color col) {
      if (st == CellBorderStyle::None) return;
      if (st == CellBorderStyle::Medium) {
        pc.DrawLine(a, b, col, StrokeStyle{.width = 2.0F});
      } else if (st == CellBorderStyle::Thick) {
        pc.DrawLine(a, b, col, StrokeStyle{.width = 3.0F});
      } else if (st == CellBorderStyle::Dashed) {
        const float dx = b.x - a.x;
        const float dy = b.y - a.y;
        const float len = std::hypot(dx, dy);
        if (len < 1.0F) return;
        const float ux = dx / len;
        const float uy = dy / len;
        const StrokeStyle thin{.width = 1.25F};
        for (float d = 0.0F; d < len; d += 7.0F) {
          const float d2 = std::min(len, d + 4.0F);
          pc.DrawLine({a.x + ux * d, a.y + uy * d}, {a.x + ux * d2, a.y + uy * d2}, col, thin);
        }
      } else if (st == CellBorderStyle::Double) {
        const float dx = b.x - a.x;
        const float dy = b.y - a.y;
        const float len = std::hypot(dx, dy);
        if (len < 1.0F) return;
        const float nx = -dy / len * 1.15F;
        const float ny = dx / len * 1.15F;
        const StrokeStyle thin{.width = 1.0F};
        pc.DrawLine({a.x - nx, a.y - ny}, {b.x - nx, b.y - ny}, col, thin);
        pc.DrawLine({a.x + nx, a.y + ny}, {b.x + nx, b.y + ny}, col, thin);
      } else {
        pc.DrawLine(a, b, col, StrokeStyle{.width = 1.25F});
      }
    }

    void DrawCell(std::uint32_t r, std::uint32_t c, float x, float y, float w, float h, bool is_merged) {
      if (w <= 0 || h <= 0) return;
      const OfficeCell* cell = Lookup(r, c);
      ResolvedCellVisual vis = grid.ResolveCellVisual(ws, m, pal, row_lookup.get(), grid.cf_precomp_, has_cf_precomp,
                                                 show_formulas, af_hdr, r, c, x, y, w, h,
                                                 is_merged, cell);

      const bool custom_bg = (vis.bg_col != surface_bg);
      if (is_merged || custom_bg) {
        paint.DrawRect({x, y, w, h}, vis.bg_col);
      }
      if (vis.cf_databar && vis.cf_databar->first > 0.005F && w > 6.0F && h > 6.0F) {
        const float bw = (w - 4.0F) * vis.cf_databar->first;
        const Rect bar_r{x + 2.0F, y + 3.0F, bw, h - 6.0F};
        paint.DrawRect(bar_r, vis.cf_databar->second, CornerRadii{1.0F});
        paint.DrawBorder(bar_r, Color{vis.cf_databar->second.red, vis.cf_databar->second.green,
                                      vis.cf_databar->second.blue, 0.78F},
                         StrokeStyle{.width = 0.85F}, CornerRadii{1.0F});
      }
      if (vis.cf_icon_col && w > 14.0F && h > 10.0F) {
        const float d = std::min(8.5F * m.zoom, h - 6.0F);
        const Rect ic{x + 4.0F, y + (h - d) * 0.5F, d, d};
        paint.DrawRect(ic, *vis.cf_icon_col, CornerRadii{d * 0.5F});
        paint.DrawBorder(ic, Color::Rgb(0, 0, 0, 0.22F), StrokeStyle{.width = 0.7F}, CornerRadii{d * 0.5F});
      }
      if (grid_col.alpha > 0.01F && (is_merged || custom_bg)) {
        paint.DrawLine({x + w - 0.5F, y}, {x + w - 0.5F, y + h}, grid_col, line1);
        paint.DrawLine({x, y + h - 0.5F}, {x + w, y + h - 0.5F}, grid_col, line1);
        if (is_merged) {
          paint.DrawLine({x, y}, {x + w, y}, grid_col, line1);
          paint.DrawLine({x, y}, {x, y + h}, grid_col, line1);
        }
      }
      if (vis.table_border) paint.DrawBorder({x, y, w, h}, *vis.table_border, line1);
      if (auto sp_it = sparkline_map.find((static_cast<std::uint64_t>(r) << 32) | c);
          sp_it != sparkline_map.end() && w > 12.0F && h > 8.0F) {
        const SparklineGroup& sg = *sp_it->second;
        if (auto srng = CellAddress::ParseRange(sg.data_range)) {
          std::vector<double> vals;
          const std::uint32_t dr0 = std::min(srng->start.row, srng->end.row);
          const std::uint32_t dr1 = std::max(srng->start.row, srng->end.row);
          const std::uint32_t dc0 = std::min(srng->start.col, srng->end.col);
          const std::uint32_t dc1 = std::max(srng->start.col, srng->end.col);
          for (std::uint32_t rr = dr0; rr <= dr1 && vals.size() < 256; ++rr) {
            for (std::uint32_t cc = dc0; cc <= dc1 && vals.size() < 256; ++cc) {
              if (const OfficeCell* sc = Lookup(rr, cc); sc && sc->numeric_value.has_value()) {
                vals.push_back(*sc->numeric_value);
              }
            }
          }
          if (!vals.empty()) {
            double vmin = vals.front(), vmax = vals.front();
            for (double v : vals) {
              vmin = std::min(vmin, v);
              vmax = std::max(vmax, v);
            }
            const float pad_x = 4.0F;
            const float pad_y = 3.0F;
            const float pw = std::max(4.0F, w - pad_x * 2.0F);
            const float ph = std::max(4.0F, h - pad_y * 2.0F);
            const Color pos_c = ParseHexColor(sg.color_rgb, Color::Rgb(37, 99, 235));
            const Color neg_c = ParseHexColor(sg.negative_color_rgb, Color::Rgb(220, 38, 38));
            if (sg.kind == SparklineKind::Line) {
              const double span = (vmax > vmin) ? (vmax - vmin) : 1.0;
              const float step_x = (vals.size() > 1) ? (pw / static_cast<float>(vals.size() - 1)) : 0.0F;
              for (std::size_t i = 1; i < vals.size(); ++i) {
                const float x0 = x + pad_x + static_cast<float>(i - 1) * step_x;
                const float x1 = x + pad_x + static_cast<float>(i) * step_x;
                const float y0 = y + pad_y + ph * (1.0F - static_cast<float>((vals[i - 1] - vmin) / span));
                const float y1 = y + pad_y + ph * (1.0F - static_cast<float>((vals[i] - vmin) / span));
                paint.DrawLine({x0, y0}, {x1, y1}, pos_c, StrokeStyle{.width = 1.4F});
              }
            } else if (sg.kind == SparklineKind::Column) {
              const double lo = std::min(0.0, vmin);
              const double hi = std::max(0.0, vmax);
              const double span = (hi > lo) ? (hi - lo) : 1.0;
              const float zero_y = y + pad_y + ph * static_cast<float>(hi / span);
              const float bw = std::max(1.5F, pw / static_cast<float>(vals.size()) - 1.5F);
              for (std::size_t i = 0; i < vals.size(); ++i) {
                const float bx = x + pad_x + static_cast<float>(i) * (pw / static_cast<float>(vals.size()));
                const float by = y + pad_y + ph * static_cast<float>((hi - vals[i]) / span);
                const float top_y = std::min(by, zero_y);
                const float bh = std::max(1.0F, std::fabs(zero_y - by));
                paint.DrawRect({bx, top_y, bw, bh}, vals[i] < 0.0 ? neg_c : pos_c);
              }
            } else {
              const float mid_y = y + pad_y + ph * 0.5F;
              const float bw = std::max(1.5F, pw / static_cast<float>(vals.size()) - 1.5F);
              for (std::size_t i = 0; i < vals.size(); ++i) {
                if (std::fabs(vals[i]) < 1e-12) continue;
                const float bx = x + pad_x + static_cast<float>(i) * (pw / static_cast<float>(vals.size()));
                const bool pos = vals[i] > 0.0;
                paint.DrawRect({bx, pos ? (y + pad_y) : mid_y, bw, ph * 0.45F}, pos ? pos_c : neg_c);
              }
            }
          }
        }
      }
      if (vis.text.has_value()) {
        cell_text.push_back(std::move(*vis.text));
      }
      if (cell) {
        // Excel-style top-left corner error triangle on formula errors (#SPILL!, #REF!, #DIV/0!, #VALUE!, etc.)
        if (cell->type == CellValueType::Error) {
          const Color tri_col = (cell->DisplayText() == "#SPILL!")
                                    ? Color::Rgb(217, 119, 6)
                                    : Color::Rgb(33, 115, 70);
          Path tri;
          tri.MoveTo({x + 0.5F, y + 0.5F});
          tri.LineTo({x + 7.5F, y + 0.5F});
          tri.LineTo({x + 0.5F, y + 7.5F});
          tri.Close();
          paint.FillPath(tri, tri_col);
        }
        // Excel-style top-right corner red triangle on cells with comments/notes
        if (!cell->comment.empty()) {
          Path ctri;
          ctri.MoveTo({x + w - 0.5F, y + 0.5F});
          ctri.LineTo({x + w - 7.5F, y + 0.5F});
          ctri.LineTo({x + w - 0.5F, y + 7.5F});
          ctri.Close();
          paint.FillPath(ctri, Color::Rgb(220, 38, 38));
        }
        // Explicit user cell borders (thin/medium/thick/dashed/double + diagonal) drawn over gridlines
        const CellBorderStyle bt = cell->EffectiveBorderTop();
        const CellBorderStyle bb = cell->EffectiveBorderBottom();
        const CellBorderStyle bl = cell->EffectiveBorderLeft();
        const CellBorderStyle br = cell->EffectiveBorderRight();
        const CellBorderStyle bdd = cell->border_diag_down_style;
        const CellBorderStyle bdu = cell->border_diag_up_style;
        if (bt != CellBorderStyle::None || bb != CellBorderStyle::None ||
            bl != CellBorderStyle::None || br != CellBorderStyle::None ||
            bdd != CellBorderStyle::None || bdu != CellBorderStyle::None) {
          const Color bc = cell->border_rgb.empty() ? cell_border_default
                                                    : ParseHexColor(cell->border_rgb, cell_border_default);
          DrawStyledBorder(paint, {x, y + 0.5F}, {x + w, y + 0.5F}, bt, bc);
          DrawStyledBorder(paint, {x, y + h - 0.5F}, {x + w, y + h - 0.5F}, bb, bc);
          DrawStyledBorder(paint, {x + 0.5F, y}, {x + 0.5F, y + h}, bl, bc);
          DrawStyledBorder(paint, {x + w - 0.5F, y}, {x + w - 0.5F, y + h}, br, bc);
          DrawStyledBorder(paint, {x + 0.5F, y + 0.5F}, {x + w - 0.5F, y + h - 0.5F}, bdd, bc);
          DrawStyledBorder(paint, {x + 0.5F, y + h - 0.5F}, {x + w - 0.5F, y + 0.5F}, bdu, bc);
        }
      }
      if (vis.show_af_btn) {
        const bool is_filtered = (ws.active_column_filters.find(c) != ws.active_column_filters.end());
        const float bw = std::clamp(15.0F * m.zoom, 11.0F, std::max(11.0F, w - 4.0F));
        const float bh = std::clamp(15.0F * m.zoom, 11.0F, std::max(11.0F, h - 3.0F));
        const Rect btn{x + w - bw - 2.0F, y + h - bh - 2.0F, bw, bh};
        paint.DrawRect(btn, is_filtered ? accent_soft : hdr_bg, CornerRadii{2.0F});
        paint.DrawBorder(btn, is_filtered ? accent : border_strong, line1, CornerRadii{2.0F});
        const Color glyph_c = is_filtered ? accent : ink_sec;
        const float cx = btn.x + btn.width * 0.5F;
        const float cy = btn.y + btn.height * 0.5F;
        Path chev;
        chev.MoveTo({cx - bw * 0.24F, cy - bh * 0.12F});
        chev.LineTo({cx + bw * 0.24F, cy - bh * 0.12F});
        chev.LineTo({cx, cy + bh * 0.20F});
        chev.Close();
        paint.FillPath(chev, glyph_c);
      }
    }

    void DrawQuadrant(std::uint32_t r_start, std::uint32_t r_end, std::uint32_t c_start, std::uint32_t c_end,
                      bool is_frozen_r, bool is_frozen_c) {
      if (r_start > r_end || c_start > c_end) return;
      // Draw quadrant gridlines in O(rows + cols) instead of O(rows * cols);
      // colored cells and merged ranges paint over gridlines and redraw their own outer edges.
      if (grid_col.alpha > 0.01F) {
        const float qx0 = grid.CellLeftX(c_start, m, sx, is_frozen_c);
        const float qx1 = grid.CellRightX(c_end, m, sx, is_frozen_c);
        const float qy0 = grid.CellTopY(r_start, m, sy, is_frozen_r);
        const float qy1 = grid.CellBottomY(r_end, m, sy, is_frozen_r);
        if (qx1 > qx0 && qy1 > qy0) {
          for (std::uint32_t c = c_start; c <= c_end; ++c) {
            const float lx = grid.CellRightX(c, m, sx, is_frozen_c) - 0.5F;
            paint.DrawLine({lx, qy0}, {lx, qy1}, grid_col, line1);
          }
          for (std::uint32_t r = r_start; r <= r_end; ++r) {
            if (m.RowHeight(r) <= 0.1F) continue;
            const float ly = grid.CellBottomY(r, m, sy, is_frozen_r) - 0.5F;
            paint.DrawLine({qx0, ly}, {qx1, ly}, grid_col, line1);
          }
        }
      }
      const bool fast_skip_empty = ws.tables.empty() && sparkline_map.empty() && !has_autofilter;
      for (std::uint32_t r = r_start; r <= r_end; ++r) {
        const float rh = m.RowHeight(r);
        if (rh <= 0.1F) continue;
        const float y = grid.CellTopY(r, m, sy, is_frozen_r);
        const bool row_has_cells = (row_lookup && row_lookup->find(r) != row_lookup->end());
        if (fast_skip_empty && !row_has_cells) continue;
        for (std::uint32_t c = c_start; c <= c_end; ++c) {
          if (!ws.merged_ranges.empty() && FindMergedRange(ws, r, c)) {
            // Skip subordinate cells; merged spans are painted in a second pass over the quadrant
            continue;
          }
          const float x = grid.CellLeftX(c, m, sx, is_frozen_c);
          DrawCell(r, c, x, y, m.ColWidth(c), rh, false);
        }
      }
      // Second pass: paint merged cell regions overlapping this quadrant
      for (const auto& mr : ws.merged_ranges) {
        if (mr.end_row < r_start || mr.start_row > r_end || mr.end_col < c_start || mr.start_col > c_end) continue;
        const float x0 = grid.CellLeftX(mr.start_col, m, sx, is_frozen_c);
        const float x1 = grid.CellRightX(mr.end_col, m, sx, is_frozen_c);
        const float y0 = grid.CellTopY(mr.start_row, m, sy, is_frozen_r);
        const float y1 = grid.CellBottomY(mr.end_row, m, sy, is_frozen_r);
        if (x1 > x0 && y1 > y0) {
          DrawCell(mr.start_row, mr.start_col, x0, y0, x1 - x0, y1 - y0, true);
        }
      }
      // Paint after cell backgrounds so neighbouring blank cells can carry overflowing text.
      for (auto& text : cell_text) {
        if (text.rotation_deg == 0 || text.rotation_deg == 255) {
          if (auto it = grid.text_cache_.find(text.key); it != grid.text_cache_.end()) {
            const bool fits = (it->second.min_x >= -0.5F &&
                               it->second.max_x <= text.rect.width + 0.5F &&
                               it->second.height <= text.rect.height + 0.5F &&
                               text.clip_rect.x <= text.rect.x + 0.01F &&
                               text.clip_rect.x + text.clip_rect.width >= text.rect.x + text.rect.width - 0.01F &&
                               text.clip_rect.y <= text.rect.y + 0.01F &&
                               text.clip_rect.y + text.clip_rect.height >= text.rect.y + text.rect.height - 0.01F);
            float ty = text.rect.y;
            if (text.options.vertical_align == TextVerticalAlign::Center) {
              ty = text.rect.y + (text.rect.height - it->second.height) * 0.5F;
            } else if (text.options.vertical_align == TextVerticalAlign::Bottom) {
              ty = text.rect.y + text.rect.height - it->second.height;
            }
            if (!fits) paint.PushClip(text.clip_rect);
            paint.DrawText({text.rect.x, ty}, it->second.layout);
            if (!fits) paint.PopClip();
            continue;
          }
        }
        paint.PushClip(text.clip_rect);
        if (text.rotation_deg != 0 && text.rotation_deg != 255) {
          const float rad = -static_cast<float>(text.rotation_deg) * 3.14159265F / 180.0F;
          const float cs = std::cos(rad);
          const float sn = std::sin(rad);
          const float cx = text.rect.x + text.rect.width * 0.5F;
          const float cy = text.rect.y + text.rect.height * 0.5F;
          const Transform2D rot{
              .m11 = cs, .m12 = sn,
              .m21 = -sn, .m22 = cs,
              .translate_x = cx - cx * cs + cy * sn,
              .translate_y = cy - cx * sn - cy * cs,
          };
          paint.PushTransform(rot);
          grid.DrawCachedText(paint, text.rect, text.key, text.style, text.options);
          paint.PopTransform();
        } else {
          grid.DrawCachedText(paint, text.rect, text.key, text.style, text.options);
        }
        paint.PopClip();
      }
      cell_text.clear();
    }

    void DrawSelection(const Rect& clip_rect, bool is_frozen_r, bool is_frozen_c) {
      paint.PushClip(clip_rect);
      // Highlight all search matches on the active worksheet
      const auto search_matches = grid.shared_->controller.SearchMatches();
      if (!search_matches.empty()) {
        const std::size_t active_idx = grid.shared_->controller.ActiveSearchMatchIndex();
        const std::size_t active_sh = grid.shared_->controller.Spreadsheet().ActiveSheetIndex();
        for (std::size_t mi = 0; mi < search_matches.size(); ++mi) {
          const auto& sm = search_matches[mi];
          if (sm.sheet_index != active_sh || sm.row == 0 || sm.col == 0) continue;
          const float mx0 = grid.CellLeftX(sm.col, m, sx, is_frozen_c);
          const float mx1 = grid.CellRightX(sm.col, m, sx, is_frozen_c);
          const float my0 = grid.CellTopY(sm.row, m, sy, is_frozen_r);
          const float my1 = grid.CellBottomY(sm.row, m, sy, is_frozen_r);
          const Rect mr{mx0, my0, mx1 - mx0, my1 - my0};
          if (!mr.Intersects(clip_rect)) continue;
          const bool is_active = (mi == active_idx);
          paint.DrawRect(mr, is_active ? Color::Rgb(249, 115, 22, 0.28F) : Color::Rgb(250, 204, 21, 0.26F));
          if (is_active) {
            paint.DrawBorder(mr, Color::Rgb(234, 88, 12), line2);
          }
        }
      }
      // Excel-style thin blue outer bounding frame around an active dynamic-array spill region
      if (const OfficeCell* ac = Lookup(sel.anchor_row, sel.anchor_col)) {
        const auto is_spill_member = [&](std::uint32_t rr, std::uint32_t cc) {
          const OfficeCell* c = Lookup(rr, cc);
          return c && c->is_spilled;
        };
        const bool in_spill = ac->is_spilled ||
                              (!ac->formula.empty() &&
                               (is_spill_member(sel.anchor_row + 1, sel.anchor_col) ||
                                is_spill_member(sel.anchor_row, sel.anchor_col + 1)));
        if (in_spill) {
          std::uint32_t sp_r0 = sel.anchor_row;
          std::uint32_t sp_c0 = sel.anchor_col;
          while (sp_r0 > 1 && is_spill_member(sp_r0, sp_c0) &&
                 (is_spill_member(sp_r0 - 1, sp_c0) ||
                  (Lookup(sp_r0 - 1, sp_c0) && !Lookup(sp_r0 - 1, sp_c0)->formula.empty()))) {
            --sp_r0;
          }
          if (!Lookup(sp_r0, sp_c0) || Lookup(sp_r0, sp_c0)->formula.empty()) {
            while (sp_c0 > 1 && is_spill_member(sp_r0, sp_c0) &&
                   (is_spill_member(sp_r0, sp_c0 - 1) ||
                    (Lookup(sp_r0, sp_c0 - 1) && !Lookup(sp_r0, sp_c0 - 1)->formula.empty()))) {
              --sp_c0;
            }
          }
          std::uint32_t sp_r1 = sp_r0;
          std::uint32_t sp_c1 = sp_c0;
          while (sp_r1 < m.total_rows && is_spill_member(sp_r1 + 1, sp_c0)) ++sp_r1;
          while (sp_c1 < m.total_cols && is_spill_member(sp_r0, sp_c1 + 1)) ++sp_c1;
          if (sp_r1 > sp_r0 || sp_c1 > sp_c0) {
            const Rect sp_rect{grid.CellLeftX(sp_c0, m, sx, is_frozen_c), grid.CellTopY(sp_r0, m, sy, is_frozen_r),
                               grid.CellRightX(sp_c1, m, sx, is_frozen_c) - grid.CellLeftX(sp_c0, m, sx, is_frozen_c),
                               grid.CellBottomY(sp_r1, m, sy, is_frozen_r) - grid.CellTopY(sp_r0, m, sy, is_frozen_r)};
            if (sp_rect.Intersects(clip_rect)) {
              paint.DrawRect(sp_rect, Color::Rgb(59, 130, 246, 0.045F));
              paint.DrawBorder({sp_rect.x + 0.5F, sp_rect.y + 0.5F,
                                std::max(0.0F, sp_rect.width - 1.0F), std::max(0.0F, sp_rect.height - 1.0F)},
                               Color::Rgb(59, 130, 246, 0.88F), StrokeStyle{.width = 1.5F});
            }
          }
        }
      }
      const float x0 = grid.CellLeftX(sel_c0, m, sx, is_frozen_c);
      const float x1 = grid.CellRightX(sel_c1, m, sx, is_frozen_c);
      const float y0 = grid.CellTopY(sel_r0, m, sy, is_frozen_r);
      const float y1 = grid.CellBottomY(sel_r1, m, sy, is_frozen_r);
      const Rect sr{x0, y0, x1 - x0, y1 - y0};
      if (sr.Intersects(clip_rect)) {
        const bool multi = (sel_r1 > sel_r0 || sel_c1 > sel_c0);
        if (multi) {
          const Color tint{accent.red, accent.green, accent.blue, 0.11F};
          const float ax0 = grid.CellLeftX(sel.anchor_col, m, sx, is_frozen_c);
          const float ax1 = grid.CellRightX(sel.anchor_col, m, sx, is_frozen_c);
          const float ay0 = grid.CellTopY(sel.anchor_row, m, sy, is_frozen_r);
          const float ay1 = grid.CellBottomY(sel.anchor_row, m, sy, is_frozen_r);
          // Shade selected range around the anchor cell so anchor text stays 100% crisp
          if (ay0 > sr.y) paint.DrawRect({sr.x, sr.y, sr.width, ay0 - sr.y}, tint);
          if (ay1 < sr.y + sr.height) paint.DrawRect({sr.x, ay1, sr.width, sr.y + sr.height - ay1}, tint);
          if (ax0 > sr.x) paint.DrawRect({sr.x, ay0, ax0 - sr.x, ay1 - ay0}, tint);
          if (ax1 < sr.x + sr.width) paint.DrawRect({ax1, ay0, sr.x + sr.width - ax1, ay1 - ay0}, tint);
        }
        paint.DrawBorder({sr.x + 0.5F, sr.y + 0.5F, std::max(0.0F, sr.width - 1.0F), std::max(0.0F, sr.height - 1.0F)},
                         accent, line2);
        // Bottom-right Fill Handle square (centered on corner vertex like Excel)
        paint.DrawRect({sr.x + sr.width - 4.0F, sr.y + sr.height - 4.0F, 6.5F, 6.5F}, accent);
        paint.DrawBorder({sr.x + sr.width - 4.0F, sr.y + sr.height - 4.0F, 6.5F, 6.5F}, surface_bg, line1);
      }
      // Colored formula-reference highlights while editing a formula in the formula bar
      if (grid.shared_->controller.Spreadsheet().IsFormulaReferencePickActive()) {
        const std::string draft = grid.shared_->controller.Spreadsheet().ActiveFormulaDraft();
        static constexpr std::array<Color, 5> kRefCols = {
            Color::Rgb(37, 99, 235), Color::Rgb(220, 38, 38), Color::Rgb(147, 51, 234),
            Color::Rgb(217, 119, 6), Color::Rgb(13, 148, 136)};
        std::size_t color_idx = 0;
        std::size_t p = 0;
        while (p < draft.size()) {
          if (draft[p] == '$' || std::isalpha(static_cast<unsigned char>(draft[p]))) {
            const std::size_t start = p;
            while (p < draft.size() && (std::isalnum(static_cast<unsigned char>(draft[p])) || draft[p] == '$' || draft[p] == ':')) ++p;
            const std::string_view tok(draft.data() + start, p - start);
            if (const auto range = CellAddress::ParseRange(tok)) {
              const auto rr0 = std::min(range->start.row, range->end.row);
              const auto rr1 = std::max(range->start.row, range->end.row);
              const auto cc0 = std::min(range->start.col, range->end.col);
              const auto cc1 = std::max(range->start.col, range->end.col);
              const Rect rr{grid.CellLeftX(cc0, m, sx, is_frozen_c), grid.CellTopY(rr0, m, sy, is_frozen_r),
                            grid.CellRightX(cc1, m, sx, is_frozen_c) - grid.CellLeftX(cc0, m, sx, is_frozen_c),
                            grid.CellBottomY(rr1, m, sy, is_frozen_r) - grid.CellTopY(rr0, m, sy, is_frozen_r)};
              if (rr.Intersects(clip_rect)) {
                const Color rc = kRefCols[color_idx % kRefCols.size()];
                paint.DrawRect(rr, Color{rc.red, rc.green, rc.blue, 0.12F});
                paint.DrawBorder(rr, rc, line2);
              }
              ++color_idx;
            }
          } else {
            ++p;
          }
        }
      }
      // Live Fill Handle target preview overlay
      if (grid.drag_mode_ == DragMode::FillHandle) {
        const float fx0 = grid.CellLeftX(grid.fill_dst_c0_, m, sx, is_frozen_c);
        const float fx1 = grid.CellRightX(grid.fill_dst_c1_, m, sx, is_frozen_c);
        const float fy0 = grid.CellTopY(grid.fill_dst_r0_, m, sy, is_frozen_r);
        const float fy1 = grid.CellBottomY(grid.fill_dst_r1_, m, sy, is_frozen_r);
        const Rect fr{fx0, fy0, fx1 - fx0, fy1 - fy0};
        if (fr.Intersects(clip_rect)) {
          paint.DrawRect(fr, Color{accent.red, accent.green, accent.blue, 0.08F});
          paint.DrawBorder({fr.x + 1.0F, fr.y + 1.0F, std::max(0.0F, fr.width - 2.0F), std::max(0.0F, fr.height - 2.0F)},
                           accent, StrokeStyle{.width = 2.0F});
        }
      }
      paint.PopClip();
    }

    void PaintCells() {
      // Main scrollable quadrant
      const Rect main_clip{body_x, body_y, std::max(0.0F, bounds.width - body_x), std::max(0.0F, bounds.height - body_y)};
      paint.PushClip(main_clip);
      DrawQuadrant(std::max(first_vis_r, m.frozen_rows + 1), last_vis_r,
                          std::max(first_vis_c, m.frozen_cols + 1), last_vis_c, false, false);
      paint.PopClip();
      DrawSelection(main_clip, false, false);

      // Frozen top rows
      if (m.frozen_rows > 0) {
        const Rect frow_clip{body_x, m.col_hdr_h, std::max(0.0F, bounds.width - body_x), m.frozen_h};
        paint.PushClip(frow_clip);
        paint.DrawRect(frow_clip, surface_bg);
        DrawQuadrant(1, m.frozen_rows, std::max(first_vis_c, m.frozen_cols + 1), last_vis_c, true, false);
        paint.PopClip();
        DrawSelection(frow_clip, true, false);
      }

      // Frozen left columns
      if (m.frozen_cols > 0) {
        const Rect fcol_clip{m.row_hdr_w, body_y, m.frozen_w, std::max(0.0F, bounds.height - body_y)};
        paint.PushClip(fcol_clip);
        paint.DrawRect(fcol_clip, surface_bg);
        DrawQuadrant(std::max(first_vis_r, m.frozen_rows + 1), last_vis_r, 1, m.frozen_cols, false, true);
        paint.PopClip();
        DrawSelection(fcol_clip, false, true);
      }

      // Top-left frozen corner intersection
      if (m.frozen_rows > 0 && m.frozen_cols > 0) {
        const Rect fboth_clip{m.row_hdr_w, m.col_hdr_h, m.frozen_w, m.frozen_h};
        paint.PushClip(fboth_clip);
        paint.DrawRect(fboth_clip, surface_bg);
        DrawQuadrant(1, m.frozen_rows, 1, m.frozen_cols, true, true);
        paint.PopClip();
        DrawSelection(fboth_clip, true, true);
      }
    }

    void PaintFormulaOverlays() {
      // Page Break Preview overlay (dashed blue page boundaries + Page N watermarks)
      if (grid.shared_->controller.Spreadsheet().PageBreakPreviewMode()) {
        const Color pb_col = Color::Rgb(37, 99, 235, 0.78F);
        const Rect grid_clip{body_x, body_y, std::max(0.0F, bounds.width - body_x), std::max(0.0F, bounds.height - body_y)};
        paint.PushClip(grid_clip);
        constexpr std::uint32_t kColsPerPage = 8;
        constexpr std::uint32_t kRowsPerPage = 38;
        for (std::uint32_t c = kColsPerPage + 1; c <= last_vis_c; c += kColsPerPage) {
          const float px = grid.CellLeftX(c, m, sx, false);
          for (float dy = body_y; dy < bounds.height; dy += 10.0F) {
            paint.DrawLine({px, dy}, {px, std::min(dy + 6.0F, bounds.height)}, pb_col, StrokeStyle{.width = 1.4F});
          }
        }
        for (std::uint32_t r = kRowsPerPage + 1; r <= last_vis_r; r += kRowsPerPage) {
          const float py = grid.CellTopY(r, m, sy, false);
          for (float dx = body_x; dx < bounds.width; dx += 10.0F) {
            paint.DrawLine({dx, py}, {std::min(dx + 6.0F, bounds.width), py}, pb_col, StrokeStyle{.width = 1.4F});
          }
        }
        paint.PopClip();
      }

      // Colored Formula Reference Highlight Boxes while editing a formula (=SUM(B2:B5)+C3)
      if (const std::string fdraft = grid.shared_->controller.Spreadsheet().ActiveFormulaDraft();
          fdraft.size() >= 2 && fdraft.front() == '=') {
        std::vector<CellRange> ref_ranges;
        std::unordered_set<std::string> seen_refs;
        bool in_str = false;
        bool in_qsheet = false;
        std::size_t fi = 1;
        while (fi < fdraft.size() && ref_ranges.size() < 16) {
          const char ch = fdraft[fi];
          if (ch == '"' && !in_qsheet) { in_str = !in_str; ++fi; continue; }
          if (in_str) { ++fi; continue; }
          if (ch == '\'') { in_qsheet = !in_qsheet; ++fi; continue; }
          if (in_qsheet) { ++fi; continue; }
          const bool prev_ok = (fi == 0) ||
                               !(std::isalnum(static_cast<unsigned char>(fdraft[fi - 1])) ||
                                 fdraft[fi - 1] == '_' || fdraft[fi - 1] == '!');
          if (prev_ok && (ch == '$' || std::isalpha(static_cast<unsigned char>(ch)))) {
            std::size_t fj = fi;
            while (fj < fdraft.size() &&
                   (std::isalnum(static_cast<unsigned char>(fdraft[fj])) || fdraft[fj] == '$' || fdraft[fj] == ':')) {
              ++fj;
            }
            if (fj < fdraft.size() && (fdraft[fj] == '(' || fdraft[fj] == '!')) {
              fi = fj + 1;
              continue;
            }
            const std::string_view tok = std::string_view(fdraft).substr(fi, fj - fi);
            if (auto parsed = CellAddress::ParseRange(tok)) {
              const std::uint32_t r0 = std::min(parsed->start.row, parsed->end.row);
              const std::uint32_t r1 = std::max(parsed->start.row, parsed->end.row);
              const std::uint32_t c0 = std::min(parsed->start.col, parsed->end.col);
              const std::uint32_t c1 = std::max(parsed->start.col, parsed->end.col);
              const std::string key = std::to_string(r0) + ":" + std::to_string(c0) + ":" +
                                      std::to_string(r1) + ":" + std::to_string(c1);
              if (seen_refs.insert(key).second) {
                ref_ranges.push_back(CellRange{{r0, c0}, {r1, c1}});
              }
            }
            fi = fj;
            continue;
          }
          ++fi;
        }
        if (!ref_ranges.empty()) {
          static constexpr std::uint8_t kRefRgb[6][3] = {
              {37, 99, 235},   // Blue
              {220, 38, 38},   // Red
              {124, 58, 237},  // Purple
              {22, 163, 74},   // Green
              {217, 119, 6},   // Amber
              {13, 148, 136},  // Teal
          };
          const Rect grid_clip{m.row_hdr_w, m.col_hdr_h, std::max(0.0F, bounds.width - m.row_hdr_w),
                               std::max(0.0F, bounds.height - m.col_hdr_h)};
          paint.PushClip(grid_clip);
          for (std::size_t ri = 0; ri < ref_ranges.size(); ++ri) {
            const auto& rr = ref_ranges[ri];
            const auto& rgb = kRefRgb[ri % 6];
            const Color base = Color::Rgb(rgb[0], rgb[1], rgb[2]);
            const Color tint = Color::Rgb(rgb[0], rgb[1], rgb[2], is_dark ? 0.20F : 0.11F);
            const float x0 = grid.CellLeftX(rr.start.col, m, sx, rr.start.col <= m.frozen_cols);
            const float y0 = grid.CellTopY(rr.start.row, m, sy, rr.start.row <= m.frozen_rows);
            const float x1 = grid.CellRightX(rr.end.col, m, sx, rr.end.col <= m.frozen_cols);
            const float y1 = grid.CellBottomY(rr.end.row, m, sy, rr.end.row <= m.frozen_rows);
            if (x1 > x0 && y1 > y0) {
              const Rect box{x0, y0, x1 - x0, y1 - y0};
              paint.DrawRect(box, tint);
              paint.DrawBorder(box, base, StrokeStyle{.width = 1.8F});
              paint.DrawRect({x0 - 2.0F, y0 - 2.0F, 4.0F, 4.0F}, base);
              paint.DrawRect({x1 - 2.0F, y0 - 2.0F, 4.0F, 4.0F}, base);
              paint.DrawRect({x0 - 2.0F, y1 - 2.0F, 4.0F, 4.0F}, base);
              paint.DrawRect({x1 - 2.0F, y1 - 2.0F, 4.0F, 4.0F}, base);
            }
          }
          paint.PopClip();
        }
      }

      // Formula Precedents / Dependents Tracer Arrows overlay
      if (auto trace_cell = grid.shared_->controller.Spreadsheet().FormulaTraceCell()) {
        const Rect grid_clip{m.row_hdr_w, m.col_hdr_h, std::max(0.0F, bounds.width - m.row_hdr_w),
                             std::max(0.0F, bounds.height - m.col_hdr_h)};
        paint.PushClip(grid_clip);
        auto cell_center = [&](CellPosition p) -> Point {
          const bool fr = (p.row <= m.frozen_rows);
          const bool fc = (p.col <= m.frozen_cols);
          return {grid.CellLeftX(p.col, m, sx, fc) + m.ColWidth(p.col) * 0.5F,
                  grid.CellTopY(p.row, m, sy, fr) + m.RowHeight(p.row) * 0.5F};
        };
        const Point target_pt = cell_center(*trace_cell);
        const Color prec_col = Color::Rgb(37, 99, 235);
        const Color dep_col = Color::Rgb(124, 58, 237);
        for (const auto& prec : grid.shared_->controller.Spreadsheet().TraceFormulaPrecedents(trace_cell->row, trace_cell->col)) {
          const Point src = cell_center(prec);
          paint.DrawLine(src, target_pt, prec_col, StrokeStyle{.width = 1.6F});
          paint.DrawRect({src.x - 3.0F, src.y - 3.0F, 6.0F, 6.0F}, prec_col, CornerRadii{3.0F});
        }
        for (const auto& dep : grid.shared_->controller.Spreadsheet().TraceFormulaDependents(trace_cell->row, trace_cell->col)) {
          const Point dst = cell_center(dep);
          paint.DrawLine(target_pt, dst, dep_col, StrokeStyle{.width = 1.6F});
          paint.DrawRect({dst.x - 3.0F, dst.y - 3.0F, 6.0F, 6.0F}, dep_col, CornerRadii{3.0F});
        }
        paint.DrawRect({target_pt.x - 3.5F, target_pt.y - 3.5F, 7.0F, 7.0F}, surface_bg, CornerRadii{3.5F});
        paint.DrawBorder({target_pt.x - 3.5F, target_pt.y - 3.5F, 7.0F, 7.0F}, prec_col, StrokeStyle{.width = 1.6F}, CornerRadii{3.5F});
        paint.PopClip();
      }
    }

    void PaintHeaders() {
      // Sticky Column Headers (A, B, ..., Z, AA...)
      const Color hdr_div = is_dark ? Color::Rgb(54, 62, 74) : Color::Rgb(218, 223, 229);
      auto draw_col_hdr = [&](std::uint32_t c, float x) {
        const float cw = m.ColWidth(c);
        const bool active = (c >= sel_c0 && c <= sel_c1);
        paint.DrawRect({x, 0.0F, cw, m.col_hdr_h}, active ? accent_soft : hdr_bg);
        if (auto oit = ws.col_outline_levels.find(c); oit != ws.col_outline_levels.end() && oit->second > 0) {
          const float bar_h = std::min(4.0F, 1.5F + static_cast<float>(oit->second) * 0.5F);
          paint.DrawRect({x + 1.0F, 1.0F, std::max(0.0F, cw - 2.0F), bar_h}, Color::Rgb(59, 130, 246, 0.65F));
        }
        paint.DrawLine({x + cw - 0.5F, 0.0F}, {x + cw - 0.5F, m.col_hdr_h}, hdr_div, line1);
        const std::string col_lbl = CellAddress::ColumnToLetters(c);
        const float hdr_sz = 11.0F * m.zoom;
        const FontWeight hdr_w = active ? FontWeight::Bold : FontWeight::Regular;
        const Color hdr_c = active ? accent_ink : ink_sec;
        const GridTextKey hdr_key = MakeGridTextKey(col_lbl, "", hdr_sz, cw, hdr_w, FontSlant::Normal,
                                                    TextDecoration::None, hdr_c, TextAlign::Center, TextWrap::NoWrap);
        grid.DrawCachedText(paint, {x, 0.0F, cw, m.col_hdr_h}, hdr_key,
                       TextStyle{Font::System(hdr_sz).WithWeight(hdr_w), hdr_c},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center,
                                         .wrap = TextWrap::NoWrap});
      };
      paint.PushClip({body_x, 0.0F, std::max(0.0F, bounds.width - body_x), m.col_hdr_h});
      for (std::uint32_t c = std::max(first_vis_c, m.frozen_cols + 1); c <= last_vis_c; ++c) {
        draw_col_hdr(c, grid.CellLeftX(c, m, sx, false));
      }
      paint.PopClip();
      if (m.frozen_cols > 0) {
        paint.PushClip({m.row_hdr_w, 0.0F, m.frozen_w, m.col_hdr_h});
        for (std::uint32_t c = 1; c <= m.frozen_cols; ++c) {
          draw_col_hdr(c, grid.CellLeftX(c, m, sx, true));
        }
        paint.PopClip();
      }
      paint.DrawLine({0.0F, m.col_hdr_h - 0.5F}, {bounds.width, m.col_hdr_h - 0.5F}, border_strong, line1);
      // Crisp 2px Excel active column indicator drawn over bottom header rule
      {
        auto draw_col_bar = [&](std::uint32_t c, float x) {
          if (c >= sel_c0 && c <= sel_c1) paint.DrawRect({x, m.col_hdr_h - 2.0F, m.ColWidth(c), 2.0F}, accent);
        };
        paint.PushClip({body_x, 0.0F, std::max(0.0F, bounds.width - body_x), m.col_hdr_h});
        for (std::uint32_t c = std::max(first_vis_c, m.frozen_cols + 1); c <= last_vis_c; ++c) {
          draw_col_bar(c, grid.CellLeftX(c, m, sx, false));
        }
        paint.PopClip();
        if (m.frozen_cols > 0) {
          paint.PushClip({m.row_hdr_w, 0.0F, m.frozen_w, m.col_hdr_h});
          for (std::uint32_t c = 1; c <= m.frozen_cols; ++c) draw_col_bar(c, grid.CellLeftX(c, m, sx, true));
          paint.PopClip();
        }
      }

      // Sticky Row Headers (1, 2, 3...)
      auto draw_row_hdr = [&](std::uint32_t r, float y) {
        const float rh = m.RowHeight(r);
        if (rh <= 0.1F) return;
        const bool active = (r >= sel_r0 && r <= sel_r1);
        paint.DrawRect({0.0F, y, m.row_hdr_w, rh}, active ? accent_soft : hdr_bg);
        if (auto oit = row_outline_map.find(r); oit != row_outline_map.end() && oit->second > 0) {
          const float bar_w = std::min(4.0F, 1.5F + static_cast<float>(oit->second) * 0.5F);
          paint.DrawRect({1.0F, y + 1.0F, bar_w, std::max(0.0F, rh - 2.0F)}, Color::Rgb(59, 130, 246, 0.65F));
        }
        paint.DrawLine({0.0F, y + rh - 0.5F}, {m.row_hdr_w, y + rh - 0.5F}, hdr_div, line1);
        const std::string row_lbl = std::to_string(r);
        const float hdr_sz = 11.0F * m.zoom;
        const FontWeight hdr_w = active ? FontWeight::Bold : FontWeight::Regular;
        const Color hdr_c = active ? accent_ink : ink_sec;
        const GridTextKey hdr_key = MakeGridTextKey(row_lbl, "", hdr_sz, m.row_hdr_w, hdr_w, FontSlant::Normal,
                                                    TextDecoration::None, hdr_c, TextAlign::Center, TextWrap::NoWrap);
        grid.DrawCachedText(paint, {0.0F, y, m.row_hdr_w, rh}, hdr_key,
                       TextStyle{Font::System(hdr_sz).WithWeight(hdr_w), hdr_c},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center,
                                         .wrap = TextWrap::NoWrap});
      };
      paint.PushClip({0.0F, body_y, m.row_hdr_w, std::max(0.0F, bounds.height - body_y)});
      for (std::uint32_t r = std::max(first_vis_r, m.frozen_rows + 1); r <= last_vis_r; ++r) {
        draw_row_hdr(r, grid.CellTopY(r, m, sy, false));
      }
      paint.PopClip();
      if (m.frozen_rows > 0) {
        paint.PushClip({0.0F, m.col_hdr_h, m.row_hdr_w, m.frozen_h});
        for (std::uint32_t r = 1; r <= m.frozen_rows; ++r) {
          draw_row_hdr(r, grid.CellTopY(r, m, sy, true));
        }
        paint.PopClip();
      }
      paint.DrawLine({m.row_hdr_w - 0.5F, 0.0F}, {m.row_hdr_w - 0.5F, bounds.height}, border_strong, line1);
      {
        auto draw_row_bar = [&](std::uint32_t r, float y) {
          const float rh = m.RowHeight(r);
          if (rh > 0.1F && r >= sel_r0 && r <= sel_r1) paint.DrawRect({m.row_hdr_w - 2.0F, y, 2.0F, rh}, accent);
        };
        paint.PushClip({0.0F, body_y, m.row_hdr_w, std::max(0.0F, bounds.height - body_y)});
        for (std::uint32_t r = std::max(first_vis_r, m.frozen_rows + 1); r <= last_vis_r; ++r) {
          draw_row_bar(r, grid.CellTopY(r, m, sy, false));
        }
        paint.PopClip();
        if (m.frozen_rows > 0) {
          paint.PushClip({0.0F, m.col_hdr_h, m.row_hdr_w, m.frozen_h});
          for (std::uint32_t r = 1; r <= m.frozen_rows; ++r) draw_row_bar(r, grid.CellTopY(r, m, sy, true));
          paint.PopClip();
        }
      }

      // Freeze split dividers (drawn cleanly above headers & grid in Excel neutral dark gray)
      const Color freeze_col = is_dark ? Color::Rgb(138, 148, 164) : Color::Rgb(118, 126, 138);
      if (m.frozen_rows > 0) {
        paint.DrawLine({0.0F, body_y - 0.5F}, {bounds.width, body_y - 0.5F}, freeze_col, StrokeStyle{.width = 1.25F});
      }
      if (m.frozen_cols > 0) {
        paint.DrawLine({body_x - 0.5F, 0.0F}, {body_x - 0.5F, bounds.height}, freeze_col, StrokeStyle{.width = 1.25F});
      }

      // Live resize guide line
      if (grid.drag_mode_ == DragMode::ResizeCol && grid.resize_index_ >= 1 && grid.resize_index_ <= m.total_cols) {
        const float gx = grid.CellRightX(grid.resize_index_, m, sx, grid.resize_index_ <= m.frozen_cols);
        paint.DrawLine({gx, 0.0F}, {gx, bounds.height}, accent, StrokeStyle{.width = 1.5F});
      } else if (grid.drag_mode_ == DragMode::ResizeRow && grid.resize_index_ >= 1 && grid.resize_index_ <= m.total_rows) {
        const float gy = grid.CellBottomY(grid.resize_index_, m, sy, grid.resize_index_ <= m.frozen_rows);
        paint.DrawLine({0.0F, gy}, {bounds.width, gy}, accent, StrokeStyle{.width = 1.5F});
      }

      // Top-left select-all corner (Excel bottom-right triangle)
      paint.DrawRect({0.0F, 0.0F, m.row_hdr_w, m.col_hdr_h}, hdr_bg);
      paint.DrawLine({m.row_hdr_w - 0.5F, 0.0F}, {m.row_hdr_w - 0.5F, m.col_hdr_h}, border_strong, line1);
      paint.DrawLine({0.0F, m.col_hdr_h - 0.5F}, {m.row_hdr_w, m.col_hdr_h - 0.5F}, border_strong, line1);
      {
        const bool all_sel = (sel_r0 == 1 && sel_c0 == 1 && sel_r1 >= std::max<std::uint32_t>(1, ws.max_row) &&
                              sel_c1 >= std::max<std::uint32_t>(1, ws.max_col));
        Path tri;
        tri.MoveTo({m.row_hdr_w - 3.0F, m.col_hdr_h - 3.0F});
        tri.LineTo({m.row_hdr_w - 11.5F, m.col_hdr_h - 3.0F});
        tri.LineTo({m.row_hdr_w - 3.0F, m.col_hdr_h - 11.5F});
        tri.Close();
        paint.FillPath(tri, all_sel ? accent : (is_dark ? Color::Rgb(110, 122, 140) : Color::Rgb(180, 190, 202)));
      }
    }

    void PaintObjects() {
      if (!ws.charts.empty() || !ws.drawings.empty()) {
        paint.PushClip({m.row_hdr_w, m.col_hdr_h,
                        std::max(0.0F, bounds.width - m.row_hdr_w - 12.0F),
                        std::max(0.0F, bounds.height - m.col_hdr_h - 12.0F)});
        for (const auto& drawing : ws.drawings) {
          const auto scale = m.zoom * 96.0F / 72.0F;
          const Rect rect{m.row_hdr_w + static_cast<float>(drawing.x_pt) * scale - sx,
                          m.col_hdr_h + static_cast<float>(drawing.y_pt) * scale - sy,
                          static_cast<float>(drawing.width_pt) * scale, static_cast<float>(drawing.height_pt) * scale};
          if (!rect.Intersects({0, 0, bounds.width, bounds.height})) continue;
          if (!drawing.image_id.empty()) {
            if (grid.shared_->drawing_cache_doc != doc.get()) {
              grid.shared_->drawing_image_cache.clear();
              grid.shared_->drawing_cache_doc = doc.get();
            }
            auto it = grid.shared_->drawing_image_cache.find(drawing.image_id);
            if (it == grid.shared_->drawing_image_cache.end()) {
              auto bytes = PackageImpl::ReadMedia(*doc, drawing.image_id);
              if (bytes.Succeeded() && !bytes->empty()) {
                try {
                  it = grid.shared_->drawing_image_cache.emplace(drawing.image_id, ImageAsset::CopyEncoded(bytes.Value())).first;
                } catch (...) {}
              }
            }
            if (it != grid.shared_->drawing_image_cache.end()) {
              paint.DrawImage(it->second, rect);
            }
          } else {
            if (!drawing.fill_rgb.empty()) paint.DrawRect(rect, ParseHexColor(drawing.fill_rgb, Color::White()));
            paint.DrawText(rect, drawing.text, TextStyle{Font::System(11 * scale), ink});
          }
        }
        for (std::size_t ci = 0; ci < ws.charts.size(); ++ci) {
          OfficeChart ch = ws.charts[ci];
          if (grid.drag_mode_ == DragMode::MoveChart && grid.drag_chart_index_ == ci) {
            ch.anchor_x_pt = grid.drag_chart_live_x_;
            ch.anchor_y_pt = grid.drag_chart_live_y_;
          } else if ((grid.drag_mode_ == DragMode::ResizeChartE || grid.drag_mode_ == DragMode::ResizeChartS ||
                      grid.drag_mode_ == DragMode::ResizeChartSE) &&
                     grid.drag_chart_index_ == ci) {
            ch.width_pt = grid.drag_chart_live_w_;
            ch.height_pt = grid.drag_chart_live_h_;
          }
          const bool is_sel = grid.selected_chart_index_.has_value() && *grid.selected_chart_index_ == ci;
          grid.PaintFloatingChart(paint, ch, grid.ChartCardRect(ch, m, sx, sy), m.zoom, accent, surface_bg, ink, ink_sec,
                             border_strong, is_dark, is_sel);
        }
        paint.PopClip();
      }
    }

    void PaintScrollbars() {
      // Interactive Vertical & Horizontal Scrollbars (12px track + draggable thumb)
      const Color sb_track = is_dark ? Color::Rgb(30, 35, 44, 0.94F) : Color::Rgb(241, 245, 249, 0.92F);
      const Color sb_border = is_dark ? Color::Rgb(50, 58, 70) : Color::Rgb(226, 232, 240);
      if (m.max_scroll_y > 1.0F && bounds.height > m.col_hdr_h + 36.0F) {
        const Rect vbar = grid.VScrollTrackRect(bounds, m);
        const Rect vthumb = grid.VScrollThumbRect(bounds, m, sy);
        paint.DrawRect(vbar, sb_track);
        paint.DrawLine({vbar.x, vbar.y}, {vbar.x, vbar.y + vbar.height}, sb_border, line1);
        const Color tcol = (grid.drag_mode_ == DragMode::ScrollV)
                               ? (is_dark ? Color::Rgb(148, 163, 184, 0.85F) : Color::Rgb(71, 85, 105, 0.85F))
                               : (is_dark ? Color::Rgb(100, 114, 134, 0.72F) : Color::Rgb(148, 163, 184, 0.78F));
        paint.DrawRect({vthumb.x + 2.0F, vthumb.y, vthumb.width - 4.0F, vthumb.height}, tcol, CornerRadii{4.0F});
      }
      if (m.max_scroll_x > 1.0F && bounds.width > m.row_hdr_w + 36.0F) {
        const Rect hbar = grid.HScrollTrackRect(bounds, m);
        const Rect hthumb = grid.HScrollThumbRect(bounds, m, sx);
        paint.DrawRect(hbar, sb_track);
        paint.DrawLine({hbar.x, hbar.y}, {hbar.x + hbar.width, hbar.y}, sb_border, line1);
        const Color tcol = (grid.drag_mode_ == DragMode::ScrollH)
                               ? (is_dark ? Color::Rgb(148, 163, 184, 0.85F) : Color::Rgb(71, 85, 105, 0.85F))
                               : (is_dark ? Color::Rgb(100, 114, 134, 0.72F) : Color::Rgb(148, 163, 184, 0.78F));
        paint.DrawRect({hthumb.x, hthumb.y + 2.0F, hthumb.width, hthumb.height - 4.0F}, tcol, CornerRadii{4.0F});
      }
      if (m.max_scroll_y > 1.0F && m.max_scroll_x > 1.0F &&
          bounds.width > m.row_hdr_w + 36.0F && bounds.height > m.col_hdr_h + 36.0F) {
        paint.DrawRect({bounds.width - 12.0F, bounds.height - 12.0F, 12.0F, 12.0F}, sb_track);
      }
    }

    void Paint() {
      paint.PushClip(bounds);
      paint.PushTransform({.translate_x = bounds.x, .translate_y = bounds.y});
      paint.DrawRect({0.0F, 0.0F, bounds.width, bounds.height}, surface_bg);

      if (ws.chart_sheet) {
        if (!ws.charts.empty()) {
          const auto& chart = ws.charts.front();
          const float top_off = chart.title.empty() ? 24.0F : 52.0F;
          if (!chart.title.empty()) {
            paint.DrawText({24.0F, 14.0F, std::max(1.0F, bounds.width - 48.0F), 28.0F}, chart.title,
                           TextStyle{Font::System(15.0F).WithWeight(FontWeight::SemiBold), ink},
                           TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
          }
          const Rect plot{24.0F, top_off, std::max(1.0F, bounds.width - 48.0F), std::max(1.0F, bounds.height - top_off - 24.0F)};
          const Color chart_grid = is_dark ? Color::Rgb(56, 64, 78) : Color::Rgb(217, 217, 217);
          PaintOfficeChartPlot(paint, grid.labels_.series, chart, plot, 1.0F, accent, ink, ink_sec, chart_grid);
        }
        paint.PopTransform();
        paint.PopClip();
        return;
      }
      BuildIndexes();
      PaintCells();
      PaintFormulaOverlays();
      PaintHeaders();
      PaintObjects();
      PaintScrollbars();
      paint.PopTransform();
      paint.PopClip();
    }

  };


  GridMetrics ComputeMetrics(const Worksheet& ws, Size vp, float zoom_override = 0.0F) const {
    const float zoom = zoom_override > 0.01F ? zoom_override : shared_->controller.Zoom();
    return ComputeMetrics(ws, vp, shared_->options, zoom, drag_mode_, resize_index_, live_resize_extent_);
  }

  static GridMetrics ComputeMetrics(const Worksheet& ws, Size vp, const SpreadsheetViewOptions& options,
                                    float zoom, DragMode drag = DragMode::None,
                                    std::uint32_t resize_index = 0, float live_extent = 0.0F) {
    GridMetrics m;
    m.zoom = zoom;
    const auto base = BaseGridDimensions(options, zoom);
    m.default_row_h = ws.default_row_height_pt
                          ? std::max(1.0F, static_cast<float>(*ws.default_row_height_pt / 0.75) * m.zoom)
                          : base.row_height;
    m.default_col_w = ws.default_col_width_px
                          ? std::max(1.0F, static_cast<float>(*ws.default_col_width_px) * m.zoom)
                          : base.column_width;
    m.row_hdr_w = base.row_header_width;
    m.col_hdr_h = base.row_height;
    m.total_rows = std::max(options.min_display_rows, ws.max_row + 30);
    m.total_cols = std::max<std::uint32_t>({options.min_display_cols, ws.max_col + 12, 36U});
    m.frozen_rows = std::min<std::uint32_t>({ws.frozen_rows, 64U, m.total_rows});
    m.frozen_cols = std::min<std::uint32_t>({ws.frozen_cols, 64U, m.total_cols});

    m.col_x.resize(m.total_cols + 1, 0.0F);
    for (std::uint32_t c = 1; c <= m.total_cols; ++c) {
      const bool is_hidden = std::find(ws.hidden_cols.begin(), ws.hidden_cols.end(), c) != ws.hidden_cols.end();
      float cw = is_hidden ? 0.0F : m.default_col_w;
      if (!is_hidden) {
        if (auto it = ws.col_widths_pt.find(c); it != ws.col_widths_pt.end()) {
          cw = static_cast<float>(it->second) * m.zoom;
        }
        if (drag == DragMode::ResizeCol && resize_index == c) {
          cw = live_extent;
        }
      }
      m.col_x[c] = m.col_x[c - 1] + cw;
    }

    for (const auto& sr : ws.rows) {
      if (sr.row_index < 1 || sr.row_index > m.total_rows) continue;
      if (sr.hidden) {
        m.custom_rows.push_back({sr.row_index, 0.0F});
      } else if (sr.height_pt.has_value()) {
        m.custom_rows.push_back({sr.row_index, std::max(1.0F, static_cast<float>(*sr.height_pt / 0.75) * m.zoom)});
      }
    }
    if (m.custom_rows.size() > 1) {
      std::sort(m.custom_rows.begin(), m.custom_rows.end(),
                [](const auto& a, const auto& b) { return a.first < b.first; });
    }
    if (drag == DragMode::ResizeRow && resize_index >= 1 && resize_index <= m.total_rows) {
      auto it = std::lower_bound(m.custom_rows.begin(), m.custom_rows.end(), resize_index,
                                 [](const auto& p, std::uint32_t r) { return p.first < r; });
      if (it != m.custom_rows.end() && it->first == resize_index) {
        it->second = live_extent;
      } else {
        m.custom_rows.insert(it, {resize_index, live_extent});
      }
    }

    m.frozen_w = (m.frozen_cols > 0) ? m.col_x[m.frozen_cols] : 0.0F;
    m.frozen_h = (m.frozen_rows > 0) ? m.RowOffset(m.frozen_rows + 1) : 0.0F;
    const float scroll_cols_w = m.col_x.back() - m.frozen_w;
    const float scroll_rows_h = m.RowOffset(m.total_rows + 1) - m.frozen_h;
    m.max_scroll_x = std::max(0.0F, scroll_cols_w - std::max(0.0F, vp.width - m.row_hdr_w - m.frozen_w) + 24.0F);
    m.max_scroll_y = std::max(0.0F, scroll_rows_h - std::max(0.0F, vp.height - m.col_hdr_h - m.frozen_h) + 24.0F);
    return m;
  }

  static float CellLeftX(std::uint32_t col, const GridMetrics& m, float sx, bool frozen_pane) {
    if (col <= m.frozen_cols || frozen_pane) {
      return m.row_hdr_w + m.ColOffset(col);
    }
    return m.row_hdr_w + m.frozen_w + (m.ColOffset(col) - m.frozen_w) - sx;
  }

  static float CellRightX(std::uint32_t col, const GridMetrics& m, float sx, bool frozen_pane) {
    return CellLeftX(col, m, sx, frozen_pane) + m.ColWidth(col);
  }

  static float CellTopY(std::uint32_t row, const GridMetrics& m, float sy, bool frozen_pane) {
    if (row <= m.frozen_rows || frozen_pane) {
      return m.col_hdr_h + m.RowOffset(row);
    }
    return m.col_hdr_h + m.frozen_h + (m.RowOffset(row) - m.frozen_h) - sy;
  }

  static float CellBottomY(std::uint32_t row, const GridMetrics& m, float sy, bool frozen_pane) {
    return CellTopY(row, m, sy, frozen_pane) + m.RowHeight(row);
  }

  static std::uint32_t ColAtX(float x, const GridMetrics& m, float sx) {
    float doc_x = 0.0F;
    if (m.frozen_cols > 0 && x < m.row_hdr_w + m.frozen_w) {
      doc_x = std::max(0.0F, x - m.row_hdr_w);
    } else {
      doc_x = m.frozen_w + std::max(0.0F, x - (m.row_hdr_w + m.frozen_w) + sx);
    }
    auto it = std::upper_bound(m.col_x.begin() + 1, m.col_x.end(), doc_x);
    const std::size_t idx = static_cast<std::size_t>(std::distance(m.col_x.begin(), it));
    return static_cast<std::uint32_t>(std::clamp<std::size_t>(idx, 1, m.total_cols));
  }

  static std::uint32_t RowAtY(float y, const GridMetrics& m, float sy) {
    float doc_y = 0.0F;
    if (m.frozen_rows > 0 && y < m.col_hdr_h + m.frozen_h) {
      doc_y = std::max(0.0F, y - m.col_hdr_h);
    } else {
      doc_y = m.frozen_h + std::max(0.0F, y - (m.col_hdr_h + m.frozen_h) + sy);
    }
    if (m.custom_rows.empty()) {
      const int idx = static_cast<int>(std::floor(doc_y / m.default_row_h)) + 1;
      return static_cast<std::uint32_t>(std::clamp(idx, 1, static_cast<int>(m.total_rows)));
    }
    // Binary search 1..total_rows using RowOffset
    std::uint32_t lo = 1;
    std::uint32_t hi = m.total_rows;
    while (lo < hi) {
      const std::uint32_t mid = lo + (hi - lo + 1) / 2;
      if (m.RowOffset(mid) <= doc_y) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  static std::optional<std::uint32_t> HitTestColDivider(float x, const GridMetrics& m, float sx) {
    for (std::uint32_t c = 1; c <= m.total_cols; ++c) {
      const bool fr = (c <= m.frozen_cols);
      const float edge = CellRightX(c, m, sx, fr);
      if (!fr && edge < m.row_hdr_w + m.frozen_w) continue;
      if (std::fabs(x - edge) <= 5.0F) return c;
      if (!fr && edge > x + 40.0F) break;
    }
    return std::nullopt;
  }

  static std::optional<std::uint32_t> HitTestRowDivider(float y, const GridMetrics& m, float sy) {
    const std::uint32_t approx = RowAtY(y, m, sy);
    const std::uint32_t lo = (approx > 2) ? (approx - 2) : 1;
    const std::uint32_t hi = std::min(m.total_rows, approx + 2);
    for (std::uint32_t r = lo; r <= hi; ++r) {
      const bool fr = (r <= m.frozen_rows);
      const float edge = CellBottomY(r, m, sy, fr);
      if (std::fabs(y - edge) <= 4.0F) return r;
    }
    return std::nullopt;
  }

  static std::optional<std::pair<std::uint32_t, std::uint32_t>> HitTestCell(
      Point p, const GridMetrics& m, float sx, float sy) {
    if (p.x < m.row_hdr_w || p.y < m.col_hdr_h) return std::nullopt;
    return std::make_pair(RowAtY(p.y, m, sy), ColAtX(p.x, m, sx));
  }

  void UpdateFillTarget(std::uint32_t r, std::uint32_t c) {
    const int dr_down = (r > fill_src_r1_) ? static_cast<int>(r - fill_src_r1_) : 0;
    const int dr_up = (r < fill_src_r0_) ? static_cast<int>(fill_src_r0_ - r) : 0;
    const int dc_right = (c > fill_src_c1_) ? static_cast<int>(c - fill_src_c1_) : 0;
    const int dc_left = (c < fill_src_c0_) ? static_cast<int>(fill_src_c0_ - c) : 0;
    const int max_v = std::max(dr_down, dr_up);
    const int max_h = std::max(dc_right, dc_left);
    if (max_v >= max_h && max_v > 0) {
      fill_dst_c0_ = fill_src_c0_;
      fill_dst_c1_ = fill_src_c1_;
      fill_dst_r0_ = std::min(fill_src_r0_, r);
      fill_dst_r1_ = std::max(fill_src_r1_, r);
    } else if (max_h > 0) {
      fill_dst_r0_ = fill_src_r0_;
      fill_dst_r1_ = fill_src_r1_;
      fill_dst_c0_ = std::min(fill_src_c0_, c);
      fill_dst_c1_ = std::max(fill_src_c1_, c);
    } else {
      fill_dst_r0_ = fill_src_r0_;
      fill_dst_r1_ = fill_src_r1_;
      fill_dst_c0_ = fill_src_c0_;
      fill_dst_c1_ = fill_src_c1_;
    }
  }

  static Rect VScrollTrackRect(Rect bounds, const GridMetrics& m) {
    return {bounds.width - 12.0F, m.col_hdr_h, 12.0F, std::max(0.0F, bounds.height - m.col_hdr_h - 12.0F)};
  }

  static Rect VScrollThumbRect(Rect bounds, const GridMetrics& m, float sy) {
    const Rect track = VScrollTrackRect(bounds, m);
    const float thumb_h = std::max(30.0F, track.height * (track.height / (track.height + m.max_scroll_y)));
    const float thumb_y = track.y + (m.max_scroll_y > 0.0F ? (sy / m.max_scroll_y) : 0.0F) * std::max(0.0F, track.height - thumb_h);
    return {track.x, thumb_y, track.width, thumb_h};
  }

  static Rect HScrollTrackRect(Rect bounds, const GridMetrics& m) {
    return {m.row_hdr_w, bounds.height - 12.0F, std::max(0.0F, bounds.width - m.row_hdr_w - 12.0F), 12.0F};
  }

  static Rect HScrollThumbRect(Rect bounds, const GridMetrics& m, float sx) {
    const Rect track = HScrollTrackRect(bounds, m);
    const float thumb_w = std::max(34.0F, track.width * (track.width / (track.width + m.max_scroll_x)));
    const float thumb_x = track.x + (m.max_scroll_x > 0.0F ? (sx / m.max_scroll_x) : 0.0F) * std::max(0.0F, track.width - thumb_w);
    return {thumb_x, track.y, thumb_w, track.height};
  }

  static Rect ChartCardRect(const OfficeChart& ch, const GridMetrics& m, float sx, float sy) {
    const float x = m.row_hdr_w + static_cast<float>(ch.anchor_x_pt / 0.75) * m.zoom - sx;
    const float y = m.col_hdr_h + static_cast<float>(ch.anchor_y_pt / 0.75) * m.zoom - sy;
    const float w = static_cast<float>(ch.width_pt / 0.75) * m.zoom;
    const float h = static_cast<float>(ch.height_pt / 0.75) * m.zoom;
    return {x, y, w, h};
  }

  void PaintFloatingChart(PaintContext& paint, const OfficeChart& ch, Rect r, float zoom, Color accent,
                          Color surface_bg, Color ink, Color ink_sec, Color border_strong, bool is_dark,
                          bool selected) const {
    // Excel / WPS native floating chart object: crisp sharp-corner paper + centered title;
    // 8 selection handles + compact quick-action buttons shown only when selected.
    const float sc = std::clamp(zoom, 0.55F, 2.0F);
    const Color frame_br = selected ? accent : (is_dark ? border_strong : Color::Rgb(217, 217, 217));
    paint.DrawShadow(r, Color::Rgb(15, 23, 42, is_dark ? 0.30F : 0.08F), {}, 8.0F, 0.0F);
    paint.DrawRect(r, surface_bg);
    paint.DrawBorder(r, frame_br, StrokeStyle{.width = selected ? 1.5F : 0.9F});

    const std::string title = ch.title.empty() ? labels_.chart : ch.title;
    const float title_h = 26.0F * sc;
    const float title_w = selected ? std::max(0.0F, r.width - 128.0F) : std::max(0.0F, r.width - 20.0F);
    const TextAlign title_align = selected ? TextAlign::Leading : TextAlign::Center;
    paint.DrawText({r.x + 10.0F, r.y + 4.0F * sc, title_w, title_h}, title,
                   TextStyle{Font::System(12.0F * sc).WithWeight(FontWeight::SemiBold), is_dark ? ink : Color::Rgb(89, 89, 89)},
                   TextLayoutOptions{.align = title_align, .vertical_align = TextVerticalAlign::Center});

    if (selected) {
      const Color btn_bg = is_dark ? Color::Rgb(42, 50, 62) : Color::Rgb(243, 246, 250);
      const Color btn_br = is_dark ? Color::Rgb(70, 80, 96) : Color::Rgb(203, 213, 225);
      if (r.width >= 128.0F) {
        // Edit button
        const Rect eb{r.x + r.width - 116.0F, r.y + 5.0F, 38.0F, 18.0F};
        paint.DrawRect(eb, btn_bg, CornerRadii{2.0F});
        paint.DrawBorder(eb, btn_br, StrokeStyle{.width = 0.8F}, CornerRadii{2.0F});
        paint.DrawText(eb, labels_.edit, TextStyle{Font::System(9.5F).WithWeight(FontWeight::Medium), accent},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        // Chart kind switcher badge
        const Rect kb{r.x + r.width - 74.0F, r.y + 5.0F, 46.0F, 18.0F};
        paint.DrawRect(kb, btn_bg, CornerRadii{2.0F});
        paint.DrawBorder(kb, btn_br, StrokeStyle{.width = 0.8F}, CornerRadii{2.0F});
        const std::string klabel = (ch.kind == ChartKind::Line) ? labels_.line
                                 : (ch.kind == ChartKind::Area) ? labels_.area
                                 : (ch.kind == ChartKind::Scatter) ? labels_.scatter
                                 : (ch.kind == ChartKind::Pie) ? labels_.pie
                                 : (ch.kind == ChartKind::Doughnut) ? std::string("Donut")
                                 : (ch.kind == ChartKind::Radar) ? std::string("Radar")
                                 : (ch.kind == ChartKind::Combo) ? labels_.combo : labels_.bar;
        paint.DrawText(kb, klabel, TextStyle{Font::System(9.0F).WithWeight(FontWeight::Medium), ink_sec},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
      // Close "×" button
      const Rect cb{r.x + r.width - 24.0F, r.y + 5.0F, 18.0F, 18.0F};
      paint.DrawRect(cb, btn_bg, CornerRadii{2.0F});
      paint.DrawBorder(cb, btn_br, StrokeStyle{.width = 0.8F}, CornerRadii{2.0F});
      paint.DrawLine({cb.x + 5.5F, cb.y + 5.5F}, {cb.x + cb.width - 5.5F, cb.y + cb.height - 5.5F},
                     ink_sec, StrokeStyle{.width = 1.2F});
      paint.DrawLine({cb.x + cb.width - 5.5F, cb.y + 5.5F}, {cb.x + 5.5F, cb.y + cb.height - 5.5F},
                     ink_sec, StrokeStyle{.width = 1.2F});
      // 8 crisp Excel circular resize handles around border
      const std::array<Point, 8> handles = {{
          {r.x, r.y}, {r.x + r.width * 0.5F, r.y}, {r.x + r.width, r.y},
          {r.x + r.width, r.y + r.height * 0.5F}, {r.x + r.width, r.y + r.height},
          {r.x + r.width * 0.5F, r.y + r.height}, {r.x, r.y + r.height}, {r.x, r.y + r.height * 0.5F},
      }};
      for (Point hp : handles) {
        const Rect hr{hp.x - 3.5F, hp.y - 3.5F, 7.0F, 7.0F};
        paint.DrawRect(hr, Color::White(), CornerRadii{3.5F});
        paint.DrawBorder(hr, accent, StrokeStyle{.width = 1.2F}, CornerRadii{3.5F});
      }
    }

    const float plot_top = std::max(28.0F, title_h + 6.0F * sc);
    const Rect plot{r.x + 10.0F * sc, r.y + plot_top, std::max(20.0F, r.width - 20.0F * sc),
                    std::max(20.0F, r.height - plot_top - 8.0F * sc)};
    const Color chart_grid = is_dark ? Color::Rgb(56, 64, 78) : Color::Rgb(217, 217, 217);
    PaintOfficeChartPlot(paint, labels_.series, ch, plot, sc, accent, ink, ink_sec, chart_grid);
  }

  void SetCursor(PointerCursorKind next) {
    const PointerCursorKind cur = shared_->cursor_kind;
    if (cur != next) {
      shared_->cursor_kind = next;
    }
  }

  static PointerCursorKind CursorForDragMode(DragMode mode) {
    switch (mode) {
      case DragMode::ResizeCol: return PointerCursorKind::ResizeHorizontal;
      case DragMode::ResizeRow: return PointerCursorKind::ResizeVertical;
      case DragMode::FillHandle: return PointerCursorKind::Crosshair;
      case DragMode::ScrollV:
      case DragMode::ScrollH: return PointerCursorKind::Hand;
      case DragMode::MoveChart: return PointerCursorKind::Move;
      case DragMode::ResizeChartE: return PointerCursorKind::ResizeHorizontal;
      case DragMode::ResizeChartS: return PointerCursorKind::ResizeVertical;
      case DragMode::ResizeChartSE: return PointerCursorKind::ResizeNorthWestSouthEast;
      default: return PointerCursorKind::Default;
    }
  }

  PointerCursorKind ResolveHoverCursor(Point pt, const Worksheet& ws, const GridMetrics& m,
                                       float sx, float sy) const {
    const Rect vp{0.0F, 0.0F, viewport_size_.width, viewport_size_.height};
    if ((m.max_scroll_y > 1.0F && VScrollTrackRect(vp, m).Contains(pt)) ||
        (m.max_scroll_x > 1.0F && HScrollTrackRect(vp, m).Contains(pt))) {
      return PointerCursorKind::Hand;
    }
    const Rect chart_clip{m.row_hdr_w, m.col_hdr_h,
                          std::max(0.0F, vp.width - m.row_hdr_w - 12.0F),
                          std::max(0.0F, vp.height - m.col_hdr_h - 12.0F)};
    if (chart_clip.Contains(pt)) {
      for (std::size_t ci = ws.charts.size(); ci-- > 0;) {
        const Rect cr = ChartCardRect(ws.charts[ci], m, sx, sy);
        if (!cr.Contains(pt)) continue;
        const bool is_sel = selected_chart_index_.has_value() && *selected_chart_index_ == ci;
        const bool show_full_btns = cr.width >= 128.0F;
        const Rect close_btn{cr.x + cr.width - 24.0F, cr.y + 5.0F, 18.0F, 18.0F};
        const Rect kind_btn{cr.x + cr.width - 74.0F, cr.y + 5.0F, 46.0F, 18.0F};
        const Rect edit_btn{cr.x + cr.width - 116.0F, cr.y + 5.0F, 38.0F, 18.0F};
        if (is_sel && (close_btn.Contains(pt) || (show_full_btns && (kind_btn.Contains(pt) || edit_btn.Contains(pt))))) {
          return PointerCursorKind::Hand;
        }
        if (shared_->options.editable) {
          const bool near_r = (cr.x + cr.width - pt.x) <= 9.0F;
          const bool near_b = (cr.y + cr.height - pt.y) <= 9.0F;
          if (near_r && near_b) return PointerCursorKind::ResizeNorthWestSouthEast;
          if (near_r) return PointerCursorKind::ResizeHorizontal;
          if (near_b) return PointerCursorKind::ResizeVertical;
          return PointerCursorKind::Move;
        }
        return PointerCursorKind::Default;
      }
    }
    if (pt.x < m.row_hdr_w && pt.y < m.col_hdr_h) {
      return PointerCursorKind::Hand;
    }
    if (pt.y < m.col_hdr_h && pt.x >= m.row_hdr_w) {
      if (shared_->options.editable && HitTestColDivider(pt.x, m, sx).has_value()) {
        return PointerCursorKind::ResizeHorizontal;
      }
      return PointerCursorKind::Hand;
    }
    if (pt.x < m.row_hdr_w && pt.y >= m.col_hdr_h) {
      if (shared_->options.editable && HitTestRowDivider(pt.y, m, sy).has_value()) {
        return PointerCursorKind::ResizeVertical;
      }
      return PointerCursorKind::Hand;
    }
    if (shared_->options.editable) {
      const CellSelection cur = shared_->controller.Spreadsheet().ActiveCellSelection();
      const std::uint32_t r1 = std::max(cur.anchor_row, cur.end_row);
      const std::uint32_t c1 = std::max(cur.anchor_col, cur.end_col);
      const float hx = CellRightX(c1, m, sx, c1 <= m.frozen_cols);
      const float hy = CellBottomY(r1, m, sy, r1 <= m.frozen_rows);
      if (std::fabs(pt.x - hx) <= 7.0F && std::fabs(pt.y - hy) <= 7.0F) {
        return PointerCursorKind::Crosshair;
      }
    }
    if (shared_->callbacks.on_filter_column) {
      if (auto cell = HitTestCell(pt, m, sx, sy)) {
        const AutoFilterHeader af = ResolveAutoFilterHeader(ws);
        bool has_filter_btn = af.Matches(cell->first, cell->second);
        if (!has_filter_btn) {
          for (const auto& table : ws.tables) {
            if (table.header && cell->first == table.range.start.row &&
                cell->second >= table.range.start.col && cell->second <= table.range.end.col) {
              has_filter_btn = true;
              break;
            }
          }
        }
        if (has_filter_btn) {
          const float cx_r = CellRightX(cell->second, m, sx, cell->second <= m.frozen_cols);
          const float hit_w = std::max(18.0F, 20.0F * m.zoom);
          if (pt.x >= cx_r - hit_w && pt.x <= cx_r) {
            return PointerCursorKind::Hand;
          }
        }
      }
    }
    return PointerCursorKind::Default;
  }

public:
  static CellEditorGeometry EditorGeometry(const SpreadsheetSharedState& shared, CellPosition pos) {
    const auto doc = ControllerAccess::SharedDoc(shared.controller);
    const auto sheet = shared.controller.Spreadsheet().ActiveSheetIndex();
    if (!doc || !doc->AsWorkbook() || sheet >= doc->AsWorkbook()->sheets.size()) return {};
    const Worksheet& ws = doc->AsWorkbook()->sheets[sheet];
    const Size viewport = shared.viewport_size;
    const auto m = ComputeMetrics(ws, viewport, shared.options, shared.controller.Zoom());
    const float sx = std::clamp<float>(shared.scroll_x, 0.0F, m.max_scroll_x);
    const float sy = std::clamp<float>(shared.scroll_y, 0.0F, m.max_scroll_y);
    CellPosition end = pos;
    if (const auto* merged = FindMergedRange(ws, pos.row, pos.col)) {
      pos = {merged->start_row, merged->start_col};
      end = {merged->end_row, merged->end_col};
    }
    const bool frozen_x = pos.col <= m.frozen_cols;
    const bool frozen_y = pos.row <= m.frozen_rows;
    const float x = CellLeftX(pos.col, m, sx, frozen_x);
    const float y = CellTopY(pos.row, m, sy, frozen_y);
    const float right = CellRightX(end.col, m, sx, end.col <= m.frozen_cols);
    const float bottom = CellBottomY(end.row, m, sy, end.row <= m.frozen_rows);
    const float left_clip = m.row_hdr_w + (frozen_x ? 0.0F : m.frozen_w);
    const float top_clip = m.col_hdr_h + (frozen_y ? 0.0F : m.frozen_h);
    return {{x, y, right - x, bottom - y},
            {left_clip, top_clip, std::max(0.0F, viewport.width - 12.0F - left_clip),
             std::max(0.0F, viewport.height - 12.0F - top_clip)}};
  }

private:
  std::shared_ptr<SpreadsheetSharedState> shared_;
  SheetChartLabels labels_;
  Size viewport_size_{800.0F, 600.0F};
  std::uint64_t obs_doc_rev_ = 0;
  std::uint64_t obs_ui_rev_ = 0;
  std::uint64_t obs_meta_rev_ = 0;
  std::optional<OfficeController> obs_controller_;
  std::size_t obs_sheet_ = 0;
  float obs_zoom_ = 0.0F;
  float obs_sx_ = 0.0F;
  float obs_sy_ = 0.0F;
  bool dirty_paint_ = false;
  DragMode drag_mode_ = DragMode::None;
  std::optional<std::int64_t> drag_pointer_id_;
  std::optional<Point> last_hover_pos_;
  std::uint32_t drag_anchor_r_ = 1;
  std::uint32_t drag_anchor_c_ = 1;
  std::uint32_t last_drag_r_ = 1;
  std::uint32_t last_drag_c_ = 1;
  Point drag_pos_{};
  std::uint32_t resize_index_ = 0;
  float resize_start_coord_ = 0.0F;
  float resize_start_extent_ = 0.0F;
  float live_resize_extent_ = 0.0F;
  std::uint32_t fill_src_r0_ = 1;
  std::uint32_t fill_src_c0_ = 1;
  std::uint32_t fill_src_r1_ = 1;
  std::uint32_t fill_src_c1_ = 1;
  std::uint32_t fill_dst_r0_ = 1;
  std::uint32_t fill_dst_c0_ = 1;
  std::uint32_t fill_dst_r1_ = 1;
  std::uint32_t fill_dst_c1_ = 1;
  std::chrono::steady_clock::time_point last_click_time_{};
  std::uint32_t last_click_r_ = 0;
  std::uint32_t last_click_c_ = 0;
  std::chrono::steady_clock::time_point last_hdr_click_time_{};
  std::uint32_t last_hdr_click_col_ = 0;
  std::chrono::steady_clock::time_point last_row_hdr_click_time_{};
  std::uint32_t last_row_hdr_click_row_ = 0;
  float scroll_drag_offset_ = 0.0F;
  std::size_t drag_chart_index_ = 0;
  std::optional<std::size_t> selected_chart_index_;
  Point drag_chart_start_pt_{};
  double drag_chart_orig_x_ = 0.0;
  double drag_chart_orig_y_ = 0.0;
  double drag_chart_live_x_ = 0.0;
  double drag_chart_live_y_ = 0.0;
  double drag_chart_orig_w_ = 340.0;
  double drag_chart_orig_h_ = 210.0;
  double drag_chart_live_w_ = 340.0;
  double drag_chart_live_h_ = 210.0;
  std::chrono::steady_clock::time_point last_chart_click_time_{};
  std::optional<std::size_t> last_chart_click_idx_;
  struct TouchCellPending {
    std::int64_t pointer_id = 0;
    Point down_pos{};
    Point last_pos{};
    bool shift = false;
    bool ctrl_or_meta = false;
    bool is_touch = true;
    bool panning = false;
    std::optional<std::size_t> chart_idx;
  };
  void WarmText(TextMeasurer& measurer, const GridTextKey& key, const TextStyle& style, float width,
                TextLayoutOptions opts) {
    if (key.text.empty() || width <= 0.5F || !std::isfinite(width)) return;
    if (auto it = text_cache_.find(key); it != text_cache_.end()) {
      it->second.last_gen = text_cache_gen_;
      return;
    }
    TextLayout tl = LayoutCellText(measurer, key.text, key.runs, style, width, opts, key.zoom);
    const Size sz = tl.Metrics().size;
    // TextLayoutMetrics::size.width is clamped to the supplied max width even in NoWrap mode;
    // read unclipped line bounds so overflowing cells always keep PushClip.
    float min_x = 0.0F;
    float max_x = sz.width;
    const auto lines = tl.Lines();
    if (!lines.empty()) {
      min_x = lines[0].bounds.x;
      max_x = lines[0].bounds.x + lines[0].bounds.width;
      for (std::size_t li = 1; li < lines.size(); ++li) {
        min_x = std::min(min_x, lines[li].bounds.x);
        max_x = std::max(max_x, lines[li].bounds.x + lines[li].bounds.width);
      }
    }
    text_cache_.emplace(key, CachedGridText{std::move(tl), min_x, max_x, sz.height, text_cache_gen_});
  }

  void DrawCachedText(PaintContext& paint, Rect rect, const GridTextKey& key, const TextStyle& style,
                      TextLayoutOptions opts) const {
    if (auto it = text_cache_.find(key); it != text_cache_.end()) {
      float ty = rect.y;
      if (opts.vertical_align == TextVerticalAlign::Center) {
        ty = rect.y + (rect.height - it->second.height) * 0.5F;
      } else if (opts.vertical_align == TextVerticalAlign::Bottom) {
        ty = rect.y + rect.height - it->second.height;
      }
      paint.DrawText({rect.x, ty}, it->second.layout);
      return;
    }
    paint.DrawText(rect, key.text, style, opts);
  }

  // Shared by PrepareGeometry (TextLayout cache warmup) and PaintAboveContent so both use identical style/layout keys.
  ResolvedCellVisual ResolveCellVisual(
      const Worksheet& ws, const GridMetrics& m, const GridPalette& pal,
      const std::unordered_map<std::uint32_t, std::size_t>* row_lookup,
      const SheetCfPrecomp& cf_precomp, bool has_cf_precomp, bool show_formulas,
      AutoFilterHeader af_hdr,
      std::uint32_t r, std::uint32_t c, float x, float y, float w, float h,
      bool is_merged, const OfficeCell* cell) const {
    ResolvedCellVisual out;
    out.bg_col = (cell && !cell->fill_rgb.empty()) ? ParseHexColor(cell->fill_rgb, pal.surface_bg) : pal.surface_bg;
    bool styled_bold = false;
    bool table_header = false;
    std::optional<Color> cf_text_override;

    for (const auto& table : ws.tables) {
      const auto& a = table.range.start;
      const auto& b = table.range.end;
      if (r < a.row || r > b.row || c < a.col || c > b.col) continue;
      table_header = table.header && r == a.row;
      styled_bold = table_header || (table.totals && r == b.row);
      if (table.accent_rgb.empty()) break;
      const Color tint = ParseHexColor(table.accent_rgb, pal.accent);
      const bool light = table.style_name.starts_with("TableStyleLight") ||
                         table.style_name == "TableStyleMedium23";
      const bool band = (table.banded_rows && (r - a.row - table.header) % 2 == 0) ||
                        (table.banded_columns && (c - a.col) % 2 == 0);
      if (styled_bold || light) out.table_border = tint;
      if (!cell || cell->fill_rgb.empty()) {
        const float strength = table_header ? (light ? 0.22F : 1.0F) : (band ? (pal.is_dark ? 0.22F : 0.14F) : 0.0F);
        out.bg_col = Color{pal.surface_bg.red + (tint.red - pal.surface_bg.red) * strength,
                           pal.surface_bg.green + (tint.green - pal.surface_bg.green) * strength,
                           pal.surface_bg.blue + (tint.blue - pal.surface_bg.blue) * strength, 1.0F};
        if (table_header && !light) cf_text_override = Color::White();
      }
      break;
    }

    if (has_cf_precomp && cell && cell->numeric_value.has_value()) {
      const double v = *cell->numeric_value;
      for (std::size_t ri = 0; ri < ws.conditional_rules.size(); ++ri) {
        const auto& rule = ws.conditional_rules[ri];
        if (r < rule.start_row || r > rule.end_row || c < rule.start_col || c > rule.end_col) continue;
        if (rule.kind == ConditionalRuleKind::DataBar) {
          const double lo = cf_precomp.rule_minmax[ri].first;
          const double hi = cf_precomp.rule_minmax[ri].second;
          const float frac = static_cast<float>(std::clamp((v - lo) / std::max(1e-6, hi - lo), 0.0, 1.0));
          const Color bar_c = ParseHexColor(rule.fill_rgb, Color::Rgb(99, 195, 132));
          out.cf_databar = std::make_pair(frac, Color{bar_c.red, bar_c.green, bar_c.blue, 0.34F});
        } else if (rule.kind == ConditionalRuleKind::IconSet) {
          const double lo = cf_precomp.rule_minmax[ri].first;
          const double hi = cf_precomp.rule_minmax[ri].second;
          const double t = std::clamp((v - lo) / std::max(1e-6, hi - lo), 0.0, 1.0);
          if (t >= 0.67) out.cf_icon_col = Color::Rgb(22, 163, 74);       // green
          else if (t >= 0.33) out.cf_icon_col = Color::Rgb(217, 119, 6);  // amber
          else out.cf_icon_col = Color::Rgb(220, 38, 38);                 // red
        } else if (rule.kind == ConditionalRuleKind::ColorScale) {
          const double lo = cf_precomp.rule_minmax[ri].first;
          const double hi = cf_precomp.rule_minmax[ri].second;
          const float t = static_cast<float>(std::clamp((v - lo) / std::max(1e-6, hi - lo), 0.0, 1.0));
          const auto lerp_u8 = [](int a, int b, float u) {
            return static_cast<std::uint8_t>(std::clamp(static_cast<int>(std::lround(a + (b - a) * u)), 0, 255));
          };
          if (t < 0.5F) {
            const float u = t * 2.0F;
            out.bg_col = Color::Rgb(lerp_u8(248, 255, u), lerp_u8(190, 235, u), lerp_u8(186, 156, u));
          } else {
            const float u = (t - 0.5F) * 2.0F;
            out.bg_col = Color::Rgb(lerp_u8(255, 167, u), lerp_u8(235, 224, u), lerp_u8(156, 178, u));
          }
        } else if (rule.kind == ConditionalRuleKind::GreaterThan && v > rule.threshold) {
          if (!rule.fill_rgb.empty()) out.bg_col = ParseHexColor(rule.fill_rgb, out.bg_col);
          styled_bold |= rule.bold;
          if (!rule.text_rgb.empty()) cf_text_override = ParseHexColor(rule.text_rgb, pal.ink);
        } else if (rule.kind == ConditionalRuleKind::LessThan && v < rule.threshold) {
          if (!rule.fill_rgb.empty()) out.bg_col = ParseHexColor(rule.fill_rgb, out.bg_col);
          styled_bold |= rule.bold;
          if (!rule.text_rgb.empty()) cf_text_override = ParseHexColor(rule.text_rgb, pal.ink);
        } else if (cf_precomp.rule_stat_valid[ri] &&
                   ((rule.kind == ConditionalRuleKind::TopN && v >= cf_precomp.rule_stat_cutoff[ri]) ||
                    (rule.kind == ConditionalRuleKind::BottomN && v <= cf_precomp.rule_stat_cutoff[ri]) ||
                    (rule.kind == ConditionalRuleKind::AboveAverage && v > cf_precomp.rule_stat_cutoff[ri]))) {
          out.bg_col = rule.fill_rgb.empty()
                           ? (rule.kind == ConditionalRuleKind::BottomN ? Color::Rgb(254, 226, 226)
                                                                        : Color::Rgb(220, 252, 231))
                           : ParseHexColor(rule.fill_rgb, out.bg_col);
          styled_bold |= rule.bold;
          if (!rule.text_rgb.empty()) cf_text_override = ParseHexColor(rule.text_rgb, pal.ink);
        }
      }
    }
    if (has_cf_precomp && cell && !cell->DisplayText().empty()) {
      const std::string disp_low = ToLowerAscii(cell->DisplayText());
      for (std::size_t ri = 0; ri < ws.conditional_rules.size(); ++ri) {
        const auto& rule = ws.conditional_rules[ri];
        if (r < rule.start_row || r > rule.end_row || c < rule.start_col || c > rule.end_col) continue;
        if (rule.kind == ConditionalRuleKind::DuplicateValues) {
          if (auto it = cf_precomp.rule_dups[ri].find(std::string(cell->DisplayText()));
              it != cf_precomp.rule_dups[ri].end() && it->second > 1) {
            out.bg_col = rule.fill_rgb.empty() ? Color::Rgb(255, 221, 224)
                                               : ParseHexColor(rule.fill_rgb, Color::Rgb(255, 221, 224));
            cf_text_override = rule.text_rgb.empty() ? Color::Rgb(156, 0, 6)
                                                     : ParseHexColor(rule.text_rgb, Color::Rgb(156, 0, 6));
          }
        } else if (rule.kind == ConditionalRuleKind::TextContains && !rule.text_match.empty()) {
          if (disp_low.find(ToLowerAscii(rule.text_match)) != std::string::npos) {
            out.bg_col = rule.fill_rgb.empty() ? Color::Rgb(254, 243, 199)
                                               : ParseHexColor(rule.fill_rgb, Color::Rgb(254, 243, 199));
            styled_bold |= rule.bold;
            if (!rule.text_rgb.empty()) cf_text_override = ParseHexColor(rule.text_rgb, pal.ink);
          }
        }
      }
    }

    out.show_af_btn = (table_header || af_hdr.Matches(r, c)) && w >= 28.0F;
    if (!cell) return out;

    const std::string disp = (show_formulas && !cell->formula.empty())
                                 ? ("=" + cell->formula)
                                 : std::string(cell->DisplayText());
    if (disp.empty() || !(ws.show_zeros || show_formulas || cell->numeric_value != 0.0)) return out;

    const float right_pad = out.show_af_btn ? 20.0F : 2.0F;
    const bool is_num = (cell->type == CellValueType::Number || cell->numeric_value.has_value()) && !show_formulas;
    const bool is_err = (cell->type == CellValueType::Error);
    TextAlign ta = is_num ? TextAlign::Trailing : TextAlign::Leading;
    if (cell->align != ParagraphAlign::Default) ta = ToTextAlign(cell->align);
    Color txt_c = is_err ? pal.danger : (!cell->text_rgb.empty() ? ParseHexColor(cell->text_rgb, pal.ink) : pal.ink);
    if (!is_err && cf_text_override.has_value()) {
      txt_c = *cf_text_override;
    } else if (!is_err && pal.is_dark) {
      // Ensure readability in Dark Mode for both pastel fills and explicit black text on dark surfaces
      const float bg_lum = 0.299F * out.bg_col.red + 0.587F * out.bg_col.green + 0.114F * out.bg_col.blue;
      const float fg_lum = 0.299F * txt_c.red + 0.587F * txt_c.green + 0.114F * txt_c.blue;
      if (bg_lum > 0.62F && cell->text_rgb.empty()) {
        txt_c = Color::Rgb(24, 30, 38);
      } else if (bg_lum < 0.30F && fg_lum < 0.22F) {
        txt_c = pal.ink;
      }
    }
    float csz = static_cast<float>(cell->font_size_pt.value_or(ws.normal_font_size_pt) / 0.75) * m.zoom;
    const float indent_px = static_cast<float>(cell->indent_level) * 10.0F * m.zoom;
    const float icon_pad = out.cf_icon_col.has_value() ? (13.0F * m.zoom) : 0.0F;
    const float pad_l = 3.0F + icon_pad + ((ta == TextAlign::Leading) ? indent_px : 0.0F);
    const float pad_r = right_pad + ((ta == TextAlign::Trailing) ? indent_px : 0.0F);
    Rect rect{x + pad_l, y, std::max(0.0F, w - pad_l - pad_r), h};
    const Rect cell_clip{x + 1.0F, y + 1.0F, std::max(0.0F, w - 2.0F), std::max(0.0F, h - 2.0F)};
    if (cell->shrink_to_fit && !cell->wrap_text && cell->text_rotation_deg == 0 && rect.width > 8.0F) {
      const float approx_w = static_cast<float>(disp.size()) * csz * 0.56F;
      if (approx_w > rect.width) {
        csz = std::max(6.5F * m.zoom, csz * (rect.width / approx_w));
      }
    }
    if (cell->type == CellValueType::String && !cell->wrap_text && !cell->shrink_to_fit &&
        cell->text_rotation_deg == 0 && !is_merged && !out.show_af_btn) {
      auto available = [&](std::uint32_t col) {
        const OfficeCell* next = LookupCell(ws, row_lookup, r, col);
        return (!next || (next->DisplayText().empty() && next->formula.empty())) && !FindMergedRange(ws, r, col);
      };
      const float limit = csz * static_cast<float>(disp.size());
      float left = 0.0F;
      float right = 0.0F;
      if (ta != TextAlign::Leading) {
        for (auto col = c; col > 1 && left < limit && available(col - 1); --col) left += m.ColWidth(col - 1);
      }
      if (ta != TextAlign::Trailing) {
        for (auto col = c; col < m.total_cols && right < limit && available(col + 1); ++col) right += m.ColWidth(col + 1);
      }
      if (ta == TextAlign::Center) left = right = std::min(left, right);
      rect.x -= left;
      rect.width += left + right;
    }
    std::string render_text = disp;
    if (cell->text_rotation_deg == 255) {
      std::string stacked;
      for (std::size_t i = 0; i < disp.size();) {
        const unsigned char ch = static_cast<unsigned char>(disp[i]);
        std::size_t clen = 1;
        if ((ch & 0xE0) == 0xC0) clen = 2;
        else if ((ch & 0xF0) == 0xE0) clen = 3;
        else if ((ch & 0xF8) == 0xF0) clen = 4;
        clen = std::min(clen, disp.size() - i);
        if (!stacked.empty()) stacked.push_back('\n');
        stacked.append(disp, i, clen);
        i += clen;
      }
      render_text = std::move(stacked);
    }
    const std::string fam = cell->font_family.empty() ? ws.normal_font_family : cell->font_family;
    const FontWeight fw = (cell->bold || styled_bold) ? FontWeight::Bold : FontWeight::Regular;
    const FontSlant fs = cell->italic ? FontSlant::Italic : FontSlant::Normal;
    const TextDecoration fd = cell->underline ? TextDecoration::Underline : TextDecoration::None;
    const TextWrap tw = (cell->wrap_text || cell->text_rotation_deg == 255) ? TextWrap::Word : TextWrap::NoWrap;
    TextStyle style{MakeCellFont(fam, csz, fw, fs), txt_c, fd};
    CellText ct;
    ct.rect = rect;
    ct.clip_rect = (cell->text_rotation_deg != 0 || cell->shrink_to_fit) ? cell_clip : rect;
    ct.key = MakeGridTextKey(render_text, fam, csz, rect.width, fw, fs, fd, txt_c, ta, tw);
    ct.style = style;
    ct.options = {.align = ta,
                  .vertical_align = ToTextVerticalAlign(cell->vertical_align),
                  .wrap = tw};
    ct.rotation_deg = cell->text_rotation_deg;
    if (cell->text_rotation_deg == 0 && internal::HasCellRichText(*cell)) {
      ct.key.runs = cell->rich_runs;
      ct.key.zoom = m.zoom;
    }
    out.text = std::move(ct);
    return out;
  }

  void WarmVisibleTextLayouts(
      TextMeasurer& measurer, const Worksheet& ws, const GridMetrics& m,
      const std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>& row_lookup,
      Rect bounds, float sx, float sy) {
    ++text_cache_gen_;
    const GridPalette pal = ResolveGridPalette(shared_->controller.ThemeMode(), true);
    const bool show_formulas = shared_->controller.Spreadsheet().ShowFormulas();
    const CellSelection sel = shared_->controller.Spreadsheet().ActiveCellSelection();
    const std::uint32_t sel_r0 = std::min(sel.anchor_row, sel.end_row);
    const std::uint32_t sel_r1 = std::max(sel.anchor_row, sel.end_row);
    const std::uint32_t sel_c0 = std::min(sel.anchor_col, sel.end_col);
    const std::uint32_t sel_c1 = std::max(sel.anchor_col, sel.end_col);
    const bool has_cf_precomp = (cf_precomp_.rule_minmax.size() == ws.conditional_rules.size());
    const AutoFilterHeader af_hdr = ResolveAutoFilterHeader(ws);

    const float body_x = m.row_hdr_w + m.frozen_w;
    const float body_y = m.col_hdr_h + m.frozen_h;
    const std::uint32_t first_vis_r = RowAtY(body_y, m, sy);
    const std::uint32_t last_vis_r = std::min(m.total_rows, RowAtY(bounds.height + 40.0F, m, sy) + 1);
    const std::uint32_t first_vis_c = ColAtX(body_x, m, sx);
    const std::uint32_t last_vis_c = std::min(m.total_cols, ColAtX(bounds.width + 60.0F, m, sx) + 1);

    const float hdr_sz = 11.0F * m.zoom;
    auto warm_col_hdr = [&](std::uint32_t c) {
      const float cw = m.ColWidth(c);
      const bool active = (c >= sel_c0 && c <= sel_c1);
      const FontWeight hdr_w = active ? FontWeight::Bold : FontWeight::Regular;
      const Color hdr_c = active ? pal.accent_ink : pal.ink_sec;
      const std::string lbl = CellAddress::ColumnToLetters(c);
      const GridTextKey key = MakeGridTextKey(lbl, "", hdr_sz, cw, hdr_w, FontSlant::Normal,
                                              TextDecoration::None, hdr_c, TextAlign::Center, TextWrap::NoWrap);
      WarmText(measurer, key, TextStyle{Font::System(hdr_sz).WithWeight(hdr_w), hdr_c}, cw,
               TextLayoutOptions{.align = TextAlign::Center, .wrap = TextWrap::NoWrap});
    };
    for (std::uint32_t c = std::max(first_vis_c, m.frozen_cols + 1); c <= last_vis_c; ++c) warm_col_hdr(c);
    for (std::uint32_t c = 1; c <= m.frozen_cols; ++c) warm_col_hdr(c);

    auto warm_row_hdr = [&](std::uint32_t r) {
      if (m.RowHeight(r) <= 0.1F) return;
      const bool active = (r >= sel_r0 && r <= sel_r1);
      const FontWeight hdr_w = active ? FontWeight::Bold : FontWeight::Regular;
      const Color hdr_c = active ? pal.accent_ink : pal.ink_sec;
      const std::string lbl = std::to_string(r);
      const GridTextKey key = MakeGridTextKey(lbl, "", hdr_sz, m.row_hdr_w, hdr_w, FontSlant::Normal,
                                              TextDecoration::None, hdr_c, TextAlign::Center, TextWrap::NoWrap);
      WarmText(measurer, key, TextStyle{Font::System(hdr_sz).WithWeight(hdr_w), hdr_c}, m.row_hdr_w,
               TextLayoutOptions{.align = TextAlign::Center, .wrap = TextWrap::NoWrap});
    };
    for (std::uint32_t r = std::max(first_vis_r, m.frozen_rows + 1); r <= last_vis_r; ++r) warm_row_hdr(r);
    for (std::uint32_t r = 1; r <= m.frozen_rows; ++r) warm_row_hdr(r);

    auto warm_cell = [&](std::uint32_t r, std::uint32_t c, float w, float h, bool is_merged) {
      if (w <= 0.0F || h <= 0.0F) return;
      const OfficeCell* cell = LookupCell(ws, row_lookup.get(), r, c);
      if (!cell) return;
      const ResolvedCellVisual vis = ResolveCellVisual(
          ws, m, pal, row_lookup.get(), cf_precomp_, has_cf_precomp, show_formulas, af_hdr,
          r, c, 0.0F, 0.0F, w, h, is_merged, cell);
      if (vis.text) {
        WarmText(measurer, vis.text->key, vis.text->style, vis.text->rect.width,
                 TextLayoutOptions{.align = vis.text->options.align, .wrap = vis.text->options.wrap});
      }
    };

    auto warm_quadrant = [&](std::uint32_t r0, std::uint32_t r1, std::uint32_t c0, std::uint32_t c1) {
      for (std::uint32_t r = r0; r <= r1; ++r) {
        if (m.RowHeight(r) <= 0.1F) continue;
        if (!row_lookup || row_lookup->find(r) == row_lookup->end()) continue;
        const float rh = m.RowHeight(r);
        for (std::uint32_t c = c0; c <= c1; ++c) {
          if (!ws.merged_ranges.empty() && FindMergedRange(ws, r, c)) continue;
          warm_cell(r, c, m.ColWidth(c), rh, false);
        }
      }
      for (const auto& mr : ws.merged_ranges) {
        if (mr.end_row < r0 || mr.start_row > r1 || mr.end_col < c0 || mr.start_col > c1) continue;
        const float mw = m.ColOffset(mr.end_col) + m.ColWidth(mr.end_col) - m.ColOffset(mr.start_col);
        const float mh = m.RowOffset(mr.end_row) + m.RowHeight(mr.end_row) - m.RowOffset(mr.start_row);
        if (mw > 0.0F && mh > 0.0F) warm_cell(mr.start_row, mr.start_col, mw, mh, true);
      }
    };
    warm_quadrant(std::max(first_vis_r, m.frozen_rows + 1), last_vis_r,
                  std::max(first_vis_c, m.frozen_cols + 1), last_vis_c);
    if (m.frozen_rows > 0) warm_quadrant(1, m.frozen_rows, std::max(first_vis_c, m.frozen_cols + 1), last_vis_c);
    if (m.frozen_cols > 0) warm_quadrant(std::max(first_vis_r, m.frozen_rows + 1), last_vis_r, 1, m.frozen_cols);
    if (m.frozen_rows > 0 && m.frozen_cols > 0) warm_quadrant(1, m.frozen_rows, 1, m.frozen_cols);

    if (text_cache_.size() > 2500) {
      std::erase_if(text_cache_, [&](const auto& kv) {
        return text_cache_gen_ > kv.second.last_gen + 6;
      });
    }
  }

  std::optional<TouchCellPending> touch_pending_;
  float obs_vp_w_ = 0.0F;
  float obs_vp_h_ = 0.0F;
  SheetCfPrecomp cf_precomp_;
  std::uint64_t text_cache_gen_ = 0;
  std::unordered_map<GridTextKey, CachedGridText, GridTextKeyHash> text_cache_;
};

struct SpreadsheetGridModifier {
  using Extension = SpreadsheetGridExtension;
  std::shared_ptr<SpreadsheetSharedState> shared;
  SheetChartLabels labels;
  std::uint64_t doc_rev = 0;
  std::uint64_t ui_rev = 0;
  float scroll_x = 0.0F;
  float scroll_y = 0.0F;
  SpreadsheetViewOptions options;

  bool operator==(const SpreadsheetGridModifier&) const = default;
};

SpreadsheetGridExtension::SpreadsheetGridExtension(ViewNode&, const SpreadsheetGridModifier& mod)
    : shared_(mod.shared), labels_(mod.labels) {}

void SpreadsheetGridExtension::Update(ViewNode&, const SpreadsheetGridModifier& mod) {
  shared_ = mod.shared;
  labels_ = mod.labels;
  InvalidatePaint();
}

struct AutoFocusOnceModifier;

class AutoFocusOnceExtension final : public NodeExtension {
public:
  AutoFocusOnceExtension(ViewNode&, const AutoFocusOnceModifier& mod);

  void Update(ViewNode&, const AutoFocusOnceModifier& mod);

  FrameResult OnFrame(ViewNode&, const FrameInfo&) override {
    if (!done_) {
      done_ = true;
      (void)handle_.RequestFocus(false);
    }
    return {.needs_frame = false};
  }

private:
  ViewHandle handle_;
  OfficeController controller_;
  std::uint64_t token_ = 0;
  bool done_ = false;
};

struct AutoFocusOnceModifier {
  using Extension = AutoFocusOnceExtension;
  ViewHandle handle;
  OfficeController controller;
  std::uint64_t token = 0;
  bool operator==(const AutoFocusOnceModifier&) const = default;
};

AutoFocusOnceExtension::AutoFocusOnceExtension(ViewNode&, const AutoFocusOnceModifier& mod)
    : handle_(mod.handle), controller_(mod.controller), token_(mod.token) {}

void AutoFocusOnceExtension::Update(ViewNode&, const AutoFocusOnceModifier& mod) {
  handle_ = mod.handle;
  if (controller_ != mod.controller || token_ != mod.token) {
    controller_ = mod.controller;
    token_ = mod.token;
    done_ = false;
  }
}

[[huxerui::composable]]
View CellEditor(std::shared_ptr<SpreadsheetSharedState> shared, CellPosition position, Rect rect,
                bool flip_dropdown = false) {
  const auto [row, col] = position;
  const auto controller = shared->controller;
  const auto* edit = ControllerAccess::CellEdit(controller);
  if (!edit) return {};
  auto tf_handle = UseViewHandle();
  const std::uint64_t cur_key = (static_cast<std::uint64_t>(row) << 32) | col;

  const bool is_dark = (shared->controller.ThemeMode() == OfficeThemeMode::Dark);
  auto update = [controller](const TextEditingValue& v) {
    const auto* current = ControllerAccess::CellEdit(controller);
    if (current && current->in_grid) ControllerAccess::UpdateCellEdit(controller, v, CellEditSource::Grid);
  };
  auto finish = [shared, controller](bool commit, int move_dr, int move_dc) {
    const auto* current = ControllerAccess::CellEdit(controller);
    if (shared->controller != controller || !current || !current->in_grid || !shared->FinishEdit(commit)) return;
    if (move_dr != 0 || move_dc != 0) {
      shared->controller.Spreadsheet().MoveCellSelection(move_dr, move_dc);
    }
    (void)shared->grid_handle.RequestFocus(false);
  };

  const std::vector<std::string> valid_opts = shared->controller.Spreadsheet().CellValidationOptions(row, col);
  View field = CellTextField(controller, position, tf_handle)
      .With(Frame{.width = std::max(24.0F, rect.width), .height = std::max(24.0F, rect.height)},
            AutoFocusOnceModifier{tf_handle, controller, cur_key})
      .On<ViewEvents::KeyIntercept>([finish, controller](const KeyEvent& ev) {
        const auto* current = ControllerAccess::CellEdit(controller);
        if (!current || ev.type != KeyEventType::Down || current->value.composition) return false;
        if (ev.key == Key::Enter && !ev.modifiers.alt) {
          finish(true, ev.modifiers.shift ? -1 : 1, 0);
          return true;
        }
        if (ev.key == Key::Escape) {
          finish(false, 0, 0);
          return true;
        }
        if (ev.key == Key::Tab) {
          finish(true, 0, ev.modifiers.shift ? -1 : 1);
          return true;
        }
        return false;
      });
  std::optional<View> dropdown;
  if (!valid_opts.empty()) {
    const Color dd_bg = is_dark ? Color::Rgb(34, 41, 55) : Color::White();
    const Color dd_ink = is_dark ? Color::Rgb(229, 234, 242) : Color::Rgb(31, 35, 40);
    const Color dd_br = is_dark ? Color::Rgb(62, 70, 82) : Color::Rgb(203, 210, 220);
    Views items;
    for (const std::string& opt : valid_opts) {
      items.Add(Row {
        Text(opt)
            .LineLimit(1)
            .Overflow(TextOverflow::Ellipsis)
            .Style(TextStyle{Font::System(11.5F), dd_ink}),
      }.With(Padding(EdgeInsets::Symmetric(8.0F, 4.0F)),
             Background(dd_bg),
             PointerCursor(PointerCursorKind::Hand))
          .OnClick([update, finish, opt] {
            update(TextEditingValue::FromText(opt));
            finish(true, 1, 0);
          }));
    }
    const float dd_w = std::max(110.0F, rect.width);
    dropdown = ScrollView(Column { std::move(items) }.With(CrossAlign(CrossAxisAlignment::Stretch)))
                   .ScrollAxis(Axis::Vertical)
                   .With(Frame{.width = dd_w, .max_height = 160.0F},
                         Background(dd_bg),
                         Border(dd_br, 1.0F),
                         CornerRadius(4.0F),
                         ClipChildren(),
                         ScrollBar());
  }
  Views box;
  if (dropdown && flip_dropdown) box.Add(std::move(*dropdown));
  box.Add(std::move(field));
  if (dropdown && !flip_dropdown) box.Add(std::move(*dropdown));
  return Column { std::move(box) }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace

[[huxerui::composable]]
View SpreadsheetGridSurface(OfficeController controller, SpreadsheetViewOptions options,
                            SpreadsheetSurfaceCallbacks callbacks) {
  const std::uint64_t d_rev = ControllerAccess::DocRevision(controller);
  const std::uint64_t u_rev = ControllerAccess::UiRevision(controller);
  const std::size_t active_sheet = controller.Spreadsheet().ActiveSheetIndex();

  auto scroll_x = UseState<float>(0.0F);
  auto scroll_y = UseState<float>(0.0F);
  auto cursor_kind = UseState<PointerCursorKind>(PointerCursorKind::Default);
  auto last_sheet = UseState<std::size_t>(std::size_t{active_sheet});
  auto grid_handle = UseViewHandle();
  auto edit_revision = UseState(std::uint64_t{});
  (void)static_cast<std::uint64_t>(edit_revision);
  auto viewport_size = UseState(Size{});
  auto app_handle = UseApplication();

  auto shared_state = UseState(std::make_shared<SpreadsheetSharedState>(SpreadsheetSharedState{
      .controller = controller,
      .options = options,
      .callbacks = callbacks,
      .clipboard = app_handle.Clipboard(),
      .grid_handle = grid_handle,
      .edit_revision = edit_revision,
      .viewport_size = viewport_size,
      .scroll_x = scroll_x,
      .scroll_y = scroll_y,
      .cursor_kind = cursor_kind,
  }));
  std::shared_ptr<SpreadsheetSharedState> shared = shared_state;
  const bool switched = shared->controller != controller;
  shared->controller = controller;
  shared->options = options;
  shared->callbacks = std::move(callbacks);
  shared->clipboard = app_handle.Clipboard();
  shared->grid_handle = grid_handle;
  shared->scroll_x = scroll_x;
  shared->scroll_y = scroll_y;
  shared->cursor_kind = cursor_kind;

  const std::uint64_t meta_rev = ControllerAccess::MetaRevision(controller);
  auto last_meta_rev = UseState<std::uint64_t>(std::uint64_t{meta_rev});
  if (switched || last_sheet != active_sheet || last_meta_rev != meta_rev) {
    scroll_x = 0.0F;
    scroll_y = 0.0F;
    last_sheet = active_sheet;
    last_meta_rev = meta_rev;
  }
  const auto* edit = ControllerAccess::CellEdit(controller);
  const float sx = scroll_x;
  const float sy = scroll_y;
  const PointerCursorKind cur_cursor = cursor_kind;

  View surface = Column {}.With(
      Grow(),
      CrossAlign(CrossAxisAlignment::Stretch),
      Focusable{},
      PreventFocusChange{edit != nullptr},
      grid_handle,
      PointerCursor(cur_cursor),
      SpreadsheetGridModifier{shared, SheetChartLabels{
          UseString(strings::btn_chart), UseString(strings::btn_edit), UseString(strings::btn_line_chart),
          UseString(strings::btn_area_chart), UseString(strings::btn_scatter_chart),
          UseString(strings::btn_pie_chart), UseString(strings::btn_bar_chart), UseString(strings::btn_combo_chart),
          UseString(strings::chart_series_fmt, "{0}")}, d_rev, u_rev, sx, sy, options})
      .On<ViewEvents::ContextMenuRequested>([shared](Point window_pos) {
        if (shared->callbacks.on_context_menu) {
          shared->callbacks.on_context_menu(shared->last_ctx_target, shared->last_ctx_row,
                                            shared->last_ctx_col, window_pos);
        }
      })
      .On<ViewEvents::KeyDown>([shared, controller](const KeyEvent& ev) {
        if (ControllerAccess::CellEdit(controller)) return false;
        auto doc = ControllerAccess::SharedDoc(controller);
        if (!doc || !doc->AsWorkbook() || doc->AsWorkbook()->sheets.empty()) return false;
        const auto& sheets = doc->AsWorkbook()->sheets;
        const Worksheet& ws = sheets[std::min(controller.Spreadsheet().ActiveSheetIndex(), sheets.size() - 1)];
        const CellSelection sel = controller.Spreadsheet().ActiveCellSelection();
        const std::uint32_t max_r = std::max(shared->options.min_display_rows, ws.max_row + 30);
        const std::uint32_t max_c = std::max<std::uint32_t>({shared->options.min_display_cols, ws.max_col + 12, 36U});
        const bool ctrl = (ev.modifiers.control || ev.modifiers.meta) && !ev.modifiers.alt;

        if (ctrl) {
          if (ev.key == Key::C) {
            const std::string t = controller.CopySelectionText();
            if (!t.empty() && shared->clipboard && shared->clipboard->SupportsSynchronousText()) {
              (void)shared->clipboard->WriteText(t);
            }
            return true;
          }
          if (ev.key == Key::X && shared->options.editable) {
            const std::string t = controller.CutSelectionText();
            if (!t.empty() && shared->clipboard && shared->clipboard->SupportsSynchronousText()) {
              (void)shared->clipboard->WriteText(t);
            }
            return true;
          }
          if (ev.key == Key::V && shared->options.editable) {
            if (shared->clipboard && shared->clipboard->SupportsSynchronousText()) {
              if (auto sys = shared->clipboard->ReadText(); sys && !sys->empty()) {
                controller.PasteRichAtSelection(*sys);
              }
            } else if (controller.HasRichClipboard()) {
              controller.PasteRichAtSelection({});
            }
            return true;
          }
          if (ev.key == Key::Z && shared->options.editable) {
            if (ev.modifiers.shift) ControllerAccess::StepHistory(controller, true);
            else ControllerAccess::StepHistory(controller, false);
            return true;
          }
          if (ev.key == Key::Y && shared->options.editable) { ControllerAccess::StepHistory(controller, true); return true; }
          if (ev.key == Key::B && shared->options.editable) { controller.Spreadsheet().ToggleActiveCellBold(); return true; }
          if (ev.key == Key::I && shared->options.editable) { controller.Spreadsheet().ToggleActiveCellItalic(); return true; }
          if (ev.key == Key::U && shared->options.editable) { controller.Spreadsheet().ToggleActiveCellUnderline(); return true; }
          if (ev.key == Key::L && ev.modifiers.shift && shared->options.editable) {
            controller.Spreadsheet().ToggleAutoFilter();
            return true;
          }
          auto jump_edge = [&](int dr, int dc) {
            std::uint32_t r = sel.anchor_row;
            std::uint32_t c = sel.anchor_col;
            auto non_empty = [&](std::uint32_t rr, std::uint32_t cc) {
              const OfficeCell* ce = ws.CellAt(rr, cc);
              return ce && !ce->DisplayText().empty();
            };
            const bool start_filled = non_empty(r, c);
            std::uint32_t nr = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(r) + dr, 1, static_cast<int>(max_r)));
            std::uint32_t nc = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(c) + dc, 1, static_cast<int>(max_c)));
            if (start_filled && non_empty(nr, nc)) {
              while (true) {
                const int tr = static_cast<int>(r) + dr;
                const int tc = static_cast<int>(c) + dc;
                if (tr < 1 || tr > static_cast<int>(max_r) || tc < 1 || tc > static_cast<int>(max_c)) break;
                if (!non_empty(static_cast<std::uint32_t>(tr), static_cast<std::uint32_t>(tc))) break;
                r = static_cast<std::uint32_t>(tr);
                c = static_cast<std::uint32_t>(tc);
              }
            } else {
              r = nr;
              c = nc;
              while (!non_empty(r, c)) {
                const int tr = static_cast<int>(r) + dr;
                const int tc = static_cast<int>(c) + dc;
                if (tr < 1 || tr > static_cast<int>(max_r) || tc < 1 || tc > static_cast<int>(max_c)) break;
                r = static_cast<std::uint32_t>(tr);
                c = static_cast<std::uint32_t>(tc);
              }
            }
            if (ev.modifiers.shift) controller.Spreadsheet().SelectRange({{sel.anchor_row, sel.anchor_col}, {r, c}});
            else controller.Spreadsheet().SelectCell(r, c);
          };
          if (ev.key == Key::ArrowUp) { jump_edge(-1, 0); return true; }
          if (ev.key == Key::ArrowDown) { jump_edge(1, 0); return true; }
          if (ev.key == Key::ArrowLeft) { jump_edge(0, -1); return true; }
          if (ev.key == Key::ArrowRight) { jump_edge(0, 1); return true; }
        }

        auto ensure_cell_visible = [&](std::uint32_t tr, std::uint32_t tc) {
          const float vp_w = shared->viewport_size->width;
          const float vp_h = shared->viewport_size->height;
          if (vp_w <= 1.0F || vp_h <= 1.0F) return;
          const float z = controller.Zoom();
          const auto [rh, cw, hw] = BaseGridDimensions(shared->options, z);
          const std::uint32_t fr = std::min<std::uint32_t>(ws.frozen_rows, 64U);
          const std::uint32_t fc = std::min<std::uint32_t>(ws.frozen_cols, 64U);
          const auto col_x = [&](std::uint32_t n) { return static_cast<float>(ColumnOffsetPx(ws, n, cw / z)) * z; };
          const auto row_y = [&](std::uint32_t n) { return static_cast<float>(RowOffsetPt(ws, n, rh * 0.75 / z) / 0.75) * z; };
          if (tc > fc) {
            const float frozen_w = col_x(fc);
            const float cl = col_x(tc - 1);
            const float cr = col_x(tc);
            float sx = shared->scroll_x;
            const float vis_w = std::max(24.0F, vp_w - hw - frozen_w - 14.0F);
            if (cl < sx + frozen_w) sx = std::max(0.0F, cl - frozen_w);
            else if (cr > sx + frozen_w + vis_w) sx = std::max(0.0F, cr - frozen_w - vis_w);
            shared->scroll_x = std::clamp(sx, 0.0F, shared->scroll_extent.width);
          }
          if (tr > fr) {
            const float frozen_h = row_y(fr);
            const float rt = row_y(tr - 1);
            const float rb = row_y(tr);
            float sy = shared->scroll_y;
            const float vis_h = std::max(24.0F, vp_h - rh - frozen_h - 14.0F);
            if (rt < sy + frozen_h) sy = std::max(0.0F, rt - frozen_h);
            else if (rb > sy + frozen_h + vis_h) sy = std::max(0.0F, rb - frozen_h - vis_h);
            shared->scroll_y = std::clamp(sy, 0.0F, shared->scroll_extent.height);
          }
        };

        auto move_cell = [&](int dr, int dc, bool extend) {
          if (extend) {
            const std::uint32_t nr = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.end_row) + dr, 1, static_cast<int>(max_r)));
            const std::uint32_t nc = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.end_col) + dc, 1, static_cast<int>(max_c)));
            controller.Spreadsheet().SelectRange({{sel.anchor_row, sel.anchor_col}, {nr, nc}});
            ensure_cell_visible(nr, nc);
          } else {
            const std::uint32_t nr = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.anchor_row) + dr, 1, static_cast<int>(max_r)));
            const std::uint32_t nc = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.anchor_col) + dc, 1, static_cast<int>(max_c)));
            controller.Spreadsheet().SelectCell(nr, nc);
            ensure_cell_visible(nr, nc);
          }
        };

        switch (ev.key) {
          case Key::ArrowUp: move_cell(-1, 0, ev.modifiers.shift); return true;
          case Key::ArrowDown: move_cell(1, 0, ev.modifiers.shift); return true;
          case Key::ArrowLeft: move_cell(0, -1, ev.modifiers.shift); return true;
          case Key::ArrowRight: move_cell(0, 1, ev.modifiers.shift); return true;
          case Key::Tab: move_cell(0, ev.modifiers.shift ? -1 : 1, false); return true;
          case Key::Enter: move_cell(ev.modifiers.shift ? -1 : 1, 0, false); return true;
          case Key::PageDown: move_cell(15, 0, ev.modifiers.shift); return true;
          case Key::PageUp: move_cell(-15, 0, ev.modifiers.shift); return true;
          case Key::Delete:
          case Key::Backspace:
            if (shared->options.editable) {
              controller.Spreadsheet().ClearActiveCell();
              return true;
            }
            return false;
          case Key::F2:
            if (shared->options.editable) {
              shared->BeginEdit(controller.Spreadsheet().ActiveFormulaBarText());
              return true;
            }
            return false;
          default:
            break;
        }
        if (shared->options.editable && !ctrl && !ev.modifiers.alt && !ev.text.empty()) {
          const unsigned char c0 = static_cast<unsigned char>(ev.text[0]);
          if (c0 >= 32U && c0 != 127U) {
            shared->BeginEdit(ev.text, CellEditSource::Overwrite);
            return true;
          }
        }
        return false;
      });

  Views layers;
  layers.Add(std::move(surface));
  if (options.editable && edit && edit->in_grid) {
    const auto [cell, clip] = SpreadsheetGridExtension::EditorGeometry(*shared, edit->position);
    // Keep the text input mounted when its cell scrolls behind a frozen pane or out of view.
    const bool visible = cell.width > 0 && cell.height > 0 &&
                         cell.x + cell.width > clip.x && cell.y + cell.height > clip.y &&
                         cell.x < clip.x + clip.width && cell.y < clip.y + clip.height;
    // Clamp editor rectangle to the visible clip intersection so scrolled wide merged cells stay covered.
    Rect vis_cell = cell;
    if (visible) {
      const float vis_x0 = std::max(cell.x, clip.x);
      const float vis_x1 = std::min(cell.x + cell.width, clip.x + clip.width);
      vis_cell.x = vis_x0;
      vis_cell.width = std::max(24.0F, vis_x1 - vis_x0);
    }
    const bool flip_dropdown = visible &&
                               !shared->controller.Spreadsheet().CellValidationOptions(edit->position.row, edit->position.col).empty() &&
                               (vis_cell.y + vis_cell.height + 164.0F > clip.y + clip.height) &&
                               (vis_cell.y - clip.y > clip.y + clip.height - (vis_cell.y + vis_cell.height));
    const float dd_est_h = flip_dropdown ? std::min(162.0F, static_cast<float>(shared->controller.Spreadsheet().CellValidationOptions(edit->position.row, edit->position.col).size()) * 24.0F + 4.0F) : 0.0F;
    const Point offset = visible
                             ? Point{vis_cell.x - clip.x, std::max(0.0F, vis_cell.y - clip.y - dd_est_h)}
                             : Point{clip.width, clip.height};
    layers.Add(Stack {
      Stack {
        CellEditor(shared, edit->position, vis_cell, flip_dropdown).With(Offset(offset)),
      }.With(Frame{.width = clip.width, .height = clip.height}, Offset(Point{clip.x, clip.y}),
             ClipChildren{}, Align(HorizontalAlignment::Start, VerticalAlignment::Start)),
    }.With(Align(HorizontalAlignment::Start, VerticalAlignment::Start)));
  }
  return Stack { std::move(layers) }
      .With(Grow(), ClipChildren{}, Align(HorizontalAlignment::Stretch, VerticalAlignment::Stretch))
      .On<ViewEvents::ScrollInput>([shared, controller](const ScrollInputEvent& ev) {
        if (ev.phase == ScrollPhase::Cancel) return false;
        if (HandleScrollZoom(controller, ev)) return true;
        auto doc = ControllerAccess::SharedDoc(controller);
        if (!doc || !doc->AsWorkbook() || doc->AsWorkbook()->sheets.empty()) return false;
        if (ev.delta_x == 0.0F && ev.delta_y == 0.0F) return true;
        const float max_sx = shared->scroll_extent.width;
        const float max_sy = shared->scroll_extent.height;
        if (ev.kind == ScrollInputKind::Wheel) {
          if (ev.modifiers.shift || std::fabs(ev.delta_x) > std::fabs(ev.delta_y)) {
            const float dx = (std::fabs(ev.delta_x) > 0.01F) ? ev.delta_x : ev.delta_y;
            const float cur_x = shared->scroll_x;
            shared->scroll_x = std::clamp(cur_x + dx, 0.0F, max_sx);
          } else {
            const float cur_y = shared->scroll_y;
            shared->scroll_y = std::clamp(cur_y + ev.delta_y, 0.0F, max_sy);
          }
        } else {
          if (ev.modifiers.shift && std::fabs(ev.delta_x) <= 0.01F) {
            const float cur_x = shared->scroll_x;
            shared->scroll_x = std::clamp(cur_x + ev.delta_y, 0.0F, max_sx);
          } else {
            if (ev.delta_x != 0.0F) {
              const float cur_x = shared->scroll_x;
              shared->scroll_x = std::clamp(cur_x + ev.delta_x, 0.0F, max_sx);
            }
            if (ev.delta_y != 0.0F) {
              const float cur_y = shared->scroll_y;
              shared->scroll_y = std::clamp(cur_y + ev.delta_y, 0.0F, max_sy);
            }
          }
        }
        return true;
      });
}

} // namespace huxerui::office::internal
