#include "internal/spreadsheet_view.h"

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>

#include <huxerui/app.h>
#include <huxerui/clipboard.h>
#include <huxerui/event.h>
#include <huxerui/huxerui.h>
#include <huxerui/paint.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>

#include "internal/controller_access.h"

namespace huxerui::office::internal {
namespace {

Color ParseHexColor(std::string_view hex, Color fallback) {
  if (hex.size() == 7 && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() != 6) return fallback;
  auto nib = [](char c) -> int {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return 10 + (c - 'a');
    if (c >= 'A' && c <= 'F') return 10 + (c - 'A');
    return -1;
  };
  const int r0 = nib(hex[0]), r1 = nib(hex[1]);
  const int g0 = nib(hex[2]), g1 = nib(hex[3]);
  const int b0 = nib(hex[4]), b1 = nib(hex[5]);
  if (r0 < 0 || r1 < 0 || g0 < 0 || g1 < 0 || b0 < 0 || b1 < 0) return fallback;
  return Color::Rgb(static_cast<std::uint8_t>((r0 << 4) | r1),
                    static_cast<std::uint8_t>((g0 << 4) | g1),
                    static_cast<std::uint8_t>((b0 << 4) | b1));
}

TextAlign ToTextAlign(ParagraphAlign a) {
  switch (a) {
    case ParagraphAlign::Center: return TextAlign::Center;
    case ParagraphAlign::Right: return TextAlign::Trailing;
    default: return TextAlign::Leading;
  }
}

Font MakeCellFont(std::string_view family, float size_px, FontWeight weight, FontSlant slant) {
  if (family == "Consolas" || family == "Courier New" || family == "Cascadia Mono" || family == "Monospace") {
    return Font::Monospace(size_px).WithWeight(weight).WithSlant(slant);
  }
  if (!family.empty() && family != "System") {
    return Font::Named(std::string(family), size_px).WithWeight(weight).WithSlant(slant);
  }
  return Font::System(size_px).WithWeight(weight).WithSlant(slant);
}

struct InlineCellEditInfo {
  bool active = false;
  std::uint32_t row = 1;
  std::uint32_t col = 1;
  std::string initial_text;
  Rect rect{};
};

struct SpreadsheetSharedState {
  OfficeController controller;
  SpreadsheetViewOptions options;
  SpreadsheetSurfaceCallbacks callbacks;
  std::shared_ptr<Clipboard> clipboard;
  ViewHandle grid_handle;
  State<float> scroll_x;
  State<float> scroll_y;
  State<InlineCellEditInfo> inline_edit;
};

struct SpreadsheetGridModifier;

class SpreadsheetGridExtension final : public NodeExtension {
public:
  SpreadsheetGridExtension(ViewNode&, const SpreadsheetGridModifier& mod);
  void Update(ViewNode&, const SpreadsheetGridModifier& mod);

  bool HitTest(ViewNode& node, Point point) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(point);
  }

  PaintInvalidation PrepareGeometry(ViewNode& node, TextMeasurer&) override {
    const Rect cb = node.ContentBounds();
    viewport_size_ = Size{cb.width, cb.height};
    const std::uint64_t d_rev = ControllerAccess::DocRevision(shared_->controller);
    const std::uint64_t u_rev = ControllerAccess::UiRevision(shared_->controller);
    const float sx = shared_->scroll_x;
    const float sy = shared_->scroll_y;
    const bool changed = (d_rev != obs_doc_rev_ || u_rev != obs_ui_rev_ ||
                          std::fabs(sx - obs_sx_) > 0.1F || std::fabs(sy - obs_sy_) > 0.1F ||
                          dirty_paint_);
    obs_doc_rev_ = d_rev;
    obs_ui_rev_ = u_rev;
    obs_sx_ = sx;
    obs_sy_ = sy;
    dirty_paint_ = false;
    return changed ? PaintInvalidation::Foreground : PaintInvalidation::None;
  }

  PointerResult OnPointer(ViewNode& node, const PointerEvent& event) override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->WorkbookData() || doc->WorkbookData()->sheets.empty()) return PointerResult::Ignored;
    const auto& sheets = doc->WorkbookData()->sheets;
    const std::size_t s_idx = std::min(shared_->controller.ActiveSheetIndex(), sheets.size() - 1);
    const Worksheet& ws = sheets[s_idx];

    const Rect cb = node.ContentBounds();
    const GridMetrics m = ComputeMetrics(ws, Size{cb.width, cb.height});
    const float sx = shared_->scroll_x;
    const float sy = shared_->scroll_y;

    if (event.type == PointerEventType::Down) {
      if (event.changed_button == PointerButton::Secondary) {
        CancelInlineEdit();
        if (auto cell = HitTestCell(event.position, m, sx, sy)) {
          const CellSelection sel = shared_->controller.ActiveCellSelection();
          const std::uint32_t r0 = std::min(sel.anchor_row, sel.end_row);
          const std::uint32_t r1 = std::max(sel.anchor_row, sel.end_row);
          const std::uint32_t c0 = std::min(sel.anchor_col, sel.end_col);
          const std::uint32_t c1 = std::max(sel.anchor_col, sel.end_col);
          if (!(cell->first >= r0 && cell->first <= r1 && cell->second >= c0 && cell->second <= c1)) {
            shared_->controller.SelectCell(cell->first, cell->second);
          }
        }
        InvalidatePaint();
        return PointerResult::Ignored;
      }

      if (event.changed_button == PointerButton::Primary || event.changed_button == PointerButton::None) {
        (void)shared_->grid_handle.RequestFocus(false);
        // Click on top-left corner selects populated region
        if (event.position.x < m.row_hdr_w && event.position.y < m.col_hdr_h) {
          CancelInlineEdit();
          shared_->controller.SelectRange(1, 1, std::max<std::uint32_t>(1, ws.max_row),
                                          std::max<std::uint32_t>(1, ws.max_col));
          InvalidatePaint();
          return PointerResult::Handled;
        }
        // Click on column header selects column
        if (event.position.y < m.col_hdr_h && event.position.x >= m.row_hdr_w) {
          CancelInlineEdit();
          const std::uint32_t c = ColAtX(event.position.x, m, sx);
          shared_->controller.SelectRange(1, c, std::max<std::uint32_t>(ws.max_row, 50U), c);
          InvalidatePaint();
          return PointerResult::Handled;
        }
        // Click on row header selects row
        if (event.position.x < m.row_hdr_w && event.position.y >= m.col_hdr_h) {
          CancelInlineEdit();
          const std::uint32_t r = RowAtY(event.position.y, m, sy);
          shared_->controller.SelectRange(r, 1, r, std::max<std::uint32_t>(ws.max_col, 16U));
          InvalidatePaint();
          return PointerResult::Handled;
        }

        if (auto cell = HitTestCell(event.position, m, sx, sy)) {
          const auto now = std::chrono::steady_clock::now();
          const double ms = std::chrono::duration<double, std::milli>(now - last_click_time_).count();
          const bool same_cell = (cell->first == last_click_r_ && cell->second == last_click_c_);
          const bool is_double = (ms < 420.0 && same_cell);
          last_click_time_ = now;
          last_click_r_ = cell->first;
          last_click_c_ = cell->second;

          if (is_double && shared_->options.editable) {
            shared_->controller.SelectCell(cell->first, cell->second);
            BeginInlineEdit(cell->first, cell->second, shared_->controller.ActiveFormulaBarText(), m, sx, sy);
            return PointerResult::Handled;
          }

          CancelInlineEdit();
          const CellSelection cur = shared_->controller.ActiveCellSelection();
          if (event.modifiers.shift) {
            shared_->controller.SelectRange(cur.anchor_row, cur.anchor_col, cell->first, cell->second);
          } else {
            shared_->controller.SelectCell(cell->first, cell->second);
          }
          drag_pointer_id_ = event.pointer_id;
          drag_anchor_r_ = event.modifiers.shift ? cur.anchor_row : cell->first;
          drag_anchor_c_ = event.modifiers.shift ? cur.anchor_col : cell->second;
          drag_pos_ = event.position;
          dirty_paint_ = true;
          InvalidatePaint();
          return PointerResult::Capture;
        }
      }
    }

    if (drag_pointer_id_ && *drag_pointer_id_ == event.pointer_id) {
      if (event.type == PointerEventType::Move) {
        drag_pos_ = event.position;
        const std::uint32_t r = RowAtY(event.position.y, m, sy);
        const std::uint32_t c = ColAtX(event.position.x, m, sx);
        shared_->controller.SelectRange(drag_anchor_r_, drag_anchor_c_, r, c);
        dirty_paint_ = true;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) {
        drag_pointer_id_.reset();
        return PointerResult::Handled;
      }
    }
    return PointerResult::Ignored;
  }

  FrameResult OnFrame(ViewNode& node, const FrameInfo& frame) override {
    if (!drag_pointer_id_) return {.needs_frame = false};
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->WorkbookData() || doc->WorkbookData()->sheets.empty()) return {.needs_frame = false};
    const auto& sheets = doc->WorkbookData()->sheets;
    const Worksheet& ws = sheets[std::min(shared_->controller.ActiveSheetIndex(), sheets.size() - 1)];
    const Rect cb = node.ContentBounds();
    const Size sz{cb.width, cb.height};
    const GridMetrics m = ComputeMetrics(ws, sz);

    float sx = shared_->scroll_x;
    float sy = shared_->scroll_y;
    bool moved = false;
    const float speed = 520.0F * static_cast<float>(frame.delta_time);
    if (drag_pos_.y > sz.height - 16.0F) {
      sy = std::clamp(sy + speed, 0.0F, m.max_scroll_y);
      moved = true;
    } else if (drag_pos_.y < m.col_hdr_h + m.frozen_h + 8.0F && sy > 0.0F) {
      sy = std::max(0.0F, sy - speed);
      moved = true;
    }
    if (drag_pos_.x > sz.width - 16.0F) {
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
      shared_->controller.SelectRange(drag_anchor_r_, drag_anchor_c_, r, c);
      InvalidatePaint();
    }
    return {.needs_frame = true};
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->WorkbookData() || doc->WorkbookData()->sheets.empty()) return;
    const auto& sheets = doc->WorkbookData()->sheets;
    const std::size_t s_idx = std::min(shared_->controller.ActiveSheetIndex(), sheets.size() - 1);
    const Worksheet& ws = sheets[s_idx];

    const Rect bounds = node.ContentBounds();
    const GridMetrics m = ComputeMetrics(ws, Size{bounds.width, bounds.height});
    const float sx = std::clamp<float>(shared_->scroll_x, 0.0F, m.max_scroll_x);
    const float sy = std::clamp<float>(shared_->scroll_y, 0.0F, m.max_scroll_y);
    const auto row_lookup = ControllerAccess::SheetRowLookup(shared_->controller, s_idx);

    const Color accent = Color::Rgb(33, 115, 70);
    const Color accent_soft = Color::Rgb(232, 244, 238);
    const Color accent_ink = Color::Rgb(22, 86, 50);
    const Color hdr_bg = Color::Rgb(245, 247, 250);
    const Color border_strong = Color::Rgb(203, 210, 220);
    const Color grid_col = shared_->controller.ShowGridLines() ? Color::Rgb(218, 223, 229) : Color::Transparent();
    const Color ink = Color::Rgb(31, 35, 40);
    const Color ink_sec = Color::Rgb(82, 91, 102);
    const Color danger = Color::Rgb(196, 43, 28);
    const bool show_formulas = shared_->controller.ShowFormulas();

    const CellSelection sel = shared_->controller.ActiveCellSelection();
    const std::uint32_t sel_r0 = std::min(sel.anchor_row, sel.end_row);
    const std::uint32_t sel_r1 = std::max(sel.anchor_row, sel.end_row);
    const std::uint32_t sel_c0 = std::min(sel.anchor_col, sel.end_col);
    const std::uint32_t sel_c1 = std::max(sel.anchor_col, sel.end_col);

    paint.PushClip(bounds);
    paint.PushTransform({.translate_x = bounds.x, .translate_y = bounds.y});
    paint.DrawRect({0.0F, 0.0F, bounds.width, bounds.height}, Color::White());

    const StrokeStyle line1{.width = 1.0F};
    const StrokeStyle line2{.width = 2.0F};

    auto draw_cell = [&](std::uint32_t r, std::uint32_t c, float x, float y) {
      const SheetRow* sr = nullptr;
      if (auto it = row_lookup->find(r); it != row_lookup->end() && it->second < ws.rows.size()) {
        sr = &ws.rows[it->second];
      }
      const OfficeCell* cell = nullptr;
      if (sr) {
        for (const auto& cc : sr->cells) {
          if (cc.col == c) { cell = &cc; break; }
        }
      }
      paint.DrawRect({x, y, m.col_w, m.row_h},
                     (cell && !cell->fill_rgb.empty()) ? ParseHexColor(cell->fill_rgb, Color::White()) : Color::White());
      if (grid_col.alpha > 0.01F) {
        paint.DrawLine({x + m.col_w - 0.5F, y}, {x + m.col_w - 0.5F, y + m.row_h}, grid_col, line1);
        paint.DrawLine({x, y + m.row_h - 0.5F}, {x + m.col_w, y + m.row_h - 0.5F}, grid_col, line1);
      }
      if (cell) {
        const std::string disp = (show_formulas && !cell->formula.empty())
                                     ? ("=" + cell->formula)
                                     : std::string(cell->DisplayText());
        if (!disp.empty()) {
          const bool is_num = (cell->type == CellValueType::Number || cell->numeric_value.has_value()) && !show_formulas;
          const bool is_err = (cell->type == CellValueType::Error);
          TextAlign ta = is_num ? TextAlign::Trailing : TextAlign::Leading;
          if (cell->align != ParagraphAlign::Default) ta = ToTextAlign(cell->align);
          const Color txt_c = is_err ? danger
                                     : (!cell->text_rgb.empty() ? ParseHexColor(cell->text_rgb, ink) : ink);
          const float csz = (cell->font_size_pt.has_value() ? static_cast<float>(*cell->font_size_pt) : 12.0F) * m.zoom;
          paint.PushClip({x + 2.0F, y, m.col_w - 4.0F, m.row_h});
          paint.DrawText({x + 6.0F, y, m.col_w - 12.0F, m.row_h}, disp,
                         TextStyle{MakeCellFont(cell->font_family, csz,
                                                cell->bold ? FontWeight::Bold : FontWeight::Regular,
                                                cell->italic ? FontSlant::Italic : FontSlant::Normal),
                                   txt_c,
                                   cell->underline ? TextDecoration::Underline : TextDecoration::None},
                         TextLayoutOptions{.align = ta, .vertical_align = TextVerticalAlign::Center,
                                           .wrap = cell->wrap_text ? TextWrap::Word : TextWrap::NoWrap});
          paint.PopClip();
        }
      }
    };

    auto draw_selection_overlay = [&](const Rect& clip_rect, bool is_frozen_r, bool is_frozen_c) {
      paint.PushClip(clip_rect);
      const float x0 = CellLeftX(sel_c0, m, sx, is_frozen_c);
      const float x1 = CellLeftX(sel_c1, m, sx, is_frozen_c) + m.col_w;
      const float y0 = CellTopY(sel_r0, m, sy, is_frozen_r);
      const float y1 = CellTopY(sel_r1, m, sy, is_frozen_r) + m.row_h;
      const Rect sr{x0, y0, x1 - x0, y1 - y0};
      if (sr.Intersects(clip_rect)) {
        const bool multi = (sel_r1 > sel_r0 || sel_c1 > sel_c0);
        if (multi) {
          paint.DrawRect(sr, Color{accent.red, accent.green, accent.blue, 0.10F});
          // Keep anchor cell white-tinted like Excel
          const float ax = CellLeftX(sel.anchor_col, m, sx, is_frozen_c);
          const float ay = CellTopY(sel.anchor_row, m, sy, is_frozen_r);
          paint.DrawRect({ax + 1.0F, ay + 1.0F, m.col_w - 2.0F, m.row_h - 2.0F}, Color::Rgb(255, 255, 255, 0.45F));
        }
        paint.DrawBorder({sr.x + 0.5F, sr.y + 0.5F, sr.width - 1.0F, sr.height - 1.0F}, accent, line2);
        // Bottom-right Fill Handle square
        paint.DrawRect({sr.x + sr.width - 5.5F, sr.y + sr.height - 5.5F, 6.0F, 6.0F}, accent);
        paint.DrawBorder({sr.x + sr.width - 5.5F, sr.y + sr.height - 5.5F, 6.0F, 6.0F}, Color::White(), line1);
      }
      paint.PopClip();
    };

    const float body_x = m.row_hdr_w + m.frozen_w;
    const float body_y = m.col_hdr_h + m.frozen_h;
    const std::uint32_t first_vis_r = m.frozen_rows + 1 + static_cast<std::uint32_t>(std::max(0.0F, sy) / m.row_h);
    const std::uint32_t last_vis_r = std::min(m.total_rows, first_vis_r + static_cast<std::uint32_t>(bounds.height / m.row_h) + 2);
    const std::uint32_t first_vis_c = m.frozen_cols + 1 + static_cast<std::uint32_t>(std::max(0.0F, sx) / m.col_w);
    const std::uint32_t last_vis_c = std::min(m.total_cols, first_vis_c + static_cast<std::uint32_t>(bounds.width / m.col_w) + 2);

    // 1. Main scrollable quadrant
    const Rect main_clip{body_x, body_y, std::max(0.0F, bounds.width - body_x), std::max(0.0F, bounds.height - body_y)};
    paint.PushClip(main_clip);
    for (std::uint32_t r = first_vis_r; r <= last_vis_r; ++r) {
      const float y = body_y + static_cast<float>(r - m.frozen_rows - 1) * m.row_h - sy;
      for (std::uint32_t c = first_vis_c; c <= last_vis_c; ++c) {
        const float x = body_x + static_cast<float>(c - m.frozen_cols - 1) * m.col_w - sx;
        draw_cell(r, c, x, y);
      }
    }
    paint.PopClip();
    draw_selection_overlay(main_clip, false, false);

    // 2. Frozen top rows (horizontally scrolled, vertically sticky)
    if (m.frozen_rows > 0) {
      const Rect frow_clip{body_x, m.col_hdr_h, std::max(0.0F, bounds.width - body_x), m.frozen_h};
      paint.PushClip(frow_clip);
      for (std::uint32_t r = 1; r <= m.frozen_rows; ++r) {
        const float y = m.col_hdr_h + static_cast<float>(r - 1) * m.row_h;
        for (std::uint32_t c = first_vis_c; c <= last_vis_c; ++c) {
          const float x = body_x + static_cast<float>(c - m.frozen_cols - 1) * m.col_w - sx;
          draw_cell(r, c, x, y);
        }
      }
      paint.PopClip();
      draw_selection_overlay(frow_clip, true, false);
    }

    // 3. Frozen left columns (vertically scrolled, horizontally sticky)
    if (m.frozen_cols > 0) {
      const Rect fcol_clip{m.row_hdr_w, body_y, m.frozen_w, std::max(0.0F, bounds.height - body_y)};
      paint.PushClip(fcol_clip);
      for (std::uint32_t r = first_vis_r; r <= last_vis_r; ++r) {
        const float y = body_y + static_cast<float>(r - m.frozen_rows - 1) * m.row_h - sy;
        for (std::uint32_t c = 1; c <= m.frozen_cols; ++c) {
          const float x = m.row_hdr_w + static_cast<float>(c - 1) * m.col_w;
          draw_cell(r, c, x, y);
        }
      }
      paint.PopClip();
      draw_selection_overlay(fcol_clip, false, true);
    }

    // 4. Top-left frozen corner intersection
    if (m.frozen_rows > 0 && m.frozen_cols > 0) {
      const Rect fboth_clip{m.row_hdr_w, m.col_hdr_h, m.frozen_w, m.frozen_h};
      paint.PushClip(fboth_clip);
      for (std::uint32_t r = 1; r <= m.frozen_rows; ++r) {
        const float y = m.col_hdr_h + static_cast<float>(r - 1) * m.row_h;
        for (std::uint32_t c = 1; c <= m.frozen_cols; ++c) {
          const float x = m.row_hdr_w + static_cast<float>(c - 1) * m.col_w;
          draw_cell(r, c, x, y);
        }
      }
      paint.PopClip();
      draw_selection_overlay(fboth_clip, true, true);
    }

    // Freeze split dividers
    if (m.frozen_rows > 0) {
      paint.DrawLine({0.0F, body_y - 0.5F}, {bounds.width, body_y - 0.5F}, accent, StrokeStyle{.width = 1.6F});
    }
    if (m.frozen_cols > 0) {
      paint.DrawLine({body_x - 0.5F, 0.0F}, {body_x - 0.5F, bounds.height}, accent, StrokeStyle{.width = 1.6F});
    }

    // 5. Sticky Column Headers (A, B, ..., Z, AA...)
    auto draw_col_hdr = [&](std::uint32_t c, float x) {
      const bool active = (c >= sel_c0 && c <= sel_c1);
      paint.DrawRect({x, 0.0F, m.col_w, m.col_hdr_h}, active ? accent_soft : hdr_bg);
      if (active) paint.DrawRect({x, m.col_hdr_h - 2.0F, m.col_w, 2.0F}, accent);
      paint.DrawLine({x + m.col_w - 0.5F, 0.0F}, {x + m.col_w - 0.5F, m.col_hdr_h}, Color::Rgb(218, 223, 229), line1);
      paint.DrawText({x, 0.0F, m.col_w, m.col_hdr_h}, CellAddress::ColumnToLetters(c),
                     TextStyle{Font::System(11.5F * m.zoom).WithWeight(active ? FontWeight::Bold : FontWeight::Medium),
                               active ? accent_ink : ink_sec},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    };
    paint.PushClip({body_x, 0.0F, std::max(0.0F, bounds.width - body_x), m.col_hdr_h});
    for (std::uint32_t c = first_vis_c; c <= last_vis_c; ++c) {
      draw_col_hdr(c, body_x + static_cast<float>(c - m.frozen_cols - 1) * m.col_w - sx);
    }
    paint.PopClip();
    if (m.frozen_cols > 0) {
      paint.PushClip({m.row_hdr_w, 0.0F, m.frozen_w, m.col_hdr_h});
      for (std::uint32_t c = 1; c <= m.frozen_cols; ++c) {
        draw_col_hdr(c, m.row_hdr_w + static_cast<float>(c - 1) * m.col_w);
      }
      paint.PopClip();
    }
    paint.DrawLine({0.0F, m.col_hdr_h - 0.5F}, {bounds.width, m.col_hdr_h - 0.5F}, border_strong, line1);

    // 6. Sticky Row Headers (1, 2, 3...)
    auto draw_row_hdr = [&](std::uint32_t r, float y) {
      const bool active = (r >= sel_r0 && r <= sel_r1);
      paint.DrawRect({0.0F, y, m.row_hdr_w, m.row_h}, active ? accent_soft : hdr_bg);
      if (active) paint.DrawRect({m.row_hdr_w - 2.0F, y, 2.0F, m.row_h}, accent);
      paint.DrawLine({0.0F, y + m.row_h - 0.5F}, {m.row_hdr_w, y + m.row_h - 0.5F}, Color::Rgb(218, 223, 229), line1);
      paint.DrawText({0.0F, y, m.row_hdr_w, m.row_h}, std::to_string(r),
                     TextStyle{Font::System(11.0F * m.zoom).WithWeight(active ? FontWeight::Bold : FontWeight::Regular),
                               active ? accent_ink : ink_sec},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    };
    paint.PushClip({0.0F, body_y, m.row_hdr_w, std::max(0.0F, bounds.height - body_y)});
    for (std::uint32_t r = first_vis_r; r <= last_vis_r; ++r) {
      draw_row_hdr(r, body_y + static_cast<float>(r - m.frozen_rows - 1) * m.row_h - sy);
    }
    paint.PopClip();
    if (m.frozen_rows > 0) {
      paint.PushClip({0.0F, m.col_hdr_h, m.row_hdr_w, m.frozen_h});
      for (std::uint32_t r = 1; r <= m.frozen_rows; ++r) {
        draw_row_hdr(r, m.col_hdr_h + static_cast<float>(r - 1) * m.row_h);
      }
      paint.PopClip();
    }
    paint.DrawLine({m.row_hdr_w - 0.5F, 0.0F}, {m.row_hdr_w - 0.5F, bounds.height}, border_strong, line1);

    // 7. Top-left select-all corner
    paint.DrawRect({0.0F, 0.0F, m.row_hdr_w, m.col_hdr_h}, hdr_bg);
    paint.DrawLine({m.row_hdr_w - 0.5F, 0.0F}, {m.row_hdr_w - 0.5F, m.col_hdr_h}, border_strong, line1);
    paint.DrawLine({0.0F, m.col_hdr_h - 0.5F}, {m.row_hdr_w, m.col_hdr_h - 0.5F}, border_strong, line1);
    paint.DrawRect({m.row_hdr_w - 10.0F, m.col_hdr_h - 10.0F, 7.0F, 7.0F}, Color::Rgb(196, 204, 214), CornerRadii{1.0F});

    // 8. Subtle scroll thumb indicators (vertical & horizontal)
    if (m.max_scroll_y > 1.0F && bounds.height > m.col_hdr_h + 30.0F) {
      const float track_h = bounds.height - m.col_hdr_h - 10.0F;
      const float thumb_h = std::max(28.0F, track_h * (track_h / (track_h + m.max_scroll_y)));
      const float thumb_y = m.col_hdr_h + 4.0F + (sy / m.max_scroll_y) * (track_h - thumb_h);
      paint.DrawRect({bounds.width - 7.0F, thumb_y, 5.0F, thumb_h}, Color::Rgb(140, 150, 165, 0.45F), CornerRadii{2.5F});
    }
    if (m.max_scroll_x > 1.0F && bounds.width > m.row_hdr_w + 30.0F) {
      const float track_w = bounds.width - m.row_hdr_w - 14.0F;
      const float thumb_w = std::max(32.0F, track_w * (track_w / (track_w + m.max_scroll_x)));
      const float thumb_x = m.row_hdr_w + 4.0F + (sx / m.max_scroll_x) * (track_w - thumb_w);
      paint.DrawRect({thumb_x, bounds.height - 7.0F, thumb_w, 5.0F}, Color::Rgb(140, 150, 165, 0.45F), CornerRadii{2.5F});
    }

    paint.PopTransform();
    paint.PopClip();
  }

private:
  struct GridMetrics {
    float zoom = 1.0F;
    float row_h = 26.0F;
    float col_w = 112.0F;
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
  };

  GridMetrics ComputeMetrics(const Worksheet& ws, Size vp) const {
    GridMetrics m;
    m.zoom = shared_->controller.Zoom();
    m.row_h = std::max(22.0F, 26.0F * m.zoom);
    m.col_w = std::max(80.0F, 112.0F * m.zoom);
    m.row_hdr_w = std::max(44.0F, 48.0F * m.zoom);
    m.col_hdr_h = m.row_h;
    m.total_rows = std::max(shared_->options.min_display_rows, ws.max_row + 30);
    m.total_cols = std::max<std::uint32_t>({shared_->options.min_display_cols, ws.max_col + 12, 36U});
    m.frozen_rows = std::min<std::uint32_t>(ws.frozen_rows, 4U);
    m.frozen_cols = std::min<std::uint32_t>(ws.frozen_cols, 4U);
    m.frozen_w = static_cast<float>(m.frozen_cols) * m.col_w;
    m.frozen_h = static_cast<float>(m.frozen_rows) * m.row_h;
    const float scroll_cols_w = static_cast<float>(m.total_cols > m.frozen_cols ? (m.total_cols - m.frozen_cols) : 0) * m.col_w;
    const float scroll_rows_h = static_cast<float>(m.total_rows > m.frozen_rows ? (m.total_rows - m.frozen_rows) : 0) * m.row_h;
    m.max_scroll_x = std::max(0.0F, scroll_cols_w - std::max(0.0F, vp.width - m.row_hdr_w - m.frozen_w) + 24.0F);
    m.max_scroll_y = std::max(0.0F, scroll_rows_h - std::max(0.0F, vp.height - m.col_hdr_h - m.frozen_h) + 24.0F);
    return m;
  }

  static float CellLeftX(std::uint32_t col, const GridMetrics& m, float sx, bool frozen_pane) {
    if (col <= m.frozen_cols || frozen_pane) {
      return m.row_hdr_w + static_cast<float>(col - 1) * m.col_w;
    }
    return m.row_hdr_w + m.frozen_w + static_cast<float>(col - m.frozen_cols - 1) * m.col_w - sx;
  }

  static float CellTopY(std::uint32_t row, const GridMetrics& m, float sy, bool frozen_pane) {
    if (row <= m.frozen_rows || frozen_pane) {
      return m.col_hdr_h + static_cast<float>(row - 1) * m.row_h;
    }
    return m.col_hdr_h + m.frozen_h + static_cast<float>(row - m.frozen_rows - 1) * m.row_h - sy;
  }

  static std::uint32_t ColAtX(float x, const GridMetrics& m, float sx) {
    if (m.frozen_cols > 0 && x < m.row_hdr_w + m.frozen_w) {
      const int idx = static_cast<int>((x - m.row_hdr_w) / m.col_w) + 1;
      return static_cast<std::uint32_t>(std::clamp(idx, 1, static_cast<int>(m.frozen_cols)));
    }
    const float rel = x - (m.row_hdr_w + m.frozen_w) + sx;
    const int idx = static_cast<int>(m.frozen_cols) + static_cast<int>(std::floor(rel / m.col_w)) + 1;
    return static_cast<std::uint32_t>(std::clamp(idx, 1, static_cast<int>(m.total_cols)));
  }

  static std::uint32_t RowAtY(float y, const GridMetrics& m, float sy) {
    if (m.frozen_rows > 0 && y < m.col_hdr_h + m.frozen_h) {
      const int idx = static_cast<int>((y - m.col_hdr_h) / m.row_h) + 1;
      return static_cast<std::uint32_t>(std::clamp(idx, 1, static_cast<int>(m.frozen_rows)));
    }
    const float rel = y - (m.col_hdr_h + m.frozen_h) + sy;
    const int idx = static_cast<int>(m.frozen_rows) + static_cast<int>(std::floor(rel / m.row_h)) + 1;
    return static_cast<std::uint32_t>(std::clamp(idx, 1, static_cast<int>(m.total_rows)));
  }

  static std::optional<std::pair<std::uint32_t, std::uint32_t>> HitTestCell(
      Point p, const GridMetrics& m, float sx, float sy) {
    if (p.x < m.row_hdr_w || p.y < m.col_hdr_h) return std::nullopt;
    return std::make_pair(RowAtY(p.y, m, sy), ColAtX(p.x, m, sx));
  }

  void BeginInlineEdit(std::uint32_t r, std::uint32_t c, std::string init_txt,
                       const GridMetrics& m, float sx, float sy) {
    const float x = CellLeftX(c, m, sx, c <= m.frozen_cols);
    const float y = CellTopY(r, m, sy, r <= m.frozen_rows);
    shared_->inline_edit = InlineCellEditInfo{
        .active = true,
        .row = r,
        .col = c,
        .initial_text = std::move(init_txt),
        .rect = {x, y, m.col_w, m.row_h},
    };
  }

  void CancelInlineEdit() {
    const InlineCellEditInfo cur = shared_->inline_edit;
    if (cur.active) {
      shared_->inline_edit = InlineCellEditInfo{};
    }
  }

  std::shared_ptr<SpreadsheetSharedState> shared_;
  Size viewport_size_{800.0F, 600.0F};
  std::uint64_t obs_doc_rev_ = 0;
  std::uint64_t obs_ui_rev_ = 0;
  float obs_sx_ = 0.0F;
  float obs_sy_ = 0.0F;
  bool dirty_paint_ = false;
  std::optional<std::int64_t> drag_pointer_id_;
  std::uint32_t drag_anchor_r_ = 1;
  std::uint32_t drag_anchor_c_ = 1;
  Point drag_pos_{};
  std::chrono::steady_clock::time_point last_click_time_{};
  std::uint32_t last_click_r_ = 0;
  std::uint32_t last_click_c_ = 0;
};

struct SpreadsheetGridModifier {
  using Extension = SpreadsheetGridExtension;
  std::shared_ptr<SpreadsheetSharedState> shared;
  std::uint64_t doc_rev = 0;
  std::uint64_t ui_rev = 0;
  float scroll_x = 0.0F;
  float scroll_y = 0.0F;
  bool operator==(const SpreadsheetGridModifier&) const = default;
};

SpreadsheetGridExtension::SpreadsheetGridExtension(ViewNode&, const SpreadsheetGridModifier& mod)
    : shared_(mod.shared) {}

void SpreadsheetGridExtension::Update(ViewNode&, const SpreadsheetGridModifier& mod) {
  shared_ = mod.shared;
  InvalidatePaint();
}

[[huxerui::composable]]
View FloatingCellEditor(OfficeController controller, InlineCellEditInfo info,
                        State<InlineCellEditInfo> edit_state, ViewHandle grid_handle) {
  auto val = UseState(TextEditingValue::FromText(info.initial_text));
  auto synced_key = UseState<std::uint64_t>(0);
  auto tf_handle = UseViewHandle();
  const std::uint64_t cur_key = (static_cast<std::uint64_t>(info.row) << 32) | info.col;
  if (synced_key != cur_key) {
    val = TextEditingValue::FromText(info.initial_text);
    synced_key = cur_key;
    UseApplicationTaskScope().Post([tf_handle] { (void)tf_handle.RequestFocus(false); });
  }
  TextFieldStyle tf = TextFieldStyle::Default();
  tf.variant = TextFieldVariant::Outlined;
  tf.show_label = false;
  tf.text_style = TextStyle{Font::System(12.0F), Color::Rgb(31, 35, 40)};
  tf.caret = Color::Rgb(33, 115, 70);
  tf.selection = Color::Rgb(33, 115, 70, 0.22F);
  tf.border_width = 2.0F;
  tf.focused_border_width = 2.0F;
  tf.padding = EdgeInsets::Symmetric(5.0F, 1.0F);
  tf.outlined.background = Color::White();
  tf.outlined.border = Color::Rgb(33, 115, 70);
  tf.outlined.focused_border = Color::Rgb(33, 115, 70);
  tf.outlined.corner_radii = CornerRadii{0.0F};
  tf.outlined.minimum_height = std::max(22.0F, info.rect.height);
  ThemeDefinition def;
  def.Set(std::move(tf));

  return Column {
    Column {}.With(Frame{.height = std::max(0.0F, info.rect.y)}),
    Row {
      Column {}.With(Frame{.width = std::max(0.0F, info.rect.x)}),
      Theme(def,
            TextField(val)
                .OnChanged([val](const TextEditingValue& v) { val = v; })
                .OnSubmitted([controller, info, val, edit_state, grid_handle] {
                  controller.EditCell(info.row, info.col, val->text);
                  edit_state = InlineCellEditInfo{};
                  controller.MoveCellSelection(1, 0);
                  (void)grid_handle.RequestFocus(false);
                })
                .With(Frame{.width = std::max(80.0F, info.rect.width + 24.0F),
                            .height = std::max(22.0F, info.rect.height)},
                      tf_handle)
                .On<ViewEvents::KeyDown>([controller, info, val, edit_state, grid_handle](const KeyEvent& ev) {
                  if (ev.key == Key::Escape) {
                    edit_state = InlineCellEditInfo{};
                    (void)grid_handle.RequestFocus(false);
                    return true;
                  }
                  if (ev.key == Key::Tab) {
                    controller.EditCell(info.row, info.col, val->text);
                    edit_state = InlineCellEditInfo{};
                    controller.MoveCellSelection(0, ev.modifiers.shift ? -1 : 1);
                    (void)grid_handle.RequestFocus(false);
                    return true;
                  }
                  return false;
                })),
    },
  }.With(Grow());
}

} // namespace

[[huxerui::composable]]
huxerui::View SpreadsheetGridSurface(OfficeController controller, SpreadsheetViewOptions options,
                                     SpreadsheetSurfaceCallbacks callbacks) {
  const std::uint64_t d_rev = ControllerAccess::DocRevision(controller);
  const std::uint64_t u_rev = ControllerAccess::UiRevision(controller);
  const std::size_t active_sheet = controller.ActiveSheetIndex();

  auto scroll_x = UseState<float>(0.0F);
  auto scroll_y = UseState<float>(0.0F);
  auto last_sheet = UseState<std::size_t>(std::size_t{active_sheet});
  auto inline_edit = UseState<InlineCellEditInfo>(InlineCellEditInfo{});
  auto grid_handle = UseViewHandle();
  auto app_handle = UseApplication();

  if (last_sheet != active_sheet) {
    scroll_x = 0.0F;
    scroll_y = 0.0F;
    inline_edit = InlineCellEditInfo{};
    last_sheet = active_sheet;
  }

  auto shared = std::make_shared<SpreadsheetSharedState>(SpreadsheetSharedState{
      .controller = controller,
      .options = options,
      .callbacks = std::move(callbacks),
      .clipboard = app_handle.Clipboard(),
      .grid_handle = grid_handle,
      .scroll_x = scroll_x,
      .scroll_y = scroll_y,
      .inline_edit = inline_edit,
  });

  const float sx = scroll_x;
  const float sy = scroll_y;

  View grid_surface = Column {}.With(
      Grow(),
      CrossAlign(CrossAxisAlignment::Stretch),
      Focusable{},
      grid_handle,
      PointerCursor(PointerCursorKind::Crosshair),
      SpreadsheetGridModifier{shared, d_rev, u_rev, sx, sy})
      .On<ViewEvents::ContextMenuRequested>([shared](Point window_pos) {
        if (shared->callbacks.on_context_menu) {
          shared->callbacks.on_context_menu(window_pos);
        }
      })
      .On<ViewEvents::ScrollInput>([shared, controller](const ScrollInputEvent& ev) {
        if (ev.modifiers.control) {
          if (ev.delta_y > 0.0F) controller.ZoomIn();
          else if (ev.delta_y < 0.0F) controller.ZoomOut();
          return true;
        }
        auto doc = ControllerAccess::SharedDoc(controller);
        if (!doc || !doc->WorkbookData() || doc->WorkbookData()->sheets.empty()) return false;
        const auto& sheets = doc->WorkbookData()->sheets;
        const Worksheet& ws = sheets[std::min(controller.ActiveSheetIndex(), sheets.size() - 1)];
        const float zoom = controller.Zoom();
        const float row_h = std::max(22.0F, 26.0F * zoom);
        const float col_w = std::max(80.0F, 112.0F * zoom);
        const std::uint32_t total_rows = std::max(shared->options.min_display_rows, ws.max_row + 30);
        const std::uint32_t total_cols = std::max<std::uint32_t>({shared->options.min_display_cols, ws.max_col + 12, 36U});
        const float max_sy = std::max(0.0F, static_cast<float>(total_rows) * row_h - 320.0F);
        const float max_sx = std::max(0.0F, static_cast<float>(total_cols) * col_w - 480.0F);
        if (ev.modifiers.shift || std::fabs(ev.delta_x) > std::fabs(ev.delta_y)) {
          const float dx = (std::fabs(ev.delta_x) > 0.01F) ? -ev.delta_x : -ev.delta_y;
          const float cur_x = shared->scroll_x;
          shared->scroll_x = std::clamp(cur_x + dx * 56.0F, 0.0F, max_sx);
        } else {
          const float cur_y = shared->scroll_y;
          shared->scroll_y = std::clamp(cur_y - ev.delta_y * 56.0F, 0.0F, max_sy);
        }
        return true;
      })
      .On<ViewEvents::KeyDown>([shared, controller](const KeyEvent& ev) {
        const InlineCellEditInfo cur_ed = shared->inline_edit;
        if (cur_ed.active) return false;
        auto doc = ControllerAccess::SharedDoc(controller);
        if (!doc || !doc->WorkbookData() || doc->WorkbookData()->sheets.empty()) return false;
        const auto& sheets = doc->WorkbookData()->sheets;
        const Worksheet& ws = sheets[std::min(controller.ActiveSheetIndex(), sheets.size() - 1)];
        const CellSelection sel = controller.ActiveCellSelection();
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
                controller.PasteTextAtSelection(*sys);
              }
            }
            return true;
          }
          if (ev.key == Key::Z && shared->options.editable) {
            if (ev.modifiers.shift) controller.Redo();
            else controller.Undo();
            return true;
          }
          if (ev.key == Key::Y && shared->options.editable) { controller.Redo(); return true; }
          if (ev.key == Key::B && shared->options.editable) { controller.ToggleActiveCellBold(); return true; }
          if (ev.key == Key::I && shared->options.editable) { controller.ToggleActiveCellItalic(); return true; }
          if (ev.key == Key::U && shared->options.editable) { controller.ToggleActiveCellUnderline(); return true; }
        }

        auto move_cell = [&](int dr, int dc, bool extend) {
          if (extend) {
            const std::uint32_t nr = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.end_row) + dr, 1, static_cast<int>(max_r)));
            const std::uint32_t nc = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.end_col) + dc, 1, static_cast<int>(max_c)));
            controller.SelectRange(sel.anchor_row, sel.anchor_col, nr, nc);
          } else {
            const std::uint32_t nr = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.anchor_row) + dr, 1, static_cast<int>(max_r)));
            const std::uint32_t nc = static_cast<std::uint32_t>(std::clamp<int>(static_cast<int>(sel.anchor_col) + dc, 1, static_cast<int>(max_c)));
            controller.SelectCell(nr, nc);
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
              controller.ClearActiveCell();
              return true;
            }
            return false;
          case Key::F2:
            if (shared->options.editable) {
              const float z = controller.Zoom();
              const float rh = std::max(22.0F, 26.0F * z);
              const float cw = std::max(80.0F, 112.0F * z);
              const float hw = std::max(44.0F, 48.0F * z);
              const float cur_sx = shared->scroll_x;
              const float cur_sy = shared->scroll_y;
              const std::uint32_t fr = std::min<std::uint32_t>(ws.frozen_rows, 4U);
              const std::uint32_t fc = std::min<std::uint32_t>(ws.frozen_cols, 4U);
              const float x = (sel.anchor_col <= fc)
                                  ? (hw + static_cast<float>(sel.anchor_col - 1) * cw)
                                  : (hw + static_cast<float>(fc) * cw + static_cast<float>(sel.anchor_col - fc - 1) * cw - cur_sx);
              const float y = (sel.anchor_row <= fr)
                                  ? (rh + static_cast<float>(sel.anchor_row - 1) * rh)
                                  : (rh + static_cast<float>(fr) * rh + static_cast<float>(sel.anchor_row - fr - 1) * rh - cur_sy);
              shared->inline_edit = InlineCellEditInfo{
                  .active = true, .row = sel.anchor_row, .col = sel.anchor_col,
                  .initial_text = controller.ActiveFormulaBarText(), .rect = {x, y, cw, rh},
              };
              return true;
            }
            return false;
          default:
            break;
        }
        if (shared->options.editable && !ctrl && !ev.modifiers.alt && !ev.text.empty()) {
          const unsigned char c0 = static_cast<unsigned char>(ev.text[0]);
          if (c0 >= 32U && c0 != 127U) {
            const float z = controller.Zoom();
            const float rh = std::max(22.0F, 26.0F * z);
            const float cw = std::max(80.0F, 112.0F * z);
            const float hw = std::max(44.0F, 48.0F * z);
            const float cur_sx = shared->scroll_x;
            const float cur_sy = shared->scroll_y;
            const std::uint32_t fr = std::min<std::uint32_t>(ws.frozen_rows, 4U);
            const std::uint32_t fc = std::min<std::uint32_t>(ws.frozen_cols, 4U);
            const float x = (sel.anchor_col <= fc)
                                ? (hw + static_cast<float>(sel.anchor_col - 1) * cw)
                                : (hw + static_cast<float>(fc) * cw + static_cast<float>(sel.anchor_col - fc - 1) * cw - cur_sx);
            const float y = (sel.anchor_row <= fr)
                                ? (rh + static_cast<float>(sel.anchor_row - 1) * rh)
                                : (rh + static_cast<float>(fr) * rh + static_cast<float>(sel.anchor_row - fr - 1) * rh - cur_sy);
            shared->inline_edit = InlineCellEditInfo{
                .active = true, .row = sel.anchor_row, .col = sel.anchor_col,
                .initial_text = ev.text, .rect = {x, y, cw, rh},
            };
            return true;
          }
        }
        return false;
      });

  const InlineCellEditInfo ed = inline_edit;
  if (ed.active && options.editable) {
    return Stack {
      std::move(grid_surface),
      FloatingCellEditor(controller, ed, inline_edit, grid_handle),
    }.With(Grow());
  }
  return grid_surface;
}

} // namespace huxerui::office::internal
