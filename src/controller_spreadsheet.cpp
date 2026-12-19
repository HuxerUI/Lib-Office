#include "internal/cell_value.h"
#include "internal/controller_access.h"
#include "internal/comments.h"
#include "internal/controller_impl.h"
#include "internal/document_text.h"
#include "internal/number_format.h"
#include "internal/print_area.h"
#include "internal/rich_text.h"
#include "internal/text_util.h"

#include <mbedtls/sha256.h>

#include <cctype>
#include <cmath>
#include <cstdio>
#include <limits>

namespace huxerui::office {

namespace strings = huxerui_office::strings;
using internal::CellEditSource;
using internal::ControllerAccess;
using internal::DocumentText;
using internal::EnsureSheetCell;

namespace {

std::string DefaultSeriesName(std::size_t number) {
  return DocumentText(StringVariant::Format(strings::chart_series_fmt, number), "Series " + std::to_string(number));
}

bool CanWriteCell(const Worksheet& sheet, std::uint32_t row, std::uint32_t col) {
  if (!sheet.protection.enabled) return true;
  const auto* cell = sheet.CellAt(row, col);
  return cell && !cell->locked;
}

struct SelectionBounds {
  std::uint32_t first_row;
  std::uint32_t last_row;
  std::uint32_t first_col;
  std::uint32_t last_col;
};

SelectionBounds BoundsOf(const CellSelection& selection) {
  return {std::min(selection.anchor_row, selection.end_row), std::max(selection.anchor_row, selection.end_row),
          std::min(selection.anchor_col, selection.end_col), std::max(selection.anchor_col, selection.end_col)};
}

template <class Fn>
void ForEachExistingCell(Worksheet& sheet, SelectionBounds bounds, Fn edit) {
  for (auto& row : sheet.rows) {
    if (row.row_index < bounds.first_row || row.row_index > bounds.last_row) continue;
    for (auto& cell : row.cells) {
      if (cell.col >= bounds.first_col && cell.col <= bounds.last_col) edit(cell);
    }
    if (bounds.first_row == bounds.last_row) break;
  }
}

template <class Fn>
bool EditExistingCells(internal::ControllerImpl& impl, Fn edit) {
  if (!impl.doc || !impl.doc->AsWorkbook() || impl.active_sheet >= impl.doc->AsWorkbook()->sheets.size()) return false;
  impl.PushUndoAndDetach();
  auto& sheet = impl.doc->AsWorkbook()->sheets[impl.active_sheet];
  ForEachExistingCell(sheet, BoundsOf(impl.active_cell), edit);
  impl.dirty = true;
  impl.NotifyDocChanged();
  return true;
}

bool ToggleCellStyle(internal::ControllerImpl& impl, bool OfficeCell::*style) {
  if (!impl.doc || !impl.doc->AsWorkbook() || impl.active_sheet >= impl.doc->AsWorkbook()->sheets.size()) return false;
  const auto bounds = BoundsOf(impl.active_cell);
  const auto& sheet = impl.doc->AsWorkbook()->sheets[impl.active_sheet];
  const auto* anchor = sheet.CellAt(bounds.first_row, bounds.first_col);
  const bool next = !(anchor && anchor->*style);
  return EditExistingCells(impl, [=](OfficeCell& cell) { cell.*style = next; });
}

} // namespace

std::size_t SpreadsheetController::ActiveSheetIndex() const { (void)impl_->ObserveUi(); return impl_->active_sheet; }

void SpreadsheetController::SetActiveSheet(std::size_t sheet_index) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return;
  if (sheet_index >= impl_->doc->AsWorkbook()->sheets.size()) return;
  if (impl_->active_sheet != sheet_index) {
    if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return;
    impl_->active_sheet = sheet_index;
    const auto& sheet = impl_->doc->AsWorkbook()->sheets[sheet_index];
    impl_->show_grid_lines = sheet.show_grid_lines;
    impl_->zoom = sheet.zoom_percent / 100.0F;
    impl_->active_cell = CellSelection{1, 1, 1, 1};
    impl_->NotifyUiChanged();
  }
}

CellSelection SpreadsheetController::ActiveCellSelection() const { (void)impl_->ObserveUi(); return impl_->active_cell; }

void SpreadsheetController::SelectCell(std::uint32_t row, std::uint32_t col) const {
  const CellSelection next{std::max<std::uint32_t>(1, row), std::max<std::uint32_t>(1, col),
                           std::max<std::uint32_t>(1, row), std::max<std::uint32_t>(1, col)};
  if (impl_->active_cell != next) {
    if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return;
    impl_->active_cell = next;
    impl_->NotifyUiChanged();
  }
}

void SpreadsheetController::SelectRange(CellRange range) const {
  const auto [start_row, start_col] = range.start;
  const auto [end_row, end_col] = range.end;
  const CellSelection next{std::max<std::uint32_t>(1, start_row), std::max<std::uint32_t>(1, start_col),
                           std::max<std::uint32_t>(1, end_row), std::max<std::uint32_t>(1, end_col)};
  if (impl_->active_cell != next) {
    if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return;
    impl_->active_cell = next;
    impl_->NotifyUiChanged();
  }
}

void SpreadsheetController::MoveCellSelection(int d_row, int d_col) const {
  const auto r = static_cast<std::uint32_t>(
      std::max<int>(1, static_cast<int>(impl_->active_cell.anchor_row) + d_row));
  const auto c = static_cast<std::uint32_t>(
      std::max<int>(1, static_cast<int>(impl_->active_cell.anchor_col) + d_col));
  SelectCell(r, c);
}

std::string SpreadsheetController::ActiveFormulaBarText() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return {};
  const auto& sheets = impl_->doc->AsWorkbook()->sheets;
  if (impl_->active_sheet >= sheets.size()) return {};
  const auto& ws = sheets[impl_->active_sheet];
  const OfficeCell* c = ws.CellAt(impl_->active_cell.anchor_row, impl_->active_cell.anchor_col);
  if (!c) return {};
  if (ws.protection.enabled && c->formula_hidden && !c->formula.empty()) return {};
  return c->FormulaBarText();
}

SelectionMetrics SpreadsheetController::ActiveSelectionMetrics() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  SelectionMetrics m;
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return m;
  const auto& sheets = impl_->doc->AsWorkbook()->sheets;
  if (impl_->active_sheet >= sheets.size()) return m;
  const auto& ws = sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);

  double min_v = std::numeric_limits<double>::infinity();
  double max_v = -std::numeric_limits<double>::infinity();
  // O(1) fast path for single-cell selection
  if (r0 == r1 && c0 == c1) {
    if (const OfficeCell* cell = ws.CellAt(r0, c0)) {
      if (!cell->DisplayText().empty()) ++m.non_empty_count;
      if (cell->numeric_value.has_value()) {
        ++m.numeric_count;
        m.sum = *cell->numeric_value;
        m.average = m.sum;
        m.min_value = m.sum;
        m.max_value = m.sum;
      }
    }
    return m;
  }

  for (const auto& row : ws.rows) {
    if (row.row_index < r0 || row.row_index > r1) continue;
    for (const auto& cell : row.cells) {
      if (cell.col < c0 || cell.col > c1) continue;
      if (!cell.DisplayText().empty()) ++m.non_empty_count;
      if (cell.numeric_value.has_value()) {
        ++m.numeric_count;
        m.sum += *cell.numeric_value;
        min_v = std::min(min_v, *cell.numeric_value);
        max_v = std::max(max_v, *cell.numeric_value);
      }
    }
  }
  if (m.numeric_count > 0) {
    m.average = m.sum / static_cast<double>(m.numeric_count);
    m.min_value = min_v;
    m.max_value = max_v;
  }
  return m;
}

bool SpreadsheetController::ShowGridLines() const { (void)impl_->ObserveUi(); return impl_->show_grid_lines; }

void SpreadsheetController::SetShowGridLines(bool show) const {
  if (impl_->show_grid_lines == show) return;
  impl_->show_grid_lines = show;
  if (impl_->doc && impl_->doc->AsWorkbook() && impl_->active_sheet < impl_->doc->AsWorkbook()->sheets.size()) {
    impl_->DetachForCoalescedTyping();
    impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].show_grid_lines = show;
  }
  impl_->NotifyUiChanged();
}

bool SpreadsheetController::ShowFormulaBar() const { (void)impl_->ObserveUi(); return impl_->show_formula_bar; }

void SpreadsheetController::SetShowFormulaBar(bool show) const {
  if (impl_->show_formula_bar != show) { impl_->show_formula_bar = show; impl_->NotifyUiChanged(); }
}

bool SpreadsheetController::IsTopRowFrozen() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  const auto& sheets = impl_->doc->AsWorkbook()->sheets;
  if (impl_->active_sheet >= sheets.size()) return false;
  return sheets[impl_->active_sheet].frozen_rows > 0;
}

bool SpreadsheetController::ToggleFreezeTopRow() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  ws.frozen_rows = (ws.frozen_rows > 0) ? 0 : 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::IsFirstColumnFrozen() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  const auto& sheets = impl_->doc->AsWorkbook()->sheets;
  if (impl_->active_sheet >= sheets.size()) return false;
  return sheets[impl_->active_sheet].frozen_cols > 0;
}

bool SpreadsheetController::ToggleFreezeFirstColumn() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  ws.frozen_cols = (ws.frozen_cols > 0) ? 0 : 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::FreezeAtActiveCell() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const std::uint32_t want_r = impl_->active_cell.anchor_row > 1 ? impl_->active_cell.anchor_row - 1 : 0;
  const std::uint32_t want_c = impl_->active_cell.anchor_col > 1 ? impl_->active_cell.anchor_col - 1 : 0;
  if (want_r == 0 && want_c == 0) return UnfreezePanes();
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (ws.frozen_rows == want_r && ws.frozen_cols == want_c) {
    ws.frozen_rows = 0;
    ws.frozen_cols = 0;
  } else {
    ws.frozen_rows = want_r;
    ws.frozen_cols = want_c;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::UnfreezePanes() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& cur = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (cur.frozen_rows == 0 && cur.frozen_cols == 0) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  ws.frozen_rows = 0;
  ws.frozen_cols = 0;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::MoveSheet(std::size_t from_index, std::size_t to_index) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  const std::size_t count = impl_->doc->AsWorkbook()->sheets.size();
  if (from_index >= count || to_index >= count || from_index == to_index) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  impl_->PushUndoAndDetach();
  auto& sheets = impl_->doc->AsWorkbook()->sheets;
  Worksheet moved = std::move(sheets[from_index]);
  sheets.erase(sheets.begin() + static_cast<std::ptrdiff_t>(from_index));
  sheets.insert(sheets.begin() + static_cast<std::ptrdiff_t>(to_index), std::move(moved));
  if (impl_->active_sheet == from_index) {
    impl_->active_sheet = to_index;
  } else if (from_index < impl_->active_sheet && impl_->active_sheet <= to_index) {
    --impl_->active_sheet;
  } else if (to_index <= impl_->active_sheet && impl_->active_sheet < from_index) {
    ++impl_->active_sheet;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace {

void ReindexRows(Worksheet& sheet, std::vector<SheetRow>& rows, std::uint32_t first_row) {
  std::unordered_map<std::uint32_t, std::uint32_t> destinations;
  for (const auto& comment : sheet.comments) {
    if (auto pos = internal::SheetCommentPosition(comment.anchor); pos && pos->row >= first_row) {
      destinations.emplace(pos->row, pos->row);
    }
  }
  // A row present in the original sheet but missing from the new order was deleted.
  if (!destinations.empty()) {
    for (const auto& row : sheet.rows) {
      if (auto it = destinations.find(row.row_index); it != destinations.end()) it->second = 0;
    }
  }
  // Keep comment-only rows free when compacting sparse data.
  std::unordered_set<std::uint32_t> blank_rows;
  for (const auto& [row, dest] : destinations) {
    if (dest) blank_rows.insert(row);
  }
  auto next = first_row;
  for (auto& row : rows) {
    while (blank_rows.contains(next)) ++next;
    if (auto it = destinations.find(row.row_index); it != destinations.end()) it->second = next;
    row.row_index = next++;
    for (auto& cell : row.cells) {
      cell.row = row.row_index;
      cell.ref = CellAddress::Format(cell.row, cell.col);
    }
  }
  internal::RemapSheetComments(sheet, [&](CellPosition pos) -> std::optional<CellPosition> {
    if (auto it = destinations.find(pos.row); it != destinations.end()) {
      if (!it->second) return std::nullopt;
      pos.row = it->second;
    }
    return pos;
  });
}

bool SplitTrailingInteger(std::string_view text, std::string& prefix, std::int64_t& num) {
  if (text.empty()) return false;
  std::size_t p = text.size();
  while (p > 0 && std::isdigit(static_cast<unsigned char>(text[p - 1]))) --p;
  if (p == text.size() || p == 0) return false;
  prefix = std::string(text.substr(0, p));
  try {
    num = std::stoll(std::string(text.substr(p)));
    return true;
  } catch (...) {
    return false;
  }
}

void CopyCellFormatOnly(const OfficeCell& src, OfficeCell& dst) {
  dst.bold = src.bold;
  dst.italic = src.italic;
  dst.underline = src.underline;
  dst.font_family = src.font_family;
  dst.font_size_pt = src.font_size_pt;
  dst.fill_rgb = src.fill_rgb;
  dst.text_rgb = src.text_rgb;
  dst.align = src.align;
  dst.vertical_align = src.vertical_align;
  dst.wrap_text = src.wrap_text;
  dst.shrink_to_fit = src.shrink_to_fit;
  dst.text_rotation_deg = src.text_rotation_deg;
  dst.indent_level = src.indent_level;
  dst.number_format = src.number_format;
  dst.border_top = src.border_top;
  dst.border_bottom = src.border_bottom;
  dst.border_left = src.border_left;
  dst.border_right = src.border_right;
  dst.border_top_style = src.border_top_style;
  dst.border_bottom_style = src.border_bottom_style;
  dst.border_left_style = src.border_left_style;
  dst.border_right_style = src.border_right_style;
  dst.border_diag_down_style = src.border_diag_down_style;
  dst.border_diag_up_style = src.border_diag_up_style;
  dst.border_rgb = src.border_rgb;
}

void FillCellText(Worksheet& sheet, std::uint32_t row, std::uint32_t col, const OfficeCell& source,
                  bool increment, int step) {
  std::string text = source.FormulaBarText();
  std::string prefix;
  std::int64_t number = 0;
  if (increment && SplitTrailingInteger(text, prefix, number)) text = prefix + std::to_string(number + step);
  if (source.type == CellValueType::String && source.formula.empty()) {
    OfficeParagraph edited;
    if (internal::HasCellRichText(source)) {
      edited.runs = source.rich_runs;
      internal::ApplyDeltaEditPreservingRuns(edited, text);
    }
    internal::SetCellString(*EnsureSheetCell(sheet, row, col), std::move(text), std::move(edited.runs));
  } else {
    sheet.SetCellInput(row, col, text);
  }
}

} // namespace

bool SpreadsheetController::AutoFill(std::string_view source, std::string_view destination) const {
  const auto from = CellAddress::ParseRange(source);
  const auto to = CellAddress::ParseRange(destination);
  return from && to && AutoFill(*from, *to);
}

bool SpreadsheetController::AutoFill(CellRange source, CellRange destination) const {
  auto [src_r0, src_c0] = source.start;
  auto [src_r1, src_c1] = source.end;
  auto [dst_r0, dst_c0] = destination.start;
  auto [dst_r1, dst_c1] = destination.end;
  if (!src_r0 || !src_c0 || !src_r1 || !src_c1 || !dst_r0 || !dst_c0 || !dst_r1 || !dst_c1) return false;
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  if (src_r0 > src_r1) std::swap(src_r0, src_r1);
  if (src_c0 > src_c1) std::swap(src_c0, src_c1);
  if (dst_r0 > dst_r1) std::swap(dst_r0, dst_r1);
  if (dst_c0 > dst_c1) std::swap(dst_c0, dst_c1);
  if (src_r0 == dst_r0 && src_r1 == dst_r1 && src_c0 == dst_c0 && src_c1 == dst_c1) return false;
  const auto& ws_chk = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (ws_chk.protection.enabled) {
    for (std::uint32_t r = dst_r0; r <= dst_r1; ++r) {
      for (std::uint32_t c = dst_c0; c <= dst_c1; ++c) {
        if (r >= src_r0 && r <= src_r1 && c >= src_c0 && c <= src_c1) continue;
        const OfficeCell* existing = ws_chk.CellAt(r, c);
        if (!existing || existing->locked) return false;
      }
    }
  }

  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const std::uint32_t src_h = src_r1 - src_r0 + 1;
  const std::uint32_t src_w = src_c1 - src_c0 + 1;

  // Snapshot source cells before mutating
  std::vector<std::vector<std::optional<OfficeCell>>> src(src_h, std::vector<std::optional<OfficeCell>>(src_w));
  for (std::uint32_t dr = 0; dr < src_h; ++dr) {
    for (std::uint32_t dc = 0; dc < src_w; ++dc) {
      if (const OfficeCell* c = ws.CellAt(src_r0 + dr, src_c0 + dc)) src[dr][dc] = *c;
    }
  }

  const bool vertical_fill = (dst_r1 > src_r1 || dst_r0 < src_r0);
  for (std::uint32_t r = dst_r0; r <= dst_r1; ++r) {
    for (std::uint32_t c = dst_c0; c <= dst_c1; ++c) {
      if (r >= src_r0 && r <= src_r1 && c >= src_c0 && c <= src_c1) continue;

      if (vertical_fill) {
        const std::uint32_t sc_off = (c >= src_c0 && c <= src_c1) ? (c - src_c0) : 0;
        const int step_idx = static_cast<int>(r) - static_cast<int>(src_r0);
        const std::uint32_t sr_off = static_cast<std::uint32_t>(((step_idx % static_cast<int>(src_h)) + static_cast<int>(src_h)) % static_cast<int>(src_h));
        const auto& tmpl = src[sr_off][sc_off];
        if (!tmpl) continue;

        if (!tmpl->formula.empty()) {
          const int dr_shift = static_cast<int>(r) - static_cast<int>(src_r0 + sr_off);
          const int dc_shift = static_cast<int>(c) - static_cast<int>(src_c0 + sc_off);
          ws.SetCellInput(r, c, "=" + internal::ShiftFormulaReferences(tmpl->formula, dr_shift, dc_shift));
        } else if (src_h >= 2 && src[0][sc_off] && src[src_h - 1][sc_off] &&
                   src[0][sc_off]->numeric_value && src[src_h - 1][sc_off]->numeric_value) {
          const double v0 = *src[0][sc_off]->numeric_value;
          const double v1 = *src[src_h - 1][sc_off]->numeric_value;
          const double step = (v1 - v0) / static_cast<double>(src_h - 1);
          const double val = v0 + step * static_cast<double>(step_idx);
          char buf[64];
          std::snprintf(buf, sizeof(buf), "%.12g", val);
          ws.SetCellInput(r, c, buf);
        } else {
          FillCellText(ws, r, c, *tmpl, src_h == 1, step_idx);
        }
        if (OfficeCell* dst_cell = ws.MutableCellAt(r, c)) CopyCellFormatOnly(*tmpl, *dst_cell);
      } else {
        const std::uint32_t sr_off = (r >= src_r0 && r <= src_r1) ? (r - src_r0) : 0;
        const int step_idx = static_cast<int>(c) - static_cast<int>(src_c0);
        const std::uint32_t sc_off = static_cast<std::uint32_t>(((step_idx % static_cast<int>(src_w)) + static_cast<int>(src_w)) % static_cast<int>(src_w));
        const auto& tmpl = src[sr_off][sc_off];
        if (!tmpl) continue;

        if (!tmpl->formula.empty()) {
          const int dr_shift = static_cast<int>(r) - static_cast<int>(src_r0 + sr_off);
          const int dc_shift = static_cast<int>(c) - static_cast<int>(src_c0 + sc_off);
          ws.SetCellInput(r, c, "=" + internal::ShiftFormulaReferences(tmpl->formula, dr_shift, dc_shift));
        } else if (src_w >= 2 && src[sr_off][0] && src[sr_off][src_w - 1] &&
                   src[sr_off][0]->numeric_value && src[sr_off][src_w - 1]->numeric_value) {
          const double v0 = *src[sr_off][0]->numeric_value;
          const double v1 = *src[sr_off][src_w - 1]->numeric_value;
          const double step = (v1 - v0) / static_cast<double>(src_w - 1);
          const double val = v0 + step * static_cast<double>(step_idx);
          char buf[64];
          std::snprintf(buf, sizeof(buf), "%.12g", val);
          ws.SetCellInput(r, c, buf);
        } else {
          FillCellText(ws, r, c, *tmpl, src_w == 1, step_idx);
        }
        if (OfficeCell* dst_cell = ws.MutableCellAt(r, c)) CopyCellFormatOnly(*tmpl, *dst_cell);
      }
    }
  }

  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->active_cell = CellSelection{dst_r0, dst_c0, dst_r1, dst_c1};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ResizeSheetColumn(std::uint32_t col, double width_pt) const {
  if (col == 0 || !impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  ws.col_widths_pt[col] = std::clamp(width_pt, 36.0, 480.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ResizeSheetRow(std::uint32_t row, double height_pt) const {
  if (row == 0 || !impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const double clamped = std::clamp(height_pt, 18.0, 240.0);
  auto it = std::lower_bound(ws.rows.begin(), ws.rows.end(), row,
                             [](const SheetRow& sr, std::uint32_t idx) { return sr.row_index < idx; });
  if (it != ws.rows.end() && it->row_index == row) {
    it->height_pt = clamped;
  } else {
    SheetRow sr;
    sr.row_index = row;
    sr.height_pt = clamped;
    ws.rows.insert(it, std::move(sr));
    ws.max_row = std::max(ws.max_row, row);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AutoFitSheetColumn(std::uint32_t col) const {
  if (col == 0 || !impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  double max_px = 64.0;
  for (const auto& sr : ws.rows) {
    for (const auto& cell : sr.cells) {
      if (cell.col != col) continue;
      const std::string_view txt = cell.DisplayText();
      // Count UTF-8 characters roughly (CJK glyphs count ~14px, ASCII ~7.5px)
      double est = 20.0;
      for (std::size_t i = 0; i < txt.size();) {
        const unsigned char b = static_cast<unsigned char>(txt[i]);
        if (b < 0x80U) { est += 7.5; ++i; }
        else if ((b & 0xE0U) == 0xC0U) { est += 11.0; i += 2; }
        else if ((b & 0xF0U) == 0xE0U) { est += 14.0; i += 3; }
        else { est += 14.0; i += 4; }
      }
      if (cell.bold) est *= 1.08;
      max_px = std::max(max_px, est);
    }
  }
  return ResizeSheetColumn(col, std::clamp(max_px, 56.0, 340.0));
}

bool SpreadsheetController::AutoFitSheetRow(std::uint32_t row) const {
  if (row == 0 || !impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  double max_h = 26.0;
  for (const auto& sr : ws.rows) {
    if (sr.row_index != row) continue;
    for (const auto& cell : sr.cells) {
      const std::string_view txt = cell.DisplayText();
      if (txt.empty()) continue;
      std::size_t lines = 1;
      for (char ch : txt) if (ch == '\n') ++lines;
      if (cell.wrap_text) {
        double col_w = 112.0;
        if (auto it = ws.col_widths_pt.find(cell.col); it != ws.col_widths_pt.end()) col_w = it->second;
        const double chars_per_line = std::max(6.0, (col_w - 12.0) / 8.0);
        const std::size_t wrapped = static_cast<std::size_t>(std::ceil(static_cast<double>(txt.size()) / chars_per_line));
        lines = std::max(lines, wrapped);
      }
      max_h = std::max(max_h, 10.0 + static_cast<double>(lines) * 18.0);
    }
    break;
  }
  return ResizeSheetRow(row, std::clamp(max_h, 24.0, 260.0));
}

std::size_t SpreadsheetController::SplitSelectionTextToColumns(std::string_view delimiter) const {
  if (delimiter.empty() || !impl_->doc || !impl_->doc->AsWorkbook()) return 0;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return 0;
  const auto bounds = BoundsOf(impl_->active_cell);

  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  std::size_t split_rows = 0;
  for (std::uint32_t r = bounds.first_row; r <= bounds.last_row; ++r) {
    const OfficeCell* c = ws.CellAt(r, bounds.first_col);
    if (!c) continue;
    const std::string src(c->DisplayText());
    if (src.find(delimiter) == std::string::npos) continue;
    std::vector<std::string> parts;
    std::size_t pos = 0;
    while (pos <= src.size()) {
      const std::size_t hit = src.find(delimiter, pos);
      std::string_view tok = (hit == std::string::npos) ? std::string_view(src).substr(pos)
                                                        : std::string_view(src).substr(pos, hit - pos);
      while (!tok.empty() && (tok.front() == ' ' || tok.front() == '\t')) tok.remove_prefix(1);
      while (!tok.empty() && (tok.back() == ' ' || tok.back() == '\t')) tok.remove_suffix(1);
      parts.emplace_back(tok);
      if (hit == std::string::npos) break;
      pos = hit + delimiter.size();
    }
    for (std::size_t i = 0; i < parts.size(); ++i) {
      ws.SetCellInput(r, bounds.first_col + static_cast<std::uint32_t>(i), parts[i]);
    }
    ++split_rows;
  }
  if (split_rows == 0) {
    impl_->RollbackUndoDetach();
    return 0;
  }
  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return split_rows;
}

bool SpreadsheetController::SetSelectionDataValidation(std::vector<std::string> allowed_values) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);

  impl_->PushUndoAndDetach();
  auto& vals = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].validations;
  vals.erase(std::remove_if(vals.begin(), vals.end(),
                            [&](const DataValidationRule& r) {
                              return r.start_row <= r1 && r.end_row >= r0 && r.start_col <= c1 && r.end_col >= c0;
                            }),
             vals.end());
  if (!allowed_values.empty()) {
    vals.push_back(DataValidationRule{r0, c0, r1, c1, std::move(allowed_values)});
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::vector<std::string> SpreadsheetController::CellValidationOptions(std::uint32_t row, std::uint32_t col) const {
  (void)impl_->ObserveDoc();
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return {};
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return {};
  for (const auto& rule : impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].validations) {
    if (row >= rule.start_row && row <= rule.end_row && col >= rule.start_col && col <= rule.end_col) {
      return rule.allowed_values;
    }
  }
  return {};
}

bool SpreadsheetController::DefineNamedRange(std::string name, std::string reference) const {
  if (name.empty() || reference.empty() || !impl_->doc || !impl_->doc->AsWorkbook()) return false;
  impl_->PushUndoAndDetach();
  auto& names = impl_->doc->AsWorkbook()->defined_names;
  for (auto& dn : names) {
    if (dn.name == name) {
      dn.formula = std::move(reference);
      impl_->dirty = true;
      impl_->NotifyDocChanged();
      return true;
    }
  }
  names.push_back(DefinedName{.name = std::move(name), .formula = std::move(reference)});
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::RemoveNamedRange(std::string_view name) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  auto& ro = impl_->doc->AsWorkbook()->defined_names;
  const bool found = std::any_of(ro.begin(), ro.end(), [&](const DefinedName& dn) { return dn.name == name; });
  if (!found) return false;
  impl_->PushUndoAndDetach();
  auto& names = impl_->doc->AsWorkbook()->defined_names;
  names.erase(std::remove_if(names.begin(), names.end(), [&](const DefinedName& dn) { return dn.name == name; }),
              names.end());
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetActiveSheetPrintArea(std::string a1_range) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (!a1_range.empty()) {
    const auto range = internal::PrintAreaRange(a1_range);
    if (!range) return false;
    a1_range = internal::PrintAreaRef(*range);
  }
  impl_->PushUndoAndDetach();
  auto& book = *impl_->doc->AsWorkbook();
  std::erase_if(book.defined_names, [&](const DefinedName& item) {
    return item.name == internal::kPrintAreaName && item.local_sheet_id == impl_->active_sheet;
  });
  book.sheets[impl_->active_sheet].print_area_ref = std::move(a1_range);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::IsActiveSelectionMerged() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  for (const auto& mr : ws.merged_ranges) {
    if (mr.start_row <= r1 && mr.end_row >= r0 && mr.start_col <= c1 && mr.end_col >= c0) return true;
  }
  return false;
}

bool SpreadsheetController::ToggleMergeAndCenterSelection() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);

  const auto& cur_ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  bool overlaps = false;
  for (const auto& mr : cur_ws.merged_ranges) {
    if (mr.start_row <= r1 && mr.end_row >= r0 && mr.start_col <= c1 && mr.end_col >= c0) {
      overlaps = true;
      break;
    }
  }
  if (!overlaps && r0 == r1 && c0 == c1) return false;

  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (overlaps) {
    std::vector<MergedRange> kept;
    for (const auto& mr : ws.merged_ranges) {
      if (!(mr.start_row <= r1 && mr.end_row >= r0 && mr.start_col <= c1 && mr.end_col >= c0)) {
        kept.push_back(mr);
      }
    }
    ws.merged_ranges = std::move(kept);
  } else {
    const auto* top = ws.CellAt(r0, c0);
    const bool keep_top = top && !top->FormulaBarText().empty();
    std::optional<OfficeCell> preserved;
    for (std::uint32_t r = r0; r <= r1; ++r) {
      for (std::uint32_t c = c0; c <= c1; ++c) {
        if (r == r0 && c == c0) continue;
        if (!keep_top && !preserved) {
          if (const auto* sub = ws.CellAt(r, c); sub && !sub->FormulaBarText().empty()) preserved = *sub;
        }
        ws.SetCellInput(r, c, {});
      }
    }
    if (preserved) FillCellText(ws, r0, c0, *preserved, false, 0);
    if (OfficeCell* anchor = EnsureSheetCell(ws, r0, c0)) {
      anchor->align = ParagraphAlign::Center;
      anchor->vertical_align = TableVerticalAlign::Center;
    }
    ws.merged_ranges.push_back(MergedRange{
        .ref = CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1),
        .start_row = r0,
        .start_col = c0,
        .end_row = r1,
        .end_col = c1,
    });
    impl_->doc->AsWorkbook()->RecalculateFormulas();
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetBorders(CellBorderPreset preset, std::string border_rgb) const {
  return SetBorderStyle(preset, preset == CellBorderPreset::None ? CellBorderStyle::None : CellBorderStyle::Thin,
                        std::move(border_rgb));
}

bool SpreadsheetController::SetBorderStyle(CellBorderPreset preset, CellBorderStyle style,
                                           std::string border_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  const bool clearing = (preset == CellBorderPreset::None || style == CellBorderStyle::None);

  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      OfficeCell* cell = clearing ? ws.MutableCellAt(r, c) : EnsureSheetCell(ws, r, c);
      if (!cell) continue;
      if (clearing) {
        cell->border_top = cell->border_bottom = cell->border_left = cell->border_right = false;
        cell->border_top_style = cell->border_bottom_style = CellBorderStyle::None;
        cell->border_left_style = cell->border_right_style = CellBorderStyle::None;
        cell->border_diag_down_style = cell->border_diag_up_style = CellBorderStyle::None;
        cell->border_rgb.clear();
      } else if (preset == CellBorderPreset::All) {
        cell->border_top = cell->border_bottom = cell->border_left = cell->border_right = true;
        cell->border_top_style = cell->border_bottom_style = style;
        cell->border_left_style = cell->border_right_style = style;
        if (!border_rgb.empty()) cell->border_rgb = border_rgb;
      } else if (preset == CellBorderPreset::Outer) {
        if (r == r0) { cell->border_top = true; cell->border_top_style = style; }
        if (r == r1) { cell->border_bottom = true; cell->border_bottom_style = style; }
        if (c == c0) { cell->border_left = true; cell->border_left_style = style; }
        if (c == c1) { cell->border_right = true; cell->border_right_style = style; }
        if (!border_rgb.empty()) cell->border_rgb = border_rgb;
      } else if (preset == CellBorderPreset::Bottom) {
        if (r == r1) { cell->border_bottom = true; cell->border_bottom_style = style; }
        if (!border_rgb.empty()) cell->border_rgb = border_rgb;
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetDiagonalBorders(CellBorderStyle diag_down, CellBorderStyle diag_up,
                                               std::string border_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  const bool clearing = (diag_down == CellBorderStyle::None && diag_up == CellBorderStyle::None);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      OfficeCell* cell = clearing ? ws.MutableCellAt(r, c) : EnsureSheetCell(ws, r, c);
      if (!cell) continue;
      cell->border_diag_down_style = diag_down;
      cell->border_diag_up_style = diag_up;
      if (!border_rgb.empty()) cell->border_rgb = border_rgb;
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetActiveCellRichRuns(std::vector<OfficeRun> runs) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const std::uint32_t r = impl_->active_cell.anchor_row;
  const std::uint32_t c = impl_->active_cell.anchor_col;
  if (!CanWriteCell(impl_->doc->AsWorkbook()->sheets[impl_->active_sheet], r, c)) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  impl_->PushUndoAndDetach();
  auto& wb = *impl_->doc->AsWorkbook();
  OfficeCell* cell = EnsureSheetCell(wb.sheets[impl_->active_sheet], r, c);
  if (!cell) {
    impl_->RollbackUndoDetach();
    return false;
  }
  std::string plain;
  for (const auto& run : runs) plain.append(run.text);
  internal::SetCellString(*cell, std::move(plain), std::move(runs));
  wb.RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetActiveCellTextRotation(int degrees) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const int normalized = (degrees == 255) ? 255 : std::clamp(degrees, -90, 90);
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = EnsureSheetCell(ws, r, c)) cell->text_rotation_deg = normalized;
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetActiveCellIndent(std::uint8_t level) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const std::uint8_t clamped = std::min<std::uint8_t>(level, 15U);
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = EnsureSheetCell(ws, r, c)) cell->indent_level = clamped;
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AdjustActiveCellIndent(int delta) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto* anchor = ws.CellAt(impl_->active_cell.anchor_row, impl_->active_cell.anchor_col);
  const int cur = anchor ? static_cast<int>(anchor->indent_level) : 0;
  return SetActiveCellIndent(static_cast<std::uint8_t>(std::clamp(cur + delta, 0, 15)));
}

bool SpreadsheetController::ToggleActiveCellShrinkToFit() const {
  return ToggleCellStyle(*impl_, &OfficeCell::shrink_to_fit);
}

bool SpreadsheetController::SetActiveCellVerticalAlign(TableVerticalAlign valign) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = EnsureSheetCell(ws, r, c)) cell->vertical_align = valign;
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AdjustActiveCellDecimals(int delta) const {
  if (delta == 0 || !impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  bool any_changed = false;
  ForEachExistingCell(ws, BoundsOf(impl_->active_cell), [&](OfficeCell& cell) {
    if (!cell.numeric_value) return;
    const double v = *cell.numeric_value;
    const std::string& disp = cell.formatted_value.empty() ? cell.raw_value : cell.formatted_value;
    const bool is_pct = (!cell.number_format.empty() && cell.number_format.find('%') != std::string::npos) ||
                        (!disp.empty() && disp.back() == '%');
    const bool is_usd = (!cell.number_format.empty() && cell.number_format.find('$') != std::string::npos) ||
                        (!disp.empty() && disp.front() == '$');
    const bool is_cny = (!cell.number_format.empty() && cell.number_format.find("\xC2\xA5") != std::string::npos) ||
                        (disp.size() >= 2 && disp[0] == '\xC2' && disp[1] == '\xA5');
    const bool use_comma = is_usd || is_cny || (cell.number_format.find(',') != std::string::npos) ||
                           (disp.find(',') != std::string::npos);

    int cur_dec = 0;
    if (const std::size_t dot = disp.find('.'); dot != std::string::npos) {
      std::size_t p = dot + 1;
      while (p < disp.size() && std::isdigit(static_cast<unsigned char>(disp[p]))) { ++cur_dec; ++p; }
    }
    const int next_dec = std::clamp(cur_dec + delta, 0, 6);
    if (is_pct) {
      char buf[64];
      const double pv = std::fabs(v) <= 1.5 ? (v * 100.0) : v;
      std::snprintf(buf, sizeof(buf), "%.*f%%", next_dec, pv);
      cell.formatted_value = buf;
      cell.number_format = (next_dec == 0) ? "0%" : ("0." + std::string(static_cast<std::size_t>(next_dec), '0') + "%");
    } else {
      std::string num_str;
      if (use_comma) {
        num_str = internal::FormatWithCommas(v, next_dec);
      } else {
        char buf[64];
        std::snprintf(buf, sizeof(buf), "%.*f", next_dec, v);
        num_str = buf;
      }
      const std::string dec_pat = (next_dec == 0) ? "" : ("." + std::string(static_cast<std::size_t>(next_dec), '0'));
      if (is_usd) {
        cell.formatted_value = "$" + num_str;
        cell.number_format = "$#,##0" + dec_pat;
      } else if (is_cny) {
        cell.formatted_value = "\xC2\xA5" + num_str;
        cell.number_format = "\xC2\xA5#,##0" + dec_pat;
      } else if (use_comma) {
        cell.formatted_value = num_str;
        cell.number_format = "#,##0" + dec_pat;
      } else {
        cell.formatted_value = num_str;
        cell.number_format = "0" + dec_pat;
      }
    }
    any_changed = true;
  });
  if (!any_changed) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::IsAutoFilterEnabled() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  return !impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].auto_filter_ref.empty();
}

bool SpreadsheetController::ToggleAutoFilter() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& prot = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection;
  if (prot.enabled && !prot.allow_filter) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (ws.auto_filter_ref.empty()) {
    const std::uint32_t last_c = std::max<std::uint32_t>(ws.max_col, 1U);
    const std::uint32_t last_r = std::max<std::uint32_t>(ws.max_row, 1U);
    ws.auto_filter_ref = "A1:" + CellAddress::Format(last_r, last_c);
  } else {
    ws.auto_filter_ref.clear();
    ws.active_column_filters.clear();
    for (auto& sr : ws.rows) sr.hidden = false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ApplyColumnFilter(std::uint32_t col, std::vector<std::string> allowed_values) const {
  if (col == 0 || !impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& prot = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection;
  if (prot.enabled && !prot.allow_filter) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (ws.auto_filter_ref.empty()) {
    ws.auto_filter_ref = "A1:" + CellAddress::Format(std::max<std::uint32_t>(ws.max_row, 1U),
                                                     std::max<std::uint32_t>(ws.max_col, col));
  }
  if (allowed_values.empty()) {
    ws.active_column_filters.erase(col);
  } else {
    ws.active_column_filters[col] = std::move(allowed_values);
  }
  // Re-evaluate row visibility across all active column filters (Row 1 header stays visible)
  for (auto& sr : ws.rows) {
    if (sr.row_index <= 1) {
      sr.hidden = false;
      continue;
    }
    bool visible = true;
    for (const auto& [fcol, allowed] : ws.active_column_filters) {
      std::string val;
      for (const auto& cell : sr.cells) {
        if (cell.col == fcol) {
          val = std::string(cell.DisplayText());
          break;
        }
      }
      if (std::find(allowed.begin(), allowed.end(), val) == allowed.end()) {
        visible = false;
        break;
      }
    }
    sr.hidden = !visible;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::vector<std::string> SpreadsheetController::DistinctColumnValues(std::uint32_t col) const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  std::vector<std::string> vals;
  if (col == 0 || !impl_->doc || !impl_->doc->AsWorkbook()) return vals;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return vals;
  const auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  std::unordered_set<std::string> seen;
  for (const auto& sr : ws.rows) {
    if (sr.row_index <= 1) continue;
    std::string txt;
    for (const auto& cell : sr.cells) {
      if (cell.col == col) { txt = std::string(cell.DisplayText()); break; }
    }
    if (!txt.empty() && seen.insert(txt).second) vals.push_back(std::move(txt));
  }
  std::sort(vals.begin(), vals.end());
  return vals;
}

bool SpreadsheetController::AddConditionalFormatRule(ConditionalRuleKind kind, double threshold,
                                                     std::string fill_rgb, std::string text_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  if (fill_rgb.empty()) {
    if (kind == ConditionalRuleKind::DataBar) fill_rgb = "63C384";
    else if (kind == ConditionalRuleKind::GreaterThan) fill_rgb = "C6EFCE";
    else fill_rgb = "FFC7CE";
  }
  if (text_rgb.empty()) {
    if (kind == ConditionalRuleKind::GreaterThan) text_rgb = "006100";
    else if (kind == ConditionalRuleKind::LessThan) text_rgb = "9C0006";
  }
  ws.conditional_rules.push_back(ConditionalRule{
      .kind = kind,
      .start_row = r0,
      .start_col = c0,
      .end_row = r1,
      .end_col = c1,
      .threshold = threshold,
      .fill_rgb = std::move(fill_rgb),
      .text_rgb = std::move(text_rgb),
  });
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ClearConditionalFormatRules() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].conditional_rules.empty()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].conditional_rules.clear();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetActiveSheetTabColor(std::string rgb) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].tab_color_rgb = std::move(rgb);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool internal::ControllerImpl::WriteCell(std::uint32_t row, std::uint32_t col, std::string_view input,
                                         std::vector<OfficeRun> runs, bool format_only) {
  const auto* wb = doc ? doc->AsWorkbook() : nullptr;
  if (!wb || active_sheet >= wb->sheets.size() || !CanWriteCell(wb->sheets[active_sheet], row, col)) return false;
  PushUndoAndDetach();
  if (format_only) {
    // A string such as "001" must keep its type and literal spelling after a style-only change.
    auto* cell = doc->AsWorkbook()->sheets[active_sheet].MutableCellAt(row, col);
    if (!cell || cell->type != CellValueType::String || !cell->formula.empty() || cell->raw_value != input) {
      RollbackUndoDetach();
      return false;
    }
    cell->rich_runs = std::move(runs);
  } else if (!doc->SetCellInput(active_sheet, row, col, input)) {
    RollbackUndoDetach();
    return false;
  }
  if (!format_only && !runs.empty()) {
    auto* cell = doc->AsWorkbook()->sheets[active_sheet].MutableCellAt(row, col);
    if (cell && cell->type == CellValueType::String) cell->rich_runs = std::move(runs);
  }
  dirty = true;
  std::string committed(input);
  NotifyDocChanged();
  if (transaction_depth > 0) {
    transaction_cell_edits.push_back({row, col, std::move(committed)});
  } else {
    Emit<OfficeEvents::CellEdited>(row, col, std::string_view(committed));
  }
  return true;
}

bool SpreadsheetController::EditCell(std::uint32_t row, std::uint32_t col, std::string_view input) const {
  const auto* wb = impl_->doc ? impl_->doc->AsWorkbook() : nullptr;
  if (!wb || impl_->active_sheet >= wb->sheets.size() || row == 0 || col == 0) return false;
  if (!CanWriteCell(wb->sheets[impl_->active_sheet], row, col)) return false;
  if (impl_->cell_edit && impl_->cell_edit->position == CellPosition{row, col}) {
    const OfficeController ctrl(impl_);
    if (impl_->cell_edit->value.composition) return false;
    const auto source = impl_->cell_edit->in_grid ? CellEditSource::Grid : CellEditSource::FormulaBar;
    ControllerAccess::UpdateCellEdit(ctrl, TextEditingValue::FromText(std::string(input)), source);
    return ControllerAccess::CommitCellEdit(ctrl);
  }
  const auto* cell = wb->sheets[impl_->active_sheet].CellAt(row, col);
  if (cell && internal::HasCellRichText(*cell) && !input.empty() && !input.starts_with('=')) {
    OfficeParagraph edited{.runs = cell->rich_runs};
    internal::ApplyDeltaEditPreservingRuns(edited, input);
    return impl_->WriteCell(row, col, input, std::move(edited.runs));
  }
  return impl_->WriteCell(row, col, input);
}

bool SpreadsheetController::CommitFormulaBar(std::string_view input) const {
  return EditCell(impl_->active_cell.anchor_row, impl_->active_cell.anchor_col, input);
}

namespace {

template <class Fn>
bool FormatCellDraft(const OfficeController& controller, Fn apply) {
  const auto* edit = ControllerAccess::CellEdit(controller);
  if (!edit || !edit->CanFormat()) return false;
  const auto* doc = controller.Document();
  const auto* book = doc ? doc->AsWorkbook() : nullptr;
  if (!book || edit->sheet >= book->sheets.size()) return false;
  const auto& sheet = book->sheets[edit->sheet];
  if (!CanWriteCell(sheet, edit->position.row, edit->position.col)) return false;
  internal::CellEditBuffer next = *edit;
  const auto style = edit->ActiveStyle();
  const auto selection = edit->value.selection;
  if (selection.IsCollapsed()) {
    next.typing_style = style;
    apply(*next.typing_style, style);
  } else {
    OfficeParagraph p{.runs = std::move(next.rich_runs)};
    if (p.runs.empty()) {
      p.runs.push_back(edit->base_style);
      p.runs.front().text = edit->value.text;
    }
    const auto range = selection.Range();
    internal::MutateRunRange(p, range.start, range.end, true, [&](OfficeRun& run) { apply(run, style); });
    next.rich_runs = std::move(p.runs);
    next.typing_style.reset();
  }
  ControllerAccess::PublishCellEdit(controller, std::move(next));
  return true;
}

} // namespace

bool SpreadsheetController::ToggleActiveCellBold() const {
  if (impl_->cell_edit) {
    return FormatCellDraft(OfficeController(impl_), [](OfficeRun& run, const OfficeRun& style) {
      run.bold = !style.bold;
    });
  }
  return ToggleCellStyle(*impl_, &OfficeCell::bold);
}

bool SpreadsheetController::ToggleActiveCellItalic() const {
  if (impl_->cell_edit) {
    return FormatCellDraft(OfficeController(impl_), [](OfficeRun& run, const OfficeRun& style) {
      run.italic = !style.italic;
    });
  }
  return ToggleCellStyle(*impl_, &OfficeCell::italic);
}

bool SpreadsheetController::SetActiveCellFillColor(std::string fill_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      auto* cell = fill_rgb.empty() ? ws.MutableCellAt(r, c) : EnsureSheetCell(ws, r, c);
      if (cell) cell->fill_rgb = fill_rgb;
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetActiveCellTextColor(std::string text_rgb) const {
  if (impl_->cell_edit) {
    return FormatCellDraft(OfficeController(impl_), [&](OfficeRun& run, const OfficeRun&) {
      run.color_rgb = text_rgb;
    });
  }
  return EditExistingCells(*impl_, [&](OfficeCell& cell) { cell.text_rgb = text_rgb; });
}

bool SpreadsheetController::SetActiveCellAlign(ParagraphAlign align) const {
  return EditExistingCells(*impl_, [&](OfficeCell& cell) { cell.align = align; });
}

bool SpreadsheetController::ToggleActiveCellWrapText() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  const OfficeCell* anchor = ws.CellAt(r0, c0);
  const bool next = !(anchor && anchor->wrap_text);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    double needed_h = 0.0;
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) {
        cell->wrap_text = next;
        if (next) {
          const double col_w = ws.col_widths_pt.count(c) ? ws.col_widths_pt.at(c) : 112.0;
          const double chars_per_line = std::max(6.0, (col_w - 12.0) / 7.2);
          const double lines = std::ceil(static_cast<double>(std::max<std::size_t>(1, cell->DisplayText().size())) / chars_per_line);
          if (lines > 1.0) {
            needed_h = std::max(needed_h, std::min(160.0, 10.0 + lines * 18.0));
          }
        }
      }
    }
    if (needed_h > 26.0) {
      for (auto& sr : ws.rows) {
        if (sr.row_index == r) {
          sr.height_pt = std::max(sr.height_pt.value_or(26.0), needed_h);
          break;
        }
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ApplyStyle(CellStylePreset preset) const {
  return EditExistingCells(*impl_, [preset](OfficeCell& cell) {
    if (preset == CellStylePreset::Good) {
      cell.fill_rgb = "C6EFCE";
      cell.text_rgb = "006100";
      cell.bold = false;
    } else if (preset == CellStylePreset::Bad) {
      cell.fill_rgb = "FFC7CE";
      cell.text_rgb = "9C0006";
      cell.bold = false;
    } else if (preset == CellStylePreset::Neutral) {
      cell.fill_rgb = "FFEB9C";
      cell.text_rgb = "9C6500";
      cell.bold = false;
    } else if (preset == CellStylePreset::Accent) {
      cell.fill_rgb = "D9E1F2";
      cell.text_rgb = "1F4E78";
      cell.bold = true;
    } else if (preset == CellStylePreset::Total) {
      cell.fill_rgb = "E8F2EC";
      cell.text_rgb = "1B5E20";
      cell.bold = true;
    } else if (preset == CellStylePreset::Heading) {
      cell.fill_rgb = "217346";
      cell.text_rgb = "FFFFFF";
      cell.bold = true;
    } else {
      cell.fill_rgb.clear();
      cell.text_rgb.clear();
      cell.bold = false;
      cell.italic = false;
      cell.underline = false;
    }
  });
}

bool SpreadsheetController::FormatNumber(NumberFormatPreset preset) const {
  return EditExistingCells(*impl_, [preset](OfficeCell& cell) {
    if (!cell.numeric_value) return;
    const double v = *cell.numeric_value;
    if (preset == NumberFormatPreset::Currency) {
      cell.number_format = "$#,##0.00";
      cell.formatted_value = "$" + internal::FormatWithCommas(v, 2);
    } else if (preset == NumberFormatPreset::Cny) {
      cell.number_format = "¥#,##0.00";
      cell.formatted_value = "¥" + internal::FormatWithCommas(v, 2);
    } else if (preset == NumberFormatPreset::Percent) {
      cell.number_format = "0.0%";
      char buf[64];
      std::snprintf(buf, sizeof(buf), "%.1f%%", std::fabs(v) <= 1.5 ? (v * 100.0) : v);
      cell.formatted_value = buf;
    } else if (preset == NumberFormatPreset::Comma) {
      cell.number_format = "#,##0";
      cell.formatted_value = internal::FormatWithCommas(v, 0);
    } else if (preset == NumberFormatPreset::Fixed2) {
      cell.number_format = "0.00";
      char buf[64];
      std::snprintf(buf, sizeof(buf), "%.2f", v);
      cell.formatted_value = buf;
    } else {
      cell.number_format = "General";
      char buf[64];
      std::snprintf(buf, sizeof(buf), "%.15g", v);
      cell.formatted_value = buf;
    }
  });
}

std::optional<std::size_t> SpreadsheetController::AddSheet(std::string name) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return std::nullopt;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return std::nullopt;
  impl_->PushUndoAndDetach();
  const std::size_t idx = impl_->doc->AddWorksheet(std::move(name)).value();
  impl_->active_sheet = idx;
  impl_->active_cell = CellSelection{1, 1, 1, 1};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return idx;
}

bool SpreadsheetController::RenameActiveSheet(std::string new_name) const {
  if (!impl_->doc) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->RenameWorksheet(impl_->active_sheet, std::move(new_name))) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::InsertRowAtSelection() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection.enabled) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].InsertRow(impl_->active_cell.anchor_row);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::DeleteRowAtSelection() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection.enabled) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const std::uint32_t target = impl_->active_cell.anchor_row;
  ws.rows.erase(std::remove_if(ws.rows.begin(), ws.rows.end(),
                               [target](const SheetRow& r) { return r.row_index == target; }),
                ws.rows.end());
  for (auto& r : ws.rows) {
    if (r.row_index > target) {
      --r.row_index;
      for (auto& cell : r.cells) {
        cell.row = r.row_index;
        cell.ref = CellAddress::Format(cell.row, cell.col);
      }
    }
  }
  internal::ShiftSheetComments(ws, &CellPosition::row, target, -1);
  if (ws.max_row > 0) --ws.max_row;
  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::InsertColumnAtSelection() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection.enabled) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const std::uint32_t target = impl_->active_cell.anchor_col;
  for (auto& r : ws.rows) {
    for (auto& cell : r.cells) {
      if (cell.col >= target) {
        ++cell.col;
        cell.ref = CellAddress::Format(cell.row, cell.col);
      }
    }
  }
  internal::ShiftSheetComments(ws, &CellPosition::col, target, 1);
  ++ws.max_col;
  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SortActiveSheetByColumn(bool ascending) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& prot = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection;
  if (prot.enabled && !prot.allow_sort) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const std::uint32_t sort_col = impl_->active_cell.anchor_col;

  std::vector<SheetRow> header_rows;
  std::vector<SheetRow> data_rows;
  for (auto& r : ws.rows) {
    if (r.row_index <= 1) header_rows.push_back(std::move(r));
    else data_rows.push_back(std::move(r));
  }
  auto cell_of = [sort_col](const SheetRow& r) -> const OfficeCell* {
    for (const auto& c : r.cells) if (c.col == sort_col) return &c;
    return nullptr;
  };
  auto compare_cells = [](const OfficeCell* ca, const OfficeCell* cb, bool asc) -> int {
    const auto cell_rank = [](const OfficeCell* c) -> int {
      if (!c) return 3;
      if (c->numeric_value.has_value()) return std::isnan(*c->numeric_value) ? 2 : 0;
      if (c->DisplayText().empty()) return 3;
      return 1;
    };
    const int ra = cell_rank(ca);
    const int rb = cell_rank(cb);
    if (ra != rb) {
      if (ra == 3) return 1;
      if (rb == 3) return -1;
      return asc ? (ra < rb ? -1 : 1) : (ra < rb ? 1 : -1);
    }
    if (ra == 3 || ra == 2) return 0;
    if (ra == 0) {
      if (*ca->numeric_value < *cb->numeric_value) return asc ? -1 : 1;
      if (*ca->numeric_value > *cb->numeric_value) return asc ? 1 : -1;
      return 0;
    }
    const std::string_view sa = ca->DisplayText();
    const std::string_view sb = cb->DisplayText();
    if (sa < sb) return asc ? -1 : 1;
    if (sa > sb) return asc ? 1 : -1;
    return 0;
  };
  std::stable_sort(data_rows.begin(), data_rows.end(), [&](const SheetRow& a, const SheetRow& b) {
    return compare_cells(cell_of(a), cell_of(b), ascending) < 0;
  });
  ReindexRows(ws, data_rows, 2);
  ws.rows.clear();
  for (auto& hr : header_rows) ws.rows.push_back(std::move(hr));
  for (auto& dr : data_rows) ws.rows.push_back(std::move(dr));
  ws.RecalculateFormulas(impl_->doc->AsWorkbook());
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SortActiveSheetMultiColumn(std::uint32_t primary_col, bool primary_asc,
                                                       std::uint32_t secondary_col, bool secondary_asc) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (primary_col == 0) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  std::vector<SheetRow> header_rows;
  std::vector<SheetRow> data_rows;
  for (auto& r : ws.rows) {
    if (r.row_index <= 1) header_rows.push_back(std::move(r));
    else data_rows.push_back(std::move(r));
  }
  auto cmp_col = [](const SheetRow& a, const SheetRow& b, std::uint32_t col, bool asc) -> int {
    const OfficeCell* ca = nullptr;
    const OfficeCell* cb = nullptr;
    for (const auto& c : a.cells) if (c.col == col) { ca = &c; break; }
    for (const auto& c : b.cells) if (c.col == col) { cb = &c; break; }
    const auto cell_rank = [](const OfficeCell* c) -> int {
      if (!c) return 3;
      if (c->numeric_value.has_value()) return std::isnan(*c->numeric_value) ? 2 : 0;
      if (c->DisplayText().empty()) return 3;
      return 1;
    };
    const int ra = cell_rank(ca);
    const int rb = cell_rank(cb);
    if (ra != rb) {
      if (ra == 3) return 1;
      if (rb == 3) return -1;
      return asc ? (ra < rb ? -1 : 1) : (ra < rb ? 1 : -1);
    }
    if (ra == 3 || ra == 2) return 0;
    if (ra == 0) {
      if (*ca->numeric_value < *cb->numeric_value) return asc ? -1 : 1;
      if (*ca->numeric_value > *cb->numeric_value) return asc ? 1 : -1;
      return 0;
    }
    const std::string_view sa = ca->DisplayText();
    const std::string_view sb = cb->DisplayText();
    if (sa < sb) return asc ? -1 : 1;
    if (sa > sb) return asc ? 1 : -1;
    return 0;
  };
  std::stable_sort(data_rows.begin(), data_rows.end(), [&](const SheetRow& a, const SheetRow& b) {
    const int p = cmp_col(a, b, primary_col, primary_asc);
    if (p != 0) return p < 0;
    if (secondary_col > 0 && secondary_col != primary_col) {
      return cmp_col(a, b, secondary_col, secondary_asc) < 0;
    }
    return false;
  });
  ReindexRows(ws, data_rows, 2);
  ws.rows.clear();
  for (auto& hr : header_rows) ws.rows.push_back(std::move(hr));
  for (auto& dr : data_rows) ws.rows.push_back(std::move(dr));
  ws.RecalculateFormulas(impl_->doc->AsWorkbook());
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::HideActiveRow() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto bounds = BoundsOf(impl_->active_cell);
  for (std::uint32_t r = bounds.first_row; r <= bounds.last_row; ++r) {
    auto it = std::lower_bound(ws.rows.begin(), ws.rows.end(), r,
                               [](const SheetRow& sr, std::uint32_t idx) { return sr.row_index < idx; });
    if (it != ws.rows.end() && it->row_index == r) {
      it->hidden = true;
    } else {
      ws.rows.insert(it, SheetRow{.row_index = r, .hidden = true});
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::UnhideAllRows() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  for (auto& sr : ws.rows) sr.hidden = false;
  ws.active_column_filters.clear();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::HideActiveColumn() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto bounds = BoundsOf(impl_->active_cell);
  for (std::uint32_t c = bounds.first_col; c <= bounds.last_col; ++c) {
    if (std::find(ws.hidden_cols.begin(), ws.hidden_cols.end(), c) == ws.hidden_cols.end()) {
      ws.hidden_cols.push_back(c);
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::UnhideAllColumns() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].hidden_cols.empty()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].hidden_cols.clear();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

const internal::CellEditSession* ControllerAccess::CellEdit(const OfficeController& ctrl) {
  (void)ctrl.impl_->ObserveUi();
  return ctrl.impl_->cell_edit ? &*ctrl.impl_->cell_edit : nullptr;
}

std::uint64_t ControllerAccess::CellEditRevision(const OfficeController& ctrl) {
  (void)ctrl.impl_->ObserveUi();
  return ctrl.impl_->cell_edit_revision;
}

namespace {

void EditCellRuns(std::vector<OfficeRun>& runs, const TextEditingValue& before, const TextEditingValue& after,
                  TextRange range) {
  if (runs.empty() || before.text == after.text) return;
  // The selection disambiguates repeated text which a prefix/suffix comparison alone cannot locate.
  const std::string_view old = before.text;
  const std::string_view text = after.text;
  auto start = internal::Utf16OffsetToUtf8Byte(old, range.start);
  auto end = internal::Utf16OffsetToUtf8Byte(old, range.end);
  if (start == end && text.size() < old.size() && after.selection.IsCollapsed()) {
    start = internal::Utf16OffsetToUtf8Byte(text, after.selection.active);
    end = start + (old.size() - text.size());
  }
  const auto suffix = old.substr(end);
  if (!old.empty() && text.size() >= start + suffix.size() &&
      text.starts_with(old.substr(0, start)) && text.ends_with(suffix)) {
    const std::pair match{start, end};
    internal::ReplaceRunMatches(runs, std::span(&match, 1), text.substr(start, text.size() - start - suffix.size()));
    return;
  }
  OfficeParagraph edited{.runs = std::move(runs)};
  internal::ApplyDeltaEditPreservingRuns(edited, text);
  runs = std::move(edited.runs);
}

} // namespace

bool internal::CellEditSession::CanFormat() const {
  if (value.composition) return false;
  if (value.text.empty()) return true;
  if (!overwrites_rich_text && value.text == original_text) return original_string;
  if (value.text.front() == '=') return false;
  OfficeCell parsed;
  UpdateCellLiteral(parsed, value.text);
  return parsed.type == CellValueType::String;
}

OfficeRun internal::CellEditSession::ActiveStyle() const {
  if (typing_style) return *typing_style;
  if (rich_runs.empty()) return base_style;
  const auto selection = Confirmed().selection;
  auto offset = selection.Range().start;
  if (selection.IsCollapsed() && offset > 0) --offset;
  auto run = SampleRunAtParagraphOffset(OfficeParagraph{.runs = rich_runs}, offset);
  run.text.clear();
  return run;
}

void internal::CellEditBuffer::Update(TextEditingValue next, std::optional<TextRange> target) {
  if (next.composition) {
    if (!before_composition) {
      before_composition = value;
      composition_target = target.value_or(value.selection.Range());
    }
  } else {
    const auto& before = Confirmed();
    const auto range = composition_target.value_or(target.value_or(before.selection.Range()));
    EditCellRuns(rich_runs, before, next, range);
    if (typing_style && before.text != next.text) {
      const auto first = Utf16OffsetToUtf8Byte(before.text, range.start);
      const auto last = Utf16OffsetToUtf8Byte(before.text, range.end);
      const auto old = std::string_view(before.text);
      const auto inserted = std::string_view(next.text);
      if (range.start == range.end && next.text.size() > old.size() &&
          inserted.starts_with(old.substr(0, first)) && inserted.ends_with(old.substr(last))) {
        if (rich_runs.empty()) {
          rich_runs.push_back(base_style);
          rich_runs.front().text = next.text;
        }
        const auto added = Utf8ToUtf16Len(inserted.substr(first, inserted.size() - old.size()));
        OfficeParagraph p{.runs = std::move(rich_runs)};
        MutateRunRange(p, range.start, range.start + added, true, [&](OfficeRun& run) {
          auto text = std::move(run.text);
          run = *typing_style;
          run.text = std::move(text);
        });
        rich_runs = std::move(p.runs);
      } else {
        typing_style.reset();
      }
    } else if (next.selection != before.selection) {
      typing_style.reset();
    }
    before_composition.reset();
    composition_target.reset();
  }
  value = std::move(next);
}

std::vector<OfficeRun> internal::CellEditBuffer::PreviewRuns() const {
  CellEditBuffer preview = *this;
  auto next = value;
  next.composition.reset();
  preview.Update(std::move(next));
  return std::move(preview.rich_runs);
}

void ControllerAccess::PublishCellEdit(const OfficeController& ctrl, CellEditBuffer next) {
  auto& state = *ctrl.impl_;
  if (!state.cell_edit) return;
  auto& edit = *state.cell_edit;
  if (edit.original_runs.empty() && next.rich_runs.size() == 1) {
    auto style = next.rich_runs.front();
    style.text.clear();
    if (style == next.base_style) next.rich_runs.clear();
  }
  if (edit.Confirmed().text != next.Confirmed().text || edit.rich_runs != next.rich_runs ||
      edit.overwrites_rich_text != next.overwrites_rich_text) {
    CellEditBuffer previous = edit;
    if (previous.before_composition) {
      previous.value = std::move(*previous.before_composition);
      previous.before_composition.reset();
      previous.composition_target.reset();
    }
    edit.undo.push_back(std::move(previous));
    if (edit.undo.size() > ControllerImpl::kMaxHistory) edit.undo.erase(edit.undo.begin());
    edit.redo.clear();
    ++state.cell_edit_revision;
  }
  static_cast<CellEditBuffer&>(edit) = std::move(next);
  state.NotifyUiChanged();
}

void ControllerAccess::UpdateCellEdit(const OfficeController& ctrl, TextEditingValue value, CellEditSource source,
                                      bool pick_references) {
  const bool in_grid = source != CellEditSource::FormulaBar;
  auto& state = *ctrl.impl_;
  if (!state.doc || !state.doc->AsWorkbook() || state.active_sheet >= state.doc->AsWorkbook()->sheets.size()) return;
  if (!state.cell_edit) {
    auto& edit = state.cell_edit.emplace();
    edit.sheet = state.active_sheet;
    edit.position = {state.active_cell.anchor_row, state.active_cell.anchor_col};
    edit.original_text = ctrl.Spreadsheet().ActiveFormulaBarText();
    edit.value = TextEditingValue::FromText(edit.original_text);
    const auto* cell = state.doc->AsWorkbook()->sheets[edit.sheet].CellAt(edit.position.row, edit.position.col);
    if (cell) {
      edit.original_string = cell->type == CellValueType::String && cell->formula.empty();
      edit.base_style.bold = cell->bold;
      edit.base_style.italic = cell->italic;
      edit.base_style.underline = cell->underline;
      edit.base_style.font_family = cell->font_family;
      edit.base_style.font_size_pt = cell->font_size_pt;
      edit.base_style.color_rgb = cell->text_rgb;
      if (HasCellRichText(*cell)) edit.original_runs = edit.rich_runs = cell->rich_runs;
    }
  } else if (state.cell_edit->value == value && state.cell_edit->in_grid == in_grid &&
             state.cell_edit->pick_references == pick_references) {
    return;
  }
  auto& edit = *state.cell_edit;
  CellEditBuffer next = edit;
  if (source == CellEditSource::Overwrite && !edit.rich_runs.empty()) {
    next.overwrites_rich_text = true;
    next.rich_runs.clear();
  }
  next.Update(std::move(value));
  edit.in_grid = in_grid;
  edit.pick_references = pick_references;
  PublishCellEdit(ctrl, std::move(next));
}

bool ControllerAccess::CanStepHistory(const OfficeController& ctrl, bool redo) {
  const auto* edit = CellEdit(ctrl);
  if (!edit) return redo ? ctrl.CanRedo() : ctrl.CanUndo();
  return !edit->value.composition && !(redo ? edit->redo : edit->undo).empty();
}

bool ControllerAccess::StepHistory(const OfficeController& ctrl, bool redo) {
  auto& state = *ctrl.impl_;
  if (!state.cell_edit) return redo ? ctrl.Redo() : ctrl.Undo();
  auto& edit = *state.cell_edit;
  auto& source = redo ? edit.redo : edit.undo;
  if (edit.value.composition || source.empty()) return false;
  auto& current = static_cast<CellEditBuffer&>(edit);
  (redo ? edit.undo : edit.redo).push_back(std::move(current));
  current = std::move(source.back());
  source.pop_back();
  ++state.cell_edit_revision;
  state.NotifyUiChanged();
  return true;
}

bool ControllerAccess::HandleCellEditKey(const OfficeController& ctrl, const KeyEvent& event) {
  if (event.type != KeyEventType::Down || !(event.modifiers.control || event.modifiers.meta) ||
      event.modifiers.alt || !CellEdit(ctrl)) return false;
  switch (event.key) {
    case Key::Y:
    case Key::Z: StepHistory(ctrl, event.key == Key::Y || event.modifiers.shift); break;
    case Key::B: ctrl.Spreadsheet().ToggleActiveCellBold(); break;
    case Key::I: ctrl.Spreadsheet().ToggleActiveCellItalic(); break;
    case Key::U: ctrl.Spreadsheet().ToggleActiveCellUnderline(); break;
    default: return false;
  }
  return true;
}

bool ControllerAccess::CellEditValid(const OfficeController& ctrl) {
  const auto* edit = CellEdit(ctrl);
  if (!edit || !edit->Changed()) return true;
  const auto& state = *ctrl.impl_;
  const auto* book = state.doc ? state.doc->AsWorkbook() : nullptr;
  if (!book || edit->sheet != state.active_sheet || edit->sheet >= book->sheets.size()) return false;
  const auto [row, col] = edit->position;
  return CanWriteCell(book->sheets[edit->sheet], row, col) &&
         ctrl.Spreadsheet().ValidateCellValue(row, col, edit->Confirmed().text);
}

void ControllerAccess::CancelCellEdit(const OfficeController& ctrl) {
  auto& state = *ctrl.impl_;
  if (!state.cell_edit) return;
  if (state.cell_edit->Changed()) ++state.cell_edit_revision;
  state.cell_edit.reset();
  state.NotifyUiChanged();
}

bool ControllerAccess::CommitCellEdit(const OfficeController& ctrl) {
  auto& state = *ctrl.impl_;
  if (!state.cell_edit) return true;
  const auto& edit = *state.cell_edit;
  if (edit.value.composition || !CellEditValid(ctrl)) return false;
  if (!edit.Changed()) {
    CancelCellEdit(ctrl);
    return true;
  }
  const auto [row, col] = edit.position;
  const bool format_only = edit.original_string && !edit.overwrites_rich_text && edit.original_text == edit.value.text;
  auto sheet = ctrl.Spreadsheet();
  // Publish one edit, including any row height change. A rejected write retains the draft.
  return ctrl.RunTransaction([&] {
    const auto text = std::move(state.cell_edit->value.text);
    auto runs = std::move(state.cell_edit->rich_runs);
    state.cell_edit.reset();
    if (!state.WriteCell(row, col, text, std::move(runs), format_only)) return false;
    if (!format_only && text.find('\n') != std::string::npos) sheet.AutoFitSheetRow(row);
    return true;
  });
}

std::shared_ptr<const OfficeDocument> ControllerAccess::SnapshotWithCellEdit(const OfficeController& ctrl) {
  const auto* edit = CellEdit(ctrl);
  if (!edit || !edit->Changed()) return SharedDoc(ctrl);

  // A detached session uses the same validation and copy-on-write path without publishing events or history.
  OfficeController snapshot;
  snapshot.impl_->doc = ctrl.impl_->doc;
  snapshot.impl_->active_sheet = ctrl.impl_->active_sheet;
  snapshot.impl_->active_cell = ctrl.impl_->active_cell;
  snapshot.impl_->cell_edit = *edit;
  snapshot.impl_->cell_edit->value = edit->Confirmed();
  snapshot.impl_->cell_edit->before_composition.reset();
  snapshot.impl_->cell_edit->composition_target.reset();
  if (!CommitCellEdit(snapshot)) return {};
  return snapshot.impl_->doc;
}

void SpreadsheetController::SetFormulaEditingDraft(bool active, std::string draft) const {
  const OfficeController ctrl(impl_);
  if (!active && draft.empty()) {
    ControllerAccess::CancelCellEdit(ctrl);
    return;
  }
  ControllerAccess::UpdateCellEdit(ctrl, TextEditingValue::FromText(std::move(draft)), CellEditSource::FormulaBar, active);
}

bool SpreadsheetController::IsFormulaReferencePickActive() const {
  const auto* edit = ControllerAccess::CellEdit(OfficeController(impl_));
  if (!edit || !edit->pick_references || edit->value.composition) return false;
  const std::string& d = edit->value.text;
  if (d.empty() || d.front() != '=') return false;
  const char last = d.back();
  return last == '=' || last == '(' || last == ',' || last == '+' || last == '-' ||
         last == '*' || last == '/' || last == ':' || last == '^' || last == '&';
}

std::string SpreadsheetController::ActiveFormulaDraft() const {
  const auto* edit = ControllerAccess::CellEdit(OfficeController(impl_));
  return edit ? edit->value.text : std::string{};
}

bool SpreadsheetController::AppendFormulaReference(std::string_view ref) const {
  if (!IsFormulaReferencePickActive() || ref.empty()) return false;
  const auto& edit = *impl_->cell_edit;
  ControllerAccess::UpdateCellEdit(OfficeController(impl_), TextEditingValue::FromText(edit.value.text + std::string(ref)),
                                   edit.in_grid ? CellEditSource::Grid : CellEditSource::FormulaBar);
  return true;
}

bool SpreadsheetController::ClearActiveCell() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  if (r0 == r1 && c0 == c1) {
    return CommitFormulaBar({});
  }
  const auto& ws_chk = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (ws_chk.protection.enabled) {
    for (std::uint32_t r = r0; r <= r1; ++r) {
      for (std::uint32_t c = c0; c <= c1; ++c) {
        const OfficeCell* existing = ws_chk.CellAt(r, c);
        if (existing && existing->locked) return false;
      }
    }
  }
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (ws.CellAt(r, c) != nullptr) {
        ws.SetCellInput(r, c, {});
      }
    }
  }
  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AutoSumActiveCell() const {
  return InsertFunctionAtActiveCell("SUM");
}

bool SpreadsheetController::InsertFunctionAtActiveCell(std::string_view fn_name) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  const auto& sheets = impl_->doc->AsWorkbook()->sheets;
  if (impl_->active_sheet >= sheets.size()) return false;
  const auto& ws = sheets[impl_->active_sheet];
  const std::uint32_t r = impl_->active_cell.anchor_row;
  const std::uint32_t c = impl_->active_cell.anchor_col;
  if (r <= 1) return false;
  std::uint32_t top = r - 1;
  while (top > 1) {
    const OfficeCell* prev = ws.CellAt(top - 1, c);
    if (!prev || !prev->numeric_value.has_value()) break;
    --top;
  }
  const std::string formula = "=" + std::string(fn_name) + "(" + CellAddress::Format(top, c) + ":" +
                              CellAddress::Format(r - 1, c) + ")";
  return EditCell(r, c, formula);
}

bool SpreadsheetController::ShowFormulas() const { (void)impl_->ObserveUi(); return impl_->show_formulas; }

void SpreadsheetController::SetShowFormulas(bool show) const {
  if (impl_->show_formulas != show) { impl_->show_formulas = show; impl_->NotifyUiChanged(); }
}

bool SpreadsheetController::ToggleActiveCellUnderline() const {
  if (impl_->cell_edit) {
    return FormatCellDraft(OfficeController(impl_), [](OfficeRun& run, const OfficeRun& style) {
      run.underline = !style.underline;
    });
  }
  return ToggleCellStyle(*impl_, &OfficeCell::underline);
}

bool SpreadsheetController::SetActiveCellFontFamily(std::string family) const {
  if (impl_->cell_edit) {
    return FormatCellDraft(OfficeController(impl_), [&](OfficeRun& run, const OfficeRun&) {
      run.font_family = family;
    });
  }
  return EditExistingCells(*impl_, [&](OfficeCell& cell) { cell.font_family = family; });
}

bool SpreadsheetController::SetActiveCellFontSize(double size_pt) const {
  const double clamped = std::clamp(size_pt, 8.0, 36.0);
  if (impl_->cell_edit) {
    return FormatCellDraft(OfficeController(impl_), [&](OfficeRun& run, const OfficeRun&) {
      run.font_size_pt = clamped;
    });
  }
  return EditExistingCells(*impl_, [&](OfficeCell& cell) { cell.font_size_pt = clamped; });
}

std::optional<std::size_t> SpreadsheetController::DuplicateActiveSheet() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return std::nullopt;
  auto& cur = impl_->doc->AsWorkbook()->sheets;
  if (impl_->active_sheet >= cur.size()) return std::nullopt;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& sheets = impl_->doc->AsWorkbook()->sheets;
  Worksheet copy = sheets[impl_->active_sheet];
  copy.name += " (2)";
  internal::RemapSheetComments(copy, [](CellPosition pos) { return pos; });
  const std::size_t pos = impl_->active_sheet + 1;
  sheets.insert(sheets.begin() + static_cast<std::ptrdiff_t>(pos), std::move(copy));
  impl_->active_sheet = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool SpreadsheetController::DeleteActiveSheet() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->doc->AsWorkbook()->sheets.size() <= 1) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  impl_->PushUndoAndDetach();
  const std::size_t removed_idx = impl_->active_sheet;
  auto& sheets = impl_->doc->AsWorkbook()->sheets;
  sheets.erase(sheets.begin() + static_cast<std::ptrdiff_t>(removed_idx));
  for (auto& s : sheets) {
    for (auto& pt : s.pivot_tables) {
      if (pt.source_sheet_index > removed_idx) {
        --pt.source_sheet_index;
      } else if (pt.source_sheet_index == removed_idx && !sheets.empty()) {
        pt.source_sheet_index = std::min(removed_idx, sheets.size() - 1);
      }
    }
  }
  if (impl_->active_sheet >= sheets.size()) impl_->active_sheet = sheets.size() - 1;
  impl_->active_cell = {1, 1, 1, 1};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::DeleteColumnAtSelection() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection.enabled) return false;
  const std::uint32_t target_col = impl_->active_cell.anchor_col;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  for (auto& row : ws.rows) {
    std::vector<OfficeCell> kept;
    kept.reserve(row.cells.size());
    for (auto& cell : row.cells) {
      if (cell.col == target_col) continue;
      if (cell.col > target_col) {
        --cell.col;
        cell.ref = CellAddress::Format(cell.row, cell.col);
      }
      kept.push_back(std::move(cell));
    }
    row.cells = std::move(kept);
  }
  internal::ShiftSheetComments(ws, &CellPosition::col, target_col, -1);
  if (ws.max_col > 1) --ws.max_col;
  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::size_t SpreadsheetController::RemoveDuplicateRows() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return 0;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return 0;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection.enabled) return 0;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  std::unordered_set<std::string> seen;
  std::vector<SheetRow> kept;
  kept.reserve(ws.rows.size());
  std::size_t removed = 0;
  for (auto& row : ws.rows) {
    if (row.row_index == 1) {
      kept.push_back(std::move(row));
      continue;
    }
    std::string sig;
    for (const auto& cell : row.cells) {
      sig += std::to_string(cell.col);
      sig.push_back('=');
      sig += cell.DisplayText();
      sig.push_back('\x1F');
    }
    if (!seen.insert(sig).second) {
      ++removed;
      continue;
    }
    kept.push_back(std::move(row));
  }
  if (removed == 0) {
    impl_->RollbackUndoDetach();
    return 0;
  }
  ReindexRows(ws, kept, 1);
  ws.rows = std::move(kept);
  ws.max_row = ws.rows.empty() ? 1 : ws.rows.back().row_index;
  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return removed;
}

bool SpreadsheetController::InsertChartFromSelection(ChartKind kind) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  OfficeChart chart;
  chart.kind = kind;
  chart.title = DocumentText(StringVariant::Format(strings::sheet_chart_name, ws.name), ws.name + " Chart");
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  const bool multi = (r1 > r0 || c1 > c0);
  const std::uint32_t scan_r0 = multi ? r0 : 2;
  const std::uint32_t scan_r1 = multi ? std::min(r1, r0 + 11) : std::min<std::uint32_t>(ws.max_row, 8);
  const std::uint32_t label_col = (multi && c1 > c0) ? c0 : 1;
  const std::uint32_t search_c0 = (multi && c1 > c0) ? (c0 + 1) : (c0 == 1 ? 2 : c0);
  const std::uint32_t search_c1 = (multi && c1 > c0) ? std::min(c1, c0 + 8U) : search_c0;
  chart.source_range = CellAddress::Format(scan_r0, label_col) + ":" + CellAddress::Format(scan_r1, search_c1);
  const std::size_t existing = ws.charts.size();
  chart.anchor_x_pt = 420.0 + static_cast<double>(existing % 3) * 28.0;
  chart.anchor_y_pt = 56.0 + static_cast<double>(existing % 4) * 28.0;
  chart.width_pt = 340.0;
  chart.height_pt = 210.0;

  // Collect columns containing at least one numeric value in [scan_r0..scan_r1]
  std::vector<std::uint32_t> num_cols;
  for (std::uint32_t col = search_c0; col <= search_c1; ++col) {
    bool has_num = false;
    for (std::uint32_t r = scan_r0; r <= scan_r1; ++r) {
      if (const OfficeCell* vc = ws.CellAt(r, col); vc && vc->numeric_value.has_value()) {
        has_num = true;
        break;
      }
    }
    if (has_num) num_cols.push_back(col);
  }
  if (!num_cols.empty()) {
    const std::uint32_t first_val_col = num_cols.front();
    std::uint32_t data_r0 = scan_r0;
    if (scan_r1 > scan_r0) {
      if (const OfficeCell* hdr = ws.CellAt(scan_r0, first_val_col);
          hdr && !hdr->numeric_value.has_value() && !hdr->DisplayText().empty()) {
        chart.series_name = std::string(hdr->DisplayText());
        data_r0 = scan_r0 + 1;
      }
    }
    for (std::uint32_t r = data_r0; r <= scan_r1; ++r) {
      const OfficeCell* vc = ws.CellAt(r, first_val_col);
      if (!vc || !vc->numeric_value.has_value()) continue;
      const OfficeCell* lc = ws.CellAt(r, label_col);
      chart.categories.push_back((lc && !lc->DisplayText().empty()) ? std::string(lc->DisplayText())
                                                                    : ("R" + std::to_string(r)));
      chart.values.push_back(*vc->numeric_value);
    }
    for (std::size_t ni = 1; ni < num_cols.size(); ++ni) {
      const std::uint32_t col = num_cols[ni];
      ChartSeries extra;
      if (data_r0 > scan_r0) {
        if (const OfficeCell* h = ws.CellAt(scan_r0, col); h && !h->DisplayText().empty()) {
          extra.name = std::string(h->DisplayText());
        }
      }
      if (extra.name.empty()) extra.name = DefaultSeriesName(ni + 1);
      for (std::uint32_t r = data_r0; r <= scan_r1; ++r) {
        const OfficeCell* vc0 = ws.CellAt(r, first_val_col);
        if (!vc0 || !vc0->numeric_value.has_value()) continue;
        const OfficeCell* vc = ws.CellAt(r, col);
        extra.values.push_back((vc && vc->numeric_value.has_value()) ? *vc->numeric_value : 0.0);
      }
      if (kind == ChartKind::Combo) {
        extra.kind_override = ChartKind::Line;
        extra.secondary_axis = true;
      }
      if (!extra.values.empty()) chart.extra_series.push_back(std::move(extra));
    }
  }
  if (chart.values.empty()) {
    chart.categories = {DocumentText(strings::doc_apac, "APAC"), DocumentText(strings::doc_emea, "EMEA"),
                        DocumentText(strings::doc_americas, "Americas")};
    chart.values = {156000.0, 112000.0, 248500.0};
    if (kind == ChartKind::Combo) {
      chart.series_name = DefaultSeriesName(1);
      chart.extra_series.push_back(ChartSeries{
          .name = DefaultSeriesName(2),
          .values = {18.5, 14.2, 26.8},
          .color_rgb = "D24726",
          .kind_override = ChartKind::Line,
          .secondary_axis = true,
      });
    }
  }
  ws.charts.push_back(std::move(chart));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::RemoveSheetChart(std::size_t chart_index) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (chart_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts.size()) return false;
  impl_->PushUndoAndDetach();
  auto& charts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts;
  charts.erase(charts.begin() + static_cast<std::ptrdiff_t>(chart_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::MoveSheetChart(std::size_t chart_index, double x_pt, double y_pt) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  auto& charts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts;
  if (chart_index >= charts.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index];
  ch.anchor_x_pt = std::max(4.0, x_pt);
  ch.anchor_y_pt = std::max(4.0, y_pt);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ResizeSheetChart(std::size_t chart_index, double width_pt, double height_pt) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  auto& charts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts;
  if (chart_index >= charts.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index];
  ch.width_pt = std::clamp(width_pt, 220.0, 960.0);
  ch.height_pt = std::clamp(height_pt, 150.0, 640.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::EditSheetChart(std::size_t chart_index, std::string title, ChartKind kind,
                                           std::string source_range, std::vector<std::string> categories,
                                           std::vector<double> values) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  auto& charts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts;
  if (chart_index >= charts.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index];
  ch.title = std::move(title);
  ch.kind = kind;
  ch.source_range = std::move(source_range);
  if (!categories.empty() && !values.empty()) {
    ch.categories = std::move(categories);
    ch.values = std::move(values);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::RefreshSheetChartFromRange(std::size_t chart_index, std::string_view range_ref) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& ws_ro = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (chart_index >= ws_ro.charts.size()) return false;

  const auto range = CellAddress::ParseRange(
      range_ref.empty() ? std::string_view(ws_ro.charts[chart_index].source_range) : range_ref);
  if (!range) return false;
  const auto r0 = std::min(range->start.row, range->end.row);
  const auto c0 = std::min(range->start.col, range->end.col);
  const auto r1 = std::max(range->start.row, range->end.row);
  const auto c1 = std::max(range->start.col, range->end.col);

  const std::uint32_t label_col = c0;
  const std::uint32_t search_c0 = (c1 > c0) ? (c0 + 1) : c0;
  const std::uint32_t search_c1 = std::min(c1, search_c0 + 7U);
  const std::uint32_t r_end = std::min(r1, r0 + 64U);
  std::vector<std::uint32_t> num_cols;
  for (std::uint32_t col = search_c0; col <= search_c1; ++col) {
    for (std::uint32_t r = r0; r <= r_end; ++r) {
      if (const OfficeCell* vc = ws_ro.CellAt(r, col); vc && vc->numeric_value.has_value()) {
        num_cols.push_back(col);
        break;
      }
    }
  }
  if (num_cols.empty()) return false;
  const std::uint32_t first_val_col = num_cols.front();
  std::uint32_t data_r0 = r0;
  std::string primary_name;
  if (r_end > r0) {
    if (const OfficeCell* h = ws_ro.CellAt(r0, first_val_col);
        h && !h->numeric_value.has_value() && !h->DisplayText().empty()) {
      primary_name = std::string(h->DisplayText());
      data_r0 = r0 + 1;
    }
  }
  std::vector<std::string> cats;
  std::vector<double> vals;
  for (std::uint32_t r = data_r0; r <= r_end; ++r) {
    const OfficeCell* vc = ws_ro.CellAt(r, first_val_col);
    if (!vc || !vc->numeric_value.has_value()) continue;
    const OfficeCell* lc = (label_col != first_val_col) ? ws_ro.CellAt(r, label_col) : nullptr;
    cats.push_back((lc && !lc->DisplayText().empty()) ? std::string(lc->DisplayText()) : ("R" + std::to_string(r)));
    vals.push_back(*vc->numeric_value);
  }
  if (vals.empty()) return false;
  std::vector<ChartSeries> extras;
  for (std::size_t ni = 1; ni < num_cols.size(); ++ni) {
    const std::uint32_t col = num_cols[ni];
    ChartSeries s;
    if (data_r0 > r0) {
      if (const OfficeCell* h = ws_ro.CellAt(r0, col); h && !h->DisplayText().empty()) s.name = std::string(h->DisplayText());
    }
    if (s.name.empty()) s.name = DefaultSeriesName(ni + 1);
    for (std::uint32_t r = data_r0; r <= r_end; ++r) {
      const OfficeCell* vc0 = ws_ro.CellAt(r, first_val_col);
      if (!vc0 || !vc0->numeric_value.has_value()) continue;
      const OfficeCell* vc = ws_ro.CellAt(r, col);
      s.values.push_back((vc && vc->numeric_value.has_value()) ? *vc->numeric_value : 0.0);
    }
    if (!s.values.empty()) extras.push_back(std::move(s));
  }

  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index];
  for (std::size_t i = 0; i < extras.size() && i < ch.extra_series.size(); ++i) {
    extras[i].color_rgb = ch.extra_series[i].color_rgb;
    extras[i].kind_override = ch.extra_series[i].kind_override;
    extras[i].secondary_axis = ch.extra_series[i].secondary_axis;
  }
  ch.source_range = CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1);
  if (!primary_name.empty()) ch.series_name = std::move(primary_name);
  ch.categories = std::move(cats);
  ch.values = std::move(vals);
  ch.extra_series = std::move(extras);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetSheetChartKind(std::size_t chart_index, ChartKind kind) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (chart_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index].kind = kind;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetSheetChartDisplayOptions(std::size_t chart_index, bool show_data_labels,
                                                        bool show_legend) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (chart_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index];
  ch.show_data_labels = show_data_labels;
  ch.show_legend = show_legend;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetSheetChartTrendline(std::size_t chart_index, bool show_trendline) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (chart_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index].show_trendline = show_trendline;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AddSheetChartSeries(std::size_t chart_index, ChartSeries series) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (chart_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts.size()) return false;
  if (series.values.empty()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index].extra_series.push_back(
      std::move(series));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetSheetChartSeriesConfig(std::size_t chart_index, std::size_t extra_series_index,
                                                      std::optional<ChartKind> kind_override,
                                                      bool secondary_axis) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  auto& charts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts;
  if (chart_index >= charts.size()) return false;
  if (extra_series_index >= charts[chart_index].extra_series.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index];
  auto& ser = ch.extra_series[extra_series_index];
  ser.kind_override = kind_override;
  ser.secondary_axis = secondary_axis;
  if (kind_override.has_value() && *kind_override != ch.EffectivePrimaryKind()) {
    ch.kind = ChartKind::Combo;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetSheetChartAxisTitles(std::size_t chart_index, std::string primary_title,
                                                    std::string secondary_title) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (chart_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].charts[chart_index];
  ch.primary_axis_title = std::move(primary_title);
  ch.secondary_axis_title = std::move(secondary_title);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SelectCellByAddress(std::string_view a1_or_range) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  auto trim = [](std::string_view sv) {
    while (!sv.empty() && (sv.front() == ' ' || sv.front() == '\t' || sv.front() == '$')) sv.remove_prefix(1);
    while (!sv.empty() && (sv.back() == ' ' || sv.back() == '\t')) sv.remove_suffix(1);
    return sv;
  };
  const std::string_view key = trim(a1_or_range);
  for (const auto& dn : impl_->doc->AsWorkbook()->defined_names) {
    if (dn.name == key && !dn.formula.empty()) {
      a1_or_range = dn.formula;
      if (const std::size_t bang = a1_or_range.find('!'); bang != std::string_view::npos) {
        std::string sh_name(a1_or_range.substr(0, bang));
        if (sh_name.size() >= 2 && sh_name.front() == '\'' && sh_name.back() == '\'') {
          sh_name = sh_name.substr(1, sh_name.size() - 2);
        }
        const auto& sheets = impl_->doc->AsWorkbook()->sheets;
        for (std::size_t si = 0; si < sheets.size(); ++si) {
          if (sheets[si].name == sh_name) {
            SetActiveSheet(si);
            break;
          }
        }
        a1_or_range = a1_or_range.substr(bang + 1);
      }
      break;
    }
  }
  const auto range = CellAddress::ParseRange(a1_or_range);
  if (!range) return false;
  SelectRange(*range);
  return true;
}

bool SpreadsheetController::SetActiveCellComment(std::string author, std::string comment_text) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const CellPosition pos{impl_->active_cell.anchor_row, impl_->active_cell.anchor_col};
  OfficeCell* cell = comment_text.empty() ? ws.MutableCellAt(pos.row, pos.col) : EnsureSheetCell(ws, pos.row, pos.col);
  if (cell) cell->comment = comment_text;
  const auto previous_count = ws.comments.size();
  const std::string ref = CellAddress::Format(impl_->active_cell.anchor_row, impl_->active_cell.anchor_col);
  ws.comments.erase(std::remove_if(ws.comments.begin(), ws.comments.end(),
                                   [&](const OfficeComment& c) {
                                     return internal::SheetCommentPosition(c.anchor) == pos;
                                   }),
                    ws.comments.end());
  if (!cell && (!comment_text.empty() || previous_count == ws.comments.size())) {
    impl_->RollbackUndoDetach();
    return false;
  }
  if (!comment_text.empty()) {
    ws.comments.push_back(OfficeComment{
        .author = author.empty() ? DocumentText(strings::author_you, "You") : std::move(author),
        .text = std::move(comment_text),
        .anchor = ref,
    });
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace {

std::string ShiftFormulaForPaste(std::string_view formula, int dr, int dc) {
  if (dr == 0 && dc == 0) return std::string(formula);
  std::string out;
  out.reserve(formula.size() + 8);
  bool in_str = false;
  std::size_t i = 0;
  while (i < formula.size()) {
    if (formula[i] == '"') {
      in_str = !in_str;
      out.push_back(formula[i++]);
      continue;
    }
    if (in_str) {
      out.push_back(formula[i++]);
      continue;
    }
    const bool prev_ident = (i > 0 && (std::isalnum(static_cast<unsigned char>(formula[i - 1])) ||
                                       formula[i - 1] == '_' || formula[i - 1] == '.'));
    if (!prev_ident && (std::isalpha(static_cast<unsigned char>(formula[i])) || formula[i] == '$')) {
      std::size_t p = i;
      const bool abs_col = (p < formula.size() && formula[p] == '$');
      if (abs_col) ++p;
      const std::size_t col_start = p;
      while (p < formula.size() && std::isalpha(static_cast<unsigned char>(formula[p]))) ++p;
      const std::size_t col_len = p - col_start;
      const bool abs_row = (p < formula.size() && formula[p] == '$');
      if (abs_row) ++p;
      const std::size_t row_start = p;
      while (p < formula.size() && std::isdigit(static_cast<unsigned char>(formula[p]))) ++p;
      const std::size_t row_len = p - row_start;
      const bool is_func = (p < formula.size() && formula[p] == '(');
      const bool next_ident = (p < formula.size() && (std::isalnum(static_cast<unsigned char>(formula[p])) ||
                                                      formula[p] == '_'));
      if (col_len >= 1 && col_len <= 3 && row_len >= 1 && !is_func && !next_ident) {
        if (auto parsed = CellAddress::Parse(formula.substr(i, p - i))) {
          const int nr = abs_row ? static_cast<int>(parsed->row) : std::max(1, static_cast<int>(parsed->row) + dr);
          const int nc = abs_col ? static_cast<int>(parsed->col) : std::max(1, static_cast<int>(parsed->col) + dc);
          if (abs_col) out.push_back('$');
          out += CellAddress::ColumnToLetters(static_cast<std::uint32_t>(nc));
          if (abs_row) out.push_back('$');
          out += std::to_string(nr);
          i = p;
          continue;
        }
      }
    }
    out.push_back(formula[i++]);
  }
  return out;
}

std::vector<std::vector<std::string>> SplitTsvGrid(std::string_view text) {
  std::vector<std::vector<std::string>> rows;
  std::size_t lp = 0;
  while (lp <= text.size()) {
    const std::size_t nl = text.find('\n', lp);
    std::string_view line = (nl == std::string_view::npos) ? text.substr(lp) : text.substr(lp, nl - lp);
    if (!line.empty() && line.back() == '\r') line.remove_suffix(1);
    if (nl == std::string_view::npos && line.empty() && !rows.empty()) break;
    std::vector<std::string> cols;
    std::size_t cp = 0;
    while (cp <= line.size()) {
      const std::size_t tb = line.find('\t', cp);
      std::string_view val = (tb == std::string_view::npos) ? line.substr(cp) : line.substr(cp, tb - cp);
      cols.emplace_back(val);
      if (tb == std::string_view::npos) break;
      cp = tb + 1;
    }
    rows.push_back(std::move(cols));
    if (nl == std::string_view::npos) break;
    lp = nl + 1;
  }
  return rows;
}

} // namespace

bool internal::ControllerImpl::PasteCopiedSheetRange(std::optional<PasteMode> mode) {
  const auto& clip = *copied_sheet_range;
  if (!doc || !doc->AsWorkbook() || active_sheet >= doc->AsWorkbook()->sheets.size() || clip.cells.empty()) return false;
  const bool transpose = mode == PasteMode::Transpose;
  const bool copy_style = !mode || transpose || mode == PasteMode::Format;
  const auto base_r = std::min(active_cell.anchor_row, active_cell.end_row);
  const auto base_c = std::min(active_cell.anchor_col, active_cell.end_col);
  const auto height = transpose ? clip.col_count : clip.row_count;
  const auto width = transpose ? clip.row_count : clip.col_count;
  constexpr auto max_index = std::numeric_limits<std::uint32_t>::max();
  if (!base_r || !base_c || height - 1 > max_index - base_r || width - 1 > max_index - base_c) return false;
  const auto& target = doc->AsWorkbook()->sheets[active_sheet];
  if (target.protection.enabled && !(mode == PasteMode::Format && target.protection.allow_format_cells)) {
    for (std::uint32_t r = 0; r < height; ++r) {
      for (std::uint32_t c = 0; c < width; ++c) {
        if (!CanWriteCell(target, base_r + r, base_c + c)) return false;
      }
    }
  }

  PushUndoAndDetach();
  auto& wb = *doc->AsWorkbook();
  auto& ws = wb.sheets[active_sheet];
  for (std::uint32_t r = 0; r < clip.row_count; ++r) {
    for (std::uint32_t c = 0; c < clip.col_count; ++c) {
      const auto row = base_r + (transpose ? c : r);
      const auto col = base_c + (transpose ? r : c);
      const auto& src = clip.cells[r][c];
      if (!src) {
        if (mode != PasteMode::Format) ws.SetCellInput(row, col, {});
        continue;
      }
      if (mode != PasteMode::Format) {
        if (mode != PasteMode::Values && !src->formula.empty()) {
          const int dr = static_cast<int>(row) - static_cast<int>(clip.src_row + r);
          const int dc = static_cast<int>(col) - static_cast<int>(clip.src_col + c);
          ws.SetCellInput(row, col, "=" + ShiftFormulaForPaste(src->formula, dr, dc));
        } else if (src->type == CellValueType::String ||
                   (!src->formula.empty() && !src->numeric_value && !src->bool_value)) {
          auto* dst = EnsureSheetCell(ws, row, col);
          const bool rich = copy_style && HasCellRichText(*src);
          SetCellString(*dst, std::string(src->DisplayText()), rich ? src->rich_runs : std::vector<OfficeRun>{});
        } else {
          ws.SetCellInput(row, col, src->raw_value);
        }
      }
      if (copy_style) CopyCellFormatOnly(*src, *EnsureSheetCell(ws, row, col));
    }
  }
  if (mode != PasteMode::Format) wb.RecalculateFormulas();
  active_cell = CellSelection{base_r, base_c, base_r + height - 1, base_c + width - 1};
  dirty = true;
  NotifyDocChanged();
  return true;
}

bool SpreadsheetController::PasteSpecial(std::string_view clipboard_text, PasteMode mode) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->copied_sheet_range->Matches(clipboard_text)) return impl_->PasteCopiedSheetRange(mode);
  if (mode == PasteMode::Format) return OfficeController(impl_).ApplyCopiedFormatToSelection();
  if (mode == PasteMode::Transpose) {
    const auto base_r = std::min(impl_->active_cell.anchor_row, impl_->active_cell.end_row);
    const auto base_c = std::min(impl_->active_cell.anchor_col, impl_->active_cell.end_col);
    if (clipboard_text.empty()) return false;
    const auto grid = SplitTsvGrid(clipboard_text);
    if (grid.empty()) return false;
    std::size_t max_cols = 0;
    for (const auto& row : grid) max_cols = std::max(max_cols, row.size());
    if (max_cols == 0) return false;
    const auto& target = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
    if (target.protection.enabled) {
      for (std::size_t ro = 0; ro < grid.size(); ++ro) {
        for (std::size_t co = 0; co < grid[ro].size(); ++co) {
          if (!CanWriteCell(target, base_r + static_cast<std::uint32_t>(co),
                            base_c + static_cast<std::uint32_t>(ro))) return false;
        }
      }
    }
    impl_->PushUndoAndDetach();
    auto& wb = *impl_->doc->AsWorkbook();
    auto& ws = wb.sheets[impl_->active_sheet];
    for (std::size_t ro = 0; ro < grid.size(); ++ro) {
      for (std::size_t co = 0; co < grid[ro].size(); ++co) {
        ws.SetCellInput(base_r + static_cast<std::uint32_t>(co),
                        base_c + static_cast<std::uint32_t>(ro), grid[ro][co]);
      }
    }
    wb.RecalculateFormulas();
    impl_->active_cell = CellSelection{base_r, base_c,
                                       base_r + static_cast<std::uint32_t>(max_cols) - 1,
                                       base_c + static_cast<std::uint32_t>(grid.size()) - 1};
    impl_->dirty = true;
    impl_->NotifyDocChanged();
    return true;
  }

  if (mode == PasteMode::Values) {
    if (clipboard_text.empty()) return false;
    std::string out;
    out.reserve(clipboard_text.size());
    bool at_cell_start = true;
    for (char ch : clipboard_text) {
      if (at_cell_start && ch == '=') {
        at_cell_start = false;
        continue;
      }
      out.push_back(ch);
      at_cell_start = (ch == '\t' || ch == '\n');
    }
    return OfficeController(impl_).PasteTextAtSelection(out);
  }

  if (clipboard_text.empty()) return false;
  return OfficeController(impl_).PasteTextAtSelection(clipboard_text);
}

std::optional<std::size_t> SpreadsheetController::ImportCsv(std::string_view csv_text,
                                                            CsvImportOptions options) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return std::nullopt;
  auto parsed = OfficeDocument::OpenCsv(csv_text, options);
  if (!parsed.Succeeded() || !parsed->AsWorkbook() || parsed->AsWorkbook()->sheets.empty()) {
    return std::nullopt;
  }
  Worksheet imported = std::move(parsed->AsWorkbook()->sheets[0]);
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return std::nullopt;

  impl_->PushUndoAndDetach();
  auto& wb = *impl_->doc->AsWorkbook();
  std::size_t target_idx = wb.sheets.size();
  const bool replace_empty =
      (impl_->active_sheet < wb.sheets.size() && wb.sheets[impl_->active_sheet].rows.empty() &&
       wb.sheets[impl_->active_sheet].charts.empty());
  if (replace_empty) {
    target_idx = impl_->active_sheet;
    if (options.sheet_name.empty()) imported.name = wb.sheets[target_idx].name;
    imported.sheet_id = wb.sheets[target_idx].sheet_id;
    wb.sheets[target_idx] = std::move(imported);
  } else {
    if (options.sheet_name.empty()) {
      imported.name = DocumentText(StringVariant::Format(strings::new_sheet_name, wb.sheets.size() + 1),
                                   "Sheet" + std::to_string(wb.sheets.size() + 1));
    }
    imported.sheet_id = std::to_string(wb.sheets.size() + 1);
    wb.sheets.push_back(std::move(imported));
  }
  impl_->active_sheet = target_idx;
  impl_->active_cell = CellSelection{1, 1, 1, 1};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return target_idx;
}

namespace {

std::string HashSheetPasswordSha256(std::string_view password) {
  if (password.empty()) return {};
  unsigned char digest[32]{};
  mbedtls_sha256(reinterpret_cast<const unsigned char*>(password.data()), password.size(), digest, 0);
  static constexpr char kHex[] = "0123456789ABCDEF";
  std::string hex;
  hex.reserve(64);
  for (unsigned char b : digest) {
    hex.push_back(kHex[(b >> 4) & 0x0F]);
    hex.push_back(kHex[b & 0x0F]);
  }
  return hex;
}

SheetRow& EnsureSheetRow(Worksheet& ws, std::uint32_t row_idx) {
  auto it = std::lower_bound(ws.rows.begin(), ws.rows.end(), row_idx,
                             [](const SheetRow& a, std::uint32_t r) { return a.row_index < r; });
  if (it != ws.rows.end() && it->row_index == row_idx) return *it;
  SheetRow nr;
  nr.row_index = row_idx;
  ws.max_row = std::max(ws.max_row, row_idx);
  return *ws.rows.insert(it, std::move(nr));
}

} // namespace

bool SpreadsheetController::GroupRows(std::uint32_t start_row, std::uint32_t end_row) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || start_row == 0 || end_row == 0) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (start_row > end_row) std::swap(start_row, end_row);
  end_row = std::min<std::uint32_t>(end_row, start_row + 5000);
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  for (std::uint32_t r = start_row; r <= end_row; ++r) {
    auto& row = EnsureSheetRow(ws, r);
    row.outline_level = static_cast<std::uint8_t>(std::min<int>(7, row.outline_level + 1));
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::UngroupRows(std::uint32_t start_row, std::uint32_t end_row) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || start_row == 0 || end_row == 0) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (start_row > end_row) std::swap(start_row, end_row);
  bool any = false;
  for (const auto& row : impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].rows) {
    if (row.row_index >= start_row && row.row_index <= end_row && row.outline_level > 0) {
      any = true;
      break;
    }
  }
  if (!any) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  for (auto& row : ws.rows) {
    if (row.row_index >= start_row && row.row_index <= end_row && row.outline_level > 0) {
      --row.outline_level;
      if (row.outline_level == 0) {
        row.collapsed = false;
        row.hidden = false;
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ToggleRowGroupCollapsed(std::uint32_t start_row, std::uint32_t end_row) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || start_row == 0 || end_row == 0) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (start_row > end_row) std::swap(start_row, end_row);
  bool has_grouped = false;
  bool any_collapsed = false;
  for (const auto& row : impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].rows) {
    if (row.row_index >= start_row && row.row_index <= end_row && row.outline_level > 0) {
      has_grouped = true;
      if (row.collapsed || row.hidden) any_collapsed = true;
    }
  }
  if (!has_grouped) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const bool next_collapsed = !any_collapsed;
  for (auto& row : ws.rows) {
    if (row.row_index >= start_row && row.row_index <= end_row && row.outline_level > 0) {
      row.collapsed = next_collapsed;
      row.hidden = next_collapsed;
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::GroupColumns(std::uint32_t start_col, std::uint32_t end_col) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || start_col == 0 || end_col == 0) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (start_col > end_col) std::swap(start_col, end_col);
  end_col = std::min<std::uint32_t>(end_col, start_col + 256);
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  for (std::uint32_t c = start_col; c <= end_col; ++c) {
    ws.col_outline_levels[c] = static_cast<std::uint8_t>(std::min<int>(7, ws.col_outline_levels[c] + 1));
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::UngroupColumns(std::uint32_t start_col, std::uint32_t end_col) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || start_col == 0 || end_col == 0) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (start_col > end_col) std::swap(start_col, end_col);
  const auto& ws0 = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  bool any = false;
  for (std::uint32_t c = start_col; c <= end_col; ++c) {
    if (auto it = ws0.col_outline_levels.find(c); it != ws0.col_outline_levels.end() && it->second > 0) {
      any = true;
      break;
    }
  }
  if (!any) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  for (std::uint32_t c = start_col; c <= end_col; ++c) {
    if (auto it = ws.col_outline_levels.find(c); it != ws.col_outline_levels.end() && it->second > 0) {
      --it->second;
      if (it->second == 0) {
        ws.col_outline_levels.erase(it);
        ws.col_collapsed.erase(c);
        std::erase(ws.hidden_cols, c);
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ToggleColGroupCollapsed(std::uint32_t start_col, std::uint32_t end_col) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || start_col == 0 || end_col == 0) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (start_col > end_col) std::swap(start_col, end_col);
  const auto& ws0 = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  bool has_grouped = false;
  bool any_collapsed = false;
  for (std::uint32_t c = start_col; c <= end_col; ++c) {
    if (auto it = ws0.col_outline_levels.find(c); it != ws0.col_outline_levels.end() && it->second > 0) {
      has_grouped = true;
      if (auto cit = ws0.col_collapsed.find(c); cit != ws0.col_collapsed.end() && cit->second) any_collapsed = true;
    }
  }
  if (!has_grouped) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const bool next_collapsed = !any_collapsed;
  for (std::uint32_t c = start_col; c <= end_col; ++c) {
    if (auto it = ws.col_outline_levels.find(c); it != ws.col_outline_levels.end() && it->second > 0) {
      ws.col_collapsed[c] = next_collapsed;
      if (next_collapsed) {
        if (std::find(ws.hidden_cols.begin(), ws.hidden_cols.end(), c) == ws.hidden_cols.end()) {
          ws.hidden_cols.push_back(c);
        }
      } else {
        std::erase(ws.hidden_cols, c);
      }
    }
  }
  std::sort(ws.hidden_cols.begin(), ws.hidden_cols.end());
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ProtectActiveSheet(std::string password, bool allow_sort, bool allow_filter) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& prot = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection;
  prot.enabled = true;
  prot.password_hash = HashSheetPasswordSha256(password);
  prot.allow_sort = allow_sort;
  prot.allow_filter = allow_filter;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::UnprotectActiveSheet(std::string password) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& prot0 = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection;
  if (!prot0.enabled) return false;
  if (!prot0.password_hash.empty() && prot0.password_hash != HashSheetPasswordSha256(password)) {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& prot = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection;
  prot.enabled = false;
  prot.password_hash.clear();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::IsActiveSheetProtected() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  return impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].protection.enabled;
}

bool SpreadsheetController::SetActiveCellLocked(bool locked, bool formula_hidden) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (auto* cell = EnsureSheetCell(ws, r, c)) {
        cell->locked = locked;
        cell->formula_hidden = formula_hidden;
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AddSparkline(SparklineKind kind, std::string data_range, std::string target_cell,
                                         std::string color_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || data_range.empty() || target_cell.empty()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (!CellAddress::ParseRange(data_range) || !CellAddress::Parse(target_cell)) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  std::erase_if(ws.sparklines, [&](const SparklineGroup& sg) { return sg.target_cell == target_cell; });
  SparklineGroup sg;
  sg.kind = kind;
  sg.data_range = std::move(data_range);
  sg.target_cell = std::move(target_cell);
  sg.color_rgb = color_rgb.empty() ? std::string("2563EB") : std::move(color_rgb);
  ws.sparklines.push_back(std::move(sg));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::ClearSparklines() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].sparklines.empty()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].sparklines.clear();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetPrintTitles(std::string repeat_rows, std::string repeat_cols) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  ws.print_title_rows = std::move(repeat_rows);
  ws.print_title_cols = std::move(repeat_cols);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AddFormulaConditionalRule(std::string formula_expr, std::string fill_rgb,
                                                      std::string text_rgb, bool bold) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || formula_expr.empty()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  const auto [r0, r1, c0, c1] = BoundsOf(impl_->active_cell);
  ConditionalRule rule;
  rule.kind = ConditionalRuleKind::Formula;
  rule.start_row = r0;
  rule.start_col = c0;
  rule.end_row = r1;
  rule.end_col = c1;
  rule.fill_rgb = std::move(fill_rgb);
  rule.text_rgb = std::move(text_rgb);
  rule.bold = bold;
  rule.formula_expr = std::move(formula_expr);
  ws.conditional_rules.push_back(std::move(rule));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetDataValidationRule(DataValidationRule rule) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (rule.start_row == 0 || rule.start_col == 0) return false;
  if (rule.end_row < rule.start_row) rule.end_row = rule.start_row;
  if (rule.end_col < rule.start_col) rule.end_col = rule.start_col;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  std::erase_if(ws.validations, [&](const DataValidationRule& existing) {
    return existing.start_row == rule.start_row && existing.start_col == rule.start_col &&
           existing.end_row == rule.end_row && existing.end_col == rule.end_col;
  });
  ws.validations.push_back(std::move(rule));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace {

std::optional<double> TryParseNumberStrict(std::string_view sv) {
  while (!sv.empty() && std::isspace(static_cast<unsigned char>(sv.front()))) sv.remove_prefix(1);
  while (!sv.empty() && std::isspace(static_cast<unsigned char>(sv.back()))) sv.remove_suffix(1);
  if (sv.empty()) return std::nullopt;
  try {
    std::size_t idx = 0;
    const std::string s(sv);
    const double v = std::stod(s, &idx);
    if (idx != s.size() || !std::isfinite(v)) return std::nullopt;
    return v;
  } catch (...) {
    return std::nullopt;
  }
}

std::optional<double> TryParseDateOrdinal(std::string_view sv) {
  // Accept YYYY-MM-DD (or Excel numeric serial)
  if (auto num = TryParseNumberStrict(sv)) return num;
  if (sv.size() == 10 && sv[4] == '-' && sv[7] == '-') {
    try {
      const int y = std::stoi(std::string(sv.substr(0, 4)));
      const int m = std::stoi(std::string(sv.substr(5, 2)));
      const int d = std::stoi(std::string(sv.substr(8, 2)));
      if (m < 1 || m > 12 || d < 1 || d > 31) return std::nullopt;
      return static_cast<double>(y * 10000 + m * 100 + d);
    } catch (...) {
      return std::nullopt;
    }
  }
  return std::nullopt;
}

bool CompareWithOperator(ValidationOperator op, double v, double a, std::optional<double> b) {
  switch (op) {
    case ValidationOperator::Between: return b.has_value() && v >= std::min(a, *b) && v <= std::max(a, *b);
    case ValidationOperator::NotBetween: return b.has_value() && (v < std::min(a, *b) || v > std::max(a, *b));
    case ValidationOperator::Equal: return std::fabs(v - a) <= 1e-9;
    case ValidationOperator::NotEqual: return std::fabs(v - a) > 1e-9;
    case ValidationOperator::GreaterThan: return v > a;
    case ValidationOperator::LessThan: return v < a;
    case ValidationOperator::GreaterOrEqual: return v >= a;
    case ValidationOperator::LessOrEqual: return v <= a;
  }
  return true;
}

} // namespace

bool SpreadsheetController::ValidateCellValue(std::uint32_t row, std::uint32_t col,
                                              std::string_view candidate_value) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return true;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return true;
  const auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  if (candidate_value.empty() || candidate_value.front() == '=') return true; // allowBlank & formula default
  for (const auto& dv : ws.validations) {
    if (row < dv.start_row || row > dv.end_row || col < dv.start_col || col > dv.end_col) continue;
    switch (dv.kind) {
      case ValidationKind::List: {
        if (!dv.allowed_values.empty()) {
          const bool ok = std::find(dv.allowed_values.begin(), dv.allowed_values.end(), candidate_value) !=
                          dv.allowed_values.end();
          if (!ok) return false;
        }
        break;
      }
      case ValidationKind::WholeNumber: {
        auto v = TryParseNumberStrict(candidate_value);
        if (!v || std::fabs(*v - std::round(*v)) > 1e-9) return false;
        auto a = TryParseNumberStrict(dv.formula1);
        auto b = TryParseNumberStrict(dv.formula2);
        if (a && !CompareWithOperator(dv.op, *v, *a, b)) return false;
        break;
      }
      case ValidationKind::Decimal: {
        auto v = TryParseNumberStrict(candidate_value);
        if (!v) return false;
        auto a = TryParseNumberStrict(dv.formula1);
        auto b = TryParseNumberStrict(dv.formula2);
        if (a && !CompareWithOperator(dv.op, *v, *a, b)) return false;
        break;
      }
      case ValidationKind::Date: {
        auto v = TryParseDateOrdinal(candidate_value);
        if (!v) return false;
        auto a = TryParseDateOrdinal(dv.formula1);
        auto b = TryParseDateOrdinal(dv.formula2);
        if (a && !CompareWithOperator(dv.op, *v, *a, b)) return false;
        break;
      }
      case ValidationKind::TextLength: {
        // Count UTF-8 codepoints
        std::size_t len = 0;
        for (unsigned char ch : candidate_value) {
          if ((ch & 0xC0) != 0x80) ++len;
        }
        auto a = TryParseNumberStrict(dv.formula1);
        auto b = TryParseNumberStrict(dv.formula2);
        if (a && !CompareWithOperator(dv.op, static_cast<double>(len), *a, b)) return false;
        break;
      }
      case ValidationKind::CustomFormula: {
        // Evaluate custom formula on a temporary scratch clone with candidate_value in (row, col)
        if (!dv.formula1.empty()) {
          OfficeDocument scratch = *impl_->doc;
          scratch.SetCellInput(impl_->active_sheet, row, col, candidate_value);
          const std::string expr = (!dv.formula1.empty() && dv.formula1.front() == '=')
                                       ? dv.formula1
                                       : ("=" + dv.formula1);
          const std::uint32_t probe_r = ws.max_row + 5;
          const std::uint32_t probe_c = ws.max_col + 5;
          scratch.SetCellInput(impl_->active_sheet, probe_r, probe_c, expr);
          const OfficeCell* res = scratch.AsWorkbook()->sheets[impl_->active_sheet].CellAt(probe_r, probe_c);
          if (!res) return false;
          if (res->bool_value.has_value()) {
            if (!*res->bool_value) return false;
          } else if (res->numeric_value.has_value()) {
            if (std::fabs(*res->numeric_value) <= 1e-9) return false;
          } else {
            const std::string_view dt = res->DisplayText();
            if (dt == "FALSE" || dt == "0" || res->type == CellValueType::Error) return false;
          }
        }
        break;
      }
    }
  }
  return true;
}

std::vector<CellPosition> SpreadsheetController::TraceFormulaPrecedents(std::uint32_t row, std::uint32_t col) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return {};
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return {};
  return impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].FormulaPrecedents(row, col);
}

std::vector<CellPosition> SpreadsheetController::TraceFormulaDependents(std::uint32_t row, std::uint32_t col) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return {};
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return {};
  return impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].FormulaDependents(row, col);
}

void SpreadsheetController::SetFormulaTraceCell(std::uint32_t row, std::uint32_t col) const {
  if (row == 0 || col == 0) {
    ClearFormulaTrace();
    return;
  }
  impl_->formula_trace_cell = CellPosition{row, col};
  impl_->NotifyUiChanged();
}

void SpreadsheetController::ClearFormulaTrace() const {
  if (!impl_->formula_trace_cell.has_value()) return;
  impl_->formula_trace_cell.reset();
  impl_->NotifyUiChanged();
}

std::optional<CellPosition> SpreadsheetController::FormulaTraceCell() const {
  (void)impl_->ObserveUi();
  return impl_->formula_trace_cell;
}

bool SpreadsheetController::PageBreakPreviewMode() const {
  (void)impl_->ObserveUi();
  return impl_->page_break_preview;
}

void SpreadsheetController::SetPageBreakPreviewMode(bool enabled) const {
  if (impl_->page_break_preview == enabled) return;
  impl_->page_break_preview = enabled;
  impl_->NotifyUiChanged();
}

namespace {

struct PivotAccum {
  double sum = 0.0;
  std::size_t count = 0;
  std::size_t num_count = 0;
  double min_v = std::numeric_limits<double>::infinity();
  double max_v = -std::numeric_limits<double>::infinity();

  void Add(const OfficeCell* cell) {
    if (!cell) return;
    if (cell->DisplayText().empty() && !cell->numeric_value.has_value()) return;
    ++count;
    if (cell->numeric_value.has_value()) {
      const double v = *cell->numeric_value;
      sum += v;
      ++num_count;
      min_v = std::min(min_v, v);
      max_v = std::max(max_v, v);
    } else if (auto parsed = TryParseNumberStrict(cell->DisplayText())) {
      sum += *parsed;
      ++num_count;
      min_v = std::min(min_v, *parsed);
      max_v = std::max(max_v, *parsed);
    }
  }

  double Result(PivotAggregation agg) const {
    switch (agg) {
      case PivotAggregation::Sum: return sum;
      case PivotAggregation::Count: return static_cast<double>(count);
      case PivotAggregation::Average: return num_count > 0 ? (sum / static_cast<double>(num_count)) : 0.0;
      case PivotAggregation::Min: return num_count > 0 ? min_v : 0.0;
      case PivotAggregation::Max: return num_count > 0 ? max_v : 0.0;
    }
    return sum;
  }
};

const char* PivotAggLabel(PivotAggregation agg) {
  switch (agg) {
    case PivotAggregation::Sum: return "Sum of ";
    case PivotAggregation::Count: return "Count of ";
    case PivotAggregation::Average: return "Average of ";
    case PivotAggregation::Min: return "Min of ";
    case PivotAggregation::Max: return "Max of ";
  }
  return "Sum of ";
}

void ClearPivotRegion(Worksheet& dst, const PivotTable& pt) {
  if (pt.last_row_count == 0 || pt.last_col_count == 0) return;
  for (std::uint32_t r = 0; r < pt.last_row_count; ++r) {
    for (std::uint32_t c = 0; c < pt.last_col_count; ++c) {
      dst.SetCellInput(pt.target_row + r, pt.target_col + c, "");
    }
  }
}

bool MaterializePivotTable(Workbook& wb, std::size_t dst_sheet_idx, PivotTable& pt) {
  if (dst_sheet_idx >= wb.sheets.size() || pt.source_sheet_index >= wb.sheets.size()) return false;
  auto rng = CellAddress::ParseRange(pt.source_range);
  if (!rng) return false;
  const std::uint32_t sr0 = std::min(rng->start.row, rng->end.row);
  const std::uint32_t sr1 = std::max(rng->start.row, rng->end.row);
  const std::uint32_t sc0 = std::min(rng->start.col, rng->end.col);
  const std::uint32_t sc1 = std::max(rng->start.col, rng->end.col);
  if (sr1 <= sr0) return false;

  // Snapshot source sheet pointers safely (in case dst_sheet_idx == source_sheet_index)
  const Worksheet src_snapshot = wb.sheets[pt.source_sheet_index];
  std::unordered_map<std::string, std::uint32_t> header_col;
  for (std::uint32_t c = sc0; c <= sc1; ++c) {
    if (const OfficeCell* hc = src_snapshot.CellAt(sr0, c); hc && !hc->DisplayText().empty()) {
      header_col[std::string(hc->DisplayText())] = c;
    }
  }
  if (header_col.empty()) return false;

  std::vector<std::uint32_t> row_cols;
  for (const auto& rf : pt.row_fields) {
    if (auto it = header_col.find(rf); it != header_col.end()) row_cols.push_back(it->second);
  }
  std::vector<std::uint32_t> col_cols;
  for (const auto& cf : pt.col_fields) {
    if (auto it = header_col.find(cf); it != header_col.end()) col_cols.push_back(it->second);
  }
  struct ResolvedValField {
    std::uint32_t col = 0;
    PivotAggregation agg = PivotAggregation::Sum;
    std::string label;
  };
  std::vector<ResolvedValField> val_fields;
  for (const auto& vf : pt.value_fields) {
    if (auto it = header_col.find(vf.field_name); it != header_col.end()) {
      std::string lbl = vf.display_name.empty() ? (std::string(PivotAggLabel(vf.aggregation)) + vf.field_name)
                                                : vf.display_name;
      val_fields.push_back(ResolvedValField{it->second, vf.aggregation, std::move(lbl)});
    }
  }
  if (val_fields.empty()) return false;

  std::vector<std::string> row_keys;
  std::unordered_set<std::string> row_key_set;
  std::vector<std::string> col_keys;
  std::unordered_set<std::string> col_key_set;
  // (row_key, col_key, val_field_idx) -> PivotAccum
  std::map<std::tuple<std::string, std::string, std::size_t>, PivotAccum> buckets;
  std::map<std::pair<std::string, std::size_t>, PivotAccum> row_totals;
  std::map<std::pair<std::string, std::size_t>, PivotAccum> col_totals;
  std::vector<PivotAccum> grand_totals(val_fields.size());

  auto make_key = [&](std::uint32_t r, const std::vector<std::uint32_t>& cols) -> std::string {
    if (cols.empty()) return "All";
    std::string k;
    for (std::size_t i = 0; i < cols.size(); ++i) {
      if (i > 0) k += " / ";
      const OfficeCell* cc = src_snapshot.CellAt(r, cols[i]);
      k += (cc && !cc->DisplayText().empty()) ? std::string(cc->DisplayText()) : "(blank)";
    }
    return k;
  };

  for (std::uint32_t r = sr0 + 1; r <= sr1; ++r) {
    // Apply slicer filters
    bool excluded = false;
    for (const auto& [fname, allowed] : pt.filter_selections) {
      if (allowed.empty()) continue;
      auto hit = header_col.find(fname);
      if (hit == header_col.end()) continue;
      const OfficeCell* fc = src_snapshot.CellAt(r, hit->second);
      const std::string fval = fc ? std::string(fc->DisplayText()) : std::string{};
      if (std::find(allowed.begin(), allowed.end(), fval) == allowed.end()) {
        excluded = true;
        break;
      }
    }
    if (excluded) continue;

    const std::string rk = make_key(r, row_cols);
    const std::string ck = make_key(r, col_cols);
    if (row_key_set.insert(rk).second) row_keys.push_back(rk);
    if (col_key_set.insert(ck).second) col_keys.push_back(ck);

    for (std::size_t vi = 0; vi < val_fields.size(); ++vi) {
      const OfficeCell* vc = src_snapshot.CellAt(r, val_fields[vi].col);
      buckets[{rk, ck, vi}].Add(vc);
      row_totals[{rk, vi}].Add(vc);
      col_totals[{ck, vi}].Add(vc);
      grand_totals[vi].Add(vc);
    }
  }
  std::sort(row_keys.begin(), row_keys.end());
  std::sort(col_keys.begin(), col_keys.end());
  if (col_keys.empty()) col_keys.push_back("All");

  Worksheet& dst = wb.sheets[dst_sheet_idx];
  ClearPivotRegion(dst, pt);

  const std::uint32_t tr = std::max<std::uint32_t>(1, pt.target_row);
  const std::uint32_t tc = std::max<std::uint32_t>(1, pt.target_col);

  auto set_styled = [&](std::uint32_t r, std::uint32_t c, const std::string& text,
                        bool bold, const std::string& fill_rgb, bool is_num = false, double num_val = 0.0) {
    if (is_num) {
      char buf[64];
      std::snprintf(buf, sizeof(buf), "%.12g", num_val);
      dst.SetCellInput(r, c, buf);
    } else {
      dst.SetCellInput(r, c, text.empty() ? " " : text);
    }
    if (OfficeCell* cell = dst.MutableCellAt(r, c)) {
      if (!is_num && text.empty()) {
        cell->raw_value.clear();
        cell->formatted_value.clear();
      }
      cell->bold = bold;
      cell->fill_rgb = fill_rgb;
      cell->border_bottom = true;
      cell->border_bottom_style = CellBorderStyle::Thin;
      cell->border_rgb = "CBD5E1";
    }
  };

  // Header row
  std::string row_hdr = pt.row_fields.empty() ? "Row Labels" : pt.row_fields.front();
  for (std::size_t i = 1; i < pt.row_fields.size(); ++i) row_hdr += " / " + pt.row_fields[i];
  set_styled(tr, tc, row_hdr, true, "E8EEF7");

  std::uint32_t cur_c = tc + 1;
  const bool has_col_pivot = !col_cols.empty();
  for (const auto& ck : col_keys) {
    for (std::size_t vi = 0; vi < val_fields.size(); ++vi) {
      const std::string hdr = has_col_pivot ? (ck + " - " + val_fields[vi].label) : val_fields[vi].label;
      set_styled(tr, cur_c++, hdr, true, "E8EEF7");
    }
  }
  if (pt.show_grand_totals && has_col_pivot) {
    for (std::size_t vi = 0; vi < val_fields.size(); ++vi) {
      set_styled(tr, cur_c++, "Grand Total - " + val_fields[vi].label, true, "DCE6F4");
    }
  }
  const std::uint32_t total_cols = cur_c - tc;

  // Body rows
  std::uint32_t cur_r = tr + 1;
  for (std::size_t ri = 0; ri < row_keys.size(); ++ri) {
    const std::string& rk = row_keys[ri];
    const std::string row_bg = (ri % 2 == 1) ? "F8FAFC" : "";
    set_styled(cur_r, tc, rk, false, row_bg);
    std::uint32_t cc = tc + 1;
    for (const auto& ck : col_keys) {
      for (std::size_t vi = 0; vi < val_fields.size(); ++vi) {
        const auto it = buckets.find({rk, ck, vi});
        const double val = (it != buckets.end()) ? it->second.Result(val_fields[vi].agg) : 0.0;
        set_styled(cur_r, cc++, {}, false, row_bg, true, val);
      }
    }
    if (pt.show_grand_totals && has_col_pivot) {
      for (std::size_t vi = 0; vi < val_fields.size(); ++vi) {
        const auto it = row_totals.find({rk, vi});
        const double val = (it != row_totals.end()) ? it->second.Result(val_fields[vi].agg) : 0.0;
        set_styled(cur_r, cc++, {}, true, "F1F5F9", true, val);
      }
    }
    ++cur_r;
  }

  // Bottom Grand Total row
  if (pt.show_grand_totals) {
    set_styled(cur_r, tc, "Grand Total", true, "E8EEF7");
    std::uint32_t cc = tc + 1;
    for (const auto& ck : col_keys) {
      for (std::size_t vi = 0; vi < val_fields.size(); ++vi) {
        const auto it = col_totals.find({ck, vi});
        const double val = (it != col_totals.end()) ? it->second.Result(val_fields[vi].agg) : 0.0;
        set_styled(cur_r, cc++, {}, true, "E8EEF7", true, val);
      }
    }
    if (has_col_pivot) {
      for (std::size_t vi = 0; vi < val_fields.size(); ++vi) {
        set_styled(cur_r, cc++, {}, true, "DCE6F4", true, grand_totals[vi].Result(val_fields[vi].agg));
      }
    }
    ++cur_r;
  }

  pt.last_row_count = cur_r - tr;
  pt.last_col_count = total_cols;
  wb.RecalculateFormulas();
  return true;
}

} // namespace

std::optional<std::size_t> SpreadsheetController::CreatePivotTable(PivotTable spec, bool on_new_sheet) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return std::nullopt;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return std::nullopt;
  if (spec.source_range.empty() || spec.value_fields.empty()) return std::nullopt;
  if (!ControllerAccess::CommitCellEdit(OfficeController(impl_))) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& wb = *impl_->doc->AsWorkbook();
  std::size_t dst_idx = impl_->active_sheet;
  if (on_new_sheet) {
    Worksheet ns;
    ns.name = "PivotTable " + std::to_string(wb.sheets.size() + 1);
    ns.sheet_id = std::to_string(wb.sheets.size() + 1);
    wb.sheets.push_back(std::move(ns));
    dst_idx = wb.sheets.size() - 1;
  }
  if (spec.name.empty()) {
    spec.name = "PivotTable" + std::to_string(wb.sheets[dst_idx].pivot_tables.size() + 1);
  }
  if (!MaterializePivotTable(wb, dst_idx, spec)) {
    impl_->RollbackUndoDetach();
    return std::nullopt;
  }
  if (on_new_sheet) {
    impl_->active_sheet = dst_idx;
  }
  wb.sheets[dst_idx].pivot_tables.push_back(std::move(spec));
  const std::size_t pidx = wb.sheets[dst_idx].pivot_tables.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  if (on_new_sheet) impl_->NotifyUiChanged();
  return pidx;
}

bool SpreadsheetController::UpdatePivotTable(std::size_t pivot_index, PivotTable spec) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  auto& pts0 = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].pivot_tables;
  if (pivot_index >= pts0.size()) return false;
  impl_->PushUndoAndDetach();
  auto& wb = *impl_->doc->AsWorkbook();
  auto& existing = wb.sheets[impl_->active_sheet].pivot_tables[pivot_index];
  spec.last_row_count = existing.last_row_count;
  spec.last_col_count = existing.last_col_count;
  if (!MaterializePivotTable(wb, impl_->active_sheet, spec)) {
    impl_->RollbackUndoDetach();
    return false;
  }
  existing = std::move(spec);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::SetPivotSlicerFilter(std::size_t pivot_index, std::string field_name,
                                                 std::vector<std::string> allowed_values) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || field_name.empty()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (pivot_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].pivot_tables.size()) return false;
  impl_->PushUndoAndDetach();
  auto& wb = *impl_->doc->AsWorkbook();
  auto& pt = wb.sheets[impl_->active_sheet].pivot_tables[pivot_index];
  if (allowed_values.empty()) pt.filter_selections.erase(field_name);
  else pt.filter_selections[std::move(field_name)] = std::move(allowed_values);
  MaterializePivotTable(wb, impl_->active_sheet, pt);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::size_t SpreadsheetController::RefreshAllPivotTables() const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return 0;
  std::size_t total_pts = 0;
  for (const auto& ws : impl_->doc->AsWorkbook()->sheets) total_pts += ws.pivot_tables.size();
  if (total_pts == 0) return 0;
  impl_->PushUndoAndDetach();
  auto& wb = *impl_->doc->AsWorkbook();
  std::size_t refreshed = 0;
  for (std::size_t si = 0; si < wb.sheets.size(); ++si) {
    for (auto& pt : wb.sheets[si].pivot_tables) {
      if (MaterializePivotTable(wb, si, pt)) ++refreshed;
    }
  }
  if (refreshed > 0) {
    impl_->dirty = true;
    impl_->NotifyDocChanged();
  } else {
    impl_->RollbackUndoDetach();
  }
  return refreshed;
}

bool SpreadsheetController::DeletePivotTable(std::size_t pivot_index) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (pivot_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].pivot_tables.size()) return false;
  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  ClearPivotRegion(ws, ws.pivot_tables[pivot_index]);
  ws.pivot_tables.erase(ws.pivot_tables.begin() + static_cast<std::ptrdiff_t>(pivot_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> SpreadsheetController::CreatePivotTableFromSelection(bool on_new_sheet) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return std::nullopt;
  const auto& wb = *impl_->doc->AsWorkbook();
  if (impl_->active_sheet >= wb.sheets.size()) return std::nullopt;
  const auto& ws = wb.sheets[impl_->active_sheet];

  const auto [sel_r0, sel_r1, sel_c0, sel_c1] = BoundsOf(impl_->active_cell);
  std::uint32_t r0 = sel_r0;
  std::uint32_t r1 = sel_r1;
  std::uint32_t c0 = sel_c0;
  std::uint32_t c1 = sel_c1;
  const bool multi = (r1 > r0 && c1 >= c0);
  if (!multi) {
    // Auto-detect populated table range on the active sheet
    r0 = 1;
    c0 = 1;
    r1 = 1;
    c1 = 1;
    bool any = false;
    for (const auto& row : ws.rows) {
      for (const auto& cell : row.cells) {
        if (cell.DisplayText().empty() && !cell.numeric_value.has_value()) continue;
        if (!any) {
          r0 = r1 = row.row_index;
          c0 = c1 = cell.col;
          any = true;
        } else {
          r0 = std::min(r0, row.row_index);
          r1 = std::max(r1, row.row_index);
          c0 = std::min(c0, cell.col);
          c1 = std::max(c1, cell.col);
        }
      }
    }
    if (!any || r1 <= r0) return std::nullopt;
  }

  std::vector<std::string> headers;
  std::vector<bool> col_is_numeric;
  for (std::uint32_t c = c0; c <= c1; ++c) {
    const OfficeCell* hc = ws.CellAt(r0, c);
    if (!hc || hc->DisplayText().empty()) continue;
    headers.push_back(std::string(hc->DisplayText()));
    bool has_num = false;
    for (std::uint32_t r = r0 + 1; r <= r1; ++r) {
      if (const OfficeCell* dc = ws.CellAt(r, c);
          dc && (dc->numeric_value.has_value() || TryParseNumberStrict(dc->DisplayText()).has_value())) {
        has_num = true;
        break;
      }
    }
    col_is_numeric.push_back(has_num);
  }
  if (headers.empty()) return std::nullopt;

  PivotTable spec;
  spec.source_sheet_index = impl_->active_sheet;
  spec.source_range = CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1);
  spec.target_row = on_new_sheet ? 1 : 1;
  spec.target_col = on_new_sheet ? 1 : (c1 + 2);
  spec.show_grand_totals = true;

  std::optional<std::size_t> first_text;
  std::optional<std::size_t> first_num;
  for (std::size_t i = 0; i < headers.size(); ++i) {
    if (!col_is_numeric[i] && !first_text) first_text = i;
    if (col_is_numeric[i] && !first_num) first_num = i;
  }
  const std::size_t row_i = first_text.value_or(0);
  spec.row_fields.push_back(headers[row_i]);
  if (first_num.has_value()) {
    spec.value_fields.push_back(PivotValueField{
        .field_name = headers[*first_num],
        .aggregation = PivotAggregation::Sum,
    });
  } else {
    const std::size_t val_i = (headers.size() > 1 && row_i == 0) ? 1 : 0;
    spec.value_fields.push_back(PivotValueField{
        .field_name = headers[val_i],
        .aggregation = PivotAggregation::Count,
    });
  }
  return CreatePivotTable(std::move(spec), on_new_sheet);
}

std::vector<std::string> SpreadsheetController::PivotTableAvailableFields(std::size_t pivot_index) const {
  std::vector<std::string> out;
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return out;
  const auto& wb = *impl_->doc->AsWorkbook();
  if (impl_->active_sheet >= wb.sheets.size()) return out;
  const auto& pts = wb.sheets[impl_->active_sheet].pivot_tables;
  if (pivot_index >= pts.size()) return out;
  const auto& pt = pts[pivot_index];
  if (pt.source_sheet_index >= wb.sheets.size()) return out;
  const auto rng = CellAddress::ParseRange(pt.source_range);
  if (!rng) return out;
  const std::uint32_t sr0 = std::min(rng->start.row, rng->end.row);
  const std::uint32_t sc0 = std::min(rng->start.col, rng->end.col);
  const std::uint32_t sc1 = std::max(rng->start.col, rng->end.col);
  const auto& src = wb.sheets[pt.source_sheet_index];
  for (std::uint32_t c = sc0; c <= sc1; ++c) {
    if (const OfficeCell* hc = src.CellAt(sr0, c); hc && !hc->DisplayText().empty()) {
      out.push_back(std::string(hc->DisplayText()));
    }
  }
  return out;
}

std::vector<std::string> SpreadsheetController::PivotTableFieldValues(std::size_t pivot_index,
                                                                      std::string_view field_name) const {
  std::vector<std::string> out;
  if (!impl_->doc || !impl_->doc->AsWorkbook() || field_name.empty()) return out;
  const auto& wb = *impl_->doc->AsWorkbook();
  if (impl_->active_sheet >= wb.sheets.size()) return out;
  const auto& pts = wb.sheets[impl_->active_sheet].pivot_tables;
  if (pivot_index >= pts.size()) return out;
  const auto& pt = pts[pivot_index];
  if (pt.source_sheet_index >= wb.sheets.size()) return out;
  const auto rng = CellAddress::ParseRange(pt.source_range);
  if (!rng) return out;
  const std::uint32_t sr0 = std::min(rng->start.row, rng->end.row);
  const std::uint32_t sr1 = std::max(rng->start.row, rng->end.row);
  const std::uint32_t sc0 = std::min(rng->start.col, rng->end.col);
  const std::uint32_t sc1 = std::max(rng->start.col, rng->end.col);
  const auto& src = wb.sheets[pt.source_sheet_index];
  std::optional<std::uint32_t> target_col;
  for (std::uint32_t c = sc0; c <= sc1; ++c) {
    if (const OfficeCell* hc = src.CellAt(sr0, c); hc && hc->DisplayText() == field_name) {
      target_col = c;
      break;
    }
  }
  if (!target_col) return out;
  std::unordered_set<std::string> seen;
  for (std::uint32_t r = sr0 + 1; r <= sr1; ++r) {
    const OfficeCell* cc = src.CellAt(r, *target_col);
    const std::string val = cc ? std::string(cc->DisplayText()) : std::string{};
    if (!val.empty() && seen.insert(val).second) out.push_back(val);
  }
  std::sort(out.begin(), out.end());
  return out;
}

bool SpreadsheetController::TogglePivotField(std::size_t pivot_index, std::string field_name,
                                             PivotFieldArea area) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook() || field_name.empty()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& pts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].pivot_tables;
  if (pivot_index >= pts.size()) return false;
  PivotTable next = pts[pivot_index];

  auto remove_from = [](std::vector<std::string>& vec, const std::string& name) -> bool {
    const auto it = std::find(vec.begin(), vec.end(), name);
    if (it == vec.end()) return false;
    vec.erase(it);
    return true;
  };

  if (area == PivotFieldArea::Rows) {
    if (!remove_from(next.row_fields, field_name)) {
      remove_from(next.col_fields, field_name);
      next.row_fields.push_back(field_name);
    }
  } else if (area == PivotFieldArea::Columns) {
    if (!remove_from(next.col_fields, field_name)) {
      remove_from(next.row_fields, field_name);
      next.col_fields.push_back(field_name);
    }
  } else {
    const auto it = std::find_if(next.value_fields.begin(), next.value_fields.end(),
                                 [&](const PivotValueField& vf) { return vf.field_name == field_name; });
    if (it != next.value_fields.end()) {
      if (next.value_fields.size() <= 1) return false;
      next.value_fields.erase(it);
    } else {
      next.value_fields.push_back(PivotValueField{
          .field_name = std::move(field_name),
          .aggregation = PivotAggregation::Sum,
      });
    }
  }
  return UpdatePivotTable(pivot_index, std::move(next));
}

bool SpreadsheetController::SetPivotValueAggregation(std::size_t pivot_index, std::size_t value_field_index,
                                                     PivotAggregation aggregation) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& pts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].pivot_tables;
  if (pivot_index >= pts.size() || value_field_index >= pts[pivot_index].value_fields.size()) return false;
  PivotTable next = pts[pivot_index];
  next.value_fields[value_field_index].aggregation = aggregation;
  next.value_fields[value_field_index].display_name.clear();
  return UpdatePivotTable(pivot_index, std::move(next));
}

bool SpreadsheetController::CyclePivotValueAggregation(std::size_t pivot_index,
                                                       std::size_t value_field_index) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& pts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].pivot_tables;
  if (pivot_index >= pts.size() || value_field_index >= pts[pivot_index].value_fields.size()) return false;
  PivotAggregation next_agg = PivotAggregation::Sum;
  switch (pts[pivot_index].value_fields[value_field_index].aggregation) {
    case PivotAggregation::Sum: next_agg = PivotAggregation::Count; break;
    case PivotAggregation::Count: next_agg = PivotAggregation::Average; break;
    case PivotAggregation::Average: next_agg = PivotAggregation::Min; break;
    case PivotAggregation::Min: next_agg = PivotAggregation::Max; break;
    case PivotAggregation::Max: next_agg = PivotAggregation::Sum; break;
  }
  return SetPivotValueAggregation(pivot_index, value_field_index, next_agg);
}

bool SpreadsheetController::SetPivotShowGrandTotals(std::size_t pivot_index, bool show_grand_totals) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& pts = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].pivot_tables;
  if (pivot_index >= pts.size()) return false;
  PivotTable next = pts[pivot_index];
  next.show_grand_totals = show_grand_totals;
  return UpdatePivotTable(pivot_index, std::move(next));
}

std::optional<std::size_t> SpreadsheetController::CreateTableFromSelection(std::string name,
                                                                           std::string style_name) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return std::nullopt;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return std::nullopt;
  const std::uint32_t r0 = std::min(impl_->active_cell.anchor_row, impl_->active_cell.end_row);
  const std::uint32_t r1 = std::max(impl_->active_cell.anchor_row, impl_->active_cell.end_row);
  const std::uint32_t c0 = std::min(impl_->active_cell.anchor_col, impl_->active_cell.end_col);
  const std::uint32_t c1 = std::max(impl_->active_cell.anchor_col, impl_->active_cell.end_col);
  if (r0 == 0 || c0 == 0 || r1 <= r0) return std::nullopt;

  impl_->PushUndoAndDetach();
  auto& wb = *impl_->doc->AsWorkbook();
  auto& ws = wb.sheets[impl_->active_sheet];

  if (name.empty()) {
    std::size_t num = 1;
    auto exists = [&](const std::string& cand) {
      for (const auto& s : wb.sheets) {
        for (const auto& t : s.tables) {
          if (t.name == cand) return true;
        }
      }
      return false;
    };
    while (exists("Table" + std::to_string(num))) ++num;
    name = "Table" + std::to_string(num);
  }

  SheetTable tbl;
  tbl.name = name;
  tbl.display_name = name;
  tbl.range = CellRange{.start = {r0, c0}, .end = {r1, c1}};
  tbl.style_name = style_name.empty() ? "TableStyleMedium2" : std::move(style_name);
  tbl.header = true;
  tbl.totals = false;
  tbl.banded_rows = true;
  tbl.accent_rgb = (tbl.style_name.find("Green") != std::string::npos || tbl.style_name == "TableStyleMedium7")
                       ? "217346"
                       : "2B579A";
  for (std::uint32_t c = c0; c <= c1; ++c) {
    const OfficeCell* hc = ws.CellAt(r0, c);
    std::string col_name = (hc && !hc->DisplayText().empty())
                               ? std::string(hc->DisplayText())
                               : ("Column" + std::to_string(c - c0 + 1));
    tbl.columns.push_back(std::move(col_name));
  }
  ws.tables.push_back(std::move(tbl));
  if (ws.auto_filter_ref.empty()) {
    ws.auto_filter_ref = CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1);
  }
  const std::size_t idx = ws.tables.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return idx;
}

bool SpreadsheetController::ToggleTableTotalsRow(std::size_t table_index, bool enabled) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  const auto& tables_ro = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].tables;
  if (table_index >= tables_ro.size() || tables_ro[table_index].totals == enabled) return false;

  impl_->PushUndoAndDetach();
  auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
  auto& tbl = ws.tables[table_index];
  const std::uint32_t c0 = std::min(tbl.range.start.col, tbl.range.end.col);
  const std::uint32_t c1 = std::max(tbl.range.start.col, tbl.range.end.col);
  const std::uint32_t r0 = std::min(tbl.range.start.row, tbl.range.end.row);
  if (enabled) {
    const std::uint32_t data_r0 = tbl.header ? (r0 + 1) : r0;
    const std::uint32_t data_r1 = tbl.range.end.row;
    const std::uint32_t tot_r = data_r1 + 1;
    tbl.range.end.row = tot_r;
    tbl.totals = true;
    impl_->doc->SetCellInput(impl_->active_sheet, tot_r, c0, "Total");
    for (std::uint32_t c = c0 + 1; c <= c1; ++c) {
      bool any_num = false;
      for (std::uint32_t r = data_r0; r <= data_r1; ++r) {
        if (const OfficeCell* cell = ws.CellAt(r, c); cell && cell->numeric_value.has_value()) {
          any_num = true;
          break;
        }
      }
      if (any_num && data_r0 <= data_r1) {
        const std::string f = "=SUBTOTAL(109," + CellAddress::Format(data_r0, c) + ":" +
                              CellAddress::Format(data_r1, c) + ")";
        impl_->doc->SetCellInput(impl_->active_sheet, tot_r, c, f);
      }
    }
  } else {
    const std::uint32_t tot_r = tbl.range.end.row;
    for (std::uint32_t c = c0; c <= c1; ++c) {
      impl_->doc->SetCellInput(impl_->active_sheet, tot_r, c, {});
    }
    if (tbl.range.end.row > r0) --tbl.range.end.row;
    tbl.totals = false;
  }
  impl_->doc->AsWorkbook()->RecalculateFormulas();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::RemoveTable(std::size_t table_index) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (table_index >= impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].tables.size()) return false;
  impl_->PushUndoAndDetach();
  auto& tables = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].tables;
  tables.erase(tables.begin() + static_cast<std::ptrdiff_t>(table_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool SpreadsheetController::AddConditionalRule(ConditionalRule rule) const {
  if (!impl_->doc || !impl_->doc->AsWorkbook()) return false;
  if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
  if (rule.start_row == 0 || rule.start_col == 0 || rule.end_row == 0 || rule.end_col == 0) return false;
  if (rule.start_row > rule.end_row) std::swap(rule.start_row, rule.end_row);
  if (rule.start_col > rule.end_col) std::swap(rule.start_col, rule.end_col);
  impl_->PushUndoAndDetach();
  impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].conditional_rules.push_back(std::move(rule));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

} // namespace huxerui::office
