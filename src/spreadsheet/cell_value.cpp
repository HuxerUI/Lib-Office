#include "spreadsheet/cell_value.h"

#include "spreadsheet/number_format.h"
#include "core/text_util.h"

#include <algorithm>
#include <cmath>
#include <cstdlib>

namespace huxerui::office::internal {

OfficeCell* EnsureSheetCell(Worksheet& sheet, std::uint32_t row, std::uint32_t col) {
  if (row == 0 || col == 0) return nullptr;
  auto& rows = sheet.rows;
  auto row_it = std::lower_bound(rows.begin(), rows.end(), row,
                                 [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (row_it == rows.end() || row_it->row_index != row) {
    row_it = rows.insert(row_it, SheetRow{.row_index = row});
  }
  auto& cells = row_it->cells;
  auto cell_it = std::lower_bound(cells.begin(), cells.end(), col,
                                  [](const OfficeCell& c, std::uint32_t ci) { return c.col < ci; });
  if (cell_it == cells.end() || cell_it->col != col) {
    cell_it = cells.insert(cell_it, OfficeCell{.row = row, .col = col, .ref = CellAddress::Format(row, col)});
  }
  sheet.max_row = std::max(sheet.max_row, row);
  sheet.max_col = std::max(sheet.max_col, col);
  return &*cell_it;
}

void ClearCellValue(OfficeCell& cell) {
  cell.type = CellValueType::Empty;
  cell.raw_value.clear();
  cell.formatted_value.clear();
  cell.formula.clear();
  cell.numeric_value.reset();
  cell.bool_value.reset();
  cell.has_cached_value = false;
  cell.is_spilled = false;
  cell.rich_runs.clear();
}

void SetCellString(OfficeCell& cell, std::string text, std::vector<OfficeRun> runs) {
  ClearCellValue(cell);
  if (text.empty()) return;
  cell.type = CellValueType::String;
  cell.raw_value = std::move(text);
  cell.formatted_value = cell.raw_value;
  cell.rich_runs = std::move(runs);
}

bool HasCellRichText(const OfficeCell& cell) {
  if (cell.rich_runs.empty() || cell.type != CellValueType::String || !cell.formula.empty() ||
      cell.raw_value.empty() || cell.DisplayText() != cell.raw_value) return false;
  std::string_view remaining = cell.raw_value;
  for (const auto& run : cell.rich_runs) {
    if (!remaining.starts_with(run.text)) return false;
    remaining.remove_prefix(run.text.size());
  }
  return remaining.empty();
}

void UpdateCellLiteral(OfficeCell& cell, std::string_view input) {
  // The caller may be passing a view of the cell's current value.
  std::string tmp(input);
  ClearCellValue(cell);
  if (tmp.empty()) return;
  const auto lower = ToLowerAscii(tmp);
  if (lower == "true" || lower == "false") {
    const bool b = lower == "true";
    cell.type = CellValueType::Boolean;
    cell.bool_value = b;
    cell.raw_value = b ? "TRUE" : "FALSE";
    cell.formatted_value = cell.raw_value;
  } else {
    char* end = nullptr;
    const double v = std::strtod(tmp.c_str(), &end);
    if (end != tmp.c_str() && *end == '\0' && std::isfinite(v)) {
      cell.type = CellValueType::Number;
      cell.numeric_value = v;
      cell.raw_value = FormatCleanDouble(v);
      cell.formatted_value = cell.raw_value;
    } else {
      cell.type = CellValueType::String;
      cell.raw_value = std::move(tmp);
      cell.formatted_value = cell.raw_value;
    }
  }
}

} // namespace huxerui::office::internal
