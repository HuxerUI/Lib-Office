#pragma once

#include <algorithm>
#include <cmath>

#include <huxerui/office/spreadsheet/model.h>

namespace huxerui::office::internal {

// Estimate Excel's maximum digit width at 96 DPI without requiring a UI font context.
inline double DigitWidthPx(const Worksheet& sheet) {
  const double em = std::clamp(sheet.normal_font_size_pt, 1.0, 409.0) * 96.0 / 72.0;
  const auto& name = sheet.normal_font_family;
  if (name == "SimSun" || name == "宋体" || name == "NSimSun" || name == "新宋体") return em * 0.5;
  return std::max(1.0, std::round(em * 0.55 * 1.5) / 1.5);
}

inline double ColumnOffsetPx(const Worksheet& sheet, double count, double fallback) {
  const double base = sheet.default_col_width_px.value_or(fallback);
  double x = count * base;
  for (const auto& [col, width] : sheet.col_widths_pt) {
    if (col <= count) x += width - base;
  }
  for (const auto col : sheet.hidden_cols) {
    if (col <= count) {
      auto it = sheet.col_widths_pt.find(col);
      x -= it != sheet.col_widths_pt.end() ? it->second : base;
    }
  }
  return x;
}

inline double RowOffsetPt(const Worksheet& sheet, double count, double fallback) {
  const double base = sheet.default_row_height_pt.value_or(fallback);
  double y = count * base;
  for (const auto& row : sheet.rows) {
    if (row.row_index > count) break;
    y += (row.hidden ? 0.0 : row.height_pt.value_or(base)) - base;
  }
  return y;
}

} // namespace huxerui::office::internal
