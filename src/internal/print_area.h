#pragma once

#include <huxerui/office/spreadsheet/model.h>

#include <algorithm>

namespace huxerui::office::internal {

inline constexpr std::string_view kPrintAreaName = "_xlnm.Print_Area";

inline std::optional<CellRange> PrintAreaRange(std::string_view ref) {
  if (ref.find("$$") != std::string_view::npos) return std::nullopt;
  auto range = CellAddress::ParseRange(ref);
  if (!range) return std::nullopt;
  auto& [start, end] = *range;
  if (start.row > end.row) std::swap(start.row, end.row);
  if (start.col > end.col) std::swap(start.col, end.col);
  if (end.row > 1'048'576 || end.col > 16'384) return std::nullopt;
  return range;
}

inline std::string PrintAreaRef(const CellRange& range) {
  const auto& [a, b] = range;
  auto ref = CellAddress::Format(a.row, a.col);
  if (a != b) ref += ":" + CellAddress::Format(b.row, b.col);
  return ref;
}

inline std::string PrintAreaFormula(std::string_view name, const CellRange& range) {
  auto absolute = [](CellPosition pos) {
    return "$" + CellAddress::ColumnToLetters(pos.col) + "$" + std::to_string(pos.row);
  };
  std::string formula = "'";
  for (char c : name) {
    if (c == '\'') formula.push_back('\'');
    formula.push_back(c);
  }
  return formula + "'!" + absolute(range.start) + ":" + absolute(range.end);
}

} // namespace huxerui::office::internal
