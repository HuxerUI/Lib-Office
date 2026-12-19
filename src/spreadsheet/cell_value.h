#pragma once

#include <huxerui/office/spreadsheet/model.h>

namespace huxerui::office::internal {

inline bool CanWriteCell(const Worksheet& sheet, std::uint32_t row, std::uint32_t col) {
  if (!sheet.protection.enabled) return true;
  const auto* cell = sheet.CellAt(row, col);
  return cell && !cell->locked;
}

OfficeCell* EnsureSheetCell(Worksheet& sheet, std::uint32_t row, std::uint32_t col);

void ClearCellValue(OfficeCell& cell);

// Keep the typed value consistent with the edited literal text.
void UpdateCellLiteral(OfficeCell& cell, std::string_view input);

void SetCellString(OfficeCell& cell, std::string text, std::vector<OfficeRun> runs = {});

// Direct model edits can leave obsolete text runs. Only render or persist runs matching the current value.
bool HasCellRichText(const OfficeCell& cell);

} // namespace huxerui::office::internal
