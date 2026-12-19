#pragma once

#include <huxerui/office/spreadsheet/model.h>

namespace huxerui::office::internal {

OfficeCell* EnsureSheetCell(Worksheet& sheet, std::uint32_t row, std::uint32_t col);

void ClearCellValue(OfficeCell& cell);

void SetCellString(OfficeCell& cell, std::string text, std::vector<OfficeRun> runs = {});

// Direct model edits can leave obsolete text runs. Only render or persist runs matching the current value.
bool HasCellRichText(const OfficeCell& cell);

} // namespace huxerui::office::internal
