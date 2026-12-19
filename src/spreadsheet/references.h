#pragma once

#include <huxerui/office/spreadsheet/model.h>

namespace huxerui::office::internal {

bool AvailableSheetName(const Workbook& book, std::string_view name, const Worksheet* except = nullptr);

void RetargetSheet(Workbook& book, std::size_t index, std::string_view new_name);

enum class SheetAxis { Row, Column };

void ShiftReferences(Workbook& book, std::size_t index, SheetAxis axis, std::uint32_t at, int delta);

} // namespace huxerui::office::internal
