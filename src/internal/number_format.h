#pragma once

#include <cstdint>
#include <string>
#include <string_view>

namespace huxerui::office {
struct OfficeCell;
}

namespace huxerui::office::internal {

/// Translate relative A1 references for fills and shared SpreadsheetML formulas.
std::string ShiftFormulaReferences(std::string_view formula, int dr, int dc);

/// Keeps typed values consistent with edited literal text.
void UpdateCellLiteral(OfficeCell& cell, std::string_view input);

std::string FormatCleanDouble(double value);

std::string FormatWithCommas(double value, int decimals);

/// @brief Returns the built-in OOXML/WPS number format string for numFmtId (0..163), or empty.
std::string BuiltInNumberFormat(std::uint32_t num_fmt_id);

/// @brief Determines whether an Excel/WPS number format code represents a date or time.
bool IsDateTimeFormat(std::uint32_t num_fmt_id, std::string_view format_code) noexcept;

/// @brief Formats an Excel/WPS numeric serial value according to its number format code,
/// supporting ISO dates, Chinese dates (yyyy年m月d日), 1900/1904 epochs, percentages, currency,
/// thousands separators, and clean General numeric display.
std::string FormatExcelNumber(double value,
                              std::uint32_t num_fmt_id,
                              std::string_view format_code,
                              bool date_system_1904);

} // namespace huxerui::office::internal
