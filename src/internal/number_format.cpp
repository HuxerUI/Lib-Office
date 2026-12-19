#include "internal/number_format.h"

#include "internal/cell_value.h"
#include "internal/text_util.h"

#include <huxerui/office/spreadsheet/model.h>

#include <charconv>
#include <cctype>
#include <cmath>
#include <cstdio>
#include <cstdlib>
#include <ctime>

namespace huxerui::office::internal {

std::string ShiftFormulaReferences(std::string_view formula, int dr, int dc) {
  auto ident = [](unsigned char ch) { return std::isalnum(ch) || ch == '_' || ch == '.' || ch >= 128; };
  auto letter = [](char ch) { return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z'); };
  std::string out;
  out.reserve(formula.size());
  for (std::size_t i = 0; i < formula.size();) {
    const char ch = formula[i];
    if (ch == '"' || ch == '\'' || ch == '[') {
      const auto start = i++;
      int depth = 1;
      while (i < formula.size() && depth) {
        const auto c = formula[i++];
        if (ch == '[') {
          if (c == '[') ++depth;
          if (c == ']') --depth;
        } else if (c == ch) {
          if (i < formula.size() && formula[i] == ch) ++i;
          else break;
        }
      }
      out.append(formula.substr(start, i - start));
      continue;
    }
    if ((i && ident(formula[i - 1])) || !(ch == '$' || letter(ch) || std::isdigit(static_cast<unsigned char>(ch)))) {
      out += formula[i++];
      continue;
    }
    auto p = i;
    const bool absolute = formula[p] == '$';
    if (absolute) ++p;
    const auto letters = p;
    std::uint32_t col = 0;
    while (p < formula.size() && letter(formula[p]) && p - letters < 3) {
      col = col * 26 + std::toupper(static_cast<unsigned char>(formula[p++])) - 'A' + 1;
    }
    const bool fixed_row = col ? p < formula.size() && formula[p] == '$' : absolute;
    if (col && fixed_row) ++p;
    const auto digits = p;
    std::uint32_t row = 0;
    auto parsed = std::from_chars(formula.data() + p, formula.data() + formula.size(), row);
    p = static_cast<std::size_t>(parsed.ptr - formula.data());
    const bool range = (i && formula[i - 1] == ':') || (p < formula.size() && formula[p] == ':');
    const bool end = p == formula.size() || (!ident(formula[p]) && formula[p] != '(' && formula[p] != '!' && formula[p] != '[');
    if (!end || col > 16384 || row > 1048576 || (!row && p != digits) ||
        (!(col && row) && !(range && (col || row)))) {
      out += formula[i++];
      continue;
    }
    const auto x = static_cast<std::int64_t>(col) + (absolute ? 0 : dc);
    const auto y = static_cast<std::int64_t>(row) + (fixed_row ? 0 : dr);
    if ((col && (x < 1 || x > 16384)) || (row && (y < 1 || y > 1048576))) {
      out += "#REF!";
    } else {
      if (col) {
        if (absolute) out += '$';
        out += CellAddress::ColumnToLetters(static_cast<std::uint32_t>(x));
      }
      if (row) {
        if (fixed_row) out += '$';
        out += std::to_string(y);
      }
    }
    i = p;
  }
  return out;
}

namespace {

// Civil date from days since 1970-01-01 (Howard Hinnant's algorithm, pure integer arithmetic)
void CivilFromDays(std::int64_t z, int& y, unsigned& m, unsigned& d) noexcept {
  z += 719468;
  const std::int64_t era = (z >= 0 ? z : z - 146096) / 146097;
  const unsigned doe = static_cast<unsigned>(z - era * 146097);
  const unsigned yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
  y = static_cast<int>(static_cast<std::int64_t>(yoe) + era * 400);
  const unsigned doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
  const unsigned mp = (5 * doy + 2) / 153;
  d = doy - (153 * mp + 2) / 5 + 1;
  m = mp < 10 ? mp + 3 : mp - 9;
  y += (m <= 2);
}

std::string StripFormatDecorations(std::string_view code) {
  std::string out;
  bool in_quotes = false;
  bool in_brackets = false;
  for (std::size_t i = 0; i < code.size(); ++i) {
    const char c = code[i];
    if (c == '\\' && i + 1 < code.size()) {
      ++i;
      continue;
    }
    if (c == '"') {
      in_quotes = !in_quotes;
      continue;
    }
    if (!in_quotes) {
      if (c == '[') {
        in_brackets = true;
        continue;
      }
      if (c == ']') {
        in_brackets = false;
        continue;
      }
      if (in_brackets) continue;
      if (c == ';') break; // Only inspect positive section
      out.push_back(c);
    }
  }
  return out;
}

std::string AddThousandsSeparators(std::string_view num_str) {
  const std::size_t dot = num_str.find('.');
  const std::string_view int_part = (dot == std::string_view::npos) ? num_str : num_str.substr(0, dot);
  const std::string_view frac_part = (dot == std::string_view::npos) ? std::string_view{} : num_str.substr(dot);

  bool neg = false;
  std::string_view digits = int_part;
  if (!digits.empty() && digits.front() == '-') {
    neg = true;
    digits.remove_prefix(1);
  }
  if (digits.size() <= 3) {
    return std::string(num_str);
  }

  std::string out;
  if (neg) out.push_back('-');
  const std::size_t first_group = digits.size() % 3;
  for (std::size_t i = 0; i < digits.size(); ++i) {
    if (i > 0 && ((i >= first_group) && ((i - first_group) % 3 == 0))) {
      out.push_back(',');
    }
    out.push_back(digits[i]);
  }
  out.append(frac_part);
  return out;
}

} // namespace

std::string FormatCleanDouble(double v) {
  if (!std::isfinite(v)) return "#NUM!";
  if (std::fabs(v - std::round(v)) < 1e-12 && std::fabs(v) < 1e15) {
    return std::to_string(static_cast<std::int64_t>(std::llround(v)));
  }
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.12g", v);
  return buf;
}

std::string FormatWithCommas(double value, int decimals) {
  char buf[96];
  std::snprintf(buf, sizeof(buf), "%.*f", decimals, std::fabs(value));
  auto formatted = AddThousandsSeparators(buf);
  if (value < 0.0) formatted.insert(formatted.begin(), '-');
  return formatted;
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

std::string BuiltInNumberFormat(std::uint32_t id) {
  switch (id) {
    case 0: return "General";
    case 1: return "0";
    case 2: return "0.00";
    case 3: return "#,##0";
    case 4: return "#,##0.00";
    case 9: return "0%";
    case 10: return "0.00%";
    case 11: return "0.00E+00";
    case 14: return "yyyy-mm-dd";
    case 15: return "d-mmm-yy";
    case 16: return "d-mmm";
    case 17: return "mmm-yy";
    case 18: return "h:mm AM/PM";
    case 19: return "h:mm:ss AM/PM";
    case 20: return "h:mm";
    case 21: return "h:mm:ss";
    case 22: return "yyyy-mm-dd hh:mm";
    case 27: return "yyyy\"年\"m\"月\"";
    case 28: return "m\"月\"d\"日\"";
    case 30: return "m-d-yy";
    case 31: return "yyyy\"年\"m\"月\"d\"日\"";
    case 32: return "h\"时\"mm\"分\"";
    case 33: return "h\"时\"mm\"分\"ss\"秒\"";
    case 45: return "mm:ss";
    case 46: return "[h]:mm:ss";
    case 47: return "mmss.0";
    case 49: return "@";
    case 57: return "yyyy\"年\"m\"月\"";
    case 58: return "m\"月\"d\"日\"";
    default: return {};
  }
}

bool IsDateTimeFormat(std::uint32_t num_fmt_id, std::string_view format_code) noexcept {
  if ((num_fmt_id >= 14 && num_fmt_id <= 22) || (num_fmt_id >= 27 && num_fmt_id <= 36) ||
      (num_fmt_id >= 45 && num_fmt_id <= 47) || (num_fmt_id >= 50 && num_fmt_id <= 58)) {
    return true;
  }
  if (format_code.empty() || format_code == "General" || format_code == "@") {
    return false;
  }
  const std::string stripped = StripFormatDecorations(format_code);
  bool has_date_token = false;
  for (char ch : stripped) {
    if (ch == 'y' || ch == 'Y' || ch == 'd' || ch == 'D' || ch == 'h' || ch == 'H' ||
        ch == 's' || ch == 'S') {
      has_date_token = true;
      break;
    }
  }
  if (has_date_token) {
    return true;
  }
  // CJK date literals like yyyy年m月d日 (even if m alone appears)
  if (format_code.find("年") != std::string_view::npos ||
      format_code.find("月") != std::string_view::npos ||
      format_code.find("日") != std::string_view::npos) {
    return true;
  }
  return false;
}

std::string FormatExcelNumber(double value,
                              std::uint32_t num_fmt_id,
                              std::string_view format_code,
                              bool date_system_1904) {
  if (!std::isfinite(value)) {
    return {};
  }

  const std::string effective_code =
      !format_code.empty() ? std::string(format_code) : BuiltInNumberFormat(num_fmt_id);

  if (IsDateTimeFormat(num_fmt_id, effective_code)) {
    const double serial_days = std::floor(value);
    if (!std::isfinite(serial_days) || serial_days < -1000000.0 || serial_days > 10000000.0) {
      return FormatCleanDouble(value);
    }
    const double frac_day = value - serial_days;
    // Excel 1900 date system: serial 1 = 1900-01-01, serial 60 = fictitious 1900-02-29 (Lotus bug)
    // Unix epoch 1970-01-01 = serial 25569 (1900 system) or 24107 (1904 system)
    std::int64_t unix_days = 0;
    if (date_system_1904) {
      unix_days = static_cast<std::int64_t>(serial_days) - 24107;
    } else {
      std::int64_t adj = static_cast<std::int64_t>(serial_days);
      if (adj >= 60) {
        unix_days = adj - 25569;
      } else {
        unix_days = adj - 25568;
      }
    }

    int year = 1970;
    unsigned month = 1;
    unsigned day = 1;
    CivilFromDays(unix_days, year, month, day);

    const int total_seconds = static_cast<int>(std::llround(frac_day * 86400.0));
    const int hour = (total_seconds / 3600) % 24;
    const int minute = (total_seconds / 60) % 60;
    const int second = total_seconds % 60;

    const std::string stripped = StripFormatDecorations(effective_code);
    const bool has_time = stripped.find('h') != std::string::npos ||
                          stripped.find('H') != std::string::npos ||
                          stripped.find('s') != std::string::npos;
    const bool has_date = stripped.find('y') != std::string::npos ||
                          stripped.find('Y') != std::string::npos ||
                          stripped.find('d') != std::string::npos ||
                          stripped.find('D') != std::string::npos ||
                          effective_code.find("年") != std::string::npos ||
                          effective_code.find("月") != std::string::npos;

    char buf[64];
    if (has_date && has_time) {
      std::snprintf(buf, sizeof(buf), "%04d-%02u-%02u %02d:%02d:%02d",
                    year, month, day, hour, minute, second);
      return buf;
    }
    if (has_time && !has_date) {
      std::snprintf(buf, sizeof(buf), "%02d:%02d:%02d", hour, minute, second);
      return buf;
    }
    const auto date_format = effective_code.substr(0, effective_code.find(';'));
    if (date_format.find("年") != std::string::npos && date_format.find("月") != std::string::npos) {
      auto date = std::to_string(year) + "年";
      if (month < 10 && date_format.find("mm") != std::string::npos) date += "0";
      date += std::to_string(month) + "月";
      if (date_format.find("日") != std::string::npos) {
        if (day < 10 && date_format.find("dd") != std::string::npos) date += "0";
        date += std::to_string(day) + "日";
      }
      return date;
    }
    std::snprintf(buf, sizeof(buf), "%04d-%02u-%02u", year, month, day);
    return buf;
  }

  const std::string stripped = StripFormatDecorations(effective_code);

  // Percentage format
  if (stripped.find('%') != std::string::npos) {
    int decimals = 0;
    if (const std::size_t dot = stripped.find('.'); dot != std::string::npos) {
      for (std::size_t i = dot + 1; i < stripped.size(); ++i) {
        if (stripped[i] == '0' || stripped[i] == '#') ++decimals;
        else break;
      }
    }
    char buf[64];
    std::snprintf(buf, sizeof(buf), "%.*f%%", decimals, value * 100.0);
    return buf;
  }

  // Currency prefix detection (¥, $, €, £)
  std::string currency_prefix;
  if (effective_code.find("¥") != std::string::npos || effective_code.find("￥") != std::string::npos) {
    currency_prefix = "¥";
  } else if (effective_code.find('$') != std::string::npos &&
             effective_code.find("[$-") == std::string::npos) {
    currency_prefix = "$";
  } else if (effective_code.find("€") != std::string::npos) {
    currency_prefix = "€";
  } else if (effective_code.find("£") != std::string::npos) {
    currency_prefix = "£";
  }

  // Fixed decimals and optional thousands separator
  const bool has_comma = stripped.find(',') != std::string::npos;
  const std::size_t dot = stripped.find('.');
  if (!currency_prefix.empty() || has_comma || dot != std::string::npos ||
      num_fmt_id == 1 || num_fmt_id == 2 || num_fmt_id == 3 || num_fmt_id == 4) {
    int decimals = 0;
    if (dot != std::string::npos) {
      for (std::size_t i = dot + 1; i < stripped.size(); ++i) {
        if (stripped[i] == '0' || stripped[i] == '#') ++decimals;
        else break;
      }
    }
    char buf[64];
    std::snprintf(buf, sizeof(buf), "%.*f", decimals, value);
    std::string formatted = has_comma ? AddThousandsSeparators(buf) : std::string(buf);
    if (!currency_prefix.empty()) {
      if (!formatted.empty() && formatted.front() == '-') {
        return "-" + currency_prefix + formatted.substr(1);
      }
      return currency_prefix + formatted;
    }
    return formatted;
  }

  return FormatCleanDouble(value);
}

} // namespace huxerui::office::internal
