#pragma once

#include <huxerui/office/spreadsheet/model.h>

#include "internal/number_format.h"
#include "internal/text_util.h"

#include <cmath>
#include <cstdint>
#include <cstdlib>
#include <functional>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace huxerui::office::internal {

// Translate relative A1 references for fills and shared SpreadsheetML formulas.
std::string ShiftFormulaReferences(std::string_view formula, int dr, int dc);

struct FormulaVal;

struct LambdaDef {
  std::vector<std::string> params;
  std::string body;
  std::unordered_map<std::string, FormulaVal> env;
};

struct FormulaVal {
  enum class Kind { Number, String, Bool, Error, Lambda };
  Kind kind = Kind::Number;
  double num = 0.0;
  std::string str;
  bool boolean = false;
  std::vector<std::vector<FormulaVal>> matrix;
  std::shared_ptr<LambdaDef> lambda;

  static FormulaVal FromNum(double v) { return FormulaVal{.kind = Kind::Number, .num = v}; }

  static FormulaVal FromStr(std::string s) { return FormulaVal{.kind = Kind::String, .str = std::move(s)}; }

  static FormulaVal FromBool(bool b) { return FormulaVal{.kind = Kind::Bool, .num = b ? 1.0 : 0.0, .boolean = b}; }

  static FormulaVal FromErr(std::string code) { return FormulaVal{.kind = Kind::Error, .str = std::move(code)}; }

  static FormulaVal FromLambda(std::shared_ptr<LambdaDef> fn) {
    return FormulaVal{.kind = Kind::Lambda, .lambda = std::move(fn)};
  }

  static FormulaVal FromMatrix(std::vector<std::vector<FormulaVal>> m) {
    if (m.empty() || m.front().empty()) return FormulaVal::FromStr({});
    FormulaVal f = m[0][0];
    if (m.size() > 1 || m[0].size() > 1) f.matrix = std::move(m);
    return f;
  }

  bool IsError() const { return kind == Kind::Error; }
  bool IsScalarError() const { return kind == Kind::Error && !IsArray(); }
  bool IsArray() const { return !matrix.empty() && !matrix.front().empty(); }

  double AsNumber(bool& ok) const {
    if (kind == Kind::Number) { ok = true; return num; }
    if (kind == Kind::Bool) { ok = true; return boolean ? 1.0 : 0.0; }
    if (kind == Kind::String) {
      if (str.empty()) { ok = true; return 0.0; }
      char* end = nullptr;
      const double v = std::strtod(str.c_str(), &end);
      if (end != str.c_str() && *end == '\0' && std::isfinite(v)) { ok = true; return v; }
    }
    ok = false;
    return 0.0;
  }

  std::string AsString() const {
    if (kind == Kind::String || kind == Kind::Error) return str;
    if (kind == Kind::Bool) return boolean ? "TRUE" : "FALSE";
    return FormatCleanDouble(num);
  }

  bool AsBool() const {
    if (kind == Kind::Bool) return boolean;
    if (kind == Kind::Number) return std::fabs(num) > 1e-15;
    if (kind == Kind::String) {
      const std::string lo = ToLowerAscii(str);
      if (lo == "true") return true;
      if (lo == "false" || lo.empty()) return false;
      return true;
    }
    return false;
  }
};

struct CellRangeSpec {
  const Worksheet* sheet = nullptr;
  std::uint32_t r1 = 0;
  std::uint32_t c1 = 0;
  std::uint32_t r2 = 0;
  std::uint32_t c2 = 0;
  bool valid = false;
};

struct FormulaEvalCache {
  struct Key {
    const Worksheet* sheet = nullptr;
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    bool operator==(const Key&) const = default;
  };
  struct KeyHash {
    std::size_t operator()(const Key& k) const noexcept {
      const std::size_t h1 = std::hash<const void*>{}(k.sheet);
      const std::size_t h2 =
          std::hash<std::uint64_t>{}((static_cast<std::uint64_t>(k.row) << 32) | k.col);
      return h1 ^ (h2 + 0x9e3779b9u + (h1 << 6) + (h1 >> 2));
    }
  };
  enum class State : std::uint8_t { Visiting, Done };
  std::unordered_map<Key, State, KeyHash> state;
  std::unordered_map<Key, FormulaVal, KeyHash> values;
};

/// Context callbacks passed to domain formula packs (lookup/array, financial/date, stats/math/engineering).
struct FormulaEvalContext {
  const Worksheet& sheet;
  const Workbook* workbook = nullptr;
  std::uint32_t cur_row = 0;
  std::uint32_t cur_col = 0;
  std::function<FormulaVal(std::string_view)> eval_arg;
  std::function<CellRangeSpec(std::string_view)> parse_range;
  std::function<std::vector<CellRangeSpec>(std::string_view)> parse_ranges_3d;
  std::function<std::vector<std::vector<FormulaVal>>(std::string_view)> arg_to_matrix;
  std::function<std::vector<double>(const CellRangeSpec&, std::string*)> read_range_numbers;
  std::function<FormulaVal(const Worksheet*, std::uint32_t, std::uint32_t)> eval_cell_ref;
  std::function<bool(const FormulaVal&, bool, const FormulaVal&)> match_criteria_val;
  std::function<int(const FormulaVal&, const FormulaVal&)> compare_vals;
  std::function<int(const FormulaVal&, const FormulaVal&)> compare_vals_strict;
  std::function<FormulaVal(const LambdaDef&, const std::vector<FormulaVal>&)> invoke_lambda;

  bool EvalNumArg(const std::vector<std::string_view>& raw_args, std::size_t idx, double& out,
                FormulaVal& err_out, std::optional<double> def_val = std::nullopt) const;

  bool CollectAllNumbers(const std::vector<std::string_view>& raw_args, std::size_t start_idx,
                         std::vector<double>& out, FormulaVal& err_out) const;

  bool CollectPairedNumbers(std::string_view a1, std::string_view a2, std::vector<double>& v1,
                            std::vector<double>& v2, FormulaVal& err_out) const;
};

std::int64_t DaysFromCivilDate(int y, int m, int d);
void CivilFromExcelSerial(double serial, int& out_y, int& out_m, int& out_d);
double ExcelSerialFromYmd(int y, int m, int d);
int DaysInMonth(int y, int m);
bool MatchWildcardAsciiCi(std::string_view text, std::string_view pattern);

/// Dispatches F2 lookup, dynamic array, reference info, AGGREGATE, and RAND* functions.
std::optional<FormulaVal> TryEvalLookupArrayFunction(std::string_view fn,
                                                     const std::vector<std::string_view>& raw_args,
                                                     const FormulaEvalContext& ctx);

/// Dispatches F3 financial (TVM, depreciation, cash flows) and date/time functions.
std::optional<FormulaVal> TryEvalFinancialDateFunction(std::string_view fn,
                                                       const std::vector<std::string_view>& raw_args,
                                                       const FormulaEvalContext& ctx);

/// Dispatches F4 statistical, probability distribution, regression, and matrix functions.
std::optional<FormulaVal> TryEvalStatsMatrixFunction(std::string_view fn,
                                                     const std::vector<std::string_view>& raw_args,
                                                     const FormulaEvalContext& ctx);

/// Dispatches F5 math/trig, extended text, info, database (D*), bitwise/base, and CONVERT functions.
std::optional<FormulaVal> TryEvalMathTextEngFunction(std::string_view fn,
                                                     const std::vector<std::string_view>& raw_args,
                                                     const FormulaEvalContext& ctx);

/// Evaluates a single formula string against a worksheet and populates cell fields.
void EvaluateFormulaToCell(const Worksheet& sheet, OfficeCell& cell, std::string_view input,
                           const Workbook* workbook = nullptr);

} // namespace huxerui::office::internal
