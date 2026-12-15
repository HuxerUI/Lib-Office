#include "internal/formula_engine.h"

#include <algorithm>
#include <array>
#include <cctype>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <iomanip>
#include <numeric>
#include <sstream>
#include <string>
#include <string_view>
#include <vector>

namespace huxerui::office::internal {

namespace {

constexpr double kPi = 3.1415926535897932384626433832795;

std::string_view TrimSv(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t')) s.remove_prefix(1);
  while (!s.empty() && (s.back() == ' ' || s.back() == '\t')) s.remove_suffix(1);
  return s;
}

bool EvalNumArg(const std::vector<std::string_view>& raw_args, std::size_t idx,
                const FormulaEvalContext& ctx, double& out, FormulaVal& err_out,
                std::optional<double> def_val = std::nullopt) {
  if (idx >= raw_args.size() || raw_args[idx].empty()) {
    if (def_val.has_value()) {
      out = *def_val;
      return true;
    }
    err_out = FormulaVal::FromErr("#VALUE!");
    return false;
  }
  const FormulaVal v = ctx.eval_arg(raw_args[idx]);
  if (v.IsError()) {
    err_out = v;
    return false;
  }
  bool ok = false;
  const double n = v.AsNumber(ok);
  if (!ok || !std::isfinite(n)) {
    err_out = FormulaVal::FromErr("#VALUE!");
    return false;
  }
  out = n;
  return true;
}

bool CollectAllNumbers(const std::vector<std::string_view>& raw_args, std::size_t start_idx,
                       const FormulaEvalContext& ctx, std::vector<double>& out, FormulaVal& err_out) {
  for (std::size_t i = start_idx; i < raw_args.size(); ++i) {
    if (raw_args[i].empty()) continue;
    const auto rngs = ctx.parse_ranges_3d(raw_args[i]);
    if (!rngs.empty()) {
      for (const auto& rng : rngs) {
        std::string rerr;
        auto rv = ctx.read_range_numbers(rng, &rerr);
        if (!rerr.empty()) {
          err_out = FormulaVal::FromErr(rerr);
          return false;
        }
        out.insert(out.end(), rv.begin(), rv.end());
      }
      continue;
    }
    const auto mat = ctx.arg_to_matrix(raw_args[i]);
    for (const auto& row : mat) {
      for (const auto& cell : row) {
        if (cell.IsError()) {
          err_out = cell;
          return false;
        }
        if (cell.kind == FormulaVal::Kind::Number && std::isfinite(cell.num)) {
          out.push_back(cell.num);
        } else if (mat.size() == 1 && row.size() == 1) {
          bool ok = false;
          const double n = cell.AsNumber(ok);
          if (ok && std::isfinite(n)) out.push_back(n);
        }
      }
    }
  }
  return true;
}

bool CollectPairedNumbers(std::string_view a1, std::string_view a2, const FormulaEvalContext& ctx,
                          std::vector<double>& v1, std::vector<double>& v2, FormulaVal& err_out) {
  auto flatten = [&](std::string_view a, std::vector<FormulaVal>& flat) {
    const auto m = ctx.arg_to_matrix(a);
    for (const auto& r : m) {
      for (const auto& c : r) flat.push_back(c);
    }
  };
  std::vector<FormulaVal> f1, f2;
  flatten(a1, f1);
  flatten(a2, f2);
  if (f1.size() != f2.size()) {
    err_out = FormulaVal::FromErr("#N/A");
    return false;
  }
  for (std::size_t i = 0; i < f1.size(); ++i) {
    if (f1[i].IsError()) { err_out = f1[i]; return false; }
    if (f2[i].IsError()) { err_out = f2[i]; return false; }
    if (f1[i].kind == FormulaVal::Kind::Number && f2[i].kind == FormulaVal::Kind::Number &&
        std::isfinite(f1[i].num) && std::isfinite(f2[i].num)) {
      v1.push_back(f1[i].num);
      v2.push_back(f2[i].num);
    }
  }
  return true;
}

std::string EncodeUtf8CodePoint(std::uint32_t cp) {
  std::string out;
  if (cp <= 0x7FU) {
    out.push_back(static_cast<char>(cp));
  } else if (cp <= 0x7FFU) {
    out.push_back(static_cast<char>(0xC0U | (cp >> 6)));
    out.push_back(static_cast<char>(0x80U | (cp & 0x3FU)));
  } else if (cp <= 0xFFFFU) {
    out.push_back(static_cast<char>(0xE0U | (cp >> 12)));
    out.push_back(static_cast<char>(0x80U | ((cp >> 6) & 0x3FU)));
    out.push_back(static_cast<char>(0x80U | (cp & 0x3FU)));
  } else if (cp <= 0x10FFFFU) {
    out.push_back(static_cast<char>(0xF0U | (cp >> 18)));
    out.push_back(static_cast<char>(0x80U | ((cp >> 12) & 0x3FU)));
    out.push_back(static_cast<char>(0x80U | ((cp >> 6) & 0x3FU)));
    out.push_back(static_cast<char>(0x80U | (cp & 0x3FU)));
  }
  return out;
}

std::optional<std::uint32_t> DecodeFirstUtf8CodePoint(std::string_view s) {
  if (s.empty()) return std::nullopt;
  const unsigned char b0 = static_cast<unsigned char>(s[0]);
  if ((b0 & 0x80U) == 0U) return static_cast<std::uint32_t>(b0);
  if ((b0 & 0xE0U) == 0xC0U && s.size() >= 2) {
    return ((static_cast<std::uint32_t>(b0) & 0x1FU) << 6) |
           (static_cast<std::uint32_t>(static_cast<unsigned char>(s[1])) & 0x3FU);
  }
  if ((b0 & 0xF0U) == 0xE0U && s.size() >= 3) {
    return ((static_cast<std::uint32_t>(b0) & 0x0FU) << 12) |
           ((static_cast<std::uint32_t>(static_cast<unsigned char>(s[1])) & 0x3FU) << 6) |
           (static_cast<std::uint32_t>(static_cast<unsigned char>(s[2])) & 0x3FU);
  }
  if ((b0 & 0xF8U) == 0xF0U && s.size() >= 4) {
    return ((static_cast<std::uint32_t>(b0) & 0x07U) << 18) |
           ((static_cast<std::uint32_t>(static_cast<unsigned char>(s[1])) & 0x3FU) << 12) |
           ((static_cast<std::uint32_t>(static_cast<unsigned char>(s[2])) & 0x3FU) << 6) |
           (static_cast<std::uint32_t>(static_cast<unsigned char>(s[3])) & 0x3FU);
  }
  return static_cast<std::uint32_t>(b0);
}

std::string FormatFixedNumber(double v, int decimals, bool with_commas) {
  const double scale = std::pow(10.0, decimals);
  const double rounded = (decimals >= 0) ? (std::round(v * scale) / scale)
                                         : (std::round(v * scale) / scale);
  const bool neg = rounded < -1e-12;
  const double mag = std::fabs(rounded);
  std::ostringstream oss;
  oss << std::fixed << std::setprecision(std::max(0, decimals)) << mag;
  std::string s = oss.str();
  if (with_commas) {
    const std::size_t dot = s.find('.');
    std::string int_part = (dot == std::string::npos) ? s : s.substr(0, dot);
    std::string frac_part = (dot == std::string::npos) ? std::string{} : s.substr(dot);
    std::string grouped;
    for (std::size_t i = 0; i < int_part.size(); ++i) {
      if (i > 0 && (int_part.size() - i) % 3 == 0) grouped.push_back(',');
      grouped.push_back(int_part[i]);
    }
    s = grouped + frac_part;
  }
  return neg ? ("-" + s) : s;
}

std::string ValueToTextImpl(const FormulaVal& v, bool strict) {
  if (v.kind == FormulaVal::Kind::String) {
    if (!strict) return v.str;
    std::string out = "\"";
    for (char ch : v.str) {
      if (ch == '"') out += "\"\"";
      else out.push_back(ch);
    }
    out.push_back('"');
    return out;
  }
  return v.AsString();
}

// Signed base conversion helpers matching Excel DEC2HEX / HEX2DEC / DEC2BIN / BIN2DEC / DEC2OCT / OCT2DEC
bool ParseSignedBase(std::string_view raw, int radix, int max_digits, std::int64_t& out) {
  std::string_view s = TrimSv(raw);
  if (s.empty() || static_cast<int>(s.size()) > max_digits) return false;
  std::uint64_t uval = 0;
  for (char ch : s) {
    int d = -1;
    if (ch >= '0' && ch <= '9') d = ch - '0';
    else if (ch >= 'a' && ch <= 'f') d = 10 + (ch - 'a');
    else if (ch >= 'A' && ch <= 'F') d = 10 + (ch - 'A');
    if (d < 0 || d >= radix) return false;
    uval = uval * static_cast<std::uint64_t>(radix) + static_cast<std::uint64_t>(d);
  }
  std::uint64_t mod = 1;
  for (int i = 0; i < max_digits; ++i) mod *= static_cast<std::uint64_t>(radix);
  const std::uint64_t half = mod / 2;
  if (uval >= half) out = static_cast<std::int64_t>(uval) - static_cast<std::int64_t>(mod);
  else out = static_cast<std::int64_t>(uval);
  return true;
}

bool FormatSignedBase(std::int64_t val, int radix, int max_digits, std::optional<int> places, std::string& out) {
  std::uint64_t mod = 1;
  for (int i = 0; i < max_digits; ++i) mod *= static_cast<std::uint64_t>(radix);
  const std::int64_t min_v = -static_cast<std::int64_t>(mod / 2);
  const std::int64_t max_v = static_cast<std::int64_t>(mod / 2) - 1;
  if (val < min_v || val > max_v) return false;
  std::uint64_t uval = (val < 0) ? (static_cast<std::uint64_t>(val + static_cast<std::int64_t>(mod)))
                                 : static_cast<std::uint64_t>(val);
  static constexpr char kDigits[] = "0123456789ABCDEF";
  std::string rev;
  if (uval == 0) {
    rev = "0";
  } else {
    while (uval > 0) {
      rev.push_back(kDigits[uval % static_cast<std::uint64_t>(radix)]);
      uval /= static_cast<std::uint64_t>(radix);
    }
  }
  std::reverse(rev.begin(), rev.end());
  if (val >= 0 && places.has_value()) {
    if (*places < 1 || *places > max_digits || static_cast<int>(rev.size()) > *places) return false;
    rev.insert(rev.begin(), static_cast<std::size_t>(*places) - rev.size(), '0');
  }
  out = std::move(rev);
  return true;
}

enum class UnitGroup { Length, Mass, Time, Temp, Area, Volume, Info, Speed, Energy, Pressure };

struct UnitSpec {
  const char* sym;
  UnitGroup group;
  double to_base; // linear factor to SI base unit (ignored for Temp)
};

// Standard Excel CONVERT unit table
const UnitSpec* LookupUnit(std::string_view u) {
  static constexpr UnitSpec kUnits[] = {
      // Length (base: m)
      {"m", UnitGroup::Length, 1.0},
      {"km", UnitGroup::Length, 1000.0},
      {"dm", UnitGroup::Length, 0.1},
      {"cm", UnitGroup::Length, 0.01},
      {"mm", UnitGroup::Length, 0.001},
      {"um", UnitGroup::Length, 1e-6},
      {"nm", UnitGroup::Length, 1e-9},
      {"in", UnitGroup::Length, 0.0254},
      {"ft", UnitGroup::Length, 0.3048},
      {"yd", UnitGroup::Length, 0.9144},
      {"mi", UnitGroup::Length, 1609.344},
      {"Nmi", UnitGroup::Length, 1852.0},
      // Mass (base: g)
      {"g", UnitGroup::Mass, 1.0},
      {"kg", UnitGroup::Mass, 1000.0},
      {"mg", UnitGroup::Mass, 0.001},
      {"ug", UnitGroup::Mass, 1e-6},
      {"lbm", UnitGroup::Mass, 453.59237},
      {"ozm", UnitGroup::Mass, 28.349523125},
      {"ton", UnitGroup::Mass, 907184.74},
      {"tonne", UnitGroup::Mass, 1e6},
      {"u", UnitGroup::Mass, 1.6605390666e-24},
      // Time (base: sec)
      {"sec", UnitGroup::Time, 1.0},
      {"s", UnitGroup::Time, 1.0},
      {"ms", UnitGroup::Time, 0.001},
      {"mn", UnitGroup::Time, 60.0},
      {"min", UnitGroup::Time, 60.0},
      {"hr", UnitGroup::Time, 3600.0},
      {"day", UnitGroup::Time, 86400.0},
      {"d", UnitGroup::Time, 86400.0},
      {"yr", UnitGroup::Time, 31557600.0},
      // Temperature
      {"C", UnitGroup::Temp, 1.0},
      {"cel", UnitGroup::Temp, 1.0},
      {"F", UnitGroup::Temp, 1.0},
      {"fah", UnitGroup::Temp, 1.0},
      {"K", UnitGroup::Temp, 1.0},
      {"kel", UnitGroup::Temp, 1.0},
      // Area (base: m2)
      {"m2", UnitGroup::Area, 1.0},
      {"km2", UnitGroup::Area, 1e6},
      {"cm2", UnitGroup::Area, 1e-4},
      {"mm2", UnitGroup::Area, 1e-6},
      {"ft2", UnitGroup::Area, 0.09290304},
      {"in2", UnitGroup::Area, 0.00064516},
      {"yd2", UnitGroup::Area, 0.83612736},
      {"mi2", UnitGroup::Area, 2589988.110336},
      {"ha", UnitGroup::Area, 10000.0},
      {"uk_acre", UnitGroup::Area, 4046.8564224},
      {"us_acre", UnitGroup::Area, 4046.87260987},
      {"ac", UnitGroup::Area, 4046.8564224},
      // Volume (base: L)
      {"l", UnitGroup::Volume, 1.0},
      {"L", UnitGroup::Volume, 1.0},
      {"lt", UnitGroup::Volume, 1.0},
      {"ml", UnitGroup::Volume, 0.001},
      {"mL", UnitGroup::Volume, 0.001},
      {"m3", UnitGroup::Volume, 1000.0},
      {"cm3", UnitGroup::Volume, 0.001},
      {"gal", UnitGroup::Volume, 3.785411784},
      {"qt", UnitGroup::Volume, 0.946352946},
      {"pt", UnitGroup::Volume, 0.473176473},
      {"cup", UnitGroup::Volume, 0.2365882365},
      {"oz", UnitGroup::Volume, 0.0295735295625},
      {"tbs", UnitGroup::Volume, 0.01478676478125},
      {"tsp", UnitGroup::Volume, 0.00492892159375},
      // Information (base: bit)
      {"bit", UnitGroup::Info, 1.0},
      {"byte", UnitGroup::Info, 8.0},
      {"B", UnitGroup::Info, 8.0},
      {"kbit", UnitGroup::Info, 1000.0},
      {"kbyte", UnitGroup::Info, 8000.0},
      {"KB", UnitGroup::Info, 8192.0},
      {"Kibyte", UnitGroup::Info, 8192.0},
      {"Mbit", UnitGroup::Info, 1e6},
      {"Mbyte", UnitGroup::Info, 8e6},
      {"MB", UnitGroup::Info, 8388608.0},
      {"Mibyte", UnitGroup::Info, 8388608.0},
      {"Gbit", UnitGroup::Info, 1e9},
      {"Gbyte", UnitGroup::Info, 8e9},
      {"GB", UnitGroup::Info, 8589934592.0},
      {"Gibyte", UnitGroup::Info, 8589934592.0},
      {"Tbyte", UnitGroup::Info, 8e12},
      {"TB", UnitGroup::Info, 8796093022208.0},
      // Speed (base: m/s)
      {"m/s", UnitGroup::Speed, 1.0},
      {"m/sec", UnitGroup::Speed, 1.0},
      {"m/h", UnitGroup::Speed, 1.0 / 3600.0},
      {"km/h", UnitGroup::Speed, 1000.0 / 3600.0},
      {"mph", UnitGroup::Speed, 0.44704},
      {"kn", UnitGroup::Speed, 1852.0 / 3600.0},
      // Energy (base: J)
      {"J", UnitGroup::Energy, 1.0},
      {"kJ", UnitGroup::Energy, 1000.0},
      {"cal", UnitGroup::Energy, 4.1868},
      {"kcal", UnitGroup::Energy, 4186.8},
      {"Wh", UnitGroup::Energy, 3600.0},
      {"kWh", UnitGroup::Energy, 3.6e6},
      {"eV", UnitGroup::Energy, 1.602176634e-19},
      // Pressure (base: Pa)
      {"Pa", UnitGroup::Pressure, 1.0},
      {"kPa", UnitGroup::Pressure, 1000.0},
      {"atm", UnitGroup::Pressure, 101325.0},
      {"mmHg", UnitGroup::Pressure, 133.322387415},
      {"psi", UnitGroup::Pressure, 6894.757293168},
      {"bar", UnitGroup::Pressure, 100000.0},
  };
  for (const auto& sp : kUnits) {
    if (u == sp.sym) return &sp;
  }
  return nullptr;
}

bool ConvertTemperature(double v, std::string_view from_u, std::string_view to_u, double& out) {
  double c = 0.0;
  if (from_u == "C" || from_u == "cel") c = v;
  else if (from_u == "F" || from_u == "fah") c = (v - 32.0) * (5.0 / 9.0);
  else if (from_u == "K" || from_u == "kel") c = v - 273.15;
  else return false;

  if (to_u == "C" || to_u == "cel") out = c;
  else if (to_u == "F" || to_u == "fah") out = c * (9.0 / 5.0) + 32.0;
  else if (to_u == "K" || to_u == "kel") out = c + 273.15;
  else return false;
  return true;
}

} // namespace

std::optional<FormulaVal> TryEvalMathTextEngFunction(std::string_view fn,
                                                     const std::vector<std::string_view>& raw_args,
                                                     const FormulaEvalContext& ctx) {
  // Math & rounding: MROUND, CEILING.MATH, FLOOR.MATH, TRUNC, QUOTIENT, EVEN, ODD
  if (fn == "mround") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n = 0.0, mult = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n, err) || !EvalNumArg(raw_args, 1, ctx, mult, err)) return err;
    if (std::fabs(mult) < 1e-18) return FormulaVal::FromNum(0.0);
    if ((n > 0.0 && mult < 0.0) || (n < 0.0 && mult > 0.0)) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromNum(std::round(n / mult) * mult);
  }
  if (fn == "ceiling.math" || fn == "floor.math") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n = 0.0, sig = 1.0, mode = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n, err) || !EvalNumArg(raw_args, 1, ctx, sig, err, 1.0) ||
        !EvalNumArg(raw_args, 2, ctx, mode, err, 0.0)) {
      return err;
    }
    sig = std::fabs(sig);
    if (sig < 1e-18 || n == 0.0) return FormulaVal::FromNum(0.0);
    const bool away_from_zero_neg = (std::fabs(mode) > 1e-12);
    if (fn == "ceiling.math") {
      if (n < 0.0 && away_from_zero_neg) return FormulaVal::FromNum(std::floor(n / sig) * sig);
      return FormulaVal::FromNum(std::ceil(n / sig) * sig);
    }
    if (n < 0.0 && away_from_zero_neg) return FormulaVal::FromNum(std::ceil(n / sig) * sig);
    return FormulaVal::FromNum(std::floor(n / sig) * sig);
  }
  if (fn == "trunc") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n = 0.0, d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n, err) || !EvalNumArg(raw_args, 1, ctx, d, err, 0.0)) return err;
    const double factor = std::pow(10.0, std::trunc(d));
    return FormulaVal::FromNum(std::trunc(n * factor) / factor);
  }
  if (fn == "quotient") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double a = 0.0, b = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, a, err) || !EvalNumArg(raw_args, 1, ctx, b, err)) return err;
    if (std::fabs(b) < 1e-18) return FormulaVal::FromErr("#DIV/0!");
    return FormulaVal::FromNum(std::trunc(a / b));
  }
  if (fn == "even" || fn == "odd") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n, err)) return err;
    if (n == 0.0) return FormulaVal::FromNum(fn == "even" ? 0.0 : 1.0);
    const double sign = (n < 0.0) ? -1.0 : 1.0;
    double a = std::ceil(std::fabs(n));
    const std::int64_t ai = static_cast<std::int64_t>(a);
    if (fn == "even") {
      if ((ai % 2) != 0) a += 1.0;
    } else {
      if ((ai % 2) == 0) a += 1.0;
    }
    return FormulaVal::FromNum(sign * a);
  }

  // Number theory & combinatorics: GCD, LCM, FACT, FACTDOUBLE, COMBIN, COMBINA, PERMUT
  if (fn == "gcd" || fn == "lcm") {
    FormulaVal err;
    std::vector<double> vals;
    if (!CollectAllNumbers(raw_args, 0, ctx, vals, err)) return err;
    if (vals.empty()) return FormulaVal::FromErr("#VALUE!");
    std::int64_t acc = (fn == "gcd") ? 0 : 1;
    for (double v : vals) {
      if (v < 0.0 || v > 9.0e15) return FormulaVal::FromErr("#NUM!");
      const std::int64_t iv = static_cast<std::int64_t>(std::trunc(v));
      if (fn == "gcd") {
        acc = std::gcd(acc, iv);
      } else {
        if (iv == 0 || acc == 0) { acc = 0; continue; }
        const std::int64_t g = std::gcd(acc, iv);
        if (acc / g > 9'000'000'000'000'000LL / iv) return FormulaVal::FromErr("#NUM!");
        acc = (acc / g) * iv;
      }
    }
    return FormulaVal::FromNum(static_cast<double>(acc));
  }
  if (fn == "fact" || fn == "factdouble") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n_d, err)) return err;
    const int n = static_cast<int>(std::trunc(n_d));
    if (fn == "fact") {
      if (n < 0 || n > 170) return FormulaVal::FromErr("#NUM!");
      double r = 1.0;
      for (int i = 2; i <= n; ++i) r *= static_cast<double>(i);
      return FormulaVal::FromNum(r);
    }
    if (n < -1 || n > 300) return FormulaVal::FromErr("#NUM!");
    if (n <= 0) return FormulaVal::FromNum(1.0);
    double r = 1.0;
    for (int i = n; i >= 2; i -= 2) r *= static_cast<double>(i);
    return std::isfinite(r) ? FormulaVal::FromNum(r) : FormulaVal::FromErr("#NUM!");
  }
  if (fn == "combin" || fn == "combina" || fn == "permut") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n_d = 0.0, k_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n_d, err) || !EvalNumArg(raw_args, 1, ctx, k_d, err)) return err;
    const int n = static_cast<int>(std::trunc(n_d));
    const int k = static_cast<int>(std::trunc(k_d));
    if (fn == "combina") {
      if (n < 0 || k < 0 || (n == 0 && k > 0)) return FormulaVal::FromErr("#NUM!");
      if (k == 0) return FormulaVal::FromNum(1.0);
      const double log_r = std::lgamma(n + k) - std::lgamma(k + 1.0) - std::lgamma(n);
      const double r = std::round(std::exp(log_r));
      return std::isfinite(r) ? FormulaVal::FromNum(r) : FormulaVal::FromErr("#NUM!");
    }
    if (n < 0 || k < 0 || k > n) return FormulaVal::FromErr("#NUM!");
    if (fn == "combin") {
      const double log_r = std::lgamma(n + 1.0) - std::lgamma(k + 1.0) - std::lgamma(n - k + 1.0);
      const double r = std::round(std::exp(log_r));
      return std::isfinite(r) ? FormulaVal::FromNum(r) : FormulaVal::FromErr("#NUM!");
    }
    const double log_r = std::lgamma(n + 1.0) - std::lgamma(n - k + 1.0);
    const double r = std::round(std::exp(log_r));
    return std::isfinite(r) ? FormulaVal::FromNum(r) : FormulaVal::FromErr("#NUM!");
  }

  // Sum of squares family: SUMSQ, SUMX2MY2, SUMX2PY2, SUMXMY2
  if (fn == "sumsq") {
    FormulaVal err;
    std::vector<double> vals;
    if (!CollectAllNumbers(raw_args, 0, ctx, vals, err)) return err;
    double s = 0.0;
    for (double v : vals) s += v * v;
    return FormulaVal::FromNum(s);
  }
  if (fn == "sumx2my2" || fn == "sumx2py2" || fn == "sumxmy2") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<double> xs, ys;
    if (!CollectPairedNumbers(raw_args[0], raw_args[1], ctx, xs, ys, err)) return err;
    double s = 0.0;
    for (std::size_t i = 0; i < xs.size(); ++i) {
      if (fn == "sumx2my2") s += xs[i] * xs[i] - ys[i] * ys[i];
      else if (fn == "sumx2py2") s += xs[i] * xs[i] + ys[i] * ys[i];
      else s += (xs[i] - ys[i]) * (xs[i] - ys[i]);
    }
    return FormulaVal::FromNum(s);
  }

  // Trig & hyperbolic
  if (fn == "degrees" || fn == "radians" || fn == "asin" || fn == "acos" || fn == "atan" ||
      fn == "sinh" || fn == "cosh" || fn == "tanh" || fn == "asinh" || fn == "acosh" || fn == "atanh") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double x = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, x, err)) return err;
    if (fn == "degrees") return FormulaVal::FromNum(x * (180.0 / kPi));
    if (fn == "radians") return FormulaVal::FromNum(x * (kPi / 180.0));
    if (fn == "asin") return (x >= -1.0 && x <= 1.0) ? FormulaVal::FromNum(std::asin(x)) : FormulaVal::FromErr("#NUM!");
    if (fn == "acos") return (x >= -1.0 && x <= 1.0) ? FormulaVal::FromNum(std::acos(x)) : FormulaVal::FromErr("#NUM!");
    if (fn == "atan") return FormulaVal::FromNum(std::atan(x));
    if (fn == "sinh") return FormulaVal::FromNum(std::sinh(x));
    if (fn == "cosh") return FormulaVal::FromNum(std::cosh(x));
    if (fn == "tanh") return FormulaVal::FromNum(std::tanh(x));
    if (fn == "asinh") return FormulaVal::FromNum(std::asinh(x));
    if (fn == "acosh") return (x >= 1.0) ? FormulaVal::FromNum(std::acosh(x)) : FormulaVal::FromErr("#NUM!");
    return (x > -1.0 && x < 1.0) ? FormulaVal::FromNum(std::atanh(x)) : FormulaVal::FromErr("#NUM!");
  }
  if (fn == "atan2") {
    // Excel ATAN2(x_num, y_num) == std::atan2(y_num, x_num)
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double x = 0.0, y = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, x, err) || !EvalNumArg(raw_args, 1, ctx, y, err)) return err;
    if (std::fabs(x) < 1e-18 && std::fabs(y) < 1e-18) return FormulaVal::FromErr("#DIV/0!");
    return FormulaVal::FromNum(std::atan2(y, x));
  }

  // ROMAN / ARABIC / BASE / DECIMAL
  if (fn == "roman") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n_d, err)) return err;
    int n = static_cast<int>(std::trunc(n_d));
    if (n < 0 || n > 3999) return FormulaVal::FromErr("#VALUE!");
    if (n == 0) return FormulaVal::FromStr({});
    static constexpr std::pair<int, const char*> kTbl[] = {
        {1000, "M"}, {900, "CM"}, {500, "D"}, {400, "CD"}, {100, "C"}, {90, "XC"}, {50, "L"},
        {40, "XL"},  {10, "X"},   {9, "IX"},  {5, "V"},    {4, "IV"},  {1, "I"}};
    std::string out;
    for (const auto& [val, sym] : kTbl) {
      while (n >= val) { out += sym; n -= val; }
    }
    return FormulaVal::FromStr(std::move(out));
  }
  if (fn == "arabic") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    const std::string raw_s = v.AsString();
    std::string_view s = TrimSv(raw_s);
    if (s.empty()) return FormulaVal::FromNum(0.0);
    bool neg = false;
    if (s.front() == '-') { neg = true; s.remove_prefix(1); }
    auto rval = [](char ch) -> int {
      switch (std::toupper(static_cast<unsigned char>(ch))) {
        case 'I': return 1;
        case 'V': return 5;
        case 'X': return 10;
        case 'L': return 50;
        case 'C': return 100;
        case 'D': return 500;
        case 'M': return 1000;
        default: return 0;
      }
    };
    int total = 0;
    for (std::size_t i = 0; i < s.size(); ++i) {
      const int cur = rval(s[i]);
      if (cur == 0) return FormulaVal::FromErr("#VALUE!");
      const int nxt = (i + 1 < s.size()) ? rval(s[i + 1]) : 0;
      total += (cur < nxt) ? -cur : cur;
    }
    return FormulaVal::FromNum(static_cast<double>(neg ? -total : total));
  }
  if (fn == "base") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n_d = 0.0, rad_d = 0.0, min_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n_d, err) || !EvalNumArg(raw_args, 1, ctx, rad_d, err) ||
        !EvalNumArg(raw_args, 2, ctx, min_d, err, 0.0)) {
      return err;
    }
    const int radix = static_cast<int>(std::trunc(rad_d));
    const int min_len = static_cast<int>(std::trunc(min_d));
    if (n_d < 0.0 || n_d >= 9.0e15 || radix < 2 || radix > 36 || min_len < 0 || min_len > 255) {
      return FormulaVal::FromErr("#NUM!");
    }
    std::uint64_t v = static_cast<std::uint64_t>(std::trunc(n_d));
    static constexpr char kAlpha[] = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
    std::string out;
    if (v == 0) out = "0";
    else {
      while (v > 0) {
        out.push_back(kAlpha[v % static_cast<std::uint64_t>(radix)]);
        v /= static_cast<std::uint64_t>(radix);
      }
      std::reverse(out.begin(), out.end());
    }
    if (static_cast<int>(out.size()) < min_len) {
      out.insert(out.begin(), static_cast<std::size_t>(min_len) - out.size(), '0');
    }
    return FormulaVal::FromStr(std::move(out));
  }
  if (fn == "decimal") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal tv = ctx.eval_arg(raw_args[0]);
    if (tv.IsError()) return tv;
    FormulaVal err;
    double rad_d = 0.0;
    if (!EvalNumArg(raw_args, 1, ctx, rad_d, err)) return err;
    const int radix = static_cast<int>(std::trunc(rad_d));
    if (radix < 2 || radix > 36) return FormulaVal::FromErr("#NUM!");
    const std::string raw_s = tv.AsString();
    const std::string_view s = TrimSv(raw_s);
    if (s.empty() || s.size() > 255) return FormulaVal::FromErr("#VALUE!");
    double acc = 0.0;
    for (char ch : s) {
      int d = -1;
      if (ch >= '0' && ch <= '9') d = ch - '0';
      else if (ch >= 'a' && ch <= 'z') d = 10 + (ch - 'a');
      else if (ch >= 'A' && ch <= 'Z') d = 10 + (ch - 'A');
      if (d < 0 || d >= radix) return FormulaVal::FromErr("#NUM!");
      acc = acc * static_cast<double>(radix) + static_cast<double>(d);
    }
    return std::isfinite(acc) ? FormulaVal::FromNum(acc) : FormulaVal::FromErr("#NUM!");
  }

  // Extended Text: NUMBERVALUE, VALUETOTEXT, ARRAYTOTEXT, UNICODE, UNICHAR, FIXED, DOLLAR, T, N, ENCODEURL
  if (fn == "numbervalue") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal tv = ctx.eval_arg(raw_args[0]);
    if (tv.IsError()) return tv;
    std::string dec_sep = ".";
    std::string grp_sep = ",";
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      dec_sep = ctx.eval_arg(raw_args[1]).AsString();
      if (!dec_sep.empty()) dec_sep.resize(1);
    }
    if (raw_args.size() >= 3 && !raw_args[2].empty()) {
      grp_sep = ctx.eval_arg(raw_args[2]).AsString();
      if (!grp_sep.empty()) grp_sep.resize(1);
    }
    if (dec_sep.empty() || dec_sep == grp_sep) return FormulaVal::FromErr("#VALUE!");
    std::string raw = tv.AsString();
    std::string clean;
    int pct_cnt = 0;
    bool seen_dec = false;
    for (char ch : raw) {
      if (ch == ' ' || ch == '\t') continue;
      if (!grp_sep.empty() && ch == grp_sep[0]) {
        if (seen_dec) return FormulaVal::FromErr("#VALUE!");
        continue;
      }
      if (ch == dec_sep[0]) {
        if (seen_dec) return FormulaVal::FromErr("#VALUE!");
        seen_dec = true;
        clean.push_back('.');
        continue;
      }
      if (ch == '%') {
        ++pct_cnt;
        continue;
      }
      clean.push_back(ch);
    }
    if (clean.empty()) return FormulaVal::FromNum(0.0);
    char* end = nullptr;
    double val = std::strtod(clean.c_str(), &end);
    if (end == clean.c_str() || *end != '\0' || !std::isfinite(val)) return FormulaVal::FromErr("#VALUE!");
    for (int i = 0; i < pct_cnt; ++i) val *= 0.01;
    return FormulaVal::FromNum(val);
  }
  if (fn == "valuetotext") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    int fmt = 0;
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      FormulaVal err;
      double fd = 0.0;
      if (!EvalNumArg(raw_args, 1, ctx, fd, err)) return err;
      fmt = static_cast<int>(std::trunc(fd));
      if (fmt != 0 && fmt != 1) return FormulaVal::FromErr("#VALUE!");
    }
    return FormulaVal::FromStr(ValueToTextImpl(v, fmt == 1));
  }
  if (fn == "arraytotext") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const auto mat = ctx.arg_to_matrix(raw_args[0]);
    int fmt = 0;
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      FormulaVal err;
      double fd = 0.0;
      if (!EvalNumArg(raw_args, 1, ctx, fd, err)) return err;
      fmt = static_cast<int>(std::trunc(fd));
      if (fmt != 0 && fmt != 1) return FormulaVal::FromErr("#VALUE!");
    }
    std::string out;
    if (fmt == 1) out.push_back('{');
    for (std::size_t r = 0; r < mat.size(); ++r) {
      if (r > 0) out += (fmt == 1 ? ";" : ", ");
      for (std::size_t c = 0; c < mat[r].size(); ++c) {
        if (c > 0) out += (fmt == 1 ? "," : ", ");
        out += ValueToTextImpl(mat[r][c], fmt == 1);
      }
    }
    if (fmt == 1) out.push_back('}');
    return FormulaVal::FromStr(std::move(out));
  }
  if (fn == "unicode") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    const auto cp = DecodeFirstUtf8CodePoint(v.AsString());
    if (!cp) return FormulaVal::FromErr("#VALUE!");
    return FormulaVal::FromNum(static_cast<double>(*cp));
  }
  if (fn == "unichar") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, n_d, err)) return err;
    const std::int64_t cp = static_cast<std::int64_t>(std::trunc(n_d));
    if (cp < 1 || cp > 0x10FFFF || (cp >= 0xD800 && cp <= 0xDFFF)) return FormulaVal::FromErr("#VALUE!");
    return FormulaVal::FromStr(EncodeUtf8CodePoint(static_cast<std::uint32_t>(cp)));
  }
  if (fn == "fixed" || fn == "dollar") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double n = 0.0, dec_d = 2.0;
    if (!EvalNumArg(raw_args, 0, ctx, n, err) || !EvalNumArg(raw_args, 1, ctx, dec_d, err, 2.0)) return err;
    const int dec = std::clamp(static_cast<int>(std::trunc(dec_d)), -15, 15);
    if (fn == "fixed") {
      bool no_commas = false;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) no_commas = ctx.eval_arg(raw_args[2]).AsBool();
      return FormulaVal::FromStr(FormatFixedNumber(n, dec, !no_commas));
    }
    const bool neg = n < -1e-12;
    const std::string mag_s = FormatFixedNumber(std::fabs(n), dec, true);
    return FormulaVal::FromStr(neg ? ("($" + mag_s + ")") : ("$" + mag_s));
  }
  if (fn == "t") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    return (v.kind == FormulaVal::Kind::String) ? v : FormulaVal::FromStr({});
  }
  if (fn == "n") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    if (v.kind == FormulaVal::Kind::Number) return v;
    if (v.kind == FormulaVal::Kind::Bool) return FormulaVal::FromNum(v.boolean ? 1.0 : 0.0);
    return FormulaVal::FromNum(0.0);
  }
  if (fn == "encodeurl") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    const std::string s = v.AsString();
    static constexpr char kHex[] = "0123456789ABCDEF";
    std::string out;
    out.reserve(s.size() * 2);
    for (unsigned char ch : s) {
      if ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') ||
          ch == '-' || ch == '_' || ch == '.' || ch == '~') {
        out.push_back(static_cast<char>(ch));
      } else {
        out.push_back('%');
        out.push_back(kHex[(ch >> 4) & 0x0FU]);
        out.push_back(kHex[ch & 0x0FU]);
      }
    }
    return FormulaVal::FromStr(std::move(out));
  }

  // Information functions: ISERR, ISNA, ISFORMULA, ISEVEN, ISODD, ISREF, ERROR.TYPE, TYPE, CELL
  if (fn == "iserr") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    return FormulaVal::FromBool(v.IsError() && v.str != "#N/A");
  }
  if (fn == "isna") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    return FormulaVal::FromBool(v.IsError() && v.str == "#N/A");
  }
  if (fn == "isformula") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const CellRangeSpec rng = ctx.parse_range(raw_args[0]);
    if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#VALUE!");
    const OfficeCell* c = rng.sheet->CellAt(rng.r1, rng.c1);
    return FormulaVal::FromBool(c != nullptr && !c->formula.empty());
  }
  if (fn == "iseven" || fn == "isodd") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    if (v.kind == FormulaVal::Kind::Bool) return FormulaVal::FromErr("#VALUE!");
    bool ok = false;
    const double n = v.AsNumber(ok);
    if (!ok) return FormulaVal::FromErr("#VALUE!");
    const std::int64_t iv = static_cast<std::int64_t>(std::trunc(n));
    const bool even = (iv % 2 == 0);
    return FormulaVal::FromBool(fn == "iseven" ? even : !even);
  }
  if (fn == "isref") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const CellRangeSpec rng = ctx.parse_range(raw_args[0]);
    return FormulaVal::FromBool(rng.valid && rng.sheet != nullptr);
  }
  if (fn == "error.type") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (!v.IsError()) return FormulaVal::FromErr("#N/A");
    if (v.str == "#NULL!") return FormulaVal::FromNum(1.0);
    if (v.str == "#DIV/0!") return FormulaVal::FromNum(2.0);
    if (v.str == "#VALUE!") return FormulaVal::FromNum(3.0);
    if (v.str == "#REF!") return FormulaVal::FromNum(4.0);
    if (v.str == "#NAME?") return FormulaVal::FromNum(5.0);
    if (v.str == "#NUM!") return FormulaVal::FromNum(6.0);
    if (v.str == "#N/A") return FormulaVal::FromNum(7.0);
    if (v.str == "#GETTING_DATA") return FormulaVal::FromNum(8.0);
    if (v.str == "#SPILL!") return FormulaVal::FromNum(9.0);
    if (v.str == "#CALC!") return FormulaVal::FromNum(14.0);
    return FormulaVal::FromErr("#N/A");
  }
  if (fn == "type") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsArray()) return FormulaVal::FromNum(64.0);
    switch (v.kind) {
      case FormulaVal::Kind::Number: return FormulaVal::FromNum(1.0);
      case FormulaVal::Kind::String: return FormulaVal::FromNum(2.0);
      case FormulaVal::Kind::Bool: return FormulaVal::FromNum(4.0);
      case FormulaVal::Kind::Error: return FormulaVal::FromNum(16.0);
      case FormulaVal::Kind::Lambda: return FormulaVal::FromNum(128.0);
    }
    return FormulaVal::FromNum(1.0);
  }
  if (fn == "cell") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal itv = ctx.eval_arg(raw_args[0]);
    if (itv.IsError()) return itv;
    const std::string info = ToLowerAscii(TrimSv(itv.AsString()));
    const Worksheet* ws = &ctx.sheet;
    std::uint32_t r = ctx.cur_row > 0 ? ctx.cur_row : 1;
    std::uint32_t c = ctx.cur_col > 0 ? ctx.cur_col : 1;
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      const CellRangeSpec rng = ctx.parse_range(raw_args[1]);
      if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#VALUE!");
      ws = rng.sheet;
      r = rng.r1;
      c = rng.c1;
    }
    const OfficeCell* cell = ws->CellAt(r, c);
    if (info == "address") {
      return FormulaVal::FromStr("$" + CellAddress::ColumnToLetters(c) + "$" + std::to_string(r));
    }
    if (info == "col") return FormulaVal::FromNum(static_cast<double>(c));
    if (info == "row") return FormulaVal::FromNum(static_cast<double>(r));
    if (info == "contents") return ctx.eval_cell_ref(ws, r, c);
    if (info == "type") {
      if (!cell || (cell->formula.empty() && cell->DisplayText().empty())) return FormulaVal::FromStr("b");
      const FormulaVal cv = ctx.eval_cell_ref(ws, r, c);
      return FormulaVal::FromStr(cv.kind == FormulaVal::Kind::String ? "l" : "v");
    }
    if (info == "format") return FormulaVal::FromStr(cell && !cell->number_format.empty() ? cell->number_format : "G");
    if (info == "protect") return FormulaVal::FromNum(cell ? (cell->locked ? 1.0 : 0.0) : 1.0);
    if (info == "width") return FormulaVal::FromNum(10.0);
    return FormulaVal::FromErr("#VALUE!");
  }

  // Database functions: DSUM, DAVERAGE, DCOUNT, DCOUNTA, DMAX, DMIN, DGET, DPRODUCT, DSTDEV, DSTDEVP, DVAR, DVARP
  if (fn == "dsum" || fn == "daverage" || fn == "dcount" || fn == "dcounta" || fn == "dmax" ||
      fn == "dmin" || fn == "dget" || fn == "dproduct" || fn == "dstdev" || fn == "dstdevp" ||
      fn == "dvar" || fn == "dvarp") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    const auto db = ctx.arg_to_matrix(raw_args[0]);
    const auto crit = ctx.arg_to_matrix(raw_args[2]);
    if (db.size() < 2 || db.front().empty() || crit.size() < 2 || crit.front().empty()) {
      return FormulaVal::FromErr("#VALUE!");
    }
    const std::size_t db_cols = db.front().size();
    const FormulaVal field_v = ctx.eval_arg(raw_args[1]);
    if (field_v.IsError()) return field_v;
    std::optional<std::size_t> target_col;
    if (field_v.kind == FormulaVal::Kind::Number) {
      const int idx = static_cast<int>(std::trunc(field_v.num));
      if (idx >= 1 && static_cast<std::size_t>(idx) <= db_cols) target_col = static_cast<std::size_t>(idx - 1);
    } else {
      const std::string flo = ToLowerAscii(TrimSv(field_v.AsString()));
      for (std::size_t c = 0; c < db_cols; ++c) {
        if (ToLowerAscii(TrimSv(db[0][c].AsString())) == flo) { target_col = c; break; }
      }
    }
    if (!target_col) return FormulaVal::FromErr("#VALUE!");

    // Map each criteria column header to its database column index
    std::vector<std::optional<std::size_t>> crit_col_map(crit.front().size(), std::nullopt);
    for (std::size_t cc = 0; cc < crit.front().size(); ++cc) {
      const std::string clo = ToLowerAscii(TrimSv(crit[0][cc].AsString()));
      for (std::size_t dc = 0; dc < db_cols; ++dc) {
        if (ToLowerAscii(TrimSv(db[0][dc].AsString())) == clo) { crit_col_map[cc] = dc; break; }
      }
    }

    const CellRangeSpec crit_rng = ctx.parse_range(raw_args[2]);
    std::vector<FormulaVal> matched_vals;
    std::vector<double> matched_nums;
    for (std::size_t dr = 1; dr < db.size(); ++dr) {
      bool row_matches = false;
      for (std::size_t cr = 1; cr < crit.size(); ++cr) {
        bool all_in_crit_row = true;
        for (std::size_t cc = 0; cc < crit[cr].size(); ++cc) {
          if (crit_rng.valid && crit_rng.sheet) {
            const OfficeCell* cc_cell = crit_rng.sheet->CellAt(
                crit_rng.r1 + static_cast<std::uint32_t>(cr), crit_rng.c1 + static_cast<std::uint32_t>(cc));
            if (!cc_cell || (cc_cell->formula.empty() && cc_cell->DisplayText().empty())) continue;
          }
          const FormulaVal& cv = crit[cr][cc];
          if (cv.kind == FormulaVal::Kind::String && cv.str.empty()) continue;
          if (!crit_col_map[cc].has_value()) { all_in_crit_row = false; break; }
          const FormulaVal& dv = db[dr][*crit_col_map[cc]];
          const bool empty = (dv.kind == FormulaVal::Kind::String && dv.str.empty());
          if (!ctx.match_criteria_val(dv, empty, cv)) { all_in_crit_row = false; break; }
        }
        if (all_in_crit_row) { row_matches = true; break; }
      }
      if (row_matches) {
        const FormulaVal& tv = db[dr][*target_col];
        matched_vals.push_back(tv);
        if (tv.kind == FormulaVal::Kind::Number && std::isfinite(tv.num)) matched_nums.push_back(tv.num);
      }
    }

    if (fn == "dget") {
      if (matched_vals.empty()) return FormulaVal::FromErr("#VALUE!");
      if (matched_vals.size() > 1) return FormulaVal::FromErr("#NUM!");
      return matched_vals[0];
    }
    if (fn == "dcount") return FormulaVal::FromNum(static_cast<double>(matched_nums.size()));
    if (fn == "dcounta") {
      std::size_t c = 0;
      for (const auto& v : matched_vals) if (!v.AsString().empty()) ++c;
      return FormulaVal::FromNum(static_cast<double>(c));
    }
    if (fn == "dsum") {
      double s = 0.0;
      for (double v : matched_nums) s += v;
      return FormulaVal::FromNum(s);
    }
    if (fn == "dproduct") {
      if (matched_nums.empty()) return FormulaVal::FromNum(0.0);
      double p = 1.0;
      for (double v : matched_nums) p *= v;
      return FormulaVal::FromNum(p);
    }
    if (matched_nums.empty()) {
      return (fn == "dmax" || fn == "dmin") ? FormulaVal::FromNum(0.0) : FormulaVal::FromErr("#DIV/0!");
    }
    if (fn == "dmax") return FormulaVal::FromNum(*std::max_element(matched_nums.begin(), matched_nums.end()));
    if (fn == "dmin") return FormulaVal::FromNum(*std::min_element(matched_nums.begin(), matched_nums.end()));
    double mean = 0.0;
    for (double v : matched_nums) mean += v;
    mean /= static_cast<double>(matched_nums.size());
    if (fn == "daverage") return FormulaVal::FromNum(mean);
    const bool sample = (fn == "dstdev" || fn == "dvar");
    if (sample && matched_nums.size() < 2) return FormulaVal::FromErr("#DIV/0!");
    double ss = 0.0;
    for (double v : matched_nums) ss += (v - mean) * (v - mean);
    const double var = ss / static_cast<double>(sample ? (matched_nums.size() - 1) : matched_nums.size());
    return FormulaVal::FromNum((fn == "dstdev" || fn == "dstdevp") ? std::sqrt(var) : var);
  }

  // Base conversions: DEC2HEX/HEX2DEC/DEC2BIN/BIN2DEC/DEC2OCT/OCT2DEC/BIN2HEX/HEX2BIN/BIN2OCT/OCT2BIN/OCT2HEX/HEX2OCT
  if (fn == "dec2hex" || fn == "dec2bin" || fn == "dec2oct" ||
      fn == "hex2dec" || fn == "bin2dec" || fn == "oct2dec" ||
      fn == "bin2hex" || fn == "hex2bin" || fn == "bin2oct" || fn == "oct2bin" ||
      fn == "oct2hex" || fn == "hex2oct") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    std::int64_t val = 0;
    if (fn.starts_with("dec2")) {
      FormulaVal err;
      double d = 0.0;
      if (!EvalNumArg(raw_args, 0, ctx, d, err)) return err;
      val = static_cast<std::int64_t>(std::trunc(d));
    } else {
      const FormulaVal v = ctx.eval_arg(raw_args[0]);
      if (v.IsError()) return v;
      const int in_radix = fn.starts_with("hex") ? 16 : (fn.starts_with("oct") ? 8 : 2);
      if (!ParseSignedBase(v.AsString(), in_radix, 10, val)) return FormulaVal::FromErr("#NUM!");
    }
    if (fn.ends_with("2dec")) return FormulaVal::FromNum(static_cast<double>(val));
    std::optional<int> places;
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      FormulaVal err;
      double pd = 0.0;
      if (!EvalNumArg(raw_args, 1, ctx, pd, err)) return err;
      places = static_cast<int>(std::trunc(pd));
    }
    const int out_radix = fn.ends_with("2hex") ? 16 : (fn.ends_with("2oct") ? 8 : 2);
    std::string out;
    if (!FormatSignedBase(val, out_radix, 10, places, out)) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromStr(std::move(out));
  }

  // Bitwise functions: BITAND, BITOR, BITXOR, BITLSHIFT, BITRSHIFT
  if (fn == "bitand" || fn == "bitor" || fn == "bitxor" || fn == "bitlshift" || fn == "bitrshift") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double a = 0.0, b = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, a, err) || !EvalNumArg(raw_args, 1, ctx, b, err)) return err;
    constexpr double kMaxBit48 = 281474976710655.0; // 2^48 - 1
    if (a < 0.0 || a > kMaxBit48 || std::floor(a) != a) return FormulaVal::FromErr("#NUM!");
    const std::uint64_t ua = static_cast<std::uint64_t>(a);
    if (fn == "bitlshift" || fn == "bitrshift") {
      if (std::fabs(b) > 53.0 || std::floor(b) != b) return FormulaVal::FromErr("#NUM!");
      const int shift = static_cast<int>(b);
      const int eff = (fn == "bitlshift") ? shift : -shift;
      std::uint64_t res = 0;
      if (eff >= 0) {
        if (eff >= 48 && ua != 0) return FormulaVal::FromErr("#NUM!");
        res = (eff >= 64) ? 0ULL : (ua << eff);
        if (res > static_cast<std::uint64_t>(kMaxBit48)) return FormulaVal::FromErr("#NUM!");
      } else {
        const int rsh = -eff;
        res = (rsh >= 64) ? 0ULL : (ua >> rsh);
      }
      return FormulaVal::FromNum(static_cast<double>(res));
    }
    if (b < 0.0 || b > kMaxBit48 || std::floor(b) != b) return FormulaVal::FromErr("#NUM!");
    const std::uint64_t ub = static_cast<std::uint64_t>(b);
    if (fn == "bitand") return FormulaVal::FromNum(static_cast<double>(ua & ub));
    if (fn == "bitor") return FormulaVal::FromNum(static_cast<double>(ua | ub));
    return FormulaVal::FromNum(static_cast<double>(ua ^ ub));
  }

  // CONVERT(number, from_unit, to_unit)
  if (fn == "convert") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double val = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, val, err)) return err;
    const FormulaVal fv = ctx.eval_arg(raw_args[1]);
    const FormulaVal tv = ctx.eval_arg(raw_args[2]);
    if (fv.IsError()) return fv;
    if (tv.IsError()) return tv;
    const std::string from_u = fv.AsString();
    const std::string to_u = tv.AsString();
    const UnitSpec* u1 = LookupUnit(from_u);
    const UnitSpec* u2 = LookupUnit(to_u);
    if (!u1 || !u2 || u1->group != u2->group) return FormulaVal::FromErr("#N/A");
    if (u1->group == UnitGroup::Temp) {
      double res = 0.0;
      if (!ConvertTemperature(val, from_u, to_u, res)) return FormulaVal::FromErr("#N/A");
      return FormulaVal::FromNum(res);
    }
    return FormulaVal::FromNum(val * u1->to_base / u2->to_base);
  }

  return std::nullopt;
}

} // namespace huxerui::office::internal
