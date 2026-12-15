#include "internal/formula_engine.h"

#include <algorithm>
#include <array>
#include <cctype>
#include <cmath>
#include <cstdint>
#include <cstdlib>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

namespace huxerui::office::internal {

namespace {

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

bool CollectNumericSeries(std::string_view arg, const FormulaEvalContext& ctx,
                          std::vector<double>& out, FormulaVal& err_out) {
  const auto mat = ctx.arg_to_matrix(arg);
  for (const auto& row : mat) {
    for (const auto& cell : row) {
      if (cell.IsError()) {
        err_out = cell;
        return false;
      }
      if (cell.kind == FormulaVal::Kind::Number && std::isfinite(cell.num)) {
        out.push_back(cell.num);
      } else if (cell.kind == FormulaVal::Kind::String && !cell.str.empty()) {
        bool ok = false;
        const double n = cell.AsNumber(ok);
        if (ok && std::isfinite(n)) out.push_back(n);
      }
    }
  }
  return true;
}

// Excel TVM formulas: pv*(1+r)^n + pmt*(1+r*type)*((1+r)^n - 1)/r + fv = 0
bool CalcPmt(double rate, double nper, double pv, double fv, int type, double& out) {
  if (std::fabs(nper) < 1e-12) return false;
  if (std::fabs(rate) < 1e-12) {
    out = -(pv + fv) / nper;
    return std::isfinite(out);
  }
  const double pvif = std::pow(1.0 + rate, nper);
  if (!std::isfinite(pvif) || std::fabs(pvif - 1.0) < 1e-18) return false;
  const double denom = (1.0 + rate * static_cast<double>(type)) * (pvif - 1.0);
  if (std::fabs(denom) < 1e-18) return false;
  out = -(pv * pvif + fv) * rate / denom;
  return std::isfinite(out);
}

bool CalcFv(double rate, double nper, double pmt, double pv, int type, double& out) {
  if (std::fabs(rate) < 1e-12) {
    out = -(pv + pmt * nper);
    return std::isfinite(out);
  }
  const double pvif = std::pow(1.0 + rate, nper);
  if (!std::isfinite(pvif)) return false;
  out = -(pv * pvif + pmt * (1.0 + rate * static_cast<double>(type)) * (pvif - 1.0) / rate);
  return std::isfinite(out);
}

bool CalcPv(double rate, double nper, double pmt, double fv, int type, double& out) {
  if (std::fabs(rate) < 1e-12) {
    out = -(fv + pmt * nper);
    return std::isfinite(out);
  }
  const double pvif = std::pow(1.0 + rate, nper);
  if (!std::isfinite(pvif) || std::fabs(pvif) < 1e-300) return false;
  out = -(fv + pmt * (1.0 + rate * static_cast<double>(type)) * (pvif - 1.0) / rate) / pvif;
  return std::isfinite(out);
}

bool CalcIpmtPpmt(double rate, double per, double nper, double pv, double fv, int type,
                  double& out_ipmt, double& out_ppmt) {
  if (per < 1.0 || per > nper + 1e-9 || nper <= 0.0) return false;
  double pmt = 0.0;
  if (!CalcPmt(rate, nper, pv, fv, type, pmt)) return false;
  if (type == 1 && std::fabs(per - 1.0) < 1e-9) {
    out_ipmt = 0.0;
    out_ppmt = pmt;
    return true;
  }
  double fv_prev = 0.0;
  if (type == 0) {
    if (!CalcFv(rate, per - 1.0, pmt, pv, 0, fv_prev)) return false;
    out_ipmt = fv_prev * rate;
  } else {
    if (!CalcFv(rate, per - 1.0, pmt, pv, 1, fv_prev)) return false;
    if (std::fabs(1.0 + rate) < 1e-15) return false;
    out_ipmt = (fv_prev / (1.0 + rate)) * rate;
  }
  out_ppmt = pmt - out_ipmt;
  return std::isfinite(out_ipmt) && std::isfinite(out_ppmt);
}

double CalcDdbSingle(double cost, double salvage, double life, double period, double factor) {
  double book = cost;
  const int full = static_cast<int>(std::floor(period));
  const double frac = period - static_cast<double>(full);
  double dep = 0.0;
  const double rate = std::min(1.0, factor / life);
  for (int p = 1; p <= full; ++p) {
    dep = std::min(book - salvage, book * rate);
    if (dep < 0.0) dep = 0.0;
    book -= dep;
  }
  if (frac > 1e-12) {
    const double next_dep = std::min(book - salvage, book * rate);
    dep = (next_dep > 0.0 ? next_dep : 0.0) * frac;
  }
  return dep;
}

double CalcVdbRange(double cost, double salvage, double life, double start_p, double end_p,
                    double factor, bool no_switch) {
  const int max_p = static_cast<int>(std::ceil(end_p));
  double book = cost;
  double total = 0.0;
  for (int p = 1; p <= max_p; ++p) {
    const double p0 = static_cast<double>(p - 1);
    const double p1 = static_cast<double>(p);
    double dep = std::min(book - salvage, book * (factor / life));
    if (dep < 0.0) dep = 0.0;
    if (!no_switch) {
      const double rem_life = life - p0;
      const double sln = (rem_life > 1e-12) ? ((book - salvage) / rem_life) : (book - salvage);
      if (sln > dep) dep = sln;
    }
    dep = std::min(std::max(0.0, book - salvage), dep);
    const double ov0 = std::max(p0, start_p);
    const double ov1 = std::min(p1, end_p);
    if (ov1 > ov0) total += dep * (ov1 - ov0);
    book -= dep;
  }
  return total;
}

// Day-of-week: 0=Mon, 1=Tue, ..., 5=Sat, 6=Sun (ISO weekday - 1)
int IsoWeekday0(std::int64_t serial) {
  int y = 0, m = 0, d = 0;
  CivilFromExcelSerial(static_cast<double>(serial), y, m, d);
  const std::int64_t z = DaysFromCivilDate(y, m, d);
  const int dow_sun0 = static_cast<int>((z >= -4 ? (z + 4) % 7 : (z + 5) % 7 + 6));
  return (dow_sun0 == 0) ? 6 : (dow_sun0 - 1);
}

bool DecodeWeekendMask(const FormulaVal& wk_val, std::array<bool, 7>& is_weekend) {
  is_weekend.fill(false);
  if (wk_val.kind == FormulaVal::Kind::String) {
    const std::string& s = wk_val.str;
    if (s.size() != 7) return false;
    int wk_count = 0;
    for (std::size_t i = 0; i < 7; ++i) {
      if (s[i] == '1') { is_weekend[i] = true; ++wk_count; }
      else if (s[i] == '0') { is_weekend[i] = false; }
      else return false;
    }
    return wk_count < 7;
  }
  bool ok = false;
  const int code = static_cast<int>(std::trunc(wk_val.AsNumber(ok)));
  if (!ok) return false;
  switch (code) {
    case 1: is_weekend[5] = is_weekend[6] = true; return true; // Sat, Sun
    case 2: is_weekend[6] = is_weekend[0] = true; return true; // Sun, Mon
    case 3: is_weekend[0] = is_weekend[1] = true; return true; // Mon, Tue
    case 4: is_weekend[1] = is_weekend[2] = true; return true; // Tue, Wed
    case 5: is_weekend[2] = is_weekend[3] = true; return true; // Wed, Thu
    case 6: is_weekend[3] = is_weekend[4] = true; return true; // Thu, Fri
    case 7: is_weekend[4] = is_weekend[5] = true; return true; // Fri, Sat
    case 11: is_weekend[6] = true; return true; // Sun
    case 12: is_weekend[0] = true; return true; // Mon
    case 13: is_weekend[1] = true; return true; // Tue
    case 14: is_weekend[2] = true; return true; // Wed
    case 15: is_weekend[3] = true; return true; // Thu
    case 16: is_weekend[4] = true; return true; // Fri
    case 17: is_weekend[5] = true; return true; // Sat
    default: return false;
  }
}

bool CollectHolidays(std::string_view arg, const FormulaEvalContext& ctx,
                     std::unordered_set<std::int64_t>& holidays, FormulaVal& err_out) {
  std::vector<double> vals;
  if (!CollectNumericSeries(arg, ctx, vals, err_out)) return false;
  for (double v : vals) holidays.insert(static_cast<std::int64_t>(std::floor(v)));
  return true;
}

bool IsLeapYear(int y) {
  return (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0);
}

int IsoWeekNumber(int y, int m, int d) {
  const std::int64_t z = DaysFromCivilDate(y, m, d);
  const int dow_sun0 = static_cast<int>((z >= -4 ? (z + 4) % 7 : (z + 5) % 7 + 6));
  const int iso_dow = (dow_sun0 == 0) ? 7 : dow_sun0; // Mon=1..Sun=7
  // Thursday of the same ISO week determines the ISO year
  const std::int64_t thu_z = z + (4 - iso_dow);
  int ty = 0, tm = 0, td = 0;
  CivilFromExcelSerial(static_cast<double>(thu_z + 25569), ty, tm, td);
  const std::int64_t jan1_z = DaysFromCivilDate(ty, 1, 1);
  return static_cast<int>((thu_z - jan1_z) / 7) + 1;
}

int MonthNameToInt(std::string_view tok) {
  const std::string lo = ToLowerAscii(tok);
  static constexpr const char* kShort[12] = {
      "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"};
  static constexpr const char* kFull[12] = {
      "january", "february", "march", "april", "may", "june",
      "july", "august", "september", "october", "november", "december"};
  for (int i = 0; i < 12; ++i) {
    if (lo == kShort[i] || lo == kFull[i]) return i + 1;
  }
  return 0;
}

bool ParseDateText(std::string_view text, int& out_y, int& out_m, int& out_d) {
  text = TrimSv(text);
  if (text.empty()) return false;

  // Strip optional trailing time portion after space/T if ISO-like
  if (const std::size_t tpos = text.find('T'); tpos != std::string_view::npos && tpos >= 8) {
    text = text.substr(0, tpos);
  }

  // Chinese date format: YYYY年M月D日
  const std::string s(text);
  const std::size_t pos_y = s.find("\xE5\xB9\xB4");
  const std::size_t pos_m = s.find("\xE6\x9C\x88");
  if (pos_y != std::string::npos && pos_m != std::string::npos && pos_m > pos_y + 3) {
    const std::size_t pos_d = s.find("\xE6\x97\xA5", pos_m + 3);
    const std::string ys = s.substr(0, pos_y);
    const std::string ms = s.substr(pos_y + 3, pos_m - (pos_y + 3));
    const std::string ds = (pos_d != std::string::npos) ? s.substr(pos_m + 3, pos_d - (pos_m + 3))
                                                        : s.substr(pos_m + 3);
    char* e1 = nullptr; char* e2 = nullptr; char* e3 = nullptr;
    const long y = std::strtol(ys.c_str(), &e1, 10);
    const long m = std::strtol(ms.c_str(), &e2, 10);
    const long d = std::strtol(ds.c_str(), &e3, 10);
    if (e1 != ys.c_str() && e2 != ms.c_str() && e3 != ds.c_str() &&
        y >= 1900 && y <= 9999 && m >= 1 && m <= 12 && d >= 1 && d <= DaysInMonth(static_cast<int>(y), static_cast<int>(m))) {
      out_y = static_cast<int>(y); out_m = static_cast<int>(m); out_d = static_cast<int>(d);
      return true;
    }
  }

  // Split by '-', '/', ' ', ','
  std::vector<std::string> parts;
  std::string cur;
  for (char ch : text) {
    if (ch == '-' || ch == '/' || ch == ' ' || ch == ',') {
      if (!cur.empty()) { parts.push_back(cur); cur.clear(); }
    } else {
      cur.push_back(ch);
    }
  }
  if (!cur.empty()) parts.push_back(cur);
  if (parts.size() < 3) return false;

  auto parse_int = [](const std::string& p, int& v) -> bool {
    if (p.empty()) return false;
    char* end = nullptr;
    const long lv = std::strtol(p.c_str(), &end, 10);
    if (end == p.c_str() || *end != '\0') return false;
    v = static_cast<int>(lv);
    return true;
  };

  int a = 0, b = 0, c = 0;
  if (parse_int(parts[0], a) && parse_int(parts[1], b) && parse_int(parts[2], c)) {
    if (a >= 1000) {
      out_y = a; out_m = b; out_d = c;
    } else if (c >= 1000) {
      // MM/DD/YYYY (or DD/MM/YYYY if first > 12)
      out_y = c;
      if (a > 12 && b <= 12) { out_d = a; out_m = b; }
      else { out_m = a; out_d = b; }
    } else {
      return false;
    }
    return out_y >= 1900 && out_y <= 9999 && out_m >= 1 && out_m <= 12 &&
           out_d >= 1 && out_d <= DaysInMonth(out_y, out_m);
  }
  // DD-Mon-YYYY
  if (parse_int(parts[0], a) && MonthNameToInt(parts[1]) > 0 && parse_int(parts[2], c)) {
    out_y = c; out_m = MonthNameToInt(parts[1]); out_d = a;
    return out_y >= 1900 && out_y <= 9999 && out_d >= 1 && out_d <= DaysInMonth(out_y, out_m);
  }
  // Mon DD, YYYY
  if (MonthNameToInt(parts[0]) > 0 && parse_int(parts[1], b) && parse_int(parts[2], c)) {
    out_y = c; out_m = MonthNameToInt(parts[0]); out_d = b;
    return out_y >= 1900 && out_y <= 9999 && out_d >= 1 && out_d <= DaysInMonth(out_y, out_m);
  }
  return false;
}

bool ParseTimeText(std::string_view text, double& out_frac) {
  text = TrimSv(text);
  if (text.empty()) return false;
  // If string contains a date + space + time, take the time tail
  if (const std::size_t colon = text.find(':'); colon != std::string_view::npos) {
    std::size_t start = colon;
    while (start > 0 && std::isdigit(static_cast<unsigned char>(text[start - 1]))) --start;
    text = TrimSv(text.substr(start));
  } else {
    return false;
  }

  std::string s = ToLowerAscii(text);
  bool has_am = false, has_pm = false;
  if (s.ends_with("am")) { has_am = true; s.resize(s.size() - 2); }
  else if (s.ends_with("pm")) { has_pm = true; s.resize(s.size() - 2); }
  const std::string_view t = TrimSv(s);

  std::vector<std::string> parts;
  std::size_t pos = 0;
  while (pos <= t.size()) {
    const std::size_t c = t.find(':', pos);
    if (c == std::string_view::npos) { parts.emplace_back(TrimSv(t.substr(pos))); break; }
    parts.emplace_back(TrimSv(t.substr(pos, c - pos)));
    pos = c + 1;
  }
  if (parts.size() < 2 || parts.size() > 3) return false;
  char* e1 = nullptr; char* e2 = nullptr; char* e3 = nullptr;
  double h = std::strtod(parts[0].c_str(), &e1);
  double m = std::strtod(parts[1].c_str(), &e2);
  double sec = (parts.size() == 3) ? std::strtod(parts[2].c_str(), &e3) : 0.0;
  if (e1 == parts[0].c_str() || *e1 != '\0' || e2 == parts[1].c_str() || *e2 != '\0') return false;
  if (parts.size() == 3 && (e3 == parts[2].c_str() || *e3 != '\0')) return false;
  if (h < 0.0 || m < 0.0 || m >= 60.0 || sec < 0.0 || sec >= 60.0) return false;

  if (has_am || has_pm) {
    if (h < 1.0 || h > 12.0) return false;
    if (has_am && std::fabs(h - 12.0) < 1e-9) h = 0.0;
    else if (has_pm && h < 12.0) h += 12.0;
  } else if (h >= 24.0) {
    h = std::fmod(h, 24.0);
  }
  out_frac = (h * 3600.0 + m * 60.0 + sec) / 86400.0;
  return true;
}

double Days360Calc(double s1, double s2, bool european) {
  int y1 = 0, m1 = 0, d1 = 0, y2 = 0, m2 = 0, d2 = 0;
  CivilFromExcelSerial(std::floor(s1), y1, m1, d1);
  CivilFromExcelSerial(std::floor(s2), y2, m2, d2);
  if (european) {
    if (d1 == 31) d1 = 30;
    if (d2 == 31) d2 = 30;
  } else {
    const bool s1_feb_end = (m1 == 2 && d1 == DaysInMonth(y1, 2));
    const bool s2_feb_end = (m2 == 2 && d2 == DaysInMonth(y2, 2));
    if (s1_feb_end) d1 = 30;
    if (d1 == 31) d1 = 30;
    if (d2 == 31 && d1 >= 30) d2 = 30;
    if (s1_feb_end && s2_feb_end) d2 = 30;
  }
  return static_cast<double>((y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1));
}

} // namespace

std::optional<FormulaVal> TryEvalFinancialDateFunction(std::string_view fn,
                                                       const std::vector<std::string_view>& raw_args,
                                                       const FormulaEvalContext& ctx) {
  // Upgraded TVM: PMT / PV / FV (full 5-arg support including type=0/1 and omitted optional args)
  if (fn == "pmt" || fn == "pv" || fn == "fv") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double a0 = 0.0, a1 = 0.0, a2 = 0.0, a3 = 0.0, type_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, a0, err) || !EvalNumArg(raw_args, 1, ctx, a1, err) ||
        !EvalNumArg(raw_args, 2, ctx, a2, err) || !EvalNumArg(raw_args, 3, ctx, a3, err, 0.0) ||
        !EvalNumArg(raw_args, 4, ctx, type_d, err, 0.0)) {
      return err;
    }
    const int type = (std::fabs(type_d) > 1e-12) ? 1 : 0;
    double res = 0.0;
    bool ok = false;
    if (fn == "pmt") ok = CalcPmt(a0, a1, a2, a3, type, res);
    else if (fn == "pv") ok = CalcPv(a0, a1, a2, a3, type, res);
    else ok = CalcFv(a0, a1, a2, a3, type, res);
    return ok ? FormulaVal::FromNum(res) : FormulaVal::FromErr("#NUM!");
  }

  // NPER(rate, pmt, pv, [fv=0], [type=0])
  if (fn == "nper") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double rate = 0.0, pmt = 0.0, pv = 0.0, fv = 0.0, type_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, rate, err) || !EvalNumArg(raw_args, 1, ctx, pmt, err) ||
        !EvalNumArg(raw_args, 2, ctx, pv, err) || !EvalNumArg(raw_args, 3, ctx, fv, err, 0.0) ||
        !EvalNumArg(raw_args, 4, ctx, type_d, err, 0.0)) {
      return err;
    }
    const int type = (std::fabs(type_d) > 1e-12) ? 1 : 0;
    if (std::fabs(rate) < 1e-12) {
      if (std::fabs(pmt) < 1e-18) return FormulaVal::FromErr("#DIV/0!");
      return FormulaVal::FromNum(-(pv + fv) / pmt);
    }
    if (rate <= -1.0) return FormulaVal::FromErr("#NUM!");
    const double adj = pmt * (1.0 + rate * static_cast<double>(type)) / rate;
    const double num = adj - fv;
    const double den = pv + adj;
    if (std::fabs(den) < 1e-18 || (num / den) <= 0.0) return FormulaVal::FromErr("#NUM!");
    const double res = std::log(num / den) / std::log(1.0 + rate);
    return std::isfinite(res) ? FormulaVal::FromNum(res) : FormulaVal::FromErr("#NUM!");
  }

  // RATE(nper, pmt, pv, [fv=0], [type=0], [guess=0.1])
  if (fn == "rate") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double nper = 0.0, pmt = 0.0, pv = 0.0, fv = 0.0, type_d = 0.0, guess = 0.1;
    if (!EvalNumArg(raw_args, 0, ctx, nper, err) || !EvalNumArg(raw_args, 1, ctx, pmt, err) ||
        !EvalNumArg(raw_args, 2, ctx, pv, err) || !EvalNumArg(raw_args, 3, ctx, fv, err, 0.0) ||
        !EvalNumArg(raw_args, 4, ctx, type_d, err, 0.0) || !EvalNumArg(raw_args, 5, ctx, guess, err, 0.1)) {
      return err;
    }
    if (nper <= 0.0) return FormulaVal::FromErr("#NUM!");
    const double type = (std::fabs(type_d) > 1e-12) ? 1.0 : 0.0;
    auto eval_f = [&](double r) {
      if (std::fabs(r) < 1e-12) return pv + pmt * nper + fv;
      const double t1 = std::pow(1.0 + r, nper);
      return pv * t1 + pmt * (1.0 + r * type) * (t1 - 1.0) / r + fv;
    };
    double r = guess;
    for (int iter = 0; iter < 100; ++iter) {
      if (!std::isfinite(r) || r <= -0.999999) return FormulaVal::FromErr("#NUM!");
      const double y = eval_f(r);
      if (std::fabs(y) < 1e-9) return FormulaVal::FromNum(r);
      const double h = std::max(1e-7, std::fabs(r) * 1e-6);
      const double dy = (eval_f(r + h) - eval_f(r - h)) / (2.0 * h);
      if (!std::isfinite(dy) || std::fabs(dy) < 1e-18) return FormulaVal::FromErr("#NUM!");
      double step = y / dy;
      if (std::fabs(step) > 0.5) step = (step > 0.0 ? 0.5 : -0.5);
      r -= step;
      if (std::fabs(step) < 1e-11 && std::fabs(eval_f(r)) < 1e-6) return FormulaVal::FromNum(r);
    }
    return (std::isfinite(r) && std::fabs(eval_f(r)) < 1e-5) ? FormulaVal::FromNum(r)
                                                              : FormulaVal::FromErr("#NUM!");
  }

  // IPMT / PPMT(rate, per, nper, pv, [fv=0], [type=0])
  if (fn == "ipmt" || fn == "ppmt") {
    if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double rate = 0.0, per = 0.0, nper = 0.0, pv = 0.0, fv = 0.0, type_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, rate, err) || !EvalNumArg(raw_args, 1, ctx, per, err) ||
        !EvalNumArg(raw_args, 2, ctx, nper, err) || !EvalNumArg(raw_args, 3, ctx, pv, err) ||
        !EvalNumArg(raw_args, 4, ctx, fv, err, 0.0) || !EvalNumArg(raw_args, 5, ctx, type_d, err, 0.0)) {
      return err;
    }
    const int type = (std::fabs(type_d) > 1e-12) ? 1 : 0;
    double ipmt = 0.0, ppmt = 0.0;
    if (!CalcIpmtPpmt(rate, per, nper, pv, fv, type, ipmt, ppmt)) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromNum(fn == "ipmt" ? ipmt : ppmt);
  }

  // CUMIPMT / CUMPRINC(rate, nper, pv, start_period, end_period, type)
  if (fn == "cumipmt" || fn == "cumprinc") {
    if (raw_args.size() < 6) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double rate = 0.0, nper = 0.0, pv = 0.0, sp_d = 0.0, ep_d = 0.0, type_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, rate, err) || !EvalNumArg(raw_args, 1, ctx, nper, err) ||
        !EvalNumArg(raw_args, 2, ctx, pv, err) || !EvalNumArg(raw_args, 3, ctx, sp_d, err) ||
        !EvalNumArg(raw_args, 4, ctx, ep_d, err) || !EvalNumArg(raw_args, 5, ctx, type_d, err)) {
      return err;
    }
    const int sp = static_cast<int>(std::trunc(sp_d));
    const int ep = static_cast<int>(std::trunc(ep_d));
    const int type = static_cast<int>(std::trunc(type_d));
    if (rate <= 0.0 || nper <= 0.0 || pv <= 0.0 || sp < 1 || ep < sp || ep > static_cast<int>(std::floor(nper)) ||
        (type != 0 && type != 1) || (ep - sp) > 100000) {
      return FormulaVal::FromErr("#NUM!");
    }
    double total = 0.0;
    for (int p = sp; p <= ep; ++p) {
      double ipmt = 0.0, ppmt = 0.0;
      if (!CalcIpmtPpmt(rate, static_cast<double>(p), nper, pv, 0.0, type, ipmt, ppmt)) {
        return FormulaVal::FromErr("#NUM!");
      }
      total += (fn == "cumipmt") ? ipmt : ppmt;
    }
    return FormulaVal::FromNum(total);
  }

  // MIRR(values, finance_rate, reinvest_rate)
  if (fn == "mirr") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<double> cfs;
    double fin_r = 0.0, reinv_r = 0.0;
    if (!CollectNumericSeries(raw_args[0], ctx, cfs, err) ||
        !EvalNumArg(raw_args, 1, ctx, fin_r, err) || !EvalNumArg(raw_args, 2, ctx, reinv_r, err)) {
      return err;
    }
    if (cfs.size() < 2) return FormulaVal::FromErr("#DIV/0!");
    if (fin_r <= -1.0 || reinv_r <= -1.0) return FormulaVal::FromErr("#DIV/0!");
    double fv_pos = 0.0, pv_neg = 0.0;
    bool has_pos = false, has_neg = false;
    const std::size_t n = cfs.size();
    for (std::size_t i = 0; i < n; ++i) {
      if (cfs[i] > 0.0) {
        has_pos = true;
        fv_pos += cfs[i] * std::pow(1.0 + reinv_r, static_cast<double>(n - 1 - i));
      } else if (cfs[i] < 0.0) {
        has_neg = true;
        pv_neg += cfs[i] / std::pow(1.0 + fin_r, static_cast<double>(i));
      }
    }
    if (!has_pos || !has_neg || std::fabs(pv_neg) < 1e-18) return FormulaVal::FromErr("#DIV/0!");
    const double res = std::pow(-fv_pos / pv_neg, 1.0 / static_cast<double>(n - 1)) - 1.0;
    return std::isfinite(res) ? FormulaVal::FromNum(res) : FormulaVal::FromErr("#NUM!");
  }

  // EFFECT(nominal_rate, npery) / NOMINAL(effect_rate, npery)
  if (fn == "effect" || fn == "nominal") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double rate = 0.0, npery_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, rate, err) || !EvalNumArg(raw_args, 1, ctx, npery_d, err)) return err;
    const double npery = std::trunc(npery_d);
    if (rate <= 0.0 || npery < 1.0) return FormulaVal::FromErr("#NUM!");
    if (fn == "effect") {
      return FormulaVal::FromNum(std::pow(1.0 + rate / npery, npery) - 1.0);
    }
    return FormulaVal::FromNum(npery * (std::pow(1.0 + rate, 1.0 / npery) - 1.0));
  }

  // DDB(cost, salvage, life, period, [factor=2])
  if (fn == "ddb") {
    if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double cost = 0.0, salvage = 0.0, life = 0.0, period = 0.0, factor = 2.0;
    if (!EvalNumArg(raw_args, 0, ctx, cost, err) || !EvalNumArg(raw_args, 1, ctx, salvage, err) ||
        !EvalNumArg(raw_args, 2, ctx, life, err) || !EvalNumArg(raw_args, 3, ctx, period, err) ||
        !EvalNumArg(raw_args, 4, ctx, factor, err, 2.0)) {
      return err;
    }
    if (cost < 0.0 || salvage < 0.0 || life <= 0.0 || period <= 0.0 || period > life + 1e-9 || factor <= 0.0) {
      return FormulaVal::FromErr("#NUM!");
    }
    return FormulaVal::FromNum(CalcDdbSingle(cost, salvage, life, period, factor));
  }

  // SYD(cost, salvage, life, per)
  if (fn == "syd") {
    if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double cost = 0.0, salvage = 0.0, life = 0.0, per = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, cost, err) || !EvalNumArg(raw_args, 1, ctx, salvage, err) ||
        !EvalNumArg(raw_args, 2, ctx, life, err) || !EvalNumArg(raw_args, 3, ctx, per, err)) {
      return err;
    }
    if (life <= 0.0 || per <= 0.0 || per > life + 1e-9) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromNum((cost - salvage) * (life - per + 1.0) * 2.0 / (life * (life + 1.0)));
  }

  // DB(cost, salvage, life, period, [month=12])
  if (fn == "db") {
    if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double cost = 0.0, salvage = 0.0, life = 0.0, period_d = 0.0, month_d = 12.0;
    if (!EvalNumArg(raw_args, 0, ctx, cost, err) || !EvalNumArg(raw_args, 1, ctx, salvage, err) ||
        !EvalNumArg(raw_args, 2, ctx, life, err) || !EvalNumArg(raw_args, 3, ctx, period_d, err) ||
        !EvalNumArg(raw_args, 4, ctx, month_d, err, 12.0)) {
      return err;
    }
    const int period = static_cast<int>(std::trunc(period_d));
    const int month = static_cast<int>(std::trunc(month_d));
    const int life_i = static_cast<int>(std::trunc(life));
    if (cost < 0.0 || salvage < 0.0 || life_i <= 0 || period < 1 || month < 1 || month > 12 ||
        (month == 12 ? period > life_i : period > life_i + 1)) {
      return FormulaVal::FromErr("#NUM!");
    }
    if (cost < 1e-15) return FormulaVal::FromNum(0.0);
    const double raw_rate = 1.0 - std::pow(salvage / cost, 1.0 / life);
    const double rate = std::round(raw_rate * 1000.0) / 1000.0;
    double total = 0.0;
    double dep = 0.0;
    for (int p = 1; p <= period; ++p) {
      if (p == 1) dep = cost * rate * static_cast<double>(month) / 12.0;
      else if (p == life_i + 1) dep = (cost - total) * rate * static_cast<double>(12 - month) / 12.0;
      else dep = (cost - total) * rate;
      total += dep;
    }
    return FormulaVal::FromNum(dep);
  }

  // VDB(cost, salvage, life, start_period, end_period, [factor=2], [no_switch=FALSE])
  if (fn == "vdb") {
    if (raw_args.size() < 5) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double cost = 0.0, salvage = 0.0, life = 0.0, sp = 0.0, ep = 0.0, factor = 2.0;
    if (!EvalNumArg(raw_args, 0, ctx, cost, err) || !EvalNumArg(raw_args, 1, ctx, salvage, err) ||
        !EvalNumArg(raw_args, 2, ctx, life, err) || !EvalNumArg(raw_args, 3, ctx, sp, err) ||
        !EvalNumArg(raw_args, 4, ctx, ep, err) || !EvalNumArg(raw_args, 5, ctx, factor, err, 2.0)) {
      return err;
    }
    bool no_switch = false;
    if (raw_args.size() >= 7 && !raw_args[6].empty()) no_switch = ctx.eval_arg(raw_args[6]).AsBool();
    if (cost < 0.0 || salvage < 0.0 || life <= 0.0 || sp < 0.0 || ep < sp || ep > life + 1e-9 || factor <= 0.0) {
      return FormulaVal::FromErr("#NUM!");
    }
    return FormulaVal::FromNum(CalcVdbRange(cost, salvage, life, sp, ep, factor, no_switch));
  }

  // FVSCHEDULE(principal, schedule)
  if (fn == "fvschedule") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double principal = 0.0;
    std::vector<double> rates;
    if (!EvalNumArg(raw_args, 0, ctx, principal, err) || !CollectNumericSeries(raw_args[1], ctx, rates, err)) {
      return err;
    }
    double val = principal;
    for (double r : rates) val *= (1.0 + r);
    return std::isfinite(val) ? FormulaVal::FromNum(val) : FormulaVal::FromErr("#NUM!");
  }

  // WORKDAY(start_date, days, [holidays]) / WORKDAY.INTL(start_date, days, [weekend=1], [holidays])
  if (fn == "workday" || fn == "workday.intl") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double start_d = 0.0, days_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, start_d, err) || !EvalNumArg(raw_args, 1, ctx, days_d, err)) return err;
    std::array<bool, 7> is_weekend{};
    is_weekend[5] = is_weekend[6] = true; // default Sat/Sun
    std::size_t hol_idx = 2;
    if (fn == "workday.intl") {
      hol_idx = 3;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        const FormulaVal wk_v = ctx.eval_arg(raw_args[2]);
        if (wk_v.IsError()) return wk_v;
        if (!DecodeWeekendMask(wk_v, is_weekend)) return FormulaVal::FromErr("#VALUE!");
      }
    }
    std::unordered_set<std::int64_t> holidays;
    if (raw_args.size() > hol_idx && !raw_args[hol_idx].empty()) {
      if (!CollectHolidays(raw_args[hol_idx], ctx, holidays, err)) return err;
    }
    std::int64_t cur = static_cast<std::int64_t>(std::floor(start_d));
    const std::int64_t steps = static_cast<std::int64_t>(std::trunc(days_d));
    if (std::llabs(steps) > 1'000'000) return FormulaVal::FromErr("#NUM!");
    const std::int64_t dir = (steps >= 0) ? 1 : -1;
    std::int64_t rem = std::llabs(steps);
    while (rem > 0) {
      cur += dir;
      if (!is_weekend[static_cast<std::size_t>(IsoWeekday0(cur))] && !holidays.contains(cur)) --rem;
    }
    return FormulaVal::FromNum(static_cast<double>(cur));
  }

  // NETWORKDAYS(start_date, end_date, [holidays]) / NETWORKDAYS.INTL(start_date, end_date, [weekend=1], [holidays])
  if (fn == "networkdays" || fn == "networkdays.intl") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double f0 = 0.0, f1 = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, f0, err) || !EvalNumArg(raw_args, 1, ctx, f1, err)) return err;
    if (std::fabs(f0) > 10'000'000.0 || std::fabs(f1) > 10'000'000.0) return FormulaVal::FromErr("#VALUE!");
    std::array<bool, 7> is_weekend{};
    is_weekend[5] = is_weekend[6] = true;
    std::size_t hol_idx = 2;
    if (fn == "networkdays.intl") {
      hol_idx = 3;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        const FormulaVal wk_v = ctx.eval_arg(raw_args[2]);
        if (wk_v.IsError()) return wk_v;
        if (!DecodeWeekendMask(wk_v, is_weekend)) return FormulaVal::FromErr("#VALUE!");
      }
    }
    std::unordered_set<std::int64_t> holidays;
    if (raw_args.size() > hol_idx && !raw_args[hol_idx].empty()) {
      if (!CollectHolidays(raw_args[hol_idx], ctx, holidays, err)) return err;
    }
    std::int64_t d0 = static_cast<std::int64_t>(std::floor(f0));
    std::int64_t d1 = static_cast<std::int64_t>(std::floor(f1));
    const int sign = (d1 >= d0) ? 1 : -1;
    if (d1 < d0) std::swap(d0, d1);
    const std::int64_t total_days = d1 - d0 + 1;
    std::int64_t work_per_week = 0;
    for (bool w : is_weekend) if (!w) ++work_per_week;
    std::int64_t workdays = (total_days / 7) * work_per_week;
    const std::int64_t rem = total_days % 7;
    for (std::int64_t off = 0; off < rem; ++off) {
      if (!is_weekend[static_cast<std::size_t>(IsoWeekday0(d0 + off))]) ++workdays;
    }
    for (std::int64_t h : holidays) {
      if (h >= d0 && h <= d1 && !is_weekend[static_cast<std::size_t>(IsoWeekday0(h))]) --workdays;
    }
    return FormulaVal::FromNum(static_cast<double>(workdays * sign));
  }

  // WEEKNUM(serial_number, [return_type=1]) / ISOWEEKNUM(date)
  if (fn == "weeknum" || fn == "isoweeknum") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double ser = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, ser, err)) return err;
    int y = 0, m = 0, d = 0;
    CivilFromExcelSerial(std::floor(ser), y, m, d);
    if (fn == "isoweeknum") {
      return FormulaVal::FromNum(static_cast<double>(IsoWeekNumber(y, m, d)));
    }
    double rt_d = 1.0;
    if (!EvalNumArg(raw_args, 1, ctx, rt_d, err, 1.0)) return err;
    const int rt = static_cast<int>(std::trunc(rt_d));
    if (rt == 21) return FormulaVal::FromNum(static_cast<double>(IsoWeekNumber(y, m, d)));
    int week_start_sun0 = -1; // 0=Sun, 1=Mon, ..., 6=Sat
    if (rt == 1 || rt == 17) week_start_sun0 = 0;
    else if (rt == 2 || rt == 11) week_start_sun0 = 1;
    else if (rt >= 12 && rt <= 16) week_start_sun0 = rt - 10;
    else return FormulaVal::FromErr("#NUM!");

    const std::int64_t z = DaysFromCivilDate(y, m, d);
    const std::int64_t jan1 = DaysFromCivilDate(y, 1, 1);
    const int jan1_dow = static_cast<int>((jan1 >= -4 ? (jan1 + 4) % 7 : (jan1 + 5) % 7 + 6));
    const int offset = (jan1_dow - week_start_sun0 + 7) % 7;
    const int wk = static_cast<int>((z - jan1 + offset) / 7) + 1;
    return FormulaVal::FromNum(static_cast<double>(wk));
  }

  // DAYS360(start_date, end_date, [method=FALSE])
  if (fn == "days360") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double s1 = 0.0, s2 = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, s1, err) || !EvalNumArg(raw_args, 1, ctx, s2, err)) return err;
    bool european = false;
    if (raw_args.size() >= 3 && !raw_args[2].empty()) european = ctx.eval_arg(raw_args[2]).AsBool();
    return FormulaVal::FromNum(Days360Calc(s1, s2, european));
  }

  // YEARFRAC(start_date, end_date, [basis=0])
  if (fn == "yearfrac") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double s1 = 0.0, s2 = 0.0, basis_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, s1, err) || !EvalNumArg(raw_args, 1, ctx, s2, err) ||
        !EvalNumArg(raw_args, 2, ctx, basis_d, err, 0.0)) {
      return err;
    }
    const int basis = static_cast<int>(std::trunc(basis_d));
    if (basis < 0 || basis > 4) return FormulaVal::FromErr("#NUM!");
    double d0 = std::floor(s1), d1 = std::floor(s2);
    if (d0 > d1) std::swap(d0, d1);
    const double actual_days = d1 - d0;
    if (basis == 0) return FormulaVal::FromNum(Days360Calc(d0, d1, false) / 360.0);
    if (basis == 2) return FormulaVal::FromNum(actual_days / 360.0);
    if (basis == 3) return FormulaVal::FromNum(actual_days / 365.0);
    if (basis == 4) return FormulaVal::FromNum(Days360Calc(d0, d1, true) / 360.0);
    // basis == 1: Actual/Actual (Excel rules)
    int y1 = 0, m1 = 0, day1 = 0, y2 = 0, m2 = 0, day2 = 0;
    CivilFromExcelSerial(d0, y1, m1, day1);
    CivilFromExcelSerial(d1, y2, m2, day2);
    if (y1 == y2) {
      return FormulaVal::FromNum(actual_days / (IsLeapYear(y1) ? 366.0 : 365.0));
    }
    if (y2 == y1 + 1 && (m2 < m1 || (m2 == m1 && day2 <= day1))) {
      // Spans <= 1 year across two calendar years: check whether Feb 29 falls inside [d0, d1]
      bool includes_feb29 = false;
      if (IsLeapYear(y1) && (m1 < 2 || (m1 == 2 && day1 <= 29))) includes_feb29 = true;
      if (IsLeapYear(y2) && (m2 > 2 || (m2 == 2 && day2 == 29))) includes_feb29 = true;
      return FormulaVal::FromNum(actual_days / (includes_feb29 ? 366.0 : 365.0));
    }
    double total_year_days = 0.0;
    for (int y = y1; y <= y2; ++y) total_year_days += IsLeapYear(y) ? 366.0 : 365.0;
    const double avg_year = total_year_days / static_cast<double>(y2 - y1 + 1);
    return FormulaVal::FromNum(actual_days / avg_year);
  }

  // DATEVALUE(date_text)
  if (fn == "datevalue") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    if (v.kind != FormulaVal::Kind::String) return FormulaVal::FromErr("#VALUE!");
    int y = 0, m = 0, d = 0;
    if (!ParseDateText(v.str, y, m, d)) return FormulaVal::FromErr("#VALUE!");
    return FormulaVal::FromNum(ExcelSerialFromYmd(y, m, d));
  }

  // TIMEVALUE(time_text)
  if (fn == "timevalue") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    if (v.kind != FormulaVal::Kind::String) return FormulaVal::FromErr("#VALUE!");
    double frac = 0.0;
    if (!ParseTimeText(v.str, frac)) return FormulaVal::FromErr("#VALUE!");
    return FormulaVal::FromNum(frac);
  }

  return std::nullopt;
}

} // namespace huxerui::office::internal
