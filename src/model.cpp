#include <huxerui/office/document.h>
#include <huxerui/office/export.h>
#include <huxerui/office/package.h>

#include "internal/comments.h"
#include "internal/number_format.h"
#include "internal/search_util.h"
#include "internal/zip.h"

#include <algorithm>
#include <cctype>
#include <chrono>
#include <cmath>
#include <cstdio>
#include <ctime>
#include <cstdlib>
#include <limits>

namespace huxerui::office {

namespace {

std::string ToLowerAscii(std::string_view s) {
  std::string out;
  out.reserve(s.size());
  for (unsigned char c : s) {
    out.push_back((c >= 'A' && c <= 'Z') ? static_cast<char>(c - 'A' + 'a') : static_cast<char>(c));
  }
  return out;
}

bool ContainsQuery(std::string_view text, std::string_view query, bool case_sensitive) {
  if (query.empty()) return false;
  if (case_sensitive) return text.find(query) != std::string_view::npos;
  return ToLowerAscii(text).find(ToLowerAscii(query)) != std::string::npos;
}

std::string FormatCleanDouble(double v) {
  if (!std::isfinite(v)) return "#NUM!";
  if (std::fabs(v - std::round(v)) < 1e-12 && std::fabs(v) < 1e15) {
    return std::to_string(static_cast<std::int64_t>(std::llround(v)));
  }
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.12g", v);
  return buf;
}

struct FormulaVal {
  enum class Kind { Number, String, Bool, Error };
  Kind kind = Kind::Number;
  double num = 0.0;
  std::string str;
  bool boolean = false;

  static FormulaVal FromNum(double v) { return FormulaVal{.kind = Kind::Number, .num = v}; }

  static FormulaVal FromStr(std::string s) { return FormulaVal{.kind = Kind::String, .str = std::move(s)}; }

  static FormulaVal FromBool(bool b) { return FormulaVal{.kind = Kind::Bool, .num = b ? 1.0 : 0.0, .boolean = b}; }

  static FormulaVal FromErr(std::string code) { return FormulaVal{.kind = Kind::Error, .str = std::move(code)}; }

  bool IsError() const { return kind == Kind::Error; }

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

// Recursive-descent Excel/WPS formula evaluator supporting arithmetic, comparisons, string concat,
// cross-sheet references (Sheet2!A1, 'My Sheet'!A1:B5), and core spreadsheet functions.
class FormulaEvaluator {
public:
  FormulaEvaluator(const Worksheet& sheet, std::string_view expr, const Workbook* workbook = nullptr)
      : sheet_(sheet), workbook_(workbook), src_(expr) {}

  FormulaVal Run() {
    SkipWs();
    if (pos_ < src_.size() && src_[pos_] == '=') ++pos_;
    FormulaVal val = ParseComparison();
    SkipWs();
    if (!error_.empty()) return FormulaVal::FromErr(error_);
    if (val.IsError()) return val;
    if (pos_ != src_.size()) return FormulaVal::FromErr("#VALUE!");
    if (val.kind == FormulaVal::Kind::Number && !std::isfinite(val.num)) return FormulaVal::FromErr("#DIV/0!");
    return val;
  }

private:
  void SkipWs() {
    while (pos_ < src_.size() && (src_[pos_] == ' ' || src_[pos_] == '\t')) ++pos_;
  }

  static std::string_view TrimSv(std::string_view s) {
    while (!s.empty() && (s.front() == ' ' || s.front() == '\t')) s.remove_prefix(1);
    while (!s.empty() && (s.back() == ' ' || s.back() == '\t')) s.remove_suffix(1);
    return s;
  }

  const Worksheet* ResolveSheetPrefix(std::string_view& token) {
    const std::size_t bang = token.find('!');
    if (bang == std::string_view::npos) return &sheet_;
    std::string_view sname = TrimSv(token.substr(0, bang));
    token = TrimSv(token.substr(bang + 1));
    if (sname.size() >= 2 && sname.front() == '\'' && sname.back() == '\'') {
      sname.remove_prefix(1);
      sname.remove_suffix(1);
    }
    if (sname == sheet_.name) return &sheet_;
    if (workbook_) {
      if (const Worksheet* found = workbook_->FindSheet(sname)) return found;
      const std::string lo = ToLowerAscii(sname);
      for (const auto& ws : workbook_->sheets) {
        if (ToLowerAscii(ws.name) == lo) return &ws;
      }
    }
    error_ = "#REF!";
    return nullptr;
  }

  CellRangeSpec ParseRangeSpec(std::string_view raw) {
    std::string_view tok = TrimSv(raw);
    const Worksheet* target = ResolveSheetPrefix(tok);
    if (!target) return {};
    const std::size_t colon = tok.find(':');
    if (colon == std::string_view::npos) {
      if (auto rc = CellAddress::Parse(tok)) {
        return CellRangeSpec{target, rc->row, rc->col, rc->row, rc->col, true};
      }
      return {};
    }
    auto a = CellAddress::Parse(TrimSv(tok.substr(0, colon)));
    auto b = CellAddress::Parse(TrimSv(tok.substr(colon + 1)));
    if (!a || !b) {
      error_ = "#REF!";
      return {};
    }
    return CellRangeSpec{target, std::min(a->row, b->row), std::min(a->col, b->col),
                         std::max(a->row, b->row), std::max(a->col, b->col), true};
  }

  static FormulaVal CellToVal(const OfficeCell* c) {
    if (!c) return FormulaVal::FromNum(0.0);
    if (c->type == CellValueType::Error) {
      return FormulaVal::FromErr(c->raw_value.empty() ? "#VALUE!" : c->raw_value);
    }
    if (c->type == CellValueType::Boolean && c->bool_value.has_value()) {
      return FormulaVal::FromBool(*c->bool_value);
    }
    if (c->numeric_value.has_value()) {
      return FormulaVal::FromNum(*c->numeric_value);
    }
    return FormulaVal::FromStr(std::string(c->DisplayText()));
  }

  static bool MatchCriteria(const OfficeCell* cell, const FormulaVal& crit) {
    std::string cstr = crit.AsString();
    std::string_view op = "=";
    std::string_view rhs = cstr;
    if (rhs.starts_with("<>")) { op = "<>"; rhs.remove_prefix(2); }
    else if (rhs.starts_with(">=")) { op = ">="; rhs.remove_prefix(2); }
    else if (rhs.starts_with("<=")) { op = "<="; rhs.remove_prefix(2); }
    else if (rhs.starts_with(">")) { op = ">"; rhs.remove_prefix(1); }
    else if (rhs.starts_with("<")) { op = "<"; rhs.remove_prefix(1); }
    else if (rhs.starts_with("=")) { op = "="; rhs.remove_prefix(1); }

    // Try numeric comparison when rhs parses as number and cell is numeric
    const std::string rhs_s(rhs);
    char* end = nullptr;
    const double rhs_num = std::strtod(rhs_s.c_str(), &end);
    const bool rhs_is_num = (!rhs_s.empty() && end != rhs_s.c_str() && *end == '\0' && std::isfinite(rhs_num));
    if (rhs_is_num && cell && cell->numeric_value.has_value()) {
      const double lhs_num = *cell->numeric_value;
      if (op == "=") return std::fabs(lhs_num - rhs_num) < 1e-9;
      if (op == "<>") return std::fabs(lhs_num - rhs_num) >= 1e-9;
      if (op == ">") return lhs_num > rhs_num;
      if (op == ">=") return lhs_num >= rhs_num;
      if (op == "<") return lhs_num < rhs_num;
      if (op == "<=") return lhs_num <= rhs_num;
    }
    const std::string lhs_lo = ToLowerAscii(cell ? cell->DisplayText() : std::string_view{});
    const std::string rhs_lo = ToLowerAscii(rhs);
    if (op == "=") return lhs_lo == rhs_lo;
    if (op == "<>") return lhs_lo != rhs_lo;
    if (op == ">") return lhs_lo > rhs_lo;
    if (op == ">=") return lhs_lo >= rhs_lo;
    if (op == "<") return lhs_lo < rhs_lo;
    if (op == "<=") return lhs_lo <= rhs_lo;
    return false;
  }

  static int CompareVals(const FormulaVal& a, const FormulaVal& b) {
    bool a_ok = false, b_ok = false;
    const double an = a.AsNumber(a_ok);
    const double bn = b.AsNumber(b_ok);
    if (a_ok && b_ok && a.kind != FormulaVal::Kind::String && b.kind != FormulaVal::Kind::String) {
      if (std::fabs(an - bn) < 1e-12) return 0;
      return (an < bn) ? -1 : 1;
    }
    const std::string as = ToLowerAscii(a.AsString());
    const std::string bs = ToLowerAscii(b.AsString());
    if (as == bs) return 0;
    return (as < bs) ? -1 : 1;
  }

  FormulaVal ParseComparison() {
    FormulaVal lhs = ParseConcat();
    while (error_.empty() && !lhs.IsError()) {
      SkipWs();
      std::string_view op;
      if (pos_ + 1 < src_.size() && src_[pos_] == '<' && src_[pos_ + 1] == '>') { op = "<>"; pos_ += 2; }
      else if (pos_ + 1 < src_.size() && src_[pos_] == '<' && src_[pos_ + 1] == '=') { op = "<="; pos_ += 2; }
      else if (pos_ + 1 < src_.size() && src_[pos_] == '>' && src_[pos_ + 1] == '=') { op = ">="; pos_ += 2; }
      else if (pos_ < src_.size() && src_[pos_] == '=') { op = "="; ++pos_; }
      else if (pos_ < src_.size() && src_[pos_] == '<') { op = "<"; ++pos_; }
      else if (pos_ < src_.size() && src_[pos_] == '>') { op = ">"; ++pos_; }
      else break;
      const FormulaVal rhs = ParseConcat();
      if (rhs.IsError()) return rhs;
      const int cmp = CompareVals(lhs, rhs);
      bool res = false;
      if (op == "=") res = (cmp == 0);
      else if (op == "<>") res = (cmp != 0);
      else if (op == "<") res = (cmp < 0);
      else if (op == "<=") res = (cmp <= 0);
      else if (op == ">") res = (cmp > 0);
      else if (op == ">=") res = (cmp >= 0);
      lhs = FormulaVal::FromBool(res);
    }
    return lhs;
  }

  FormulaVal ParseConcat() {
    FormulaVal lhs = ParseExpr();
    while (error_.empty() && !lhs.IsError()) {
      SkipWs();
      if (pos_ < src_.size() && src_[pos_] == '&') {
        ++pos_;
        const FormulaVal rhs = ParseExpr();
        if (rhs.IsError()) return rhs;
        lhs = FormulaVal::FromStr(lhs.AsString() + rhs.AsString());
      } else {
        break;
      }
    }
    return lhs;
  }

  FormulaVal ParseExpr() {
    FormulaVal lhs = ParseTerm();
    while (error_.empty() && !lhs.IsError()) {
      SkipWs();
      if (pos_ < src_.size() && (src_[pos_] == '+' || src_[pos_] == '-')) {
        const char op = src_[pos_++];
        const FormulaVal rhs = ParseTerm();
        if (rhs.IsError()) return rhs;
        bool ok1 = false, ok2 = false;
        const double a = lhs.AsNumber(ok1);
        const double b = rhs.AsNumber(ok2);
        if (!ok1 || !ok2) { error_ = "#VALUE!"; return FormulaVal::FromErr("#VALUE!"); }
        lhs = FormulaVal::FromNum(op == '+' ? (a + b) : (a - b));
      } else {
        break;
      }
    }
    return lhs;
  }

  FormulaVal ParseTerm() {
    FormulaVal lhs = ParsePower();
    while (error_.empty() && !lhs.IsError()) {
      SkipWs();
      if (pos_ < src_.size() && (src_[pos_] == '*' || src_[pos_] == '/')) {
        const char op = src_[pos_++];
        const FormulaVal rhs = ParsePower();
        if (rhs.IsError()) return rhs;
        bool ok1 = false, ok2 = false;
        const double a = lhs.AsNumber(ok1);
        const double b = rhs.AsNumber(ok2);
        if (!ok1 || !ok2) { error_ = "#VALUE!"; return FormulaVal::FromErr("#VALUE!"); }
        if (op == '/') {
          if (std::fabs(b) < 1e-18) { error_ = "#DIV/0!"; return FormulaVal::FromErr("#DIV/0!"); }
          lhs = FormulaVal::FromNum(a / b);
        } else {
          lhs = FormulaVal::FromNum(a * b);
        }
      } else {
        break;
      }
    }
    return lhs;
  }

  FormulaVal ParsePower() {
    FormulaVal lhs = ParseUnary();
    while (error_.empty() && !lhs.IsError()) {
      SkipWs();
      if (pos_ < src_.size() && src_[pos_] == '^') {
        ++pos_;
        const FormulaVal rhs = ParseUnary();
        if (rhs.IsError()) return rhs;
        bool ok1 = false, ok2 = false;
        const double a = lhs.AsNumber(ok1);
        const double b = rhs.AsNumber(ok2);
        if (!ok1 || !ok2) { error_ = "#VALUE!"; return FormulaVal::FromErr("#VALUE!"); }
        lhs = FormulaVal::FromNum(std::pow(a, b));
      } else {
        break;
      }
    }
    return lhs;
  }

  FormulaVal ParseUnary() {
    SkipWs();
    if (pos_ < src_.size() && src_[pos_] == '-') {
      ++pos_;
      const FormulaVal v = ParseUnary();
      if (v.IsError()) return v;
      bool ok = false;
      const double n = v.AsNumber(ok);
      if (!ok) { error_ = "#VALUE!"; return FormulaVal::FromErr("#VALUE!"); }
      return FormulaVal::FromNum(-n);
    }
    if (pos_ < src_.size() && src_[pos_] == '+') {
      ++pos_;
      return ParseUnary();
    }
    return ParsePrimary();
  }

  // Splits a top-level comma-separated argument list starting right after '(' and advances pos_ past ')'.
  std::vector<std::string_view> SplitRawArgs() {
    std::vector<std::string_view> args;
    int depth = 0;
    bool in_str = false;
    bool in_sq = false;
    std::size_t seg_start = pos_;
    while (pos_ < src_.size()) {
      const char c = src_[pos_];
      if (c == '"' && !in_sq) { in_str = !in_str; ++pos_; continue; }
      if (c == '\'' && !in_str) { in_sq = !in_sq; ++pos_; continue; }
      if (!in_str && !in_sq) {
        if (c == '(') { ++depth; }
        else if (c == ')') {
          if (depth == 0) {
            std::string_view seg = TrimSv(src_.substr(seg_start, pos_ - seg_start));
            if (!seg.empty() || !args.empty()) args.push_back(seg);
            ++pos_;
            return args;
          }
          --depth;
        } else if (c == ',' && depth == 0) {
          args.push_back(TrimSv(src_.substr(seg_start, pos_ - seg_start)));
          seg_start = pos_ + 1;
        }
      }
      ++pos_;
    }
    error_ = "#VALUE!";
    return args;
  }

  FormulaVal EvalSub(std::string_view sub) {
    FormulaEvaluator child(sheet_, sub, workbook_);
    return child.Run();
  }

  std::vector<double> ReadRangeNumbers(const CellRangeSpec& rng) const {
    std::vector<double> vals;
    if (!rng.valid || !rng.sheet) return vals;
    for (const auto& row : rng.sheet->rows) {
      if (row.row_index < rng.r1 || row.row_index > rng.r2) continue;
      for (const auto& cell : row.cells) {
        if (cell.col >= rng.c1 && cell.col <= rng.c2 && cell.numeric_value.has_value()) {
          vals.push_back(*cell.numeric_value);
        }
      }
    }
    return vals;
  }

  FormulaVal ParseFunction(std::string_view fn_name) {
    const std::string fn = ToLowerAscii(fn_name);
    if (pos_ >= src_.size() || src_[pos_] != '(') {
      error_ = "#NAME?";
      return FormulaVal::FromErr("#NAME?");
    }
    ++pos_;
    const auto raw_args = SplitRawArgs();
    if (!error_.empty()) return FormulaVal::FromErr(error_);

    // Conditional branching: IF(cond, true_val, [false_val])
    if (fn == "if") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal cond = EvalSub(raw_args[0]);
      if (cond.IsError()) return cond;
      if (cond.AsBool()) return EvalSub(raw_args[1]);
      return (raw_args.size() >= 3 && !raw_args[2].empty()) ? EvalSub(raw_args[2]) : FormulaVal::FromBool(false);
    }

    if (fn == "iferror") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal v = EvalSub(raw_args[0]);
      return v.IsError() ? EvalSub(raw_args[1]) : v;
    }

    if (fn == "and" || fn == "or") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      bool acc = (fn == "and");
      for (std::string_view arg : raw_args) {
        const FormulaVal v = EvalSub(arg);
        if (v.IsError()) return v;
        if (fn == "and") acc = acc && v.AsBool();
        else acc = acc || v.AsBool();
      }
      return FormulaVal::FromBool(acc);
    }
    if (fn == "not") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal v = EvalSub(raw_args[0]);
      if (v.IsError()) return v;
      return FormulaVal::FromBool(!v.AsBool());
    }
    if (fn == "isblank") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      if (rng.valid && rng.sheet) {
        const OfficeCell* cc = rng.sheet->CellAt(rng.r1, rng.c1);
        return FormulaVal::FromBool(!cc || (cc->formula.empty() && cc->DisplayText().empty()));
      }
      const FormulaVal v = EvalSub(raw_args[0]);
      return FormulaVal::FromBool(v.kind == FormulaVal::Kind::String && v.str.empty());
    }
    if (fn == "isnumber") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromBool(EvalSub(raw_args[0]).kind == FormulaVal::Kind::Number);
    }
    if (fn == "iserror") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromBool(EvalSub(raw_args[0]).IsError());
    }

    if (fn == "today" || fn == "now") {
      const auto now_tp = std::chrono::system_clock::now();
      const std::time_t tt = std::chrono::system_clock::to_time_t(now_tp);
      std::tm local_tm{};
#if defined(_WIN32)
      localtime_s(&local_tm, &tt);
#else
      localtime_r(&tt, &local_tm);
#endif
      // Excel serial date (days since 1899-12-30)
      const int y = local_tm.tm_year + 1900;
      const int m = local_tm.tm_mon + 1;
      const int d = local_tm.tm_mday;
      auto days_from_civil = [](int yr, int mo, int dy) -> std::int64_t {
        yr -= (mo <= 2) ? 1 : 0;
        const std::int64_t era = (yr >= 0 ? yr : yr - 399) / 400;
        const unsigned yoe = static_cast<unsigned>(yr - era * 400);
        const unsigned doy = (153U * static_cast<unsigned>(mo + (mo > 2 ? -3 : 9)) + 2U) / 5U + static_cast<unsigned>(dy) - 1U;
        const unsigned doe = yoe * 365U + yoe / 4U - yoe / 100U + doy;
        return era * 146097 + static_cast<std::int64_t>(doe) - 719468;
      };
      const double serial_day = static_cast<double>(days_from_civil(y, m, d) - days_from_civil(1899, 12, 30));
      if (fn == "today") return FormulaVal::FromNum(serial_day);
      const double frac = (local_tm.tm_hour * 3600.0 + local_tm.tm_min * 60.0 + local_tm.tm_sec) / 86400.0;
      return FormulaVal::FromNum(serial_day + frac);
    }

    if (fn == "sumifs" || fn == "countifs" || fn == "averageif") {
      if (fn == "averageif") {
        if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
        const CellRangeSpec cr = ParseRangeSpec(raw_args[0]);
        if (!cr.valid || !cr.sheet) return FormulaVal::FromErr("#REF!");
        const FormulaVal crit = EvalSub(raw_args[1]);
        if (crit.IsError()) return crit;
        CellRangeSpec ar = cr;
        if (raw_args.size() >= 3 && !raw_args[2].empty()) {
          ar = ParseRangeSpec(raw_args[2]);
          if (!ar.valid || !ar.sheet) return FormulaVal::FromErr("#REF!");
        }
        double sum = 0.0;
        std::size_t hits = 0;
        for (std::uint32_t dr = 0; dr <= (cr.r2 - cr.r1); ++dr) {
          for (std::uint32_t dc = 0; dc <= (cr.c2 - cr.c1); ++dc) {
            if (!MatchCriteria(cr.sheet->CellAt(cr.r1 + dr, cr.c1 + dc), crit)) continue;
            if (const OfficeCell* ac = ar.sheet->CellAt(ar.r1 + dr, ar.c1 + dc); ac && ac->numeric_value.has_value()) {
              sum += *ac->numeric_value;
              ++hits;
            }
          }
        }
        if (hits == 0) return FormulaVal::FromErr("#DIV/0!");
        return FormulaVal::FromNum(sum / static_cast<double>(hits));
      }
      const bool is_sum = (fn == "sumifs");
      const std::size_t min_args = is_sum ? 3 : 2;
      if (raw_args.size() < min_args || ((raw_args.size() - (is_sum ? 1 : 0)) % 2 != 0)) {
        return FormulaVal::FromErr("#VALUE!");
      }
      CellRangeSpec sum_rng;
      std::size_t start = 0;
      if (is_sum) {
        sum_rng = ParseRangeSpec(raw_args[0]);
        if (!sum_rng.valid || !sum_rng.sheet) return FormulaVal::FromErr("#REF!");
        start = 1;
      }
      std::vector<std::pair<CellRangeSpec, FormulaVal>> pairs;
      for (std::size_t i = start; i + 1 < raw_args.size(); i += 2) {
        CellRangeSpec r = ParseRangeSpec(raw_args[i]);
        if (!r.valid || !r.sheet) return FormulaVal::FromErr("#REF!");
        FormulaVal cv = EvalSub(raw_args[i + 1]);
        if (cv.IsError()) return cv;
        pairs.emplace_back(r, std::move(cv));
      }
      const CellRangeSpec& base = is_sum ? sum_rng : pairs.front().first;
      double total = 0.0;
      std::size_t hits = 0;
      for (std::uint32_t dr = 0; dr <= (base.r2 - base.r1); ++dr) {
        for (std::uint32_t dc = 0; dc <= (base.c2 - base.c1); ++dc) {
          bool ok = true;
          for (const auto& [pr, pv] : pairs) {
            if (!MatchCriteria(pr.sheet->CellAt(pr.r1 + dr, pr.c1 + dc), pv)) {
              ok = false;
              break;
            }
          }
          if (!ok) continue;
          ++hits;
          if (is_sum) {
            if (const OfficeCell* sc = sum_rng.sheet->CellAt(sum_rng.r1 + dr, sum_rng.c1 + dc);
                sc && sc->numeric_value.has_value()) {
              total += *sc->numeric_value;
            }
          }
        }
      }
      return FormulaVal::FromNum(is_sum ? total : static_cast<double>(hits));
    }

    if (fn == "xlookup") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal needle = EvalSub(raw_args[0]);
      if (needle.IsError()) return needle;
      const CellRangeSpec lr = ParseRangeSpec(raw_args[1]);
      const CellRangeSpec rr = ParseRangeSpec(raw_args[2]);
      if (!lr.valid || !lr.sheet || !rr.valid || !rr.sheet) return FormulaVal::FromErr("#REF!");
      const bool by_row = (lr.r2 - lr.r1) >= (lr.c2 - lr.c1);
      const std::uint32_t n = by_row ? (lr.r2 - lr.r1 + 1) : (lr.c2 - lr.c1 + 1);
      for (std::uint32_t i = 0; i < n; ++i) {
        const OfficeCell* lc = by_row ? lr.sheet->CellAt(lr.r1 + i, lr.c1) : lr.sheet->CellAt(lr.r1, lr.c1 + i);
        if (CompareVals(CellToVal(lc), needle) == 0) {
          const OfficeCell* rc = by_row ? rr.sheet->CellAt(rr.r1 + i, rr.c1) : rr.sheet->CellAt(rr.r1, rr.c1 + i);
          return CellToVal(rc);
        }
      }
      if (raw_args.size() >= 4 && !raw_args[3].empty()) return EvalSub(raw_args[3]);
      return FormulaVal::FromErr("#N/A");
    }

    if (fn == "index") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
      bool ok_r = false;
      const int rn = static_cast<int>(std::llround(EvalSub(raw_args[1]).AsNumber(ok_r)));
      int cn = 1;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        bool ok_c = false;
        cn = static_cast<int>(std::llround(EvalSub(raw_args[2]).AsNumber(ok_c)));
        if (!ok_c) return FormulaVal::FromErr("#VALUE!");
      }
      if (!ok_r || rn < 1 || cn < 1) return FormulaVal::FromErr("#REF!");
      const std::uint32_t rr = rng.r1 + static_cast<std::uint32_t>(rn - 1);
      const std::uint32_t cc = rng.c1 + static_cast<std::uint32_t>(cn - 1);
      if (rr > rng.r2 || cc > rng.c2) return FormulaVal::FromErr("#REF!");
      return CellToVal(rng.sheet->CellAt(rr, cc));
    }

    if (fn == "match") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal needle = EvalSub(raw_args[0]);
      if (needle.IsError()) return needle;
      const CellRangeSpec rng = ParseRangeSpec(raw_args[1]);
      if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
      int match_type = 1;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        bool ok = false;
        match_type = static_cast<int>(std::llround(EvalSub(raw_args[2]).AsNumber(ok)));
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      const bool by_row = (rng.r2 - rng.r1) >= (rng.c2 - rng.c1);
      const std::uint32_t n = by_row ? (rng.r2 - rng.r1 + 1) : (rng.c2 - rng.c1 + 1);
      std::optional<std::uint32_t> best;
      for (std::uint32_t i = 0; i < n; ++i) {
        const OfficeCell* c = by_row ? rng.sheet->CellAt(rng.r1 + i, rng.c1) : rng.sheet->CellAt(rng.r1, rng.c1 + i);
        const int cmp = CompareVals(CellToVal(c), needle);
        if (cmp == 0) return FormulaVal::FromNum(static_cast<double>(i + 1));
        if (match_type > 0 && cmp < 0) best = i + 1;
        else if (match_type < 0 && cmp > 0) best = i + 1;
      }
      if (match_type != 0 && best.has_value()) return FormulaVal::FromNum(static_cast<double>(*best));
      return FormulaVal::FromErr("#N/A");
    }

    if (fn == "hlookup") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal needle = EvalSub(raw_args[0]);
      if (needle.IsError()) return needle;
      const CellRangeSpec tbl = ParseRangeSpec(raw_args[1]);
      if (!tbl.valid || !tbl.sheet) return FormulaVal::FromErr("#REF!");
      bool ok_ri = false;
      const int row_idx = static_cast<int>(std::llround(EvalSub(raw_args[2]).AsNumber(ok_ri)));
      if (!ok_ri || row_idx < 1 || tbl.r1 + static_cast<std::uint32_t>(row_idx - 1) > tbl.r2) {
        return FormulaVal::FromErr("#REF!");
      }
      const std::uint32_t ret_row = tbl.r1 + static_cast<std::uint32_t>(row_idx - 1);
      bool approx = false;
      if (raw_args.size() >= 4 && !raw_args[3].empty()) approx = EvalSub(raw_args[3]).AsBool();
      std::optional<std::uint32_t> best_col;
      for (std::uint32_t c = tbl.c1; c <= tbl.c2; ++c) {
        const int cmp = CompareVals(CellToVal(tbl.sheet->CellAt(tbl.r1, c)), needle);
        if (cmp == 0) return CellToVal(tbl.sheet->CellAt(ret_row, c));
        if (approx && cmp < 0) best_col = c;
      }
      if (approx && best_col.has_value()) return CellToVal(tbl.sheet->CellAt(ret_row, *best_col));
      return FormulaVal::FromErr("#N/A");
    }

    if (fn == "mid") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      bool ok1 = false, ok2 = false;
      const int st = static_cast<int>(std::llround(EvalSub(raw_args[1]).AsNumber(ok1)));
      const int ln = static_cast<int>(std::llround(EvalSub(raw_args[2]).AsNumber(ok2)));
      if (!ok1 || !ok2 || st < 1 || ln < 0) return FormulaVal::FromErr("#VALUE!");
      const std::string s = sv.AsString();
      const std::size_t idx = static_cast<std::size_t>(st - 1);
      if (idx >= s.size()) return FormulaVal::FromStr({});
      return FormulaVal::FromStr(s.substr(idx, static_cast<std::size_t>(ln)));
    }
    if (fn == "trim") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      std::string out;
      bool prev_sp = true;
      for (char ch : sv.AsString()) {
        if (ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n') {
          if (!prev_sp) { out.push_back(' '); prev_sp = true; }
        } else {
          out.push_back(ch);
          prev_sp = false;
        }
      }
      if (!out.empty() && out.back() == ' ') out.pop_back();
      return FormulaVal::FromStr(std::move(out));
    }
    if (fn == "substitute") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      const FormulaVal ov = EvalSub(raw_args[1]);
      const FormulaVal nv = EvalSub(raw_args[2]);
      if (sv.IsError()) return sv;
      if (ov.IsError()) return ov;
      if (nv.IsError()) return nv;
      std::string s = sv.AsString();
      const std::string old_s = ov.AsString();
      const std::string new_s = nv.AsString();
      if (old_s.empty()) return FormulaVal::FromStr(std::move(s));
      std::size_t pos = 0;
      while ((pos = s.find(old_s, pos)) != std::string::npos) {
        s.replace(pos, old_s.size(), new_s);
        pos += new_s.size();
      }
      return FormulaVal::FromStr(std::move(s));
    }
    if (fn == "find" || fn == "search") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal fv = EvalSub(raw_args[0]);
      const FormulaVal wv = EvalSub(raw_args[1]);
      if (fv.IsError()) return fv;
      if (wv.IsError()) return wv;
      std::size_t start_idx = 0;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        bool ok = false;
        const int st = static_cast<int>(std::llround(EvalSub(raw_args[2]).AsNumber(ok)));
        if (!ok || st < 1) return FormulaVal::FromErr("#VALUE!");
        start_idx = static_cast<std::size_t>(st - 1);
      }
      std::string hay = wv.AsString();
      std::string needle = fv.AsString();
      if (fn == "search") {
        hay = ToLowerAscii(hay);
        needle = ToLowerAscii(needle);
      }
      if (start_idx > hay.size()) return FormulaVal::FromErr("#VALUE!");
      const std::size_t p = hay.find(needle, start_idx);
      if (p == std::string::npos) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromNum(static_cast<double>(p + 1));
    }
    if (fn == "textjoin") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal dv = EvalSub(raw_args[0]);
      if (dv.IsError()) return dv;
      const std::string delim = dv.AsString();
      const bool ignore_empty = EvalSub(raw_args[1]).AsBool();
      std::string out;
      bool first_item = true;
      auto append_item = [&](const std::string& t) {
        if (ignore_empty && t.empty()) return;
        if (!first_item) out += delim;
        out += t;
        first_item = false;
      };
      for (std::size_t i = 2; i < raw_args.size(); ++i) {
        if (raw_args[i].find(':') != std::string_view::npos && raw_args[i].find('"') == std::string_view::npos) {
          const CellRangeSpec rng = ParseRangeSpec(raw_args[i]);
          if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
          for (std::uint32_t r = rng.r1; r <= rng.r2; ++r) {
            for (std::uint32_t c = rng.c1; c <= rng.c2; ++c) {
              const OfficeCell* cc = rng.sheet->CellAt(r, c);
              append_item(cc ? std::string(cc->DisplayText()) : std::string{});
            }
          }
        } else {
          const FormulaVal v = EvalSub(raw_args[i]);
          if (v.IsError()) return v;
          append_item(v.AsString());
        }
      }
      return FormulaVal::FromStr(std::move(out));
    }
    if (fn == "sumproduct") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      std::vector<std::vector<double>> vecs;
      std::size_t expected = 0;
      for (std::string_view arg : raw_args) {
        const CellRangeSpec rng = ParseRangeSpec(arg);
        if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
        std::vector<double> vals;
        for (std::uint32_t r = rng.r1; r <= rng.r2; ++r) {
          for (std::uint32_t c = rng.c1; c <= rng.c2; ++c) {
            const OfficeCell* cc = rng.sheet->CellAt(r, c);
            vals.push_back((cc && cc->numeric_value.has_value()) ? *cc->numeric_value : 0.0);
          }
        }
        if (vecs.empty()) expected = vals.size();
        else if (vals.size() != expected) return FormulaVal::FromErr("#VALUE!");
        vecs.push_back(std::move(vals));
      }
      double sum = 0.0;
      for (std::size_t k = 0; k < expected; ++k) {
        double prod = 1.0;
        for (const auto& v : vecs) prod *= v[k];
        sum += prod;
      }
      return FormulaVal::FromNum(sum);
    }

    // COUNTIF(range, criteria) & SUMIF(range, criteria, [sum_range])
    if (fn == "countif" || fn == "sumif") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec crit_rng = ParseRangeSpec(raw_args[0]);
      if (!crit_rng.valid || !crit_rng.sheet) return FormulaVal::FromErr("#REF!");
      const FormulaVal crit = EvalSub(raw_args[1]);
      if (crit.IsError()) return crit;
      CellRangeSpec sum_rng = crit_rng;
      if (fn == "sumif" && raw_args.size() >= 3 && !raw_args[2].empty()) {
        sum_rng = ParseRangeSpec(raw_args[2]);
        if (!sum_rng.valid || !sum_rng.sheet) return FormulaVal::FromErr("#REF!");
      }
      double total = 0.0;
      std::size_t hits = 0;
      for (std::uint32_t dr = 0; dr <= (crit_rng.r2 - crit_rng.r1); ++dr) {
        for (std::uint32_t dc = 0; dc <= (crit_rng.c2 - crit_rng.c1); ++dc) {
          const OfficeCell* cc = crit_rng.sheet->CellAt(crit_rng.r1 + dr, crit_rng.c1 + dc);
          if (!MatchCriteria(cc, crit)) continue;
          ++hits;
          if (fn == "sumif") {
            if (const OfficeCell* sc = sum_rng.sheet->CellAt(sum_rng.r1 + dr, sum_rng.c1 + dc)) {
              if (sc->numeric_value.has_value()) total += *sc->numeric_value;
            }
          }
        }
      }
      return FormulaVal::FromNum(fn == "countif" ? static_cast<double>(hits) : total);
    }

    // VLOOKUP(lookup_val, table_array, col_index_num, [range_lookup])
    if (fn == "vlookup") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal needle = EvalSub(raw_args[0]);
      if (needle.IsError()) return needle;
      const CellRangeSpec tbl = ParseRangeSpec(raw_args[1]);
      if (!tbl.valid || !tbl.sheet) return FormulaVal::FromErr("#REF!");
      const FormulaVal col_v = EvalSub(raw_args[2]);
      if (col_v.IsError()) return col_v;
      bool ok_ci = false;
      const int col_idx = static_cast<int>(std::llround(col_v.AsNumber(ok_ci)));
      if (!ok_ci || col_idx < 1 || tbl.c1 + static_cast<std::uint32_t>(col_idx - 1) > tbl.c2) {
        return FormulaVal::FromErr("#REF!");
      }
      const std::uint32_t ret_col = tbl.c1 + static_cast<std::uint32_t>(col_idx - 1);
      bool approx = false;
      if (raw_args.size() >= 4 && !raw_args[3].empty()) {
        const FormulaVal rl = EvalSub(raw_args[3]);
        approx = rl.AsBool();
      }
      std::optional<std::uint32_t> best_row;
      for (std::uint32_t r = tbl.r1; r <= tbl.r2; ++r) {
        const FormulaVal key = CellToVal(tbl.sheet->CellAt(r, tbl.c1));
        const int cmp = CompareVals(key, needle);
        if (cmp == 0) {
          return CellToVal(tbl.sheet->CellAt(r, ret_col));
        }
        if (approx && cmp < 0) best_row = r;
      }
      if (approx && best_row.has_value()) return CellToVal(tbl.sheet->CellAt(*best_row, ret_col));
      return FormulaVal::FromErr("#N/A");
    }

    // String functions: CONCAT / CONCATENATE / LEFT / RIGHT / LEN / UPPER / LOWER
    if (fn == "concat" || fn == "concatenate") {
      std::string out;
      for (std::string_view arg : raw_args) {
        if (arg.find(':') != std::string_view::npos) {
          const CellRangeSpec rng = ParseRangeSpec(arg);
          if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
          for (std::uint32_t r = rng.r1; r <= rng.r2; ++r) {
            for (std::uint32_t c = rng.c1; c <= rng.c2; ++c) {
              if (const OfficeCell* cell = rng.sheet->CellAt(r, c)) out += cell->DisplayText();
            }
          }
        } else {
          const FormulaVal v = EvalSub(arg);
          if (v.IsError()) return v;
          out += v.AsString();
        }
      }
      return FormulaVal::FromStr(std::move(out));
    }
    if (fn == "left" || fn == "right") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      const std::string s = sv.AsString();
      std::size_t n = 1;
      if (raw_args.size() >= 2) {
        bool ok = false;
        const int nv = static_cast<int>(std::llround(EvalSub(raw_args[1]).AsNumber(ok)));
        if (!ok || nv < 0) return FormulaVal::FromErr("#VALUE!");
        n = static_cast<std::size_t>(nv);
      }
      if (n >= s.size()) return FormulaVal::FromStr(s);
      return FormulaVal::FromStr(fn == "left" ? s.substr(0, n) : s.substr(s.size() - n));
    }
    if (fn == "len") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      return FormulaVal::FromNum(static_cast<double>(sv.AsString().size()));
    }
    if (fn == "upper" || fn == "lower") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      std::string s = sv.AsString();
      for (char& ch : s) {
        const unsigned char u = static_cast<unsigned char>(ch);
        ch = static_cast<char>(fn == "upper" ? std::toupper(u) : std::tolower(u));
      }
      return FormulaVal::FromStr(std::move(s));
    }

    // COUNTA counts non-empty cells across ranges & scalar args
    if (fn == "counta") {
      std::size_t cnt = 0;
      for (std::string_view arg : raw_args) {
        if (arg.find(':') != std::string_view::npos) {
          const CellRangeSpec rng = ParseRangeSpec(arg);
          if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
          for (const auto& row : rng.sheet->rows) {
            if (row.row_index < rng.r1 || row.row_index > rng.r2) continue;
            for (const auto& cell : row.cells) {
              if (cell.col >= rng.c1 && cell.col <= rng.c2 && !cell.DisplayText().empty()) ++cnt;
            }
          }
        } else {
          const FormulaVal v = EvalSub(arg);
          if (!v.AsString().empty()) ++cnt;
        }
      }
      return FormulaVal::FromNum(static_cast<double>(cnt));
    }

    // Numeric / aggregate functions
    std::vector<double> nums;
    for (std::string_view arg : raw_args) {
      if (arg.empty()) continue;
      if (arg.find(':') != std::string_view::npos && arg.find('"') == std::string_view::npos &&
          arg.find('(') == std::string_view::npos) {
        const CellRangeSpec rng = ParseRangeSpec(arg);
        if (!rng.valid) return FormulaVal::FromErr("#REF!");
        auto rv = ReadRangeNumbers(rng);
        nums.insert(nums.end(), rv.begin(), rv.end());
      } else {
        const FormulaVal v = EvalSub(arg);
        if (v.IsError()) return v;
        bool ok = false;
        const double n = v.AsNumber(ok);
        if (ok) nums.push_back(n);
      }
    }

    if (fn == "sum") {
      double s = 0.0;
      for (double v : nums) s += v;
      return FormulaVal::FromNum(s);
    }
    if (fn == "average" || fn == "avg") {
      if (nums.empty()) return FormulaVal::FromErr("#DIV/0!");
      double s = 0.0;
      for (double v : nums) s += v;
      return FormulaVal::FromNum(s / static_cast<double>(nums.size()));
    }
    if (fn == "median") {
      if (nums.empty()) return FormulaVal::FromErr("#NUM!");
      std::sort(nums.begin(), nums.end());
      const std::size_t n = nums.size();
      const double med = (n % 2 == 1) ? nums[n / 2] : (0.5 * (nums[n / 2 - 1] + nums[n / 2]));
      return FormulaVal::FromNum(med);
    }
    if (fn == "min") return FormulaVal::FromNum(nums.empty() ? 0.0 : *std::min_element(nums.begin(), nums.end()));
    if (fn == "max") return FormulaVal::FromNum(nums.empty() ? 0.0 : *std::max_element(nums.begin(), nums.end()));
    if (fn == "count") return FormulaVal::FromNum(static_cast<double>(nums.size()));
    if (fn == "abs" && !nums.empty()) return FormulaVal::FromNum(std::fabs(nums[0]));
    if (fn == "sqrt" && !nums.empty()) {
      if (nums[0] < 0.0) return FormulaVal::FromErr("#NUM!");
      return FormulaVal::FromNum(std::sqrt(nums[0]));
    }
    if (fn == "power" && nums.size() >= 2) return FormulaVal::FromNum(std::pow(nums[0], nums[1]));
    if (fn == "round" && !nums.empty()) {
      const int digits = (nums.size() >= 2) ? static_cast<int>(nums[1]) : 0;
      const double factor = std::pow(10.0, digits);
      return FormulaVal::FromNum(std::round(nums[0] * factor) / factor);
    }
    if (fn == "roundup" && !nums.empty()) {
      const int digits = (nums.size() >= 2) ? static_cast<int>(nums[1]) : 0;
      const double factor = std::pow(10.0, digits);
      const double v = nums[0] * factor;
      return FormulaVal::FromNum((v >= 0.0 ? std::ceil(v) : std::floor(v)) / factor);
    }
    if (fn == "rounddown" && !nums.empty()) {
      const int digits = (nums.size() >= 2) ? static_cast<int>(nums[1]) : 0;
      const double factor = std::pow(10.0, digits);
      return FormulaVal::FromNum(std::trunc(nums[0] * factor) / factor);
    }
    if (fn == "int" && !nums.empty()) return FormulaVal::FromNum(std::floor(nums[0]));
    if (fn == "mod" && nums.size() >= 2) {
      if (std::fabs(nums[1]) < 1e-18) return FormulaVal::FromErr("#DIV/0!");
      return FormulaVal::FromNum(nums[0] - nums[1] * std::floor(nums[0] / nums[1]));
    }
    if (fn == "pmt" && nums.size() >= 3) {
      const double rate = nums[0];
      const double nper = nums[1];
      const double pv = nums[2];
      const double fv = (nums.size() >= 4) ? nums[3] : 0.0;
      if (std::fabs(nper) < 1e-12) return FormulaVal::FromErr("#NUM!");
      if (std::fabs(rate) < 1e-12) return FormulaVal::FromNum(-(pv + fv) / nper);
      const double pow_v = std::pow(1.0 + rate, nper);
      return FormulaVal::FromNum(-(pv * pow_v + fv) * rate / (pow_v - 1.0));
    }
    if (fn == "npv" && nums.size() >= 2) {
      const double rate = nums[0];
      double acc = 0.0;
      for (std::size_t k = 1; k < nums.size(); ++k) {
        acc += nums[k] / std::pow(1.0 + rate, static_cast<double>(k));
      }
      return FormulaVal::FromNum(acc);
    }
    if (fn == "stdev" && nums.size() >= 2) {
      double mean = 0.0;
      for (double v : nums) mean += v;
      mean /= static_cast<double>(nums.size());
      double ss = 0.0;
      for (double v : nums) ss += (v - mean) * (v - mean);
      return FormulaVal::FromNum(std::sqrt(ss / static_cast<double>(nums.size() - 1)));
    }
    error_ = "#NAME?";
    return FormulaVal::FromErr("#NAME?");
  }

  FormulaVal ParsePrimary() {
    SkipWs();
    if (pos_ >= src_.size()) {
      error_ = "#VALUE!";
      return FormulaVal::FromErr("#VALUE!");
    }
    if (src_[pos_] == '(') {
      ++pos_;
      const FormulaVal v = ParseComparison();
      SkipWs();
      if (pos_ >= src_.size() || src_[pos_] != ')') {
        error_ = "#VALUE!";
        return FormulaVal::FromErr("#VALUE!");
      }
      ++pos_;
      return v;
    }

    // String literal "..." (with "" escape)
    if (src_[pos_] == '"') {
      ++pos_;
      std::string out;
      while (pos_ < src_.size()) {
        if (src_[pos_] == '"') {
          if (pos_ + 1 < src_.size() && src_[pos_ + 1] == '"') {
            out.push_back('"');
            pos_ += 2;
            continue;
          }
          ++pos_;
          return FormulaVal::FromStr(std::move(out));
        }
        out.push_back(src_[pos_++]);
      }
      error_ = "#VALUE!";
      return FormulaVal::FromErr("#VALUE!");
    }

    // Quoted cross-sheet cell ref: 'Sheet Name'!A1
    if (src_[pos_] == '\'') {
      const std::size_t start = pos_++;
      while (pos_ < src_.size() && src_[pos_] != '\'') ++pos_;
      if (pos_ < src_.size()) ++pos_;
      if (pos_ < src_.size() && src_[pos_] == '!') {
        ++pos_;
        while (pos_ < src_.size() && (std::isalnum(static_cast<unsigned char>(src_[pos_])) || src_[pos_] == '$')) ++pos_;
        const std::string_view full = src_.substr(start, pos_ - start);
        const CellRangeSpec spec = ParseRangeSpec(full);
        if (!spec.valid || !spec.sheet) return FormulaVal::FromErr("#REF!");
        return CellToVal(spec.sheet->CellAt(spec.r1, spec.c1));
      }
      error_ = "#REF!";
      return FormulaVal::FromErr("#REF!");
    }

    // Number literal
    if ((src_[pos_] >= '0' && src_[pos_] <= '9') || src_[pos_] == '.') {
      const std::string sub(src_.substr(pos_));
      char* end = nullptr;
      const double v = std::strtod(sub.c_str(), &end);
      if (end == sub.c_str()) {
        error_ = "#VALUE!";
        return FormulaVal::FromErr("#VALUE!");
      }
      pos_ += static_cast<std::size_t>(end - sub.c_str());
      return FormulaVal::FromNum(v);
    }

    // Identifier: function name, boolean literal, local cell ref, or Sheet2!A1
    const std::size_t start = pos_;
    while (pos_ < src_.size() &&
           (std::isalnum(static_cast<unsigned char>(src_[pos_])) || src_[pos_] == '$' ||
            src_[pos_] == '_')) {
      ++pos_;
    }
    const std::string_view ident = src_.substr(start, pos_ - start);
    if (ident.empty()) {
      error_ = "#VALUE!";
      return FormulaVal::FromErr("#VALUE!");
    }
    // Check unquoted cross-sheet ref: Sheet2!A1
    if (pos_ < src_.size() && src_[pos_] == '!') {
      ++pos_;
      while (pos_ < src_.size() && (std::isalnum(static_cast<unsigned char>(src_[pos_])) || src_[pos_] == '$')) ++pos_;
      const std::string_view full = src_.substr(start, pos_ - start);
      const CellRangeSpec spec = ParseRangeSpec(full);
      if (!spec.valid || !spec.sheet) return FormulaVal::FromErr("#REF!");
      return CellToVal(spec.sheet->CellAt(spec.r1, spec.c1));
    }
    SkipWs();
    if (pos_ < src_.size() && src_[pos_] == '(') {
      return ParseFunction(ident);
    }
    const std::string lo = ToLowerAscii(ident);
    if (lo == "true") return FormulaVal::FromBool(true);
    if (lo == "false") return FormulaVal::FromBool(false);
    if (auto rc = CellAddress::Parse(ident)) {
      return CellToVal(sheet_.CellAt(rc->row, rc->col));
    }
    error_ = "#NAME?";
    return FormulaVal::FromErr("#NAME?");
  }

  const Worksheet& sheet_;
  const Workbook* workbook_ = nullptr;
  std::string_view src_;
  std::size_t pos_ = 0;
  std::string error_;
};

} // namespace

std::string_view SlideLayoutName(SlideLayout layout) noexcept {
  switch (layout) {
    case SlideLayout::TitleSlide: return "Title Slide";
    case SlideLayout::TitleAndContent: return "Title & Content";
    case SlideLayout::TwoColumn: return "Two Column";
    case SlideLayout::SectionHeader: return "Section Header";
    case SlideLayout::PictureAndCaption: return "Picture & Caption";
    case SlideLayout::Blank: return "Blank";
  }
  return {};
}

std::string_view SlideTransitionName(SlideTransitionEffect transition) noexcept {
  switch (transition) {
    case SlideTransitionEffect::None: return "none";
    case SlideTransitionEffect::Fade: return "fade";
    case SlideTransitionEffect::Push: return "push";
    case SlideTransitionEffect::Wipe: return "wipe";
    case SlideTransitionEffect::Zoom: return "zoom";
  }
  return {};
}

std::string CellAddress::ColumnToLetters(std::uint32_t col_1based) {
  if (col_1based == 0) return {};
  std::string out;
  std::uint32_t n = col_1based;
  while (n > 0) {
    --n;
    out.push_back(static_cast<char>('A' + (n % 26U)));
    n /= 26U;
  }
  std::reverse(out.begin(), out.end());
  return out;
}

std::string CellAddress::Format(std::uint32_t row_1based, std::uint32_t col_1based) {
  return ColumnToLetters(col_1based) + std::to_string(row_1based);
}

std::optional<CellPosition> CellAddress::Parse(std::string_view ref) {
  std::uint32_t col = 0;
  std::uint32_t row = 0;
  std::size_t i = 0;
  while (i < ref.size() && ref[i] == '$') ++i;
  const std::size_t col_start = i;
  while (i < ref.size() && ((ref[i] >= 'A' && ref[i] <= 'Z') || (ref[i] >= 'a' && ref[i] <= 'z'))) {
    const char c = (ref[i] >= 'a') ? static_cast<char>(ref[i] - 'a' + 'A') : ref[i];
    if (col > 1000000U) return std::nullopt;
    col = col * 26U + static_cast<std::uint32_t>(c - 'A' + 1);
    ++i;
  }
  if (i == col_start) return std::nullopt;
  while (i < ref.size() && ref[i] == '$') ++i;
  const std::size_t row_start = i;
  while (i < ref.size() && ref[i] >= '0' && ref[i] <= '9') {
    if (row > 100000000U) return std::nullopt;
    row = row * 10U + static_cast<std::uint32_t>(ref[i] - '0');
    ++i;
  }
  if (i == row_start || i != ref.size() || row == 0 || col == 0) return std::nullopt;
  return CellPosition{row, col};
}

std::optional<CellRange> CellAddress::ParseRange(std::string_view ref) {
  const auto parse = [](std::string_view part) {
    while (!part.empty() && (part.front() == ' ' || part.front() == '\t')) part.remove_prefix(1);
    while (!part.empty() && (part.back() == ' ' || part.back() == '\t')) part.remove_suffix(1);
    return Parse(part);
  };
  const auto colon = ref.find(':');
  const auto start = parse(ref.substr(0, colon));
  if (!start) return std::nullopt;
  const auto end = colon == std::string_view::npos ? start : parse(ref.substr(colon + 1));
  if (!end) return std::nullopt;
  return CellRange{*start, *end};
}

std::string OfficeParagraph::PlainText(bool include_deletions) const {
  std::string out;
  for (const auto& r : runs) {
    if (r.is_deletion && !include_deletions) continue;
    out.append(r.text);
  }
  for (const auto& m : math_expressions) {
    if (!out.empty() && out.back() != ' ') out.push_back(' ');
    out.append(m);
  }
  return out;
}

bool OfficeParagraph::IsEmpty() const noexcept {
  if (!image_ids.empty() || !math_expressions.empty()) return false;
  for (const auto& r : runs) {
    if (!r.text.empty()) return false;
  }
  return true;
}

std::string OfficeTableCell::PlainText(bool include_deletions) const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText(include_deletions));
  }
  return out;
}

std::size_t OfficeTable::ColCount() const noexcept {
  std::size_t cols = 0;
  for (const auto& row : rows) {
    std::size_t c = 0;
    for (const auto& cell : row.cells) c += std::max<std::uint32_t>(1, cell.col_span);
    cols = std::max(cols, c);
  }
  return cols;
}

TableBorderSides OfficeTable::EffectiveBorders() const noexcept {
  if (!show_borders) return TableBorderSides{false, false, false, false, false, false};
  switch (border_preset) {
    case TableBorderPreset::All: return TableBorderSides{};
    case TableBorderPreset::OuterBox: return TableBorderSides{true, true, true, true, false, false};
    case TableBorderPreset::ThreeLine: return TableBorderSides{true, true, false, false, true, false};
    case TableBorderPreset::None: return TableBorderSides{false, false, false, false, false, false};
    case TableBorderPreset::Custom: return custom_borders;
  }
  return TableBorderSides{};
}

std::string Footnote::PlainText() const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText());
  }
  return out;
}

std::string HeaderFooter::PlainText() const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText());
  }
  return out;
}

std::vector<OutlineItem> WordDocument::BuildOutline() const {
  std::vector<OutlineItem> out;
  for (std::size_t i = 0; i < blocks.size(); ++i) {
    if (blocks[i].kind == BlockKind::Paragraph && blocks[i].paragraph.heading_level > 0) {
      out.push_back(OutlineItem{i, blocks[i].paragraph.heading_level, blocks[i].paragraph.PlainText()});
    }
  }
  return out;
}

std::string OfficeCell::FormulaBarText() const {
  if (!formula.empty()) return "=" + formula;
  return std::string(DisplayText());
}

std::string CellSelection::Address() const {
  if (anchor_row == end_row && anchor_col == end_col) {
    return CellAddress::Format(anchor_row, anchor_col);
  }
  return CellAddress::Format(std::min(anchor_row, end_row), std::min(anchor_col, end_col)) + ":" +
         CellAddress::Format(std::max(anchor_row, end_row), std::max(anchor_col, end_col));
}

const OfficeCell* Worksheet::CellAt(std::uint32_t row, std::uint32_t col) const noexcept {
  for (const auto& r : rows) {
    if (r.row_index == row) {
      for (const auto& c : r.cells) {
        if (c.col == col) return &c;
      }
      return nullptr;
    }
  }
  return nullptr;
}

OfficeCell* Worksheet::MutableCellAt(std::uint32_t row, std::uint32_t col) noexcept {
  for (auto& r : rows) {
    if (r.row_index == row) {
      for (auto& c : r.cells) {
        if (c.col == col) return &c;
      }
      return nullptr;
    }
  }
  return nullptr;
}

const OfficeCell* Worksheet::CellByRef(std::string_view a1_ref) const noexcept {
  if (auto rc = CellAddress::Parse(a1_ref)) return CellAt(rc->row, rc->col);
  return nullptr;
}

void internal::UpdateCellLiteral(OfficeCell& cell, std::string_view input) {
  cell.numeric_value.reset();
  cell.bool_value.reset();
  cell.has_cached_value = false;
  if (ToLowerAscii(input) == "true" || ToLowerAscii(input) == "false") {
    const bool b = (ToLowerAscii(input) == "true");
    cell.type = CellValueType::Boolean;
    cell.bool_value = b;
    cell.raw_value = b ? "TRUE" : "FALSE";
    cell.formatted_value = cell.raw_value;
  } else {
    const std::string tmp(input);
    char* end = nullptr;
    const double v = std::strtod(tmp.c_str(), &end);
    if (end != tmp.c_str() && *end == '\0' && std::isfinite(v)) {
      cell.type = CellValueType::Number;
      cell.numeric_value = v;
      cell.raw_value = FormatCleanDouble(v);
      cell.formatted_value = cell.raw_value;
    } else {
      cell.type = CellValueType::String;
      cell.raw_value = tmp;
      cell.formatted_value = tmp;
    }
  }
}

bool Worksheet::SetCellInput(std::uint32_t row, std::uint32_t col, std::string_view input) {
  if (row == 0 || col == 0) return false;

  // Locate or insert SheetRow in sorted order
  auto row_it = std::lower_bound(rows.begin(), rows.end(), row,
                                 [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (input.empty()) {
    if (row_it != rows.end() && row_it->row_index == row) {
      auto& cells = row_it->cells;
      auto cell = std::find_if(cells.begin(), cells.end(), [col](const OfficeCell& c) { return c.col == col; });
      if (cell != cells.end()) {
        if (cell->comment.empty()) {
          cells.erase(cell);
        } else {
          cell->raw_value.clear();
          cell->formatted_value.clear();
          cell->formula.clear();
          cell->numeric_value.reset();
          cell->bool_value.reset();
          cell->has_cached_value = false;
          cell->type = CellValueType::Empty;
        }
      }
      if (cells.empty()) rows.erase(row_it);
    }
    RecalculateFormulas();
    return true;
  }

  if (row_it == rows.end() || row_it->row_index != row) {
    row_it = rows.insert(row_it, SheetRow{.row_index = row});
  }

  auto& cells = row_it->cells;
  auto cell_it = std::lower_bound(cells.begin(), cells.end(), col,
                                  [](const OfficeCell& c, std::uint32_t ci) { return c.col < ci; });
  if (cell_it == cells.end() || cell_it->col != col) {
    cell_it = cells.insert(cell_it, OfficeCell{.row = row, .col = col, .ref = CellAddress::Format(row, col)});
  }

  OfficeCell& cell = *cell_it;
  cell.formula.clear();
  cell.numeric_value.reset();
  cell.bool_value.reset();
  cell.has_cached_value = false;

  if (input.front() == '=') {
    cell.type = CellValueType::Formula;
    cell.formula = std::string(input.substr(1));
    FormulaEvaluator eval(*this, input);
    const auto res = eval.Run();
    if (res.kind == FormulaVal::Kind::Number) {
      cell.numeric_value = res.num;
      cell.raw_value = FormatCleanDouble(res.num);
      cell.formatted_value = cell.raw_value;
      cell.has_cached_value = true;
    } else if (res.kind == FormulaVal::Kind::Bool) {
      cell.bool_value = res.boolean;
      cell.raw_value = res.boolean ? "TRUE" : "FALSE";
      cell.formatted_value = cell.raw_value;
      cell.has_cached_value = true;
    } else if (res.kind == FormulaVal::Kind::String) {
      cell.raw_value = res.str;
      cell.formatted_value = res.str;
      cell.has_cached_value = true;
    } else {
      cell.type = CellValueType::Error;
      cell.raw_value = res.str;
      cell.formatted_value = res.str;
      cell.has_cached_value = true;
    }
  } else {
    internal::UpdateCellLiteral(cell, input);
  }

  max_row = std::max(max_row, row);
  max_col = std::max(max_col, col);
  RecalculateFormulas();
  return true;
}

void Worksheet::RecalculateFormulas(const Workbook* workbook) {
  formula_count = 0;
  formula_error_count = 0;
  for (int pass = 0; pass < 2; ++pass) {
    formula_count = 0;
    formula_error_count = 0;
    for (auto& r : rows) {
      for (auto& c : r.cells) {
        if (!c.formula.empty()) {
          ++formula_count;
          FormulaEvaluator eval(*this, c.formula, workbook);
          const auto res = eval.Run();
          if (res.kind == FormulaVal::Kind::Number) {
            c.type = CellValueType::Formula;
            c.numeric_value = res.num;
            c.bool_value.reset();
            c.raw_value = FormatCleanDouble(res.num);
            c.formatted_value = !c.number_format.empty()
                                    ? internal::FormatExcelNumber(res.num, 0, c.number_format, false)
                                    : c.raw_value;
            c.has_cached_value = true;
          } else if (res.kind == FormulaVal::Kind::Bool) {
            c.type = CellValueType::Formula;
            c.numeric_value.reset();
            c.bool_value = res.boolean;
            c.raw_value = res.boolean ? "TRUE" : "FALSE";
            c.formatted_value = c.raw_value;
            c.has_cached_value = true;
          } else if (res.kind == FormulaVal::Kind::String) {
            c.type = CellValueType::Formula;
            c.numeric_value.reset();
            c.bool_value.reset();
            c.raw_value = res.str;
            c.formatted_value = res.str;
            c.has_cached_value = true;
          } else {
            c.type = CellValueType::Error;
            c.numeric_value.reset();
            c.bool_value.reset();
            c.raw_value = res.str;
            c.formatted_value = res.str;
            ++formula_error_count;
          }
        } else if (c.type == CellValueType::Error) {
          ++formula_error_count;
        }
      }
    }
  }

  // Refresh any range-bound charts live whenever cell values or formulas change
  for (auto& ch : charts) {
    if (ch.source_range.empty()) continue;
    const std::size_t colon = ch.source_range.find(':');
    if (colon == std::string::npos) continue;
    auto a = CellAddress::Parse(std::string_view(ch.source_range).substr(0, colon));
    auto b = CellAddress::Parse(std::string_view(ch.source_range).substr(colon + 1));
    if (!a || !b) continue;
    const std::uint32_t r0 = std::min(a->row, b->row);
    const std::uint32_t r1 = std::max(a->row, b->row);
    const std::uint32_t c0 = std::min(a->col, b->col);
    const std::uint32_t c1 = std::max(a->col, b->col);
    const std::uint32_t val_col = (c1 > c0) ? c1 : c0;
    const std::uint32_t label_col = (c1 > c0) ? c0 : (val_col > 1 ? 1U : val_col);
    std::vector<std::string> cats;
    std::vector<double> vals;
    for (std::uint32_t r = r0; r <= r1; ++r) {
      const OfficeCell* vc = CellAt(r, val_col);
      if (!vc || !vc->numeric_value.has_value()) continue;
      const OfficeCell* lc = CellAt(r, label_col);
      cats.push_back((lc && !lc->DisplayText().empty()) ? std::string(lc->DisplayText())
                                                        : ("R" + std::to_string(r)));
      vals.push_back(*vc->numeric_value);
    }
    if (!vals.empty()) {
      ch.categories = std::move(cats);
      ch.values = std::move(vals);
    }
  }
}

void Worksheet::InsertRow(std::uint32_t row_index) {
  if (row_index == 0) row_index = 1;
  internal::ShiftSheetComments(*this, &CellPosition::row, row_index, 1);
  for (auto& r : rows) {
    if (r.row_index >= row_index) {
      r.row_index += 1;
      for (auto& c : r.cells) {
        c.row = r.row_index;
        c.ref = CellAddress::Format(c.row, c.col);
      }
    }
  }
  max_row += 1;
}

const Worksheet* Workbook::FindSheet(std::string_view name) const noexcept {
  for (const auto& s : sheets) if (s.name == name) return &s;
  return nullptr;
}

Worksheet* Workbook::FindSheetMutable(std::string_view name) noexcept {
  for (auto& s : sheets) if (s.name == name) return &s;
  return nullptr;
}

void Workbook::RecalculateFormulas() {
  for (int pass = 0; pass < 2; ++pass) {
    for (auto& ws : sheets) {
      ws.RecalculateFormulas(this);
    }
  }
}

std::string SlideElement::PlainText() const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText());
  }
  if (table.has_value()) {
    for (const auto& r : table->rows) {
      if (!out.empty()) out.push_back('\n');
      for (std::size_t c = 0; c < r.cells.size(); ++c) {
        if (c > 0) out.push_back('\t');
        out.append(r.cells[c].PlainText());
      }
    }
  }
  for (const auto& ch : children) {
    const std::string sub = ch.PlainText();
    if (!sub.empty()) {
      if (!out.empty()) out.push_back('\n');
      out.append(sub);
    }
  }
  return out;
}

std::string Slide::NotesText() const {
  std::string out;
  for (std::size_t i = 0; i < notes.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(notes[i].PlainText());
  }
  return out;
}

OfficeResult<OfficeDocument> OfficeDocument::Open(const File& file, ParseOptions options) {
  auto pkg = OfficePackage::Open(file, options.open);
  if (!pkg.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  return pkg.Value().ReadDocument(options);
}

OfficeResult<OfficeDocument> OfficeDocument::Open(std::span<const std::byte> bytes, ParseOptions options) {
  auto pkg = OfficePackage::Open(bytes, options.open);
  if (!pkg.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  return pkg.Value().ReadDocument(options);
}

Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenAsync(File file,
                                                             ParseOptions options) {
  co_return co_await RunWorker([f = std::move(file), opts = std::move(options)]() {
    return OfficeDocument::Open(f, opts);
  });
}

Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenAsync(FileReference file,
                                                             ParseOptions options) {
  auto pkg = co_await OfficePackage::OpenAsync(std::move(file), options.open);
  if (!pkg.Succeeded()) co_return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  co_return co_await pkg.Value().ReadDocumentAsync(std::move(options));
}

OfficeDocument OfficeDocument::CreateWord(std::string title) {
  OfficeDocument doc;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& w = doc.content_.emplace<WordDocument>();
  w.sections.push_back(PageSetup{});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = doc.metadata_.title, .bold = true}},
                                   .heading_level = 1}});
  return doc;
}

OfficeDocument OfficeDocument::CreateWorkbook(std::string title) {
  OfficeDocument doc;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& wb = doc.content_.emplace<Workbook>();
  wb.sheets.push_back(Worksheet{.name = "Sheet1", .sheet_id = "1"});
  return doc;
}

OfficeDocument OfficeDocument::CreatePresentation(std::string title) {
  OfficeDocument doc;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& p = doc.content_.emplace<Presentation>();
  p.slides.push_back(Slide{.index = 1, .slide_id = "256", .title = doc.metadata_.title});
  return doc;
}

DocumentFormat OfficeDocument::Format() const noexcept {
  if (AsWord()) return DocumentFormat::Docx;
  if (AsWorkbook()) return DocumentFormat::Xlsx;
  if (AsPresentation()) return DocumentFormat::Pptx;
  return DocumentFormat::Unknown;
}

const MediaAsset* OfficeDocument::FindMedia(std::string_view id) const noexcept {
  for (const auto& m : media_) if (m.id == id) return &m;
  return nullptr;
}

std::vector<SearchMatch> OfficeDocument::Search(std::string_view query, SearchOptions options) const {
  std::vector<SearchMatch> matches;
  if (query.empty() || options.max_matches == 0) return matches;

  auto add_comment = [&](SearchMatch match, const std::string& text, const OfficeComment* thread) {
    auto add_message = [&](const std::string& message) {
      const auto spans = internal::FindQuerySpans(message, query, options);
      if (spans.empty()) return;
      const auto [first, last] = spans.front();
      std::size_t begin = first > 40 ? first - 40 : 0;
      std::size_t end = std::min(message.size(), std::max(last, begin + 100));
      while (begin && (message[begin] & 0xc0) == 0x80) --begin;
      while (end < message.size() && (message[end] & 0xc0) == 0x80) ++end;
      match.snippet = (begin ? "..." : "") + message.substr(begin, end - begin);
      if (end < message.size()) match.snippet += "...";
      matches.push_back(match);
    };
    match.kind = SearchMatchKind::Comment;
    match.locator += match.locator.ends_with(':') ? "comment" : ",comment";
    if (match.comment_index) match.locator += "=" + std::to_string(*match.comment_index + 1);
    add_message(text);
    if (!thread) return;
    const auto base = match.locator.size();
    for (std::size_t r = 0; r < thread->replies.size() && matches.size() < options.max_matches; ++r) {
      match.kind = SearchMatchKind::CommentReply;
      match.reply_index = r;
      match.locator.resize(base);
      match.locator += ",reply=" + std::to_string(r + 1);
      add_message(thread->replies[r]);
    }
  };

  if (const auto* word = AsWord()) {
    for (std::size_t i = 0; i < word->blocks.size() && matches.size() < options.max_matches; ++i) {
      const auto& blk = word->blocks[i];
      std::string text;
      if (blk.kind == BlockKind::Paragraph) text = blk.paragraph.PlainText();
      else if (blk.kind == BlockKind::Table) {
        for (const auto& r : blk.table.rows)
          for (const auto& c : r.cells) text.append(c.PlainText()).push_back(' ');
      } else if (blk.kind == BlockKind::TextBox) {
        for (const auto& p : blk.textbox_paragraphs) text.append(p.PlainText()).push_back(' ');
      }
      if (internal::MatchesQuery(text, query, options)) {
        matches.push_back(SearchMatch{
            .locator = "docx:block=" + std::to_string(i + 1),
            .snippet = text.size() > 100 ? (text.substr(0, 100) + "...") : text,
            .block_index = i});
      }
    }
    if (options.search_comments) {
      for (std::size_t i = 0; i < word->comments.size() && matches.size() < options.max_matches; ++i) {
        const auto& comment = word->comments[i];
        auto block = internal::WordCommentBlock(comment.anchor);
        if (block && *block >= word->blocks.size()) block.reset();
        add_comment({.locator = block ? comment.anchor : "docx:", .block_index = block, .comment_index = i},
                    comment.text, &comment);
      }
    }
  } else if (const auto* workbook = AsWorkbook()) {
    for (std::size_t s = 0; s < workbook->sheets.size() && matches.size() < options.max_matches; ++s) {
      const auto& ws = workbook->sheets[s];
      for (const auto& row : ws.rows) {
        for (const auto& cell : row.cells) {
          const bool formula_hit = options.search_formulas && !cell.formula.empty() &&
                                   internal::MatchesQuery(cell.formula, query, options);
          if (formula_hit || internal::MatchesQuery(cell.DisplayText(), query, options)) {
            matches.push_back(SearchMatch{
                .locator = "xlsx:" + ws.name + "!" + cell.ref,
                .snippet = formula_hit ? cell.FormulaBarText() : std::string(cell.DisplayText()),
                .sheet_index = s,
                .row = cell.row,
                .col = cell.col});
            if (matches.size() >= options.max_matches) break;
          }
        }
        if (matches.size() >= options.max_matches) break;
      }
      if (options.search_comments && matches.size() < options.max_matches) {
        internal::VisitSheetComments(ws, [&](std::optional<std::size_t> index, CellPosition pos, const std::string& text) {
          std::string locator = "xlsx:" + ws.name;
          if (pos.row && pos.col) locator += "!" + CellAddress::Format(pos.row, pos.col);
          add_comment({.locator = std::move(locator), .sheet_index = s, .row = pos.row, .col = pos.col,
                       .comment_index = index}, text, index ? &ws.comments[*index] : nullptr);
          return matches.size() < options.max_matches;
        });
      }
    }
  } else if (const auto* presentation = AsPresentation()) {
    for (std::size_t i = 0; i < presentation->slides.size() && matches.size() < options.max_matches; ++i) {
      const auto& sl = presentation->slides[i];
      std::string text = sl.title;
      for (const auto& el : sl.elements) text.append(" ").append(el.PlainText());
      if (options.search_notes) text.append(" ").append(sl.NotesText());
      if (internal::MatchesQuery(text, query, options)) {
        matches.push_back(SearchMatch{
            .locator = "pptx:slide=" + std::to_string(sl.index),
            .snippet = !sl.title.empty() ? sl.title : (text.size() > 80 ? text.substr(0, 80) : text),
            .slide_index = i});
      }
      if (options.search_comments) {
        for (std::size_t j = 0; j < sl.comments.size() && matches.size() < options.max_matches; ++j) {
          add_comment({.locator = "pptx:slide=" + std::to_string(sl.index), .slide_index = i, .comment_index = j},
                      sl.comments[j].text, &sl.comments[j]);
        }
      }
    }
  }
  return matches;
}

DocumentStats OfficeDocument::Stats() const {
  DocumentStats st;
  st.media_count = media_.size();
  const std::string text = OfficeExporter::ToPlainText(*this);
  st.character_count = text.size();

  bool in_word = false;
  for (std::size_t i = 0; i < text.size();) {
    const auto b = static_cast<unsigned char>(text[i]);
    if (b < 0x80U) {
      if (std::isalnum(b)) {
        if (!in_word) { ++st.word_count; in_word = true; }
      } else {
        in_word = false;
      }
      ++i;
    } else {
      in_word = false;
      ++st.word_count;
      if ((b & 0xE0U) == 0xC0U) i += 2;
      else if ((b & 0xF0U) == 0xE0U) i += 3;
      else if ((b & 0xF8U) == 0xF0U) i += 4;
      else ++i;
    }
  }

  if (const auto* word = AsWord()) {
    for (const auto& b : word->blocks) {
      if (b.kind == BlockKind::Paragraph) ++st.paragraph_count;
      else if (b.kind == BlockKind::Table) ++st.table_count;
    }
    st.comment_count = word->comments.size();
    st.tracked_change_count = word->tracked_changes.size();
  }
  if (const auto* workbook = AsWorkbook()) {
    st.sheet_count = workbook->sheets.size();
    for (const auto& s : workbook->sheets) {
      for (const auto& r : s.rows) st.cell_count += r.cells.size();
      internal::VisitSheetComments(s, [&](std::optional<std::size_t>, CellPosition, const std::string&) {
        ++st.comment_count;
        return true;
      });
    }
  }
  if (const auto* presentation = AsPresentation()) {
    st.slide_count = presentation->slides.size();
    for (const auto& s : presentation->slides) st.comment_count += s.comments.size();
  }
  return st;
}

std::string OfficeDocument::Summary() const {
  const auto st = Stats();
  std::string out = std::string(FormatName(Format())) + " (" + std::string(ProducerName(producer_.producer)) + "): ";
  if (Format() == DocumentFormat::Docx) {
    out += std::to_string(st.paragraph_count) + " paragraphs, " + std::to_string(st.table_count) + " tables";
  } else if (Format() == DocumentFormat::Xlsx) {
    out += std::to_string(st.sheet_count) + " sheets, " + std::to_string(st.cell_count) + " cells";
  } else if (Format() == DocumentFormat::Pptx) {
    out += std::to_string(st.slide_count) + " slides";
  } else {
    out += "empty";
  }
  return out;
}

bool OfficeDocument::SetParagraphText(std::size_t block_index, std::string text) {
  auto* word = AsWord();
  if (!word || block_index >= word->blocks.size()) return false;
  auto& blk = word->blocks[block_index];
  if (blk.kind != BlockKind::Paragraph) return false;
  OfficeRun base_style = blk.paragraph.runs.empty() ? OfficeRun{} : blk.paragraph.runs.front();
  base_style.text = std::move(text);
  base_style.is_insertion = false;
  base_style.is_deletion = false;
  blk.paragraph.runs.clear();
  blk.paragraph.runs.push_back(std::move(base_style));
  return true;
}

std::optional<std::size_t> OfficeDocument::AppendParagraph(std::string text, std::uint32_t heading_level) {
  if (!AsWord()) return std::nullopt;
  auto& w = *AsWord();
  OfficeParagraph p;
  p.heading_level = heading_level;
  p.runs.push_back(OfficeRun{.text = std::move(text), .bold = (heading_level > 0)});
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
  return w.blocks.size() - 1;
}

bool OfficeDocument::AcceptAllTrackedChanges() {
  auto* word = AsWord();
  if (!word || word->tracked_changes.empty()) return false;
  for (auto& blk : word->blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_deletion; }),
               runs.end());
    for (auto& r : runs) r.is_insertion = false;
  }
  word->tracked_changes.clear();
  return true;
}

bool OfficeDocument::RejectAllTrackedChanges() {
  auto* word = AsWord();
  if (!word || word->tracked_changes.empty()) return false;
  for (auto& blk : word->blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_insertion; }),
               runs.end());
    for (auto& r : runs) r.is_deletion = false;
  }
  word->tracked_changes.clear();
  return true;
}

bool OfficeDocument::SetCellInput(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                  std::string_view input) {
  auto* workbook = AsWorkbook();
  if (!workbook || sheet_index >= workbook->sheets.size()) return false;
  if (!workbook->sheets[sheet_index].SetCellInput(row, col, input)) return false;
  workbook->RecalculateFormulas();
  return true;
}

std::optional<std::size_t> OfficeDocument::AddWorksheet(std::string name) {
  if (!AsWorkbook()) return std::nullopt;
  auto& wb = *AsWorkbook();
  if (name.empty()) name = "Sheet" + std::to_string(wb.sheets.size() + 1);
  wb.sheets.push_back(Worksheet{.name = std::move(name), .sheet_id = std::to_string(wb.sheets.size() + 1)});
  return wb.sheets.size() - 1;
}

bool OfficeDocument::RenameWorksheet(std::size_t sheet_index, std::string new_name) {
  auto* workbook = AsWorkbook();
  if (!workbook || sheet_index >= workbook->sheets.size() || new_name.empty()) return false;
  auto& sheet = workbook->sheets[sheet_index];
  sheet.name = std::move(new_name);
  internal::RemapSheetComments(sheet, [](CellPosition pos) { return pos; });
  return true;
}

std::optional<std::size_t> OfficeDocument::AddSlide(std::string title, std::string body) {
  if (!AsPresentation()) return std::nullopt;
  auto& pres = *AsPresentation();
  Slide s;
  s.index = static_cast<std::uint32_t>(pres.slides.size() + 1);
  s.slide_id = std::to_string(256 + pres.slides.size());
  s.title = title.empty() ? ("Slide " + std::to_string(s.index)) : std::move(title);
  s.elements.push_back(SlideElement{
      .kind = SlideElementKind::Title,
      .id = "1",
      .name = "Title",
      .x_pt = 56.0,
      .y_pt = 36.0,
      .width_pt = std::max(320.0, pres.slide_width_pt - 112.0),
      .height_pt = 64.0,
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = s.title, .bold = true}}}}});
  if (!body.empty()) {
    s.elements.push_back(SlideElement{
        .kind = SlideElementKind::Body,
        .id = "2",
        .name = "Body",
        .x_pt = 56.0,
        .y_pt = 122.0,
        .width_pt = std::max(320.0, pres.slide_width_pt - 112.0),
        .height_pt = 210.0,
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(body)}}}}});
  }
  pres.slides.push_back(std::move(s));
  return pres.slides.size() - 1;
}

bool OfficeDocument::DeleteSlide(std::size_t slide_index) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size() ||
      presentation->slides.size() <= 1) {
    return false;
  }
  presentation->slides.erase(presentation->slides.begin() + static_cast<std::ptrdiff_t>(slide_index));
  for (std::size_t i = 0; i < presentation->slides.size(); ++i) {
    presentation->slides[i].index = static_cast<std::uint32_t>(i + 1);
  }
  return true;
}

bool OfficeDocument::MoveSlide(std::size_t from_index, std::size_t to_index) {
  auto* presentation = AsPresentation();
  if (!presentation || from_index >= presentation->slides.size() ||
      to_index >= presentation->slides.size() || from_index == to_index) {
    return false;
  }
  Slide moved = std::move(presentation->slides[from_index]);
  presentation->slides.erase(presentation->slides.begin() + static_cast<std::ptrdiff_t>(from_index));
  presentation->slides.insert(presentation->slides.begin() + static_cast<std::ptrdiff_t>(to_index),
                               std::move(moved));
  for (std::size_t i = 0; i < presentation->slides.size(); ++i) {
    presentation->slides[i].index = static_cast<std::uint32_t>(i + 1);
  }
  return true;
}

bool OfficeDocument::SetSlideTitle(std::size_t slide_index, std::string title) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size()) return false;
  auto& sl = presentation->slides[slide_index];
  sl.title = title;
  for (auto& el : sl.elements) {
    if (el.kind == SlideElementKind::Title) {
      el.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = title}}}};
      return true;
    }
  }
  return true;
}

bool OfficeDocument::SetSlideBodyText(std::size_t slide_index, std::string body_text) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size()) return false;
  auto& sl = presentation->slides[slide_index];
  std::vector<OfficeParagraph> paras;
  std::size_t pos = 0;
  while (pos <= body_text.size()) {
    const std::size_t nl = body_text.find('\n', pos);
    const std::string line = (nl == std::string::npos) ? body_text.substr(pos) : body_text.substr(pos, nl - pos);
    if (!line.empty()) paras.push_back(OfficeParagraph{.runs = {OfficeRun{.text = line}}});
    if (nl == std::string::npos) break;
    pos = nl + 1;
  }
  for (auto& el : sl.elements) {
    if (el.kind == SlideElementKind::Body || el.kind == SlideElementKind::TextBox) {
      el.paragraphs = std::move(paras);
      return true;
    }
  }
  sl.elements.push_back(SlideElement{.kind = SlideElementKind::Body, .name = "Body", .paragraphs = std::move(paras)});
  return true;
}

bool OfficeDocument::SetSlideNotes(std::size_t slide_index, std::string notes_text) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size()) return false;
  auto& sl = presentation->slides[slide_index];
  sl.notes.clear();
  if (!notes_text.empty()) {
    sl.notes.push_back(OfficeParagraph{.runs = {OfficeRun{.text = std::move(notes_text)}}});
  }
  return true;
}

OfficeResult<void> OfficeDocument::Save(const File& destination, WriteOptions options) const {
  auto bytes = SaveToBytes(options);
  if (!bytes.Succeeded()) return OfficeResult<void>::Failure(std::move(bytes.Error()));
  if (!destination.WriteBytes(bytes.Value())) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed writing OOXML file: " + destination.Path(), {}, std::nullopt});
  }
  return OfficeResult<void>::Success();
}

Task<OfficeResult<void>> OfficeDocument::SaveAsync(File destination,
                                                   WriteOptions options) const {
  OfficeDocument snapshot = *this;
  auto bytes = co_await RunWorker([doc = std::move(snapshot), opts = options]() {
    return doc.SaveToBytes(opts);
  });
  if (!bytes.Succeeded()) co_return OfficeResult<void>::Failure(std::move(bytes.Error()));
  const bool ok = co_await destination.WriteBytesAsync(bytes.Value());
  if (!ok) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed writing OOXML file asynchronously: " + destination.Path(),
         {}, std::nullopt});
  }
  co_return OfficeResult<void>::Success();
}

} // namespace huxerui::office
