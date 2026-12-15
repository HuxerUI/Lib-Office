#include <huxerui/office/document.h>
#include <huxerui/office/export.h>
#include <huxerui/office/package.h>

#include "internal/comments.h"
#include "internal/document_text.h"
#include "internal/number_format.h"
#include "internal/text_util.h"

#include <algorithm>
#include <atomic>
#include <cctype>
#include <chrono>
#include <cmath>
#include <cstdlib>
#include <ctime>
#include <filesystem>
#include <limits>
#include <sstream>

#include <rapidcsv.h>

namespace huxerui::office {

namespace strings = huxerui_office::strings;
using internal::DocumentText;

namespace {

std::string DefaultSheetName(std::size_t number) {
  return DocumentText(StringVariant::Format(strings::new_sheet_name, number), "Sheet" + std::to_string(number));
}

using internal::FormatCleanDouble;
using internal::ToLowerAscii;

std::vector<std::size_t> Utf8CodepointStarts(std::string_view s) {
  std::vector<std::size_t> offsets;
  offsets.reserve(s.size());
  for (std::size_t i = 0; i < s.size();) {
    offsets.push_back(i);
    const unsigned char b = static_cast<unsigned char>(s[i]);
    std::size_t len = 1;
    if ((b & 0x80) == 0) len = 1;
    else if ((b & 0xE0) == 0xC0) len = 2;
    else if ((b & 0xF0) == 0xE0) len = 3;
    else if ((b & 0xF8) == 0xF0) len = 4;
    i = std::min(s.size(), i + len);
  }
  return offsets;
}

std::size_t Utf8CodepointCount(std::string_view s) {
  std::size_t n = 0;
  for (unsigned char b : s) {
    if ((b & 0xC0) != 0x80) ++n;
  }
  return n;
}

std::string Utf8CodepointSubstr(std::string_view s, std::size_t cp_start, std::size_t cp_len) {
  const auto starts = Utf8CodepointStarts(s);
  if (cp_start >= starts.size() || cp_len == 0) return {};
  const std::size_t b0 = starts[cp_start];
  const std::size_t end_cp = (cp_len >= starts.size() - cp_start) ? starts.size() : (cp_start + cp_len);
  const std::size_t b1 = (end_cp >= starts.size()) ? s.size() : starts[end_cp];
  return std::string(s.substr(b0, b1 - b0));
}

std::filesystem::path Utf8ToFsPath(const std::string& utf8) {
  return std::filesystem::path(reinterpret_cast<const char8_t*>(utf8.c_str()));
}

std::string MakeTempSiblingPath(const std::string& dest_path) {
  static std::atomic<std::uint64_t> seq{0};
  const auto tick = static_cast<std::uint64_t>(
      std::chrono::steady_clock::now().time_since_epoch().count());
  return dest_path + ".huxtmp." + std::to_string(tick) + "." +
         std::to_string(seq.fetch_add(1, std::memory_order_relaxed));
}

bool AtomicWriteBytes(const File& destination, const Bytes& data) {
  const std::string& dest_path = destination.Path();
  if (dest_path.empty()) return false;
  const std::string tmp_path = MakeTempSiblingPath(dest_path);
  File tmp_file(tmp_path);
  if (tmp_file.WriteBytes(data)) {
    std::error_code ec;
    std::filesystem::rename(Utf8ToFsPath(tmp_path), Utf8ToFsPath(dest_path), ec);
    if (!ec) return true;
    std::error_code rm_ec;
    std::filesystem::remove(Utf8ToFsPath(tmp_path), rm_ec);
  }
  return destination.WriteBytes(data);
}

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

// Howard Hinnant integer civil-date conversions for Excel 1900 serial dates
std::int64_t DaysFromCivilDate(int y, int m, int d) {
  y -= (m <= 2) ? 1 : 0;
  const std::int64_t era = (y >= 0 ? y : y - 399) / 400;
  const unsigned yoe = static_cast<unsigned>(y - era * 400);
  const unsigned doy = (153u * static_cast<unsigned>(m + (m > 2 ? -3 : 9)) + 2u) / 5u + static_cast<unsigned>(d) - 1u;
  const unsigned doe = yoe * 365u + yoe / 4u - yoe / 100u + doy;
  return era * 146097 + static_cast<std::int64_t>(doe) - 719468;
}

void CivilFromExcelSerial(double serial, int& out_y, int& out_m, int& out_d) {
  const std::int64_t whole = static_cast<std::int64_t>(std::floor(serial));
  const std::int64_t z = ((whole >= 60) ? (whole - 25569) : (whole - 25568)) + 719468;
  const std::int64_t era = (z >= 0 ? z : z - 146096) / 146097;
  const unsigned doe = static_cast<unsigned>(z - era * 146097);
  const unsigned yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
  const std::int64_t y = static_cast<std::int64_t>(yoe) + era * 400;
  const unsigned doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
  const unsigned mp = (5 * doy + 2) / 153;
  const unsigned d = doy - (153 * mp + 2) / 5 + 1;
  const unsigned m = mp < 10 ? mp + 3 : mp - 9;
  out_y = static_cast<int>(y + (m <= 2 ? 1 : 0));
  out_m = static_cast<int>(m);
  out_d = static_cast<int>(d);
}

double ExcelSerialFromYmd(int y, int m, int d) {
  // Normalize month overflow/underflow like Excel DATE(2025, 14, 1)
  if (m > 12 || m < 1) {
    const int total_m = (m - 1);
    const int dy = (total_m >= 0) ? (total_m / 12) : ((total_m - 11) / 12);
    y += dy;
    m = total_m - dy * 12 + 1;
  }
  const std::int64_t days = DaysFromCivilDate(y, m, 1) + (d - 1);
  const std::int64_t serial = days + 25569;
  return static_cast<double>(serial < 60 ? serial - 1 : serial);
}

int DaysInMonth(int y, int m) {
  static constexpr int kDays[12] = {31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31};
  if (m < 1 || m > 12) return 30;
  if (m == 2 && ((y % 4 == 0 && y % 100 != 0) || (y % 400 == 0))) return 29;
  return kDays[m - 1];
}

bool MatchWildcardAsciiCi(std::string_view text, std::string_view pattern) {
  const std::string t = ToLowerAscii(text);
  const std::string p = ToLowerAscii(pattern);
  std::size_t ti = 0, pi = 0;
  std::size_t star_pi = std::string::npos, star_ti = 0;
  while (ti < t.size()) {
    if (pi < p.size() && (p[pi] == '?' || p[pi] == t[ti])) {
      ++ti;
      ++pi;
    } else if (pi < p.size() && p[pi] == '*') {
      star_pi = pi++;
      star_ti = ti;
    } else if (star_pi != std::string::npos) {
      pi = star_pi + 1;
      ti = ++star_ti;
    } else {
      return false;
    }
  }
  while (pi < p.size() && p[pi] == '*') ++pi;
  return pi == p.size();
}

// DAG-aware recursive-descent Excel/WPS formula evaluator supporting arithmetic, comparisons, string concat,
// cross-sheet references, DefinedName, structured Table[Col] references, wildcard criteria, and 100+ functions.
class FormulaEvaluator {
public:
  FormulaEvaluator(const Worksheet& sheet, std::string_view expr, const Workbook* workbook = nullptr,
                   FormulaEvalCache* cache = nullptr, std::uint32_t cur_row = 0, std::uint32_t cur_col = 0,
                   int depth = 0, const std::unordered_map<std::string, FormulaVal>* locals = nullptr,
                   const std::unordered_map<std::string, CellRangeSpec>* local_ranges = nullptr)
      : sheet_(sheet), workbook_(workbook), cache_(cache), cur_row_(cur_row), cur_col_(cur_col),
        depth_(depth), locals_(locals), local_ranges_(local_ranges), src_(expr) {}

  FormulaVal Run() {
    if (depth_ > 64) return FormulaVal::FromErr("#VALUE!");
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
  static constexpr std::size_t kMaxFormulaRangeCells = 250'000;
  static constexpr std::size_t kMaxFormulaStringBytes = 1'048'576;

  static bool RangeExceedsLimit(const CellRangeSpec& rng, std::size_t max_cells = kMaxFormulaRangeCells) {
    if (!rng.valid || !rng.sheet || rng.r2 < rng.r1 || rng.c2 < rng.c1) return true;
    const std::size_t rows = static_cast<std::size_t>(rng.r2 - rng.r1) + 1;
    const std::size_t cols = static_cast<std::size_t>(rng.c2 - rng.c1) + 1;
    return rows > max_cells / std::max<std::size_t>(1, cols);
  }

  static int SafeDoubleToInt(double v, int min_v, int max_v, bool& ok) {
    if (!std::isfinite(v) || v < static_cast<double>(min_v) || v > static_cast<double>(max_v)) {
      ok = false;
      return 0;
    }
    ok = true;
    return static_cast<int>(v);
  }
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

  const DefinedName* LookupDefinedName(std::string_view name) const {
    if (!workbook_ || name.empty()) return nullptr;
    const std::string lo = ToLowerAscii(name);
    std::optional<std::uint32_t> active_idx;
    for (std::size_t i = 0; i < workbook_->sheets.size(); ++i) {
      if (&workbook_->sheets[i] == &sheet_) { active_idx = static_cast<std::uint32_t>(i); break; }
    }
    const DefinedName* global_hit = nullptr;
    for (const auto& dn : workbook_->defined_names) {
      if (ToLowerAscii(dn.name) != lo) continue;
      if (dn.local_sheet_id.has_value()) {
        if (active_idx.has_value() && *dn.local_sheet_id == *active_idx) return &dn;
      } else {
        global_hit = &dn;
      }
    }
    return global_hit;
  }

  CellRangeSpec ResolveStructuredTableRef(std::string_view tok) const {
    const std::size_t lb = tok.find('[');
    const std::size_t rb = tok.rfind(']');
    if (lb == std::string_view::npos || rb == std::string_view::npos || rb <= lb + 1) return {};
    const std::string tname = ToLowerAscii(TrimSv(tok.substr(0, lb)));
    std::string_view col_spec = TrimSv(tok.substr(lb + 1, rb - lb - 1));
    bool this_row = false;
    if (col_spec.starts_with("@")) {
      this_row = true;
      col_spec = TrimSv(col_spec.substr(1));
      if (col_spec.size() >= 2 && col_spec.front() == '[' && col_spec.back() == ']') {
        col_spec = col_spec.substr(1, col_spec.size() - 2);
      }
    }
    const std::string cname = ToLowerAscii(col_spec);
    auto match_in_sheet = [&](const Worksheet& ws) -> CellRangeSpec {
      for (const auto& tbl : ws.tables) {
        if (!tname.empty() && ToLowerAscii(tbl.name) != tname && ToLowerAscii(tbl.display_name) != tname) continue;
        const std::uint32_t r0 = std::min(tbl.range.start.row, tbl.range.end.row);
        const std::uint32_t r1 = std::max(tbl.range.start.row, tbl.range.end.row);
        const std::uint32_t c0 = std::min(tbl.range.start.col, tbl.range.end.col);
        for (std::size_t ci = 0; ci < tbl.columns.size(); ++ci) {
          if (ToLowerAscii(tbl.columns[ci]) != cname) continue;
          const std::uint32_t col = c0 + static_cast<std::uint32_t>(ci);
          const std::uint32_t dr0 = tbl.header ? std::min(r1, r0 + 1) : r0;
          const std::uint32_t dr1 = (tbl.totals && r1 > dr0) ? (r1 - 1) : r1;
          if (this_row && &ws == &sheet_ && cur_row_ >= dr0 && cur_row_ <= dr1) {
            return CellRangeSpec{&ws, cur_row_, col, cur_row_, col, true};
          }
          return CellRangeSpec{&ws, dr0, col, dr1, col, true};
        }
      }
      return {};
    };
    if (auto hit = match_in_sheet(sheet_); hit.valid) return hit;
    if (workbook_) {
      for (const auto& ws : workbook_->sheets) {
        if (&ws == &sheet_) continue;
        if (auto hit = match_in_sheet(ws); hit.valid) return hit;
      }
    }
    return {};
  }

  CellRangeSpec ParseRangeSpec(std::string_view raw) {
    std::string_view tok = TrimSv(raw);
    if (local_ranges_ && !tok.empty() && tok.find('!') == std::string_view::npos &&
        tok.find(':') == std::string_view::npos) {
      if (auto it = local_ranges_->find(ToLowerAscii(tok)); it != local_ranges_->end()) {
        return it->second;
      }
    }
    if (tok.find('[') != std::string_view::npos && tok.find(']') != std::string_view::npos) {
      if (auto tr = ResolveStructuredTableRef(tok); tr.valid) return tr;
    }
    if (tok.find('!') == std::string_view::npos && tok.find(':') == std::string_view::npos && depth_ < 8) {
      if (const DefinedName* dn = LookupDefinedName(tok)) {
        std::string_view f = TrimSv(dn->formula);
        if (!f.empty() && f.front() == '=') f.remove_prefix(1);
        return FormulaEvaluator(sheet_, f, workbook_, cache_, cur_row_, cur_col_, depth_ + 1, locals_, local_ranges_)
            .ParseRangeSpec(f);
      }
    }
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

  FormulaVal EvalCellRef(const Worksheet* ws, std::uint32_t row, std::uint32_t col) const {
    if (!ws) return FormulaVal::FromErr("#REF!");
    const OfficeCell* c = ws->CellAt(row, col);
    if (!c || c->formula.empty() || !cache_) return CellToVal(c);
    const FormulaEvalCache::Key key{ws, row, col};
    if (auto it = cache_->state.find(key); it != cache_->state.end()) {
      if (it->second == FormulaEvalCache::State::Visiting) {
        return FormulaVal::FromErr("#CIRC!");
      }
      if (auto vit = cache_->values.find(key); vit != cache_->values.end()) {
        return vit->second;
      }
    }
    if (depth_ > 64) return FormulaVal::FromErr("#CIRC!");
    cache_->state[key] = FormulaEvalCache::State::Visiting;
    FormulaEvaluator dep(*ws, c->formula, workbook_, cache_, row, col, depth_ + 1);
    FormulaVal res = dep.Run();
    cache_->values[key] = res;
    cache_->state[key] = FormulaEvalCache::State::Done;
    return res;
  }

  static bool MatchCriteriaVal(const FormulaVal& cell_val, bool cell_empty, const FormulaVal& crit) {
    std::string cstr = crit.AsString();
    std::string_view op = "=";
    std::string_view rhs = cstr;
    if (rhs.starts_with("<>")) { op = "<>"; rhs.remove_prefix(2); }
    else if (rhs.starts_with(">=")) { op = ">="; rhs.remove_prefix(2); }
    else if (rhs.starts_with("<=")) { op = "<="; rhs.remove_prefix(2); }
    else if (rhs.starts_with(">")) { op = ">"; rhs.remove_prefix(1); }
    else if (rhs.starts_with("<")) { op = "<"; rhs.remove_prefix(1); }
    else if (rhs.starts_with("=")) { op = "="; rhs.remove_prefix(1); }

    const std::string rhs_s(rhs);
    char* end = nullptr;
    const double rhs_num = std::strtod(rhs_s.c_str(), &end);
    const bool rhs_is_num = (!rhs_s.empty() && end != rhs_s.c_str() && *end == '\0' && std::isfinite(rhs_num));
    if (rhs_is_num && !cell_empty && cell_val.kind == FormulaVal::Kind::Number) {
      const double lhs_num = cell_val.num;
      if (op == "=") return std::fabs(lhs_num - rhs_num) < 1e-9;
      if (op == "<>") return std::fabs(lhs_num - rhs_num) >= 1e-9;
      if (op == ">") return lhs_num > rhs_num;
      if (op == ">=") return lhs_num >= rhs_num;
      if (op == "<") return lhs_num < rhs_num;
      if (op == "<=") return lhs_num <= rhs_num;
    }
    const std::string lhs_s = cell_empty ? std::string{} : cell_val.AsString();
    if (rhs.find('*') != std::string_view::npos || rhs.find('?') != std::string_view::npos) {
      const bool m = MatchWildcardAsciiCi(lhs_s, rhs);
      if (op == "=") return m;
      if (op == "<>") return !m;
    }
    const std::string lhs_lo = ToLowerAscii(lhs_s);
    const std::string rhs_lo = ToLowerAscii(rhs);
    if (op == "=") return lhs_lo == rhs_lo;
    if (op == "<>") return lhs_lo != rhs_lo;
    if (op == ">") return lhs_lo > rhs_lo;
    if (op == ">=") return lhs_lo >= rhs_lo;
    if (op == "<") return lhs_lo < rhs_lo;
    if (op == "<=") return lhs_lo <= rhs_lo;
    return false;
  }

  bool MatchCriteria(const Worksheet* ws, const OfficeCell* cell, const FormulaVal& crit) const {
    if (!cell) return MatchCriteriaVal(FormulaVal::FromStr({}), true, crit);
    const Worksheet* target = ws ? ws : &sheet_;
    const FormulaVal cv = cell->formula.empty() ? CellToVal(cell) : EvalCellRef(target, cell->row, cell->col);
    const bool empty = (cell->formula.empty() && cell->DisplayText().empty());
    return MatchCriteriaVal(cv, empty, crit);
  }

  bool MatchCriteriaAt(const Worksheet* ws, std::uint32_t r, std::uint32_t c, const FormulaVal& crit) const {
    if (!ws) return false;
    const OfficeCell* cell = ws->CellAt(r, c);
    if (!cell) return MatchCriteriaVal(FormulaVal::FromStr({}), true, crit);
    const FormulaVal cv = EvalCellRef(ws, r, c);
    const bool empty = (cell->formula.empty() && cell->DisplayText().empty());
    return MatchCriteriaVal(cv, empty, crit);
  }

  static int ValKindRank(FormulaVal::Kind k) {
    switch (k) {
      case FormulaVal::Kind::Number: return 0;
      case FormulaVal::Kind::String: return 1;
      case FormulaVal::Kind::Bool: return 2;
      case FormulaVal::Kind::Error: return 3;
      case FormulaVal::Kind::Lambda: return 4;
    }
    return 4;
  }

  // Strictly transitive total order for std::sort (Number < String < Bool < Error).
  static int CompareValsStrict(const FormulaVal& a, const FormulaVal& b) {
    const int ra = ValKindRank(a.kind);
    const int rb = ValKindRank(b.kind);
    if (ra != rb) return (ra < rb) ? -1 : 1;
    if (a.kind == FormulaVal::Kind::Number) {
      const bool a_nan = std::isnan(a.num);
      const bool b_nan = std::isnan(b.num);
      if (a_nan || b_nan) return (a_nan == b_nan) ? 0 : (a_nan ? 1 : -1);
      if (a.num < b.num) return -1;
      if (a.num > b.num) return 1;
      return 0;
    }
    if (a.kind == FormulaVal::Kind::Bool) {
      if (a.boolean == b.boolean) return 0;
      return a.boolean ? 1 : -1;
    }
    const std::string as = ToLowerAscii(a.AsString());
    const std::string bs = ToLowerAscii(b.AsString());
    if (as == bs) return 0;
    return (as < bs) ? -1 : 1;
  }

  static int CompareVals(const FormulaVal& a, const FormulaVal& b) {
    bool a_ok = false, b_ok = false;
    const double an = a.AsNumber(a_ok);
    const double bn = b.AsNumber(b_ok);
    if (a_ok && b_ok && a.kind != FormulaVal::Kind::String && b.kind != FormulaVal::Kind::String) {
      if (std::isnan(an) || std::isnan(bn)) return (std::isnan(an) == std::isnan(bn)) ? 0 : (std::isnan(an) ? 1 : -1);
      if (std::fabs(an - bn) < 1e-12) return 0;
      return (an < bn) ? -1 : 1;
    }
    if (a.kind != b.kind) {
      return (ValKindRank(a.kind) < ValKindRank(b.kind)) ? -1 : 1;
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
        const std::string ls = lhs.AsString();
        const std::string rs = rhs.AsString();
        if (ls.size() + rs.size() > kMaxFormulaStringBytes) {
          error_ = "#VALUE!";
          return FormulaVal::FromErr("#VALUE!");
        }
        lhs = FormulaVal::FromStr(ls + rs);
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
      if (depth_ >= 64) { error_ = "#VALUE!"; return FormulaVal::FromErr("#VALUE!"); }
      ++pos_;
      ++depth_;
      const FormulaVal v = ParseUnary();
      --depth_;
      if (v.IsError()) return v;
      bool ok = false;
      const double n = v.AsNumber(ok);
      if (!ok) { error_ = "#VALUE!"; return FormulaVal::FromErr("#VALUE!"); }
      return FormulaVal::FromNum(-n);
    }
    if (pos_ < src_.size() && src_[pos_] == '+') {
      if (depth_ >= 64) { error_ = "#VALUE!"; return FormulaVal::FromErr("#VALUE!"); }
      ++pos_;
      ++depth_;
      const FormulaVal v = ParseUnary();
      --depth_;
      return v;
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
    if (depth_ >= 64) return FormulaVal::FromErr("#VALUE!");
    FormulaEvaluator child(sheet_, sub, workbook_, cache_, cur_row_, cur_col_, depth_ + 1, locals_, local_ranges_);
    return child.Run();
  }

  static bool IsValidLetName(std::string_view name) {
    if (name.empty() || name.size() > 255) return false;
    const unsigned char c0 = static_cast<unsigned char>(name[0]);
    if (!(std::isalpha(c0) || c0 == '_' || c0 >= 0x80)) return false;
    for (std::size_t i = 1; i < name.size(); ++i) {
      const unsigned char c = static_cast<unsigned char>(name[i]);
      if (!(std::isalnum(c) || c == '_' || c == '.' || c >= 0x80)) return false;
    }
    const std::string lo = ToLowerAscii(name);
    if (lo == "true" || lo == "false") return false;
    if (CellAddress::Parse(name).has_value()) return false;
    return true;
  }

  static std::vector<std::string> SplitStringByDelim(const std::string& text, const std::string& delim,
                                                     bool ignore_empty, bool case_insensitive) {
    std::vector<std::string> out;
    if (delim.empty()) {
      if (!ignore_empty || !text.empty()) out.push_back(text);
      return out;
    }
    const std::string hay = case_insensitive ? ToLowerAscii(text) : text;
    const std::string ndl = case_insensitive ? ToLowerAscii(delim) : delim;
    std::size_t pos = 0;
    while (pos <= text.size()) {
      const std::size_t found = hay.find(ndl, pos);
      if (found == std::string::npos) {
        std::string part = text.substr(pos);
        if (!ignore_empty || !part.empty()) out.push_back(std::move(part));
        break;
      }
      std::string part = text.substr(pos, found - pos);
      if (!ignore_empty || !part.empty()) out.push_back(std::move(part));
      pos = found + delim.size();
    }
    return out;
  }

  FormulaVal RangeToMatrix(const CellRangeSpec& rng) const {
    if (!rng.valid || !rng.sheet || RangeExceedsLimit(rng, 50000)) return FormulaVal::FromErr("#VALUE!");
    const std::size_t nr = static_cast<std::size_t>(rng.r2 - rng.r1) + 1;
    const std::size_t nc = static_cast<std::size_t>(rng.c2 - rng.c1) + 1;
    std::vector<std::vector<FormulaVal>> mat(nr, std::vector<FormulaVal>(nc));
    for (std::size_t dr = 0; dr < nr; ++dr) {
      for (std::size_t dc = 0; dc < nc; ++dc) {
        mat[dr][dc] = EvalCellRef(rng.sheet, rng.r1 + static_cast<std::uint32_t>(dr),
                                  rng.c1 + static_cast<std::uint32_t>(dc));
      }
    }
    return FormulaVal::FromMatrix(std::move(mat));
  }

  std::vector<double> ReadRangeNumbers(const CellRangeSpec& rng) const {
    std::vector<double> vals;
    if (!rng.valid || !rng.sheet) return vals;
    for (const auto& row : rng.sheet->rows) {
      if (row.row_index < rng.r1 || row.row_index > rng.r2) continue;
      for (const auto& cell : row.cells) {
        if (cell.col >= rng.c1 && cell.col <= rng.c2) {
          if (!cell.formula.empty() && cache_) {
            const FormulaVal fv = EvalCellRef(rng.sheet, row.row_index, cell.col);
            if (fv.kind == FormulaVal::Kind::Number) vals.push_back(fv.num);
          } else if (cell.numeric_value.has_value()) {
            vals.push_back(*cell.numeric_value);
          }
        }
      }
    }
    return vals;
  }

  std::vector<std::vector<FormulaVal>> ArgToMatrix(std::string_view arg) {
    const std::string_view trimmed = TrimSv(arg);
    const bool no_expr = (trimmed.find('"') == std::string_view::npos &&
                          trimmed.find('(') == std::string_view::npos &&
                          trimmed.find_first_of("+-*/^=<>") == std::string_view::npos);
    if (no_expr && (trimmed.find(':') != std::string_view::npos ||
                    trimmed.find('[') != std::string_view::npos ||
                    (local_ranges_ && local_ranges_->contains(ToLowerAscii(trimmed))) ||
                    LookupDefinedName(trimmed) != nullptr)) {
      const CellRangeSpec rng = ParseRangeSpec(trimmed);
      if (rng.valid && rng.sheet) {
        if (RangeExceedsLimit(rng, 10000)) return {{FormulaVal::FromErr("#VALUE!")}};
        const FormulaVal m = RangeToMatrix(rng);
        if (m.IsArray()) return m.matrix;
        return {{m}};
      }
    }
    const FormulaVal v = EvalSub(arg);
    if (v.IsArray()) return v.matrix;
    return {{v}};
  }

  FormulaVal InvokeLambda(const LambdaDef& def, const std::vector<FormulaVal>& call_args) {
    if (depth_ >= 56) return FormulaVal::FromErr("#VALUE!");
    if (call_args.size() != def.params.size()) return FormulaVal::FromErr("#VALUE!");
    std::unordered_map<std::string, FormulaVal> env = def.env;
    if (locals_) {
      for (const auto& [k, v] : *locals_) env.try_emplace(k, v);
    }
    for (std::size_t i = 0; i < def.params.size(); ++i) {
      env[def.params[i]] = call_args[i];
    }
    FormulaEvaluator body(sheet_, def.body, workbook_, cache_, cur_row_, cur_col_, depth_ + 1, &env, local_ranges_);
    return body.Run();
  }

  FormulaVal ParseFunction(std::string_view fn_name) {
    std::string fn = ToLowerAscii(fn_name);
    if (fn.starts_with("_xlfn.")) fn.erase(0, 6);
    if (fn.starts_with("_xlws.")) fn.erase(0, 6);
    if (pos_ >= src_.size() || src_[pos_] != '(') {
      error_ = "#NAME?";
      return FormulaVal::FromErr("#NAME?");
    }
    ++pos_;
    const auto raw_args = SplitRawArgs();
    if (!error_.empty()) return FormulaVal::FromErr(error_);

    // Invoke LET-bound LAMBDA by name: LET(f, LAMBDA(x, x*2), f(5))
    if (locals_) {
      if (auto it = locals_->find(fn); it != locals_->end() && it->second.kind == FormulaVal::Kind::Lambda &&
                                       it->second.lambda) {
        std::vector<FormulaVal> cargs;
        cargs.reserve(raw_args.size());
        for (std::string_view a : raw_args) {
          const auto mat = ArgToMatrix(a);
          if (mat.size() == 1 && mat[0].size() == 1) cargs.push_back(mat[0][0]);
          else cargs.push_back(FormulaVal::FromMatrix(mat));
        }
        return InvokeLambda(*it->second.lambda, cargs);
      }
    }

    // First-class LAMBDA(param1, [param2...], body) with optional immediate call LAMBDA(...)(arg1, ...)
    if (fn == "lambda") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      auto def = std::make_shared<LambdaDef>();
      for (std::size_t i = 0; i + 1 < raw_args.size(); ++i) {
        const std::string_view pn = TrimSv(raw_args[i]);
        if (!IsValidLetName(pn)) return FormulaVal::FromErr("#NAME?");
        def->params.push_back(ToLowerAscii(pn));
      }
      def->body = std::string(TrimSv(raw_args.back()));
      if (def->body.empty()) return FormulaVal::FromErr("#VALUE!");
      if (locals_) def->env = *locals_;
      SkipWs();
      if (pos_ < src_.size() && src_[pos_] == '(') {
        ++pos_;
        const auto call_raw = SplitRawArgs();
        if (!error_.empty()) return FormulaVal::FromErr(error_);
        std::vector<FormulaVal> cargs;
        cargs.reserve(call_raw.size());
        for (std::string_view a : call_raw) {
          const auto mat = ArgToMatrix(a);
          if (mat.size() == 1 && mat[0].size() == 1) cargs.push_back(mat[0][0]);
          else cargs.push_back(FormulaVal::FromMatrix(mat));
        }
        return InvokeLambda(*def, cargs);
      }
      return FormulaVal::FromLambda(std::move(def));
    }

    // Higher-order LAMBDA array combinators: MAP, REDUCE, SCAN, BYROW, BYCOL
    if (fn == "map") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal lf = EvalSub(raw_args.back());
      if (lf.IsError()) return lf;
      if (lf.kind != FormulaVal::Kind::Lambda || !lf.lambda) return FormulaVal::FromErr("#VALUE!");
      std::vector<std::vector<std::vector<FormulaVal>>> mats;
      std::size_t rows = 1, cols = 1;
      for (std::size_t i = 0; i + 1 < raw_args.size(); ++i) {
        auto m = ArgToMatrix(raw_args[i]);
        rows = std::max(rows, m.size());
        cols = std::max(cols, m.empty() ? 1 : m[0].size());
        mats.push_back(std::move(m));
      }
      if (rows * cols > 5000) return FormulaVal::FromErr("#VALUE!");
      std::vector<std::vector<FormulaVal>> out(rows, std::vector<FormulaVal>(cols));
      for (std::size_t r = 0; r < rows; ++r) {
        for (std::size_t c = 0; c < cols; ++c) {
          std::vector<FormulaVal> args;
          args.reserve(mats.size());
          for (const auto& m : mats) {
            const std::size_t rr = (m.size() == 1) ? 0 : r;
            const std::size_t cc = (m[0].size() == 1) ? 0 : c;
            if (rr >= m.size() || cc >= m[rr].size()) args.push_back(FormulaVal::FromErr("#N/A"));
            else args.push_back(m[rr][cc]);
          }
          out[r][c] = InvokeLambda(*lf.lambda, args);
        }
      }
      return FormulaVal::FromMatrix(std::move(out));
    }
    if (fn == "reduce" || fn == "scan") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      FormulaVal acc = raw_args[0].empty() ? FormulaVal::FromNum(0.0) : EvalSub(raw_args[0]);
      if (acc.IsError()) return acc;
      const auto mat = ArgToMatrix(raw_args[1]);
      const FormulaVal lf = EvalSub(raw_args[2]);
      if (lf.IsError()) return lf;
      if (lf.kind != FormulaVal::Kind::Lambda || !lf.lambda) return FormulaVal::FromErr("#VALUE!");
      if (mat.empty() || mat[0].empty()) return acc;
      if (mat.size() * mat[0].size() > 5000) return FormulaVal::FromErr("#VALUE!");
      std::vector<std::vector<FormulaVal>> out(mat.size(), std::vector<FormulaVal>(mat[0].size()));
      for (std::size_t r = 0; r < mat.size(); ++r) {
        for (std::size_t c = 0; c < mat[r].size(); ++c) {
          acc = InvokeLambda(*lf.lambda, {acc, mat[r][c]});
          if (fn == "scan") out[r][c] = acc;
        }
      }
      return (fn == "scan") ? FormulaVal::FromMatrix(std::move(out)) : acc;
    }
    if (fn == "byrow" || fn == "bycol") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const auto mat = ArgToMatrix(raw_args[0]);
      const FormulaVal lf = EvalSub(raw_args[1]);
      if (lf.IsError()) return lf;
      if (lf.kind != FormulaVal::Kind::Lambda || !lf.lambda) return FormulaVal::FromErr("#VALUE!");
      if (mat.empty() || mat[0].empty()) return FormulaVal::FromErr("#CALC!");
      if (fn == "byrow") {
        std::vector<std::vector<FormulaVal>> out;
        out.reserve(mat.size());
        for (std::size_t r = 0; r < mat.size(); ++r) {
          std::vector<std::vector<FormulaVal>> slice = {mat[r]};
          FormulaVal arg = FormulaVal::FromMatrix(std::move(slice));
          if (arg.matrix.empty()) arg.matrix = {mat[r]};
          out.push_back({InvokeLambda(*lf.lambda, {arg})});
        }
        return FormulaVal::FromMatrix(std::move(out));
      } else {
        const std::size_t ncols = mat[0].size();
        std::vector<FormulaVal> row_out;
        row_out.reserve(ncols);
        for (std::size_t c = 0; c < ncols; ++c) {
          std::vector<std::vector<FormulaVal>> slice;
          slice.reserve(mat.size());
          for (std::size_t r = 0; r < mat.size(); ++r) {
            slice.push_back({c < mat[r].size() ? mat[r][c] : FormulaVal::FromNum(0.0)});
          }
          FormulaVal arg = FormulaVal::FromMatrix(std::move(slice));
          row_out.push_back(InvokeLambda(*lf.lambda, {arg}));
        }
        return FormulaVal::FromMatrix({std::move(row_out)});
      }
    }

    // Dynamic range reference: OFFSET(reference, rows, cols, [height], [width])
    if (fn == "offset") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec base = ParseRangeSpec(raw_args[0]);
      if (!base.valid || !base.sheet) return FormulaVal::FromErr("#REF!");
      bool ok_r = false, ok_c = false;
      const int dr = SafeDoubleToInt(std::trunc(EvalSub(raw_args[1]).AsNumber(ok_r)), -1048576, 1048576, ok_r);
      const int dc = SafeDoubleToInt(std::trunc(EvalSub(raw_args[2]).AsNumber(ok_c)), -16384, 16384, ok_c);
      if (!ok_r || !ok_c) return FormulaVal::FromErr("#VALUE!");
      int h = static_cast<int>(base.r2 - base.r1 + 1);
      int w = static_cast<int>(base.c2 - base.c1 + 1);
      if (raw_args.size() >= 4 && !raw_args[3].empty()) {
        bool ok_h = false;
        h = SafeDoubleToInt(std::trunc(EvalSub(raw_args[3]).AsNumber(ok_h)), 1, 10000, ok_h);
        if (!ok_h || h <= 0) return FormulaVal::FromErr("#REF!");
      }
      if (raw_args.size() >= 5 && !raw_args[4].empty()) {
        bool ok_w = false;
        w = SafeDoubleToInt(std::trunc(EvalSub(raw_args[4]).AsNumber(ok_w)), 1, 1000, ok_w);
        if (!ok_w || w <= 0) return FormulaVal::FromErr("#REF!");
      }
      const std::int64_t r1 = static_cast<std::int64_t>(base.r1) + dr;
      const std::int64_t c1 = static_cast<std::int64_t>(base.c1) + dc;
      if (r1 < 1 || c1 < 1 || r1 + h - 1 > 1048576 || c1 + w - 1 > 16384) return FormulaVal::FromErr("#REF!");
      const CellRangeSpec out_rng{base.sheet, static_cast<std::uint32_t>(r1), static_cast<std::uint32_t>(c1),
                                  static_cast<std::uint32_t>(r1 + h - 1), static_cast<std::uint32_t>(c1 + w - 1), true};
      if (RangeExceedsLimit(out_rng, 10000)) return FormulaVal::FromErr("#VALUE!");
      return RangeToMatrix(out_rng);
    }

    // Dynamic array shaping: VSTACK, HSTACK, TAKE, DROP, CHOOSECOLS, CHOOSEROWS, TOCOL, TOROW
    if (fn == "vstack" || fn == "hstack") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      std::vector<std::vector<std::vector<FormulaVal>>> mats;
      mats.reserve(raw_args.size());
      for (std::string_view a : raw_args) mats.push_back(ArgToMatrix(a));
      if (fn == "vstack") {
        std::size_t max_c = 0, total_r = 0;
        for (const auto& m : mats) {
          total_r += m.size();
          for (const auto& r : m) max_c = std::max(max_c, r.size());
        }
        if (total_r == 0 || max_c == 0 || total_r * max_c > 10000) return FormulaVal::FromErr("#VALUE!");
        std::vector<std::vector<FormulaVal>> out;
        out.reserve(total_r);
        for (const auto& m : mats) {
          for (const auto& r : m) {
            auto row = r;
            while (row.size() < max_c) row.push_back(FormulaVal::FromErr("#N/A"));
            out.push_back(std::move(row));
          }
        }
        return FormulaVal::FromMatrix(std::move(out));
      } else {
        std::size_t max_r = 0, total_c = 0;
        for (const auto& m : mats) {
          max_r = std::max(max_r, m.size());
          total_c += m.empty() ? 0 : m[0].size();
        }
        if (max_r == 0 || total_c == 0 || max_r * total_c > 10000) return FormulaVal::FromErr("#VALUE!");
        std::vector<std::vector<FormulaVal>> out(max_r);
        for (std::size_t r = 0; r < max_r; ++r) {
          out[r].reserve(total_c);
          for (const auto& m : mats) {
            const std::size_t mc = m.empty() ? 0 : m[0].size();
            for (std::size_t c = 0; c < mc; ++c) {
              out[r].push_back((r < m.size() && c < m[r].size()) ? m[r][c] : FormulaVal::FromErr("#N/A"));
            }
          }
        }
        return FormulaVal::FromMatrix(std::move(out));
      }
    }
    if (fn == "take" || fn == "drop") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const auto mat = ArgToMatrix(raw_args[0]);
      if (mat.empty() || mat[0].empty()) return FormulaVal::FromErr("#CALC!");
      const int R = static_cast<int>(mat.size());
      const int C = static_cast<int>(mat[0].size());
      int r_arg = (fn == "take") ? R : 0;
      int c_arg = (fn == "take") ? C : 0;
      if (!raw_args[1].empty()) {
        bool ok = false;
        r_arg = SafeDoubleToInt(std::trunc(EvalSub(raw_args[1]).AsNumber(ok)), -100000, 100000, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        bool ok = false;
        c_arg = SafeDoubleToInt(std::trunc(EvalSub(raw_args[2]).AsNumber(ok)), -100000, 100000, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      int r0 = 0, r1 = R, c0 = 0, c1 = C;
      if (fn == "take") {
        if (r_arg == 0 || c_arg == 0) return FormulaVal::FromErr("#CALC!");
        if (r_arg > 0) r1 = std::min(R, r_arg);
        else r0 = std::max(0, R + r_arg);
        if (c_arg > 0) c1 = std::min(C, c_arg);
        else c0 = std::max(0, C + c_arg);
      } else {
        if (r_arg > 0) r0 = std::min(R, r_arg);
        else if (r_arg < 0) r1 = std::max(0, R + r_arg);
        if (c_arg > 0) c0 = std::min(C, c_arg);
        else if (c_arg < 0) c1 = std::max(0, C + c_arg);
      }
      if (r0 >= r1 || c0 >= c1) return FormulaVal::FromErr("#CALC!");
      std::vector<std::vector<FormulaVal>> out;
      for (int r = r0; r < r1; ++r) {
        std::vector<FormulaVal> row;
        for (int c = c0; c < c1; ++c) row.push_back(mat[static_cast<std::size_t>(r)][static_cast<std::size_t>(c)]);
        out.push_back(std::move(row));
      }
      return FormulaVal::FromMatrix(std::move(out));
    }
    if (fn == "choosecols" || fn == "chooserows") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const auto mat = ArgToMatrix(raw_args[0]);
      if (mat.empty() || mat[0].empty()) return FormulaVal::FromErr("#VALUE!");
      const int R = static_cast<int>(mat.size());
      const int C = static_cast<int>(mat[0].size());
      std::vector<int> idxs;
      for (std::size_t i = 1; i < raw_args.size(); ++i) {
        bool ok = false;
        const int idx = SafeDoubleToInt(std::trunc(EvalSub(raw_args[i]).AsNumber(ok)), -100000, 100000, ok);
        const int lim = (fn == "choosecols") ? C : R;
        if (!ok || idx == 0 || std::abs(idx) > lim) return FormulaVal::FromErr("#VALUE!");
        idxs.push_back(idx > 0 ? (idx - 1) : (lim + idx));
      }
      if (fn == "choosecols") {
        std::vector<std::vector<FormulaVal>> out(mat.size());
        for (std::size_t r = 0; r < mat.size(); ++r) {
          for (int ci : idxs) out[r].push_back(mat[r][static_cast<std::size_t>(ci)]);
        }
        return FormulaVal::FromMatrix(std::move(out));
      } else {
        std::vector<std::vector<FormulaVal>> out;
        for (int ri : idxs) out.push_back(mat[static_cast<std::size_t>(ri)]);
        return FormulaVal::FromMatrix(std::move(out));
      }
    }
    if (fn == "tocol" || fn == "torow") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const auto mat = ArgToMatrix(raw_args[0]);
      int ignore = 0;
      if (raw_args.size() >= 2 && !raw_args[1].empty()) {
        bool ok = false;
        ignore = SafeDoubleToInt(std::trunc(EvalSub(raw_args[1]).AsNumber(ok)), 0, 3, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      const bool by_col = (raw_args.size() >= 3 && !raw_args[2].empty()) ? EvalSub(raw_args[2]).AsBool() : false;
      std::vector<FormulaVal> flat;
      auto keep = [&](const FormulaVal& v) {
        const bool is_blank = (v.kind == FormulaVal::Kind::String && v.str.empty());
        if ((ignore == 1 || ignore == 3) && is_blank) return false;
        if ((ignore == 2 || ignore == 3) && v.IsError()) return false;
        return true;
      };
      const std::size_t R = mat.size();
      const std::size_t C = mat.empty() ? 0 : mat[0].size();
      if (by_col) {
        for (std::size_t c = 0; c < C; ++c) {
          for (std::size_t r = 0; r < R; ++r) {
            if (c < mat[r].size() && keep(mat[r][c])) flat.push_back(mat[r][c]);
          }
        }
      } else {
        for (std::size_t r = 0; r < R; ++r) {
          for (std::size_t c = 0; c < mat[r].size(); ++c) {
            if (keep(mat[r][c])) flat.push_back(mat[r][c]);
          }
        }
      }
      if (flat.empty()) return FormulaVal::FromErr("#CALC!");
      if (fn == "torow") return FormulaVal::FromMatrix({std::move(flat)});
      std::vector<std::vector<FormulaVal>> col_mat;
      col_mat.reserve(flat.size());
      for (auto& v : flat) col_mat.push_back({std::move(v)});
      return FormulaVal::FromMatrix(std::move(col_mat));
    }

    // Financial & Statistical paired-array functions: XNPV, XIRR, CORREL, FORECAST.LINEAR
    if (fn == "xnpv" || fn == "xirr") {
      auto read_num_vec = [&](std::string_view a, std::vector<double>& out) -> bool {
        const auto m = ArgToMatrix(a);
        for (const auto& row : m) {
          for (const auto& cell : row) {
            if (cell.IsError()) return false;
            bool ok = false;
            const double v = cell.AsNumber(ok);
            if (!ok || !std::isfinite(v)) return false;
            out.push_back(v);
          }
        }
        return !out.empty();
      };
      if (fn == "xnpv") {
        if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
        bool ok_r = false;
        const double rate = EvalSub(raw_args[0]).AsNumber(ok_r);
        if (!ok_r || rate <= -1.0) return FormulaVal::FromErr("#NUM!");
        std::vector<double> vals, dates;
        if (!read_num_vec(raw_args[1], vals) || !read_num_vec(raw_args[2], dates) || vals.size() != dates.size()) {
          return FormulaVal::FromErr("#NUM!");
        }
        const double d0 = dates[0];
        double npv = 0.0;
        for (std::size_t i = 0; i < vals.size(); ++i) {
          npv += vals[i] / std::pow(1.0 + rate, (dates[i] - d0) / 365.0);
        }
        return std::isfinite(npv) ? FormulaVal::FromNum(npv) : FormulaVal::FromErr("#NUM!");
      } else {
        if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
        std::vector<double> vals, dates;
        if (!read_num_vec(raw_args[0], vals) || !read_num_vec(raw_args[1], dates) ||
            vals.size() != dates.size() || vals.size() < 2) {
          return FormulaVal::FromErr("#NUM!");
        }
        double r = 0.1;
        if (raw_args.size() >= 3 && !raw_args[2].empty()) {
          bool ok_g = false;
          const double g = EvalSub(raw_args[2]).AsNumber(ok_g);
          if (ok_g && std::isfinite(g) && g > -0.999) r = g;
        }
        const double d0 = dates[0];
        for (int iter = 0; iter < 100; ++iter) {
          if (!std::isfinite(r) || r <= -0.999999) return FormulaVal::FromErr("#NUM!");
          double f = 0.0, df = 0.0;
          for (std::size_t i = 0; i < vals.size(); ++i) {
            const double t = (dates[i] - d0) / 365.0;
            const double pw = std::pow(1.0 + r, t);
            if (!std::isfinite(pw) || std::fabs(pw) < 1e-300) return FormulaVal::FromErr("#NUM!");
            f += vals[i] / pw;
            df -= t * vals[i] / (pw * (1.0 + r));
          }
          if (std::fabs(f) < 1e-7) break;
          if (!std::isfinite(df) || std::fabs(df) < 1e-15) return FormulaVal::FromErr("#NUM!");
          const double step = std::clamp(f / df, -0.5, 0.5);
          r -= step;
        }
        return std::isfinite(r) ? FormulaVal::FromNum(r) : FormulaVal::FromErr("#NUM!");
      }
    }
    if (fn == "correl" || fn == "forecast" || fn == "forecast.linear") {
      auto read_pair = [&](std::string_view a1, std::string_view a2,
                           std::vector<double>& v1, std::vector<double>& v2) -> bool {
        const auto m1 = ArgToMatrix(a1);
        const auto m2 = ArgToMatrix(a2);
        std::vector<FormulaVal> f1, f2;
        for (const auto& r : m1) for (const auto& c : r) f1.push_back(c);
        for (const auto& r : m2) for (const auto& c : r) f2.push_back(c);
        if (f1.size() != f2.size() || f1.empty()) return false;
        for (std::size_t i = 0; i < f1.size(); ++i) {
          bool ok1 = false, ok2 = false;
          const double x = f1[i].AsNumber(ok1), y = f2[i].AsNumber(ok2);
          if (ok1 && ok2 && std::isfinite(x) && std::isfinite(y)) {
            v1.push_back(x);
            v2.push_back(y);
          }
        }
        return v1.size() >= 2;
      };
      if (fn == "correl") {
        if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
        std::vector<double> xs, ys;
        if (!read_pair(raw_args[0], raw_args[1], xs, ys)) return FormulaVal::FromErr("#DIV/0!");
        const double n = static_cast<double>(xs.size());
        double mx = 0.0, my = 0.0;
        for (std::size_t i = 0; i < xs.size(); ++i) { mx += xs[i]; my += ys[i]; }
        mx /= n; my /= n;
        double num = 0.0, dx2 = 0.0, dy2 = 0.0;
        for (std::size_t i = 0; i < xs.size(); ++i) {
          const double dx = xs[i] - mx, dy = ys[i] - my;
          num += dx * dy; dx2 += dx * dx; dy2 += dy * dy;
        }
        const double denom = std::sqrt(dx2 * dy2);
        if (denom < 1e-15) return FormulaVal::FromErr("#DIV/0!");
        return FormulaVal::FromNum(num / denom);
      } else {
        if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
        bool ok_x = false;
        const double x_target = EvalSub(raw_args[0]).AsNumber(ok_x);
        if (!ok_x || !std::isfinite(x_target)) return FormulaVal::FromErr("#VALUE!");
        std::vector<double> ys, xs;
        if (!read_pair(raw_args[1], raw_args[2], ys, xs)) return FormulaVal::FromErr("#DIV/0!");
        const double n = static_cast<double>(xs.size());
        double mx = 0.0, my = 0.0;
        for (std::size_t i = 0; i < xs.size(); ++i) { mx += xs[i]; my += ys[i]; }
        mx /= n; my /= n;
        double num = 0.0, den = 0.0;
        for (std::size_t i = 0; i < xs.size(); ++i) {
          num += (xs[i] - mx) * (ys[i] - my);
          den += (xs[i] - mx) * (xs[i] - mx);
        }
        if (std::fabs(den) < 1e-15) return FormulaVal::FromErr("#DIV/0!");
        const double slope = num / den;
        const double intercept = my - slope * mx;
        return FormulaVal::FromNum(intercept + slope * x_target);
      }
    }

    // Lexical variable binding: LET(name1, val1, [name2, val2, ...], calculation)
    if (fn == "let") {
      if (raw_args.size() < 3 || (raw_args.size() % 2) == 0) return FormulaVal::FromErr("#VALUE!");
      if (depth_ >= 60) return FormulaVal::FromErr("#VALUE!");
      std::unordered_map<std::string, FormulaVal> next_locals =
          locals_ ? *locals_ : std::unordered_map<std::string, FormulaVal>{};
      std::unordered_map<std::string, CellRangeSpec> next_ranges =
          local_ranges_ ? *local_ranges_ : std::unordered_map<std::string, CellRangeSpec>{};
      for (std::size_t i = 0; i + 1 < raw_args.size(); i += 2) {
        const std::string_view var_name = TrimSv(raw_args[i]);
        if (!IsValidLetName(var_name)) return FormulaVal::FromErr("#NAME?");
        const std::string key = ToLowerAscii(var_name);
        const std::string_view val_expr = TrimSv(raw_args[i + 1]);
        if (val_expr.empty()) return FormulaVal::FromErr("#VALUE!");
        const bool looks_like_range =
            (val_expr.find('"') == std::string_view::npos && val_expr.find('(') == std::string_view::npos &&
             val_expr.find_first_of("+-*/^=<>") == std::string_view::npos &&
             (val_expr.find(':') != std::string_view::npos || val_expr.find('[') != std::string_view::npos ||
              next_ranges.contains(ToLowerAscii(val_expr)) || LookupDefinedName(val_expr) != nullptr));
        CellRangeSpec bound_rng{};
        if (looks_like_range) {
          FormulaEvaluator probe(sheet_, val_expr, workbook_, cache_, cur_row_, cur_col_, depth_ + 1, &next_locals,
                                 &next_ranges);
          bound_rng = probe.ParseRangeSpec(val_expr);
        }
        if (bound_rng.valid && bound_rng.sheet &&
            (bound_rng.r2 > bound_rng.r1 || bound_rng.c2 > bound_rng.c1)) {
          next_ranges[key] = bound_rng;
          next_locals[key] = RangeToMatrix(bound_rng);
        } else {
          next_ranges.erase(key);
          FormulaEvaluator sub(sheet_, val_expr, workbook_, cache_, cur_row_, cur_col_, depth_ + 1, &next_locals,
                               &next_ranges);
          next_locals[key] = sub.Run();
        }
      }
      FormulaEvaluator body(sheet_, raw_args.back(), workbook_, cache_, cur_row_, cur_col_, depth_ + 1, &next_locals,
                            &next_ranges);
      return body.Run();
    }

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
    if (fn == "ifna") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal v = EvalSub(raw_args[0]);
      return (v.IsError() && v.str == "#N/A") ? EvalSub(raw_args[1]) : v;
    }
    if (fn == "na") return FormulaVal::FromErr("#N/A");
    if (fn == "istext") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromBool(EvalSub(raw_args[0]).kind == FormulaVal::Kind::String);
    }
    if (fn == "islogical") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromBool(EvalSub(raw_args[0]).kind == FormulaVal::Kind::Bool);
    }
    if (fn == "xor") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      bool acc = false;
      for (std::string_view arg : raw_args) {
        const FormulaVal v = EvalSub(arg);
        if (v.IsError()) return v;
        if (v.AsBool()) acc = !acc;
      }
      return FormulaVal::FromBool(acc);
    }
    if (fn == "ifs") {
      if (raw_args.size() < 2 || (raw_args.size() % 2) != 0) return FormulaVal::FromErr("#VALUE!");
      for (std::size_t i = 0; i + 1 < raw_args.size(); i += 2) {
        const FormulaVal c = EvalSub(raw_args[i]);
        if (c.IsError()) return c;
        if (c.AsBool()) return EvalSub(raw_args[i + 1]);
      }
      return FormulaVal::FromErr("#N/A");
    }
    if (fn == "switch") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal expr_v = EvalSub(raw_args[0]);
      if (expr_v.IsError()) return expr_v;
      std::size_t i = 1;
      for (; i + 1 < raw_args.size(); i += 2) {
        const FormulaVal cand = EvalSub(raw_args[i]);
        if (cand.IsError()) return cand;
        if (CompareVals(expr_v, cand) == 0) return EvalSub(raw_args[i + 1]);
      }
      if (i < raw_args.size()) return EvalSub(raw_args[i]);
      return FormulaVal::FromErr("#N/A");
    }
    if (fn == "choose") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      bool ok = false;
      const double idx_d = EvalSub(raw_args[0]).AsNumber(ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      const int idx = SafeDoubleToInt(std::round(idx_d), 1, static_cast<int>(raw_args.size()) - 1, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      return EvalSub(raw_args[static_cast<std::size_t>(idx)]);
    }
    if (fn == "row" || fn == "column") {
      if (raw_args.empty()) {
        const std::uint32_t v = (fn == "row") ? cur_row_ : cur_col_;
        return FormulaVal::FromNum(static_cast<double>(v == 0 ? 1 : v));
      }
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      if (!rng.valid) return FormulaVal::FromErr("#REF!");
      return FormulaVal::FromNum(static_cast<double>(fn == "row" ? rng.r1 : rng.c1));
    }
    if (fn == "rows" || fn == "columns") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      if (!rng.valid) return FormulaVal::FromErr("#REF!");
      return FormulaVal::FromNum(static_cast<double>(fn == "rows" ? (rng.r2 - rng.r1 + 1) : (rng.c2 - rng.c1 + 1)));
    }
    if (fn == "indirect") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal ref_v = EvalSub(raw_args[0]);
      if (ref_v.IsError()) return ref_v;
      const CellRangeSpec rng = ParseRangeSpec(ref_v.AsString());
      if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
      return EvalCellRef(rng.sheet, rng.r1, rng.c1);
    }
    if (fn == "countblank") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
      if (RangeExceedsLimit(rng)) return FormulaVal::FromErr("#VALUE!");
      std::size_t blanks = 0;
      for (std::uint32_t r = rng.r1; r <= rng.r2; ++r) {
        for (std::uint32_t c = rng.c1; c <= rng.c2; ++c) {
          const OfficeCell* cc = rng.sheet->CellAt(r, c);
          if (!cc || (cc->formula.empty() && cc->DisplayText().empty())) ++blanks;
        }
      }
      return FormulaVal::FromNum(static_cast<double>(blanks));
    }
    // Date & Time functions
    if (fn == "date") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      bool ok1 = false, ok2 = false, ok3 = false;
      const double y_d = EvalSub(raw_args[0]).AsNumber(ok1);
      const double m_d = EvalSub(raw_args[1]).AsNumber(ok2);
      const double d_d = EvalSub(raw_args[2]).AsNumber(ok3);
      if (!ok1 || !ok2 || !ok3) return FormulaVal::FromErr("#VALUE!");
      const int y = SafeDoubleToInt(std::floor(y_d), 0, 9999, ok1);
      const int m = SafeDoubleToInt(std::floor(m_d), -100000, 100000, ok2);
      const int d = SafeDoubleToInt(std::floor(d_d), -1000000, 1000000, ok3);
      if (!ok1 || !ok2 || !ok3) return FormulaVal::FromErr("#NUM!");
      return FormulaVal::FromNum(ExcelSerialFromYmd(y < 1900 ? (1900 + y) : y, m, d));
    }
    if (fn == "year" || fn == "month" || fn == "day" || fn == "weekday") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      bool ok = false;
      const double ser = EvalSub(raw_args[0]).AsNumber(ok);
      if (!ok || ser < 0.0) return FormulaVal::FromErr("#VALUE!");
      int y = 0, m = 0, d = 0;
      CivilFromExcelSerial(ser, y, m, d);
      if (fn == "year") return FormulaVal::FromNum(static_cast<double>(y));
      if (fn == "month") return FormulaVal::FromNum(static_cast<double>(m));
      if (fn == "day") return FormulaVal::FromNum(static_cast<double>(d));
      // weekday: return_type 1 (Sun=1..Sat=7), 2 (Mon=1..Sun=7), 3 (Mon=0..Sun=6)
      int rtype = 1;
      if (raw_args.size() >= 2 && !raw_args[1].empty()) {
        bool ok2 = false;
        rtype = static_cast<int>(std::llround(EvalSub(raw_args[1]).AsNumber(ok2)));
      }
      const std::int64_t z = DaysFromCivilDate(y, m, d);
      const int dow_sun0 = static_cast<int>((z >= -4 ? (z + 4) % 7 : (z + 5) % 7 + 6));
      if (rtype == 2) return FormulaVal::FromNum(static_cast<double>(dow_sun0 == 0 ? 7 : dow_sun0));
      if (rtype == 3) return FormulaVal::FromNum(static_cast<double>(dow_sun0 == 0 ? 6 : dow_sun0 - 1));
      return FormulaVal::FromNum(static_cast<double>(dow_sun0 + 1));
    }
    if (fn == "edate" || fn == "eomonth") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      bool ok1 = false, ok2 = false;
      const double ser = EvalSub(raw_args[0]).AsNumber(ok1);
      const int months = static_cast<int>(std::trunc(EvalSub(raw_args[1]).AsNumber(ok2)));
      if (!ok1 || !ok2) return FormulaVal::FromErr("#VALUE!");
      int y = 0, m = 0, d = 0;
      CivilFromExcelSerial(ser, y, m, d);
      const int total = (y * 12 + (m - 1)) + months;
      const int ny = (total >= 0) ? (total / 12) : ((total - 11) / 12);
      const int nm = total - ny * 12 + 1;
      const int dim = DaysInMonth(ny, nm);
      const int nd = (fn == "eomonth") ? dim : std::min(d, dim);
      return FormulaVal::FromNum(ExcelSerialFromYmd(ny, nm, nd));
    }
    if (fn == "days") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      bool ok1 = false, ok2 = false;
      const double end_d = EvalSub(raw_args[0]).AsNumber(ok1);
      const double start_d = EvalSub(raw_args[1]).AsNumber(ok2);
      if (!ok1 || !ok2) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromNum(std::floor(end_d) - std::floor(start_d));
    }
    if (fn == "datedif") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      bool ok1 = false, ok2 = false;
      const double s1 = EvalSub(raw_args[0]).AsNumber(ok1);
      const double s2 = EvalSub(raw_args[1]).AsNumber(ok2);
      const std::string unit = ToLowerAscii(EvalSub(raw_args[2]).AsString());
      if (!ok1 || !ok2 || s2 < s1) return FormulaVal::FromErr("#NUM!");
      int y1 = 0, m1 = 0, d1 = 0, y2 = 0, m2 = 0, d2 = 0;
      CivilFromExcelSerial(s1, y1, m1, d1);
      CivilFromExcelSerial(s2, y2, m2, d2);
      if (unit == "d") return FormulaVal::FromNum(std::floor(s2) - std::floor(s1));
      if (unit == "y") {
        int dy = y2 - y1;
        if (m2 < m1 || (m2 == m1 && d2 < d1)) --dy;
        return FormulaVal::FromNum(static_cast<double>(std::max(0, dy)));
      }
      if (unit == "m") {
        int dm = (y2 - y1) * 12 + (m2 - m1);
        if (d2 < d1) --dm;
        return FormulaVal::FromNum(static_cast<double>(std::max(0, dm)));
      }
      return FormulaVal::FromErr("#NUM!");
    }
    if (fn == "networkdays") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      bool ok1 = false, ok2 = false;
      const double f0 = std::floor(EvalSub(raw_args[0]).AsNumber(ok1));
      const double f1 = std::floor(EvalSub(raw_args[1]).AsNumber(ok2));
      if (!ok1 || !ok2 || !std::isfinite(f0) || !std::isfinite(f1) ||
          std::fabs(f0) > 10000000.0 || std::fabs(f1) > 10000000.0) {
        return FormulaVal::FromErr("#VALUE!");
      }
      std::int64_t d0 = static_cast<std::int64_t>(f0);
      std::int64_t d1 = static_cast<std::int64_t>(f1);
      const int sign = (d1 >= d0) ? 1 : -1;
      if (d1 < d0) std::swap(d0, d1);
      const std::int64_t total_days = d1 - d0 + 1;
      const std::int64_t full_weeks = total_days / 7;
      const std::int64_t rem_days = total_days % 7;
      std::int64_t workdays = full_weeks * 5;
      for (std::int64_t off = 0; off < rem_days; ++off) {
        int y = 0, m = 0, d = 0;
        CivilFromExcelSerial(static_cast<double>(d0 + off), y, m, d);
        const std::int64_t z = DaysFromCivilDate(y, m, d);
        const int dow = static_cast<int>((z >= -4 ? (z + 4) % 7 : (z + 5) % 7 + 6));
        if (dow != 0 && dow != 6) ++workdays;
      }
      return FormulaVal::FromNum(static_cast<double>(workdays * sign));
    }
    if (fn == "time") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      bool ok1 = false, ok2 = false, ok3 = false;
      const double h = EvalSub(raw_args[0]).AsNumber(ok1);
      const double m = EvalSub(raw_args[1]).AsNumber(ok2);
      const double s = EvalSub(raw_args[2]).AsNumber(ok3);
      if (!ok1 || !ok2 || !ok3) return FormulaVal::FromErr("#VALUE!");
      const double frac = std::fmod((h * 3600.0 + m * 60.0 + s) / 86400.0, 1.0);
      return FormulaVal::FromNum(frac < 0.0 ? frac + 1.0 : frac);
    }
    if (fn == "hour" || fn == "minute" || fn == "second") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      bool ok = false;
      const double v = EvalSub(raw_args[0]).AsNumber(ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      const double frac = v - std::floor(v);
      const int total_sec = static_cast<int>(std::llround(frac * 86400.0)) % 86400;
      if (fn == "hour") return FormulaVal::FromNum(static_cast<double>(total_sec / 3600));
      if (fn == "minute") return FormulaVal::FromNum(static_cast<double>((total_sec % 3600) / 60));
      return FormulaVal::FromNum(static_cast<double>(total_sec % 60));
    }
    // Extended text functions
    if (fn == "text") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal v = EvalSub(raw_args[0]);
      if (v.IsError()) return v;
      const std::string fmt = EvalSub(raw_args[1]).AsString();
      bool ok = false;
      const double num = v.AsNumber(ok);
      if (ok) return FormulaVal::FromStr(internal::FormatExcelNumber(num, 0, fmt, workbook_ && workbook_->date_system_1904));
      return FormulaVal::FromStr(v.AsString());
    }
    if (fn == "value") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      bool ok = false;
      const double n = EvalSub(raw_args[0]).AsNumber(ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromNum(n);
    }
    if (fn == "exact") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal a = EvalSub(raw_args[0]);
      const FormulaVal b = EvalSub(raw_args[1]);
      if (a.IsError()) return a;
      if (b.IsError()) return b;
      return FormulaVal::FromBool(a.AsString() == b.AsString());
    }
    if (fn == "rept") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      bool ok = false;
      const double td = EvalSub(raw_args[1]).AsNumber(ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      const int times = SafeDoubleToInt(std::floor(td), 0, 10000, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      const std::string s = sv.AsString();
      if (!s.empty() && static_cast<std::size_t>(times) > kMaxFormulaStringBytes / s.size()) {
        return FormulaVal::FromErr("#VALUE!");
      }
      std::string out;
      out.reserve(s.size() * static_cast<std::size_t>(times));
      for (int i = 0; i < times; ++i) out += s;
      return FormulaVal::FromStr(std::move(out));
    }
    if (fn == "replace") {
      if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
      const std::string orig = EvalSub(raw_args[0]).AsString();
      bool ok1 = false, ok2 = false;
      const int st = static_cast<int>(std::floor(EvalSub(raw_args[1]).AsNumber(ok1)));
      const int num_ch = static_cast<int>(std::floor(EvalSub(raw_args[2]).AsNumber(ok2)));
      const std::string rep = EvalSub(raw_args[3]).AsString();
      if (!ok1 || !ok2 || st < 1 || num_ch < 0) return FormulaVal::FromErr("#VALUE!");
      const std::size_t total = Utf8CodepointCount(orig);
      const std::size_t p0 = std::min<std::size_t>(static_cast<std::size_t>(st - 1), total);
      const std::size_t p1 = std::min<std::size_t>(p0 + static_cast<std::size_t>(num_ch), total);
      return FormulaVal::FromStr(Utf8CodepointSubstr(orig, 0, p0) + rep + Utf8CodepointSubstr(orig, p1, total - p1));
    }
    if (fn == "proper") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      std::string s = EvalSub(raw_args[0]).AsString();
      bool cap = true;
      for (char& ch : s) {
        const unsigned char u = static_cast<unsigned char>(ch);
        if (std::isalpha(u)) {
          ch = static_cast<char>(cap ? std::toupper(u) : std::tolower(u));
          cap = false;
        } else {
          cap = true;
        }
      }
      return FormulaVal::FromStr(std::move(s));
    }
    if (fn == "char") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      bool ok = false;
      const int code = static_cast<int>(std::floor(EvalSub(raw_args[0]).AsNumber(ok)));
      if (!ok || code < 1 || code > 255) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromStr(std::string(1, static_cast<char>(code)));
    }
    if (fn == "code") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const std::string s = EvalSub(raw_args[0]).AsString();
      if (s.empty()) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromNum(static_cast<double>(static_cast<unsigned char>(s[0])));
    }
    if (fn == "clean") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const std::string s = EvalSub(raw_args[0]).AsString();
      std::string out;
      for (unsigned char ch : s) if (ch >= 32) out.push_back(static_cast<char>(ch));
      return FormulaVal::FromStr(std::move(out));
    }
    // Multi-criteria conditional stats: AVERAGEIFS / MAXIFS / MINIFS
    if (fn == "averageifs" || fn == "maxifs" || fn == "minifs") {
      if (raw_args.size() < 3 || (raw_args.size() % 2) == 0) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec target_rng = ParseRangeSpec(raw_args[0]);
      if (!target_rng.valid || !target_rng.sheet) return FormulaVal::FromErr("#REF!");
      if (RangeExceedsLimit(target_rng)) return FormulaVal::FromErr("#VALUE!");
      std::vector<std::pair<CellRangeSpec, FormulaVal>> pairs;
      for (std::size_t i = 1; i + 1 < raw_args.size(); i += 2) {
        const CellRangeSpec cr = ParseRangeSpec(raw_args[i]);
        if (!cr.valid || !cr.sheet) return FormulaVal::FromErr("#REF!");
        pairs.emplace_back(cr, EvalSub(raw_args[i + 1]));
      }
      std::vector<double> matched;
      for (std::uint32_t dr = 0; dr <= (target_rng.r2 - target_rng.r1); ++dr) {
        for (std::uint32_t dc = 0; dc <= (target_rng.c2 - target_rng.c1); ++dc) {
          bool ok = true;
          for (const auto& [cr, cv] : pairs) {
            if (!MatchCriteriaAt(cr.sheet, cr.r1 + dr, cr.c1 + dc, cv)) { ok = false; break; }
          }
          if (!ok) continue;
          const FormulaVal tv = EvalCellRef(target_rng.sheet, target_rng.r1 + dr, target_rng.c1 + dc);
          if (tv.kind == FormulaVal::Kind::Number) matched.push_back(tv.num);
        }
      }
      if (matched.empty()) {
        return fn == "averageifs" ? FormulaVal::FromErr("#DIV/0!") : FormulaVal::FromNum(0.0);
      }
      if (fn == "maxifs") return FormulaVal::FromNum(*std::max_element(matched.begin(), matched.end()));
      if (fn == "minifs") return FormulaVal::FromNum(*std::min_element(matched.begin(), matched.end()));
      double s = 0.0;
      for (double v : matched) s += v;
      return FormulaVal::FromNum(s / static_cast<double>(matched.size()));
    }
    // Order & ranking stats: LARGE / SMALL / RANK / PERCENTILE
    if (fn == "large" || fn == "small" || fn == "percentile") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
      auto vals = ReadRangeNumbers(rng);
      if (vals.empty()) return FormulaVal::FromErr("#NUM!");
      std::sort(vals.begin(), vals.end());
      bool ok = false;
      const double k = EvalSub(raw_args[1]).AsNumber(ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      if (fn == "percentile") {
        if (k < 0.0 || k > 1.0) return FormulaVal::FromErr("#NUM!");
        const double pos = k * static_cast<double>(vals.size() - 1);
        const std::size_t lo = static_cast<std::size_t>(std::floor(pos));
        const std::size_t hi = std::min(vals.size() - 1, lo + 1);
        const double frac = pos - static_cast<double>(lo);
        return FormulaVal::FromNum(vals[lo] * (1.0 - frac) + vals[hi] * frac);
      }
      const int ki = static_cast<int>(std::llround(k));
      if (ki < 1 || static_cast<std::size_t>(ki) > vals.size()) return FormulaVal::FromErr("#NUM!");
      return FormulaVal::FromNum(fn == "small" ? vals[static_cast<std::size_t>(ki - 1)]
                                               : vals[vals.size() - static_cast<std::size_t>(ki)]);
    }
    if (fn == "rank") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      bool ok = false;
      const double target = EvalSub(raw_args[0]).AsNumber(ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[1]);
      if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
      bool ascending = false;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) ascending = EvalSub(raw_args[2]).AsBool();
      auto vals = ReadRangeNumbers(rng);
      std::size_t rank = 1;
      bool found = false;
      for (double v : vals) {
        if (std::fabs(v - target) < 1e-12) found = true;
        else if (ascending ? (v < target) : (v > target)) ++rank;
      }
      return found ? FormulaVal::FromNum(static_cast<double>(rank)) : FormulaVal::FromErr("#N/A");
    }
    // Dynamic array functions: SEQUENCE / TRANSPOSE / UNIQUE / SORT / FILTER (real multi-cell spill!)
    if (fn == "sequence") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      bool ok = false;
      const int rows_n = static_cast<int>(std::llround(EvalSub(raw_args[0]).AsNumber(ok)));
      if (!ok || rows_n < 1 || rows_n > 500) return FormulaVal::FromErr("#VALUE!");
      int cols_n = 1;
      if (raw_args.size() >= 2 && !raw_args[1].empty()) {
        cols_n = static_cast<int>(std::llround(EvalSub(raw_args[1]).AsNumber(ok)));
        if (!ok || cols_n < 1 || cols_n > 100) return FormulaVal::FromErr("#VALUE!");
      }
      double start_v = 1.0, step_v = 1.0;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        start_v = EvalSub(raw_args[2]).AsNumber(ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      if (raw_args.size() >= 4 && !raw_args[3].empty()) {
        step_v = EvalSub(raw_args[3]).AsNumber(ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      std::vector<std::vector<FormulaVal>> mat(static_cast<std::size_t>(rows_n),
                                               std::vector<FormulaVal>(static_cast<std::size_t>(cols_n)));
      double cur = start_v;
      for (int r = 0; r < rows_n; ++r) {
        for (int c = 0; c < cols_n; ++c) {
          mat[static_cast<std::size_t>(r)][static_cast<std::size_t>(c)] = FormulaVal::FromNum(cur);
          cur += step_v;
        }
      }
      return FormulaVal::FromMatrix(std::move(mat));
    }
    if (fn == "transpose") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      std::vector<std::vector<FormulaVal>> src_mat;
      if (rng.valid && rng.sheet) {
        if (RangeExceedsLimit(rng, 5000)) return FormulaVal::FromErr("#VALUE!");
        const std::size_t nr = static_cast<std::size_t>(rng.r2 - rng.r1 + 1);
        const std::size_t nc = static_cast<std::size_t>(rng.c2 - rng.c1 + 1);
        src_mat.assign(nr, std::vector<FormulaVal>(nc));
        for (std::size_t r = 0; r < nr; ++r) {
          for (std::size_t c = 0; c < nc; ++c) {
            src_mat[r][c] = EvalCellRef(rng.sheet, rng.r1 + static_cast<std::uint32_t>(r),
                                        rng.c1 + static_cast<std::uint32_t>(c));
          }
        }
      } else {
        src_mat = ArgToMatrix(raw_args[0]);
        if (src_mat.empty() || src_mat.front().empty()) return FormulaVal::FromErr("#VALUE!");
        if (src_mat.size() == 1 && src_mat[0].size() == 1 && src_mat[0][0].IsError()) return src_mat[0][0];
      }
      const std::size_t nr = src_mat.size();
      const std::size_t nc = src_mat.front().size();
      if (nr * nc > 5000) return FormulaVal::FromErr("#VALUE!");
      std::vector<std::vector<FormulaVal>> mat(nc, std::vector<FormulaVal>(nr));
      for (std::size_t r = 0; r < nr; ++r) {
        for (std::size_t c = 0; c < nc && c < src_mat[r].size(); ++c) {
          mat[c][r] = std::move(src_mat[r][c]);
        }
      }
      return FormulaVal::FromMatrix(std::move(mat));
    }
    if (fn == "unique" || fn == "sort" || fn == "filter") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const CellRangeSpec rng = ParseRangeSpec(raw_args[0]);
      std::vector<std::vector<FormulaVal>> src_mat;
      if (rng.valid && rng.sheet) {
        if (RangeExceedsLimit(rng, 50000)) return FormulaVal::FromErr("#VALUE!");
        const std::size_t nr0 = static_cast<std::size_t>(rng.r2 - rng.r1 + 1);
        const std::size_t nc0 = static_cast<std::size_t>(rng.c2 - rng.c1 + 1);
        src_mat.assign(nr0, std::vector<FormulaVal>(nc0));
        for (std::size_t r = 0; r < nr0; ++r) {
          for (std::size_t c = 0; c < nc0; ++c) {
            src_mat[r][c] = EvalCellRef(rng.sheet, rng.r1 + static_cast<std::uint32_t>(r),
                                        rng.c1 + static_cast<std::uint32_t>(c));
          }
        }
      } else {
        src_mat = ArgToMatrix(raw_args[0]);
        if (src_mat.empty() || src_mat.front().empty()) return FormulaVal::FromErr("#VALUE!");
        if (src_mat.size() == 1 && src_mat[0].size() == 1 && src_mat[0][0].IsError()) return src_mat[0][0];
      }
      const std::size_t nr = src_mat.size();
      const std::size_t nc = src_mat.front().size();
      std::vector<std::vector<FormulaVal>> rows_out;
      if (fn == "filter") {
        if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
        const std::string_view cond_expr = TrimSv(raw_args[1]);
        std::string_view cmp_op;
        std::size_t op_pos = std::string_view::npos;
        for (std::string_view op : {"<>", ">=", "<=", "=", ">", "<"}) {
          const std::size_t p = cond_expr.find(op);
          if (p != std::string_view::npos) { cmp_op = op; op_pos = p; break; }
        }
        CellRangeSpec cond_rng;
        FormulaVal rhs_val;
        bool has_inline_cmp = false;
        if (op_pos != std::string_view::npos) {
          cond_rng = ParseRangeSpec(cond_expr.substr(0, op_pos));
          if (cond_rng.valid && cond_rng.sheet) {
            rhs_val = EvalSub(cond_expr.substr(op_pos + cmp_op.size()));
            if (rhs_val.IsError()) return rhs_val;
            has_inline_cmp = true;
          }
        }
        std::vector<std::vector<FormulaVal>> cond_mat;
        if (!has_inline_cmp) {
          cond_rng = ParseRangeSpec(cond_expr);
          if (!cond_rng.valid || !cond_rng.sheet) {
            cond_mat = ArgToMatrix(cond_expr);
            if (cond_mat.size() < nr) return FormulaVal::FromErr("#VALUE!");
          }
        }
        if (cond_mat.empty()) {
          const std::size_t cond_rows = static_cast<std::size_t>(cond_rng.r2 - cond_rng.r1) + 1;
          if (cond_rows < nr) return FormulaVal::FromErr("#VALUE!");
        }
        for (std::size_t dr = 0; dr < nr; ++dr) {
          const FormulaVal cv = cond_mat.empty()
              ? EvalCellRef(cond_rng.sheet, cond_rng.r1 + static_cast<std::uint32_t>(dr), cond_rng.c1)
              : cond_mat[dr][0];
          bool keep = false;
          if (has_inline_cmp) {
            const int cmp = CompareVals(cv, rhs_val);
            if (cmp_op == "=") keep = (cmp == 0);
            else if (cmp_op == "<>") keep = (cmp != 0);
            else if (cmp_op == ">") keep = (cmp > 0);
            else if (cmp_op == "<") keep = (cmp < 0);
            else if (cmp_op == ">=") keep = (cmp >= 0);
            else if (cmp_op == "<=") keep = (cmp <= 0);
          } else {
            keep = cv.AsBool();
          }
          if (keep) {
            rows_out.push_back(src_mat[dr]);
          }
        }
        if (rows_out.empty()) {
          return raw_args.size() >= 3 ? EvalSub(raw_args[2]) : FormulaVal::FromErr("#CALC!");
        }
      } else {
        std::vector<std::string> seen_keys;
        for (std::size_t dr = 0; dr < nr; ++dr) {
          std::vector<FormulaVal> row_v;
          std::string key;
          bool any_non_empty = false;
          for (std::size_t dc = 0; dc < nc && dc < src_mat[dr].size(); ++dc) {
            const FormulaVal& v = src_mat[dr][dc];
            const std::string s = v.AsString();
            if (!s.empty()) any_non_empty = true;
            if (dc > 0) key.push_back('\x1F');
            key += s;
            row_v.push_back(v);
          }
          if (!any_non_empty) continue;
          if (fn == "unique") {
            if (std::find(seen_keys.begin(), seen_keys.end(), key) != seen_keys.end()) continue;
            seen_keys.push_back(std::move(key));
          }
          rows_out.push_back(std::move(row_v));
        }
        if (fn == "sort" && rows_out.size() > 1) {
          std::size_t sort_col = 0;
          if (raw_args.size() >= 2 && !raw_args[1].empty()) {
            bool ok = false;
            const int sc = static_cast<int>(std::llround(EvalSub(raw_args[1]).AsNumber(ok)));
            if (ok && sc >= 1 && static_cast<std::size_t>(sc) <= nc) sort_col = static_cast<std::size_t>(sc - 1);
          }
          bool desc = false;
          if (raw_args.size() >= 3 && !raw_args[2].empty()) {
            bool ok = false;
            desc = (EvalSub(raw_args[2]).AsNumber(ok) < 0.0);
          }
          std::stable_sort(rows_out.begin(), rows_out.end(), [&](const auto& a, const auto& b) {
            const int c = CompareValsStrict(a[sort_col], b[sort_col]);
            return desc ? (c > 0) : (c < 0);
          });
        }
      }
      if (rows_out.empty()) return FormulaVal::FromStr({});
      return FormulaVal::FromMatrix(std::move(rows_out));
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
        if (RangeExceedsLimit(cr)) return FormulaVal::FromErr("#VALUE!");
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
            if (!MatchCriteriaAt(cr.sheet, cr.r1 + dr, cr.c1 + dc, crit)) continue;
            const FormulaVal av = EvalCellRef(ar.sheet, ar.r1 + dr, ar.c1 + dc);
            if (av.IsError()) return av;
            if (av.kind == FormulaVal::Kind::Number) {
              sum += av.num;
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
      if (RangeExceedsLimit(base)) return FormulaVal::FromErr("#VALUE!");
      double total = 0.0;
      std::size_t hits = 0;
      for (std::uint32_t dr = 0; dr <= (base.r2 - base.r1); ++dr) {
        for (std::uint32_t dc = 0; dc <= (base.c2 - base.c1); ++dc) {
          bool ok = true;
          for (const auto& [pr, pv] : pairs) {
            if (!MatchCriteriaAt(pr.sheet, pr.r1 + dr, pr.c1 + dc, pv)) {
              ok = false;
              break;
            }
          }
          if (!ok) continue;
          ++hits;
          if (is_sum) {
            const FormulaVal sv = EvalCellRef(sum_rng.sheet, sum_rng.r1 + dr, sum_rng.c1 + dc);
            if (sv.IsError()) return sv;
            if (sv.kind == FormulaVal::Kind::Number) total += sv.num;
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
        const FormulaVal lv = by_row ? EvalCellRef(lr.sheet, lr.r1 + i, lr.c1) : EvalCellRef(lr.sheet, lr.r1, lr.c1 + i);
        if (CompareVals(lv, needle) == 0) {
          return by_row ? EvalCellRef(rr.sheet, rr.r1 + i, rr.c1) : EvalCellRef(rr.sheet, rr.r1, rr.c1 + i);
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
      return EvalCellRef(rng.sheet, rr, cc);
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
        const FormulaVal cv = by_row ? EvalCellRef(rng.sheet, rng.r1 + i, rng.c1) : EvalCellRef(rng.sheet, rng.r1, rng.c1 + i);
        const int cmp = CompareVals(cv, needle);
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
        const int cmp = CompareVals(EvalCellRef(tbl.sheet, tbl.r1, c), needle);
        if (cmp == 0) return EvalCellRef(tbl.sheet, ret_row, c);
        if (approx && cmp < 0) best_col = c;
      }
      if (approx && best_col.has_value()) return EvalCellRef(tbl.sheet, ret_row, *best_col);
      return FormulaVal::FromErr("#N/A");
    }

    if (fn == "mid") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      bool ok1 = false, ok2 = false;
      const double st_d = EvalSub(raw_args[1]).AsNumber(ok1);
      const double ln_d = EvalSub(raw_args[2]).AsNumber(ok2);
      if (!ok1 || !ok2) return FormulaVal::FromErr("#VALUE!");
      const int st = SafeDoubleToInt(std::round(st_d), 1, 10000000, ok1);
      const int ln = SafeDoubleToInt(std::round(ln_d), 0, 10000000, ok2);
      if (!ok1 || !ok2) return FormulaVal::FromErr("#VALUE!");
      const std::string s = sv.AsString();
      return FormulaVal::FromStr(Utf8CodepointSubstr(s, static_cast<std::size_t>(st - 1),
                                                     static_cast<std::size_t>(ln)));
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
        if (new_s.size() > old_s.size() &&
            s.size() - old_s.size() + new_s.size() > kMaxFormulaStringBytes) {
          return FormulaVal::FromErr("#VALUE!");
        }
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
      std::size_t start_cp = 0;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        bool ok = false;
        const int st = static_cast<int>(std::llround(EvalSub(raw_args[2]).AsNumber(ok)));
        if (!ok || st < 1) return FormulaVal::FromErr("#VALUE!");
        start_cp = static_cast<std::size_t>(st - 1);
      }
      std::string hay = wv.AsString();
      std::string needle = fv.AsString();
      if (fn == "search") {
        hay = ToLowerAscii(hay);
        needle = ToLowerAscii(needle);
      }
      const auto starts = Utf8CodepointStarts(hay);
      if (start_cp > starts.size()) return FormulaVal::FromErr("#VALUE!");
      const std::size_t start_byte = (start_cp == starts.size()) ? hay.size() : starts[start_cp];
      const std::size_t p = hay.find(needle, start_byte);
      if (p == std::string::npos) return FormulaVal::FromErr("#VALUE!");
      const auto it = std::lower_bound(starts.begin(), starts.end(), p);
      const std::size_t cp_pos = static_cast<std::size_t>(it - starts.begin());
      return FormulaVal::FromNum(static_cast<double>(cp_pos + 1));
    }
    if (fn == "textbefore" || fn == "textafter") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal tv = EvalSub(raw_args[0]);
      if (tv.IsError()) return tv;
      const FormulaVal dv = EvalSub(raw_args[1]);
      if (dv.IsError()) return dv;
      const std::string text = tv.AsString();
      const std::string delim = dv.AsString();

      int instance_num = 1;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        const FormulaVal iv = EvalSub(raw_args[2]);
        if (iv.IsError()) return iv;
        bool ok = false;
        const double d = iv.AsNumber(ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
        instance_num = SafeDoubleToInt(std::trunc(d), -1000000, 1000000, ok);
        if (!ok || instance_num == 0) return FormulaVal::FromErr("#VALUE!");
      }
      int match_mode = 0;
      if (raw_args.size() >= 4 && !raw_args[3].empty()) {
        const FormulaVal mv = EvalSub(raw_args[3]);
        if (mv.IsError()) return mv;
        bool ok = false;
        match_mode = SafeDoubleToInt(std::trunc(mv.AsNumber(ok)), 0, 1, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      int match_end = 0;
      if (raw_args.size() >= 5 && !raw_args[4].empty()) {
        const FormulaVal ev = EvalSub(raw_args[4]);
        if (ev.IsError()) return ev;
        bool ok = false;
        match_end = SafeDoubleToInt(std::trunc(ev.AsNumber(ok)), 0, 1, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }

      if (delim.empty()) {
        if (fn == "textbefore") {
          return FormulaVal::FromStr(instance_num > 0 ? std::string{} : text);
        }
        return FormulaVal::FromStr(instance_num > 0 ? text : std::string{});
      }

      const std::string hay = (match_mode == 1) ? ToLowerAscii(text) : text;
      const std::string ndl = (match_mode == 1) ? ToLowerAscii(delim) : delim;
      std::size_t hit = std::string::npos;
      if (instance_num > 0) {
        std::size_t search_pos = 0;
        int seen = 0;
        while (search_pos <= hay.size()) {
          const std::size_t p = hay.find(ndl, search_pos);
          if (p == std::string::npos) break;
          if (++seen == instance_num) { hit = p; break; }
          search_pos = p + ndl.size();
        }
      } else {
        const int target = -instance_num;
        std::size_t right_limit = hay.size();
        int seen = 0;
        while (right_limit >= ndl.size()) {
          const std::size_t max_start = right_limit - ndl.size();
          const std::size_t p = hay.rfind(ndl, max_start);
          if (p == std::string::npos) break;
          if (++seen == target) { hit = p; break; }
          if (p == 0) break;
          right_limit = p;
        }
      }

      if (hit != std::string::npos) {
        if (fn == "textbefore") return FormulaVal::FromStr(text.substr(0, hit));
        return FormulaVal::FromStr(text.substr(hit + delim.size()));
      }
      if (match_end == 1) {
        if (fn == "textbefore") {
          return FormulaVal::FromStr(instance_num > 0 ? text : std::string{});
        }
        return FormulaVal::FromStr(instance_num > 0 ? std::string{} : text);
      }
      if (raw_args.size() >= 6 && !raw_args[5].empty()) {
        return EvalSub(raw_args[5]);
      }
      return FormulaVal::FromErr("#N/A");
    }

    if (fn == "textsplit") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal tv = EvalSub(raw_args[0]);
      if (tv.IsError()) return tv;
      const std::string text = tv.AsString();

      std::string col_delim;
      if (!raw_args[1].empty()) {
        const FormulaVal cv = EvalSub(raw_args[1]);
        if (cv.IsError()) return cv;
        col_delim = cv.AsString();
      }
      std::string row_delim;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        const FormulaVal rv = EvalSub(raw_args[2]);
        if (rv.IsError()) return rv;
        row_delim = rv.AsString();
      }
      if (col_delim.empty() && row_delim.empty()) return FormulaVal::FromErr("#VALUE!");

      bool ignore_empty = false;
      if (raw_args.size() >= 4 && !raw_args[3].empty()) {
        const FormulaVal iv = EvalSub(raw_args[3]);
        if (iv.IsError()) return iv;
        ignore_empty = iv.AsBool();
      }
      int match_mode = 0;
      if (raw_args.size() >= 5 && !raw_args[4].empty()) {
        const FormulaVal mv = EvalSub(raw_args[4]);
        if (mv.IsError()) return mv;
        bool ok = false;
        match_mode = SafeDoubleToInt(std::trunc(mv.AsNumber(ok)), 0, 1, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      FormulaVal pad_val = FormulaVal::FromErr("#N/A");
      if (raw_args.size() >= 6 && !raw_args[5].empty()) {
        pad_val = EvalSub(raw_args[5]);
      }

      const bool ci = (match_mode == 1);
      std::vector<std::string> row_parts;
      if (!row_delim.empty()) {
        row_parts = SplitStringByDelim(text, row_delim, ignore_empty, ci);
      } else {
        row_parts.push_back(text);
      }
      if (row_parts.empty()) return FormulaVal::FromErr("#CALC!");
      if (row_parts.size() > 2000) return FormulaVal::FromErr("#VALUE!");

      std::vector<std::vector<FormulaVal>> mat;
      mat.reserve(row_parts.size());
      std::size_t max_cols = 0;
      for (const std::string& rp : row_parts) {
        std::vector<std::string> cols =
            col_delim.empty() ? std::vector<std::string>{rp} : SplitStringByDelim(rp, col_delim, ignore_empty, ci);
        if (cols.size() > 256) return FormulaVal::FromErr("#VALUE!");
        if (cols.empty() && ignore_empty) continue;
        max_cols = std::max(max_cols, cols.size());
        std::vector<FormulaVal> rvals;
        rvals.reserve(cols.size());
        for (std::string& cstr : cols) rvals.push_back(FormulaVal::FromStr(std::move(cstr)));
        mat.push_back(std::move(rvals));
      }
      if (mat.empty() || max_cols == 0) return FormulaVal::FromErr("#CALC!");
      if (mat.size() > 10000 / max_cols) return FormulaVal::FromErr("#VALUE!");
      for (auto& rvals : mat) {
        while (rvals.size() < max_cols) rvals.push_back(pad_val);
      }
      return FormulaVal::FromMatrix(std::move(mat));
    }

    if (fn == "regexmatch" || fn == "regextest") {
      if (raw_args.size() < 2 || raw_args.size() > 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal tv = EvalSub(raw_args[0]);
      if (tv.IsError()) return tv;
      const FormulaVal pv = EvalSub(raw_args[1]);
      if (pv.IsError()) return pv;
      bool case_insensitive = false;
      if (raw_args.size() == 3 && !raw_args[2].empty()) {
        const FormulaVal cv = EvalSub(raw_args[2]);
        if (cv.IsError()) return cv;
        bool ok = false;
        const int cs = SafeDoubleToInt(std::trunc(cv.AsNumber(ok)), 0, 1, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
        case_insensitive = (cs == 1);
      }
      bool matched = false;
      const auto st = internal::RegexMatch(tv.AsString(), pv.AsString(), case_insensitive, matched);
      if (st == internal::RegexStatus::InvalidPattern) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromBool(matched);
    }

    if (fn == "regexextract") {
      if (raw_args.size() < 2 || raw_args.size() > 4) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal tv = EvalSub(raw_args[0]);
      if (tv.IsError()) return tv;
      const FormulaVal pv = EvalSub(raw_args[1]);
      if (pv.IsError()) return pv;
      int return_mode = 0;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        const FormulaVal mv = EvalSub(raw_args[2]);
        if (mv.IsError()) return mv;
        bool ok = false;
        return_mode = SafeDoubleToInt(std::trunc(mv.AsNumber(ok)), 0, 2, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      bool case_insensitive = false;
      if (raw_args.size() >= 4 && !raw_args[3].empty()) {
        const FormulaVal cv = EvalSub(raw_args[3]);
        if (cv.IsError()) return cv;
        bool ok = false;
        const int cs = SafeDoubleToInt(std::trunc(cv.AsNumber(ok)), 0, 1, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
        case_insensitive = (cs == 1);
      }
      std::vector<std::string> extracted;
      const auto st = internal::RegexExtract(tv.AsString(), pv.AsString(), return_mode, case_insensitive, extracted);
      if (st == internal::RegexStatus::InvalidPattern) return FormulaVal::FromErr("#VALUE!");
      if (st == internal::RegexStatus::NoMatch || extracted.empty()) return FormulaVal::FromErr("#N/A");
      if (extracted.size() == 1) return FormulaVal::FromStr(std::move(extracted.front()));
      std::vector<FormulaVal> row_vals;
      row_vals.reserve(extracted.size());
      for (std::string& item : extracted) row_vals.push_back(FormulaVal::FromStr(std::move(item)));
      std::vector<std::vector<FormulaVal>> mat;
      mat.push_back(std::move(row_vals));
      return FormulaVal::FromMatrix(std::move(mat));
    }

    if (fn == "regexreplace") {
      if (raw_args.size() < 3 || raw_args.size() > 5) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal tv = EvalSub(raw_args[0]);
      if (tv.IsError()) return tv;
      const FormulaVal pv = EvalSub(raw_args[1]);
      if (pv.IsError()) return pv;
      const FormulaVal rv = EvalSub(raw_args[2]);
      if (rv.IsError()) return rv;
      int occurrence = 0;
      if (raw_args.size() >= 4 && !raw_args[3].empty()) {
        const FormulaVal ov = EvalSub(raw_args[3]);
        if (ov.IsError()) return ov;
        bool ok = false;
        occurrence = SafeDoubleToInt(std::trunc(ov.AsNumber(ok)), -10000, 10000, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
      }
      bool case_insensitive = false;
      if (raw_args.size() >= 5 && !raw_args[4].empty()) {
        const FormulaVal cv = EvalSub(raw_args[4]);
        if (cv.IsError()) return cv;
        bool ok = false;
        const int cs = SafeDoubleToInt(std::trunc(cv.AsNumber(ok)), 0, 1, ok);
        if (!ok) return FormulaVal::FromErr("#VALUE!");
        case_insensitive = (cs == 1);
      }
      std::string replaced;
      const auto st =
          internal::RegexReplace(tv.AsString(), pv.AsString(), rv.AsString(), occurrence, case_insensitive, replaced);
      if (st == internal::RegexStatus::InvalidPattern) return FormulaVal::FromErr("#VALUE!");
      return FormulaVal::FromStr(std::move(replaced));
    }

    if (fn == "textjoin") {
      if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal dv = EvalSub(raw_args[0]);
      if (dv.IsError()) return dv;
      const std::string delim = dv.AsString();
      const bool ignore_empty = EvalSub(raw_args[1]).AsBool();
      std::string out;
      bool first_item = true;
      bool str_overflow = false;
      auto append_item = [&](const std::string& t) {
        if (str_overflow || (ignore_empty && t.empty())) return;
        const std::size_t add_len = (first_item ? 0 : delim.size()) + t.size();
        if (out.size() + add_len > kMaxFormulaStringBytes) { str_overflow = true; return; }
        if (!first_item) out += delim;
        out += t;
        first_item = false;
      };
      for (std::size_t i = 2; i < raw_args.size(); ++i) {
        const bool maybe_rng = (raw_args[i].find('"') == std::string_view::npos &&
                                raw_args[i].find('(') == std::string_view::npos &&
                                (raw_args[i].find(':') != std::string_view::npos ||
                                 raw_args[i].find('[') != std::string_view::npos ||
                                 LookupDefinedName(TrimSv(raw_args[i])) != nullptr));
        const CellRangeSpec rng = maybe_rng ? ParseRangeSpec(raw_args[i]) : CellRangeSpec{};
        if (rng.valid && rng.sheet) {
          if (RangeExceedsLimit(rng)) return FormulaVal::FromErr("#VALUE!");
          for (std::uint32_t r = rng.r1; r <= rng.r2 && !str_overflow; ++r) {
            for (std::uint32_t c = rng.c1; c <= rng.c2 && !str_overflow; ++c) {
              const FormulaVal cv = EvalCellRef(rng.sheet, r, c);
              if (cv.IsError()) return cv;
              append_item(cv.AsString());
            }
          }
        } else {
          const FormulaVal v = EvalSub(raw_args[i]);
          if (v.IsError()) return v;
          if (v.IsArray()) {
            for (const auto& mrow : v.matrix) {
              for (const auto& mv : mrow) {
                if (mv.IsError()) return mv;
                append_item(mv.AsString());
              }
            }
          } else {
            append_item(v.AsString());
          }
        }
        if (str_overflow) return FormulaVal::FromErr("#VALUE!");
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
        if (RangeExceedsLimit(rng)) return FormulaVal::FromErr("#VALUE!");
        std::vector<double> vals;
        for (std::uint32_t r = rng.r1; r <= rng.r2; ++r) {
          for (std::uint32_t c = rng.c1; c <= rng.c2; ++c) {
            const FormulaVal cv = EvalCellRef(rng.sheet, r, c);
            if (cv.IsError()) return cv;
            vals.push_back(cv.kind == FormulaVal::Kind::Number ? cv.num : 0.0);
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
      if (RangeExceedsLimit(crit_rng)) return FormulaVal::FromErr("#VALUE!");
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
          if (!MatchCriteriaAt(crit_rng.sheet, crit_rng.r1 + dr, crit_rng.c1 + dc, crit)) continue;
          ++hits;
          if (fn == "sumif") {
            const FormulaVal sv = EvalCellRef(sum_rng.sheet, sum_rng.r1 + dr, sum_rng.c1 + dc);
            if (sv.IsError()) return sv;
            if (sv.kind == FormulaVal::Kind::Number) total += sv.num;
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
        const FormulaVal key = EvalCellRef(tbl.sheet, r, tbl.c1);
        const int cmp = CompareVals(key, needle);
        if (cmp == 0) {
          return EvalCellRef(tbl.sheet, r, ret_col);
        }
        if (approx && cmp < 0) best_row = r;
      }
      if (approx && best_row.has_value()) return EvalCellRef(tbl.sheet, *best_row, ret_col);
      return FormulaVal::FromErr("#N/A");
    }

    // String functions: CONCAT / CONCATENATE / LEFT / RIGHT / LEN / UPPER / LOWER
    if (fn == "concat" || fn == "concatenate") {
      std::string out;
      for (std::string_view arg : raw_args) {
        if (arg.find(':') != std::string_view::npos) {
          const CellRangeSpec rng = ParseRangeSpec(arg);
          if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#REF!");
          if (RangeExceedsLimit(rng)) return FormulaVal::FromErr("#VALUE!");
          for (std::uint32_t r = rng.r1; r <= rng.r2; ++r) {
            for (std::uint32_t c = rng.c1; c <= rng.c2; ++c) {
              const FormulaVal cv = EvalCellRef(rng.sheet, r, c);
              if (cv.IsError()) return cv;
              const std::string s = cv.AsString();
              if (out.size() + s.size() > kMaxFormulaStringBytes) return FormulaVal::FromErr("#VALUE!");
              out += s;
            }
          }
        } else {
          const FormulaVal v = EvalSub(arg);
          if (v.IsError()) return v;
          const std::string s = v.AsString();
          if (out.size() + s.size() > kMaxFormulaStringBytes) return FormulaVal::FromErr("#VALUE!");
          out += s;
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
      const auto starts = Utf8CodepointStarts(s);
      if (n >= starts.size()) return FormulaVal::FromStr(s);
      if (fn == "left") return FormulaVal::FromStr(Utf8CodepointSubstr(s, 0, n));
      return FormulaVal::FromStr(Utf8CodepointSubstr(s, starts.size() - n, n));
    }
    if (fn == "len") {
      if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal sv = EvalSub(raw_args[0]);
      if (sv.IsError()) return sv;
      return FormulaVal::FromNum(static_cast<double>(Utf8CodepointCount(sv.AsString())));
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
        const bool maybe_rng = (arg.find('"') == std::string_view::npos &&
                                arg.find('(') == std::string_view::npos &&
                                (arg.find(':') != std::string_view::npos ||
                                 arg.find('[') != std::string_view::npos ||
                                 LookupDefinedName(TrimSv(arg)) != nullptr));
        const CellRangeSpec rng = maybe_rng ? ParseRangeSpec(arg) : CellRangeSpec{};
        if (rng.valid && rng.sheet) {
          for (const auto& row : rng.sheet->rows) {
            if (row.row_index < rng.r1 || row.row_index > rng.r2) continue;
            for (const auto& cell : row.cells) {
              if (cell.col < rng.c1 || cell.col > rng.c2) continue;
              if (!cell.formula.empty()) {
                const FormulaVal cv = EvalCellRef(rng.sheet, row.row_index, cell.col);
                if (!cv.AsString().empty()) ++cnt;
              } else if (!cell.DisplayText().empty()) {
                ++cnt;
              }
            }
          }
        } else {
          const FormulaVal v = EvalSub(arg);
          if (v.IsArray()) {
            for (const auto& mrow : v.matrix) {
              for (const auto& mv : mrow) {
                if (!mv.AsString().empty()) ++cnt;
              }
            }
          } else if (!v.AsString().empty()) {
            ++cnt;
          }
        }
      }
      return FormulaVal::FromNum(static_cast<double>(cnt));
    }
    if (fn == "subtotal" && raw_args.size() >= 2) {
      const FormulaVal code_v = EvalSub(raw_args[0]);
      if (code_v.IsError()) return code_v;
      bool ok_c = false;
      const int code = static_cast<int>(std::llround(code_v.AsNumber(ok_c)));
      if (!ok_c) return FormulaVal::FromErr("#VALUE!");
      const bool skip_hidden = (code >= 101 && code <= 111);
      const int op = skip_hidden ? (code - 100) : code;
      if (op < 1 || op > 11) return FormulaVal::FromErr("#VALUE!");
      std::vector<double> vals;
      std::size_t non_empty = 0;
      for (std::size_t ai = 1; ai < raw_args.size(); ++ai) {
        const CellRangeSpec rng = ParseRangeSpec(raw_args[ai]);
        if (rng.valid && rng.sheet) {
          for (const auto& sr : rng.sheet->rows) {
            if (sr.row_index < rng.r1 || sr.row_index > rng.r2) continue;
            if (skip_hidden && sr.hidden) continue;
            for (const auto& cell : sr.cells) {
              if (cell.col < rng.c1 || cell.col > rng.c2) continue;
              const FormulaVal cv = EvalCellRef(rng.sheet, sr.row_index, cell.col);
              if (cv.IsError()) return cv;
              if (!cv.AsString().empty()) ++non_empty;
              if (cv.kind == FormulaVal::Kind::Number) vals.push_back(cv.num);
            }
          }
        } else {
          const FormulaVal v = EvalSub(raw_args[ai]);
          if (v.IsError()) return v;
          if (!v.AsString().empty()) ++non_empty;
          bool ok = false;
          const double n = v.AsNumber(ok);
          if (ok) vals.push_back(n);
        }
      }
      if (op == 2) return FormulaVal::FromNum(static_cast<double>(vals.size()));
      if (op == 3) return FormulaVal::FromNum(static_cast<double>(non_empty));
      if (op == 9) {
        double s = 0.0;
        for (double v : vals) s += v;
        return FormulaVal::FromNum(s);
      }
      if (op == 6) {
        if (vals.empty()) return FormulaVal::FromNum(0.0);
        double p = 1.0;
        for (double v : vals) p *= v;
        return FormulaVal::FromNum(p);
      }
      if (vals.empty()) return (op == 4 || op == 5) ? FormulaVal::FromNum(0.0) : FormulaVal::FromErr("#DIV/0!");
      if (op == 4) return FormulaVal::FromNum(*std::max_element(vals.begin(), vals.end()));
      if (op == 5) return FormulaVal::FromNum(*std::min_element(vals.begin(), vals.end()));
      double mean = 0.0;
      for (double v : vals) mean += v;
      mean /= static_cast<double>(vals.size());
      if (op == 1) return FormulaVal::FromNum(mean);
      if ((op == 7 || op == 10) && vals.size() < 2) return FormulaVal::FromErr("#DIV/0!");
      double sq = 0.0;
      for (double v : vals) sq += (v - mean) * (v - mean);
      const double denom = (op == 7 || op == 10) ? static_cast<double>(vals.size() - 1) : static_cast<double>(vals.size());
      const double var = sq / denom;
      return FormulaVal::FromNum((op == 7 || op == 8) ? std::sqrt(var) : var);
    }

    // Numeric / aggregate functions
    std::vector<double> nums;
    for (std::string_view arg : raw_args) {
      if (arg.empty()) continue;
      const bool has_colon_or_table = (arg.find(':') != std::string_view::npos ||
                                       arg.find('[') != std::string_view::npos);
      const bool no_expr = (arg.find('"') == std::string_view::npos &&
                            arg.find('(') == std::string_view::npos &&
                            arg.find_first_of("+-*/^=<>") == std::string_view::npos);
      const bool has_local_rng = (local_ranges_ && local_ranges_->contains(ToLowerAscii(TrimSv(arg))));
      if (no_expr && (has_colon_or_table || has_local_rng || LookupDefinedName(TrimSv(arg)) != nullptr)) {
        const CellRangeSpec rng = ParseRangeSpec(arg);
        if (rng.valid && rng.sheet) {
          auto rv = ReadRangeNumbers(rng);
          nums.insert(nums.end(), rv.begin(), rv.end());
          continue;
        }
        if (has_colon_or_table) return FormulaVal::FromErr("#REF!");
      }
      const FormulaVal v = EvalSub(arg);
      if (v.IsError()) return v;
      if (v.IsArray()) {
        for (const auto& mrow : v.matrix) {
          for (const auto& mv : mrow) {
            if (mv.IsError()) return mv;
            bool ok = false;
            const double n = mv.AsNumber(ok);
            if (ok) nums.push_back(n);
          }
        }
      } else {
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
      if (!std::isfinite(pow_v) || std::fabs(pow_v - 1.0) < 1e-18) return FormulaVal::FromErr("#NUM!");
      return FormulaVal::FromNum(-(pv * pow_v + fv) * rate / (pow_v - 1.0));
    }
    if (fn == "npv" && nums.size() >= 2) {
      const double rate = nums[0];
      if (std::fabs(1.0 + rate) < 1e-15) return FormulaVal::FromErr("#DIV/0!");
      double acc = 0.0;
      for (std::size_t k = 1; k < nums.size(); ++k) {
        const double d = std::pow(1.0 + rate, static_cast<double>(k));
        if (!std::isfinite(d) || std::fabs(d) < 1e-300) return FormulaVal::FromErr("#NUM!");
        acc += nums[k] / d;
      }
      return std::isfinite(acc) ? FormulaVal::FromNum(acc) : FormulaVal::FromErr("#NUM!");
    }
    if (fn == "stdev" && nums.size() >= 2) {
      double mean = 0.0;
      for (double v : nums) mean += v;
      mean /= static_cast<double>(nums.size());
      double ss = 0.0;
      for (double v : nums) ss += (v - mean) * (v - mean);
      return FormulaVal::FromNum(std::sqrt(ss / static_cast<double>(nums.size() - 1)));
    }
    if (fn == "stdevp" && !nums.empty()) {
      double mean = 0.0;
      for (double v : nums) mean += v;
      mean /= static_cast<double>(nums.size());
      double ss = 0.0;
      for (double v : nums) ss += (v - mean) * (v - mean);
      return FormulaVal::FromNum(std::sqrt(ss / static_cast<double>(nums.size())));
    }
    if (fn == "var" && nums.size() >= 2) {
      double mean = 0.0;
      for (double v : nums) mean += v;
      mean /= static_cast<double>(nums.size());
      double ss = 0.0;
      for (double v : nums) ss += (v - mean) * (v - mean);
      return FormulaVal::FromNum(ss / static_cast<double>(nums.size() - 1));
    }
    if (fn == "product") {
      if (nums.empty()) return FormulaVal::FromNum(0.0);
      double prod = 1.0;
      for (double v : nums) prod *= v;
      return FormulaVal::FromNum(prod);
    }
    if (fn == "pi") return FormulaVal::FromNum(3.14159265358979323846);
    if (fn == "sign" && !nums.empty()) return FormulaVal::FromNum(nums[0] > 0.0 ? 1.0 : (nums[0] < 0.0 ? -1.0 : 0.0));
    if (fn == "sin" && !nums.empty()) return FormulaVal::FromNum(std::sin(nums[0]));
    if (fn == "cos" && !nums.empty()) return FormulaVal::FromNum(std::cos(nums[0]));
    if (fn == "tan" && !nums.empty()) return FormulaVal::FromNum(std::tan(nums[0]));
    if (fn == "exp" && !nums.empty()) return FormulaVal::FromNum(std::exp(nums[0]));
    if (fn == "ln" && !nums.empty()) {
      return nums[0] > 0.0 ? FormulaVal::FromNum(std::log(nums[0])) : FormulaVal::FromErr("#NUM!");
    }
    if (fn == "log10" && !nums.empty()) {
      return nums[0] > 0.0 ? FormulaVal::FromNum(std::log10(nums[0])) : FormulaVal::FromErr("#NUM!");
    }
    if (fn == "log" && !nums.empty()) {
      const double base = (nums.size() >= 2) ? nums[1] : 10.0;
      if (nums[0] <= 0.0 || base <= 0.0 || std::fabs(base - 1.0) < 1e-12) return FormulaVal::FromErr("#NUM!");
      return FormulaVal::FromNum(std::log(nums[0]) / std::log(base));
    }
    if (fn == "ceiling" && nums.size() >= 2) {
      if (std::fabs(nums[1]) < 1e-18) return FormulaVal::FromNum(0.0);
      return FormulaVal::FromNum(std::ceil(nums[0] / nums[1]) * nums[1]);
    }
    if (fn == "floor" && nums.size() >= 2) {
      if (std::fabs(nums[1]) < 1e-18) return FormulaVal::FromErr("#DIV/0!");
      return FormulaVal::FromNum(std::floor(nums[0] / nums[1]) * nums[1]);
    }
    if (fn == "fv" && nums.size() >= 3) {
      const double rate = nums[0], nper = nums[1], pmt = nums[2];
      const double pv = nums.size() >= 4 ? nums[3] : 0.0;
      if (std::fabs(rate) < 1e-12) return FormulaVal::FromNum(-(pv + pmt * nper));
      const double pow_v = std::pow(1.0 + rate, nper);
      return FormulaVal::FromNum(-(pv * pow_v + pmt * (pow_v - 1.0) / rate));
    }
    if (fn == "pv" && nums.size() >= 3) {
      const double rate = nums[0], nper = nums[1], pmt = nums[2];
      const double fv = nums.size() >= 4 ? nums[3] : 0.0;
      if (std::fabs(rate) < 1e-12) return FormulaVal::FromNum(-(fv + pmt * nper));
      const double pow_v = std::pow(1.0 + rate, nper);
      return FormulaVal::FromNum(-(fv + pmt * (pow_v - 1.0) / rate) / pow_v);
    }
    if (fn == "sln" && nums.size() >= 3) {
      if (std::fabs(nums[2]) < 1e-12) return FormulaVal::FromErr("#DIV/0!");
      return FormulaVal::FromNum((nums[0] - nums[1]) / nums[2]);
    }
    if (fn == "irr" && nums.size() >= 2) {
      double r = 0.1;
      for (int iter = 0; iter < 50; ++iter) {
        if (!std::isfinite(r) || r <= -0.999999) return FormulaVal::FromErr("#NUM!");
        double f = 0.0, df = 0.0;
        for (std::size_t t = 0; t < nums.size(); ++t) {
          const double denom = std::pow(1.0 + r, static_cast<double>(t));
          if (!std::isfinite(denom) || std::fabs(denom) < 1e-300) return FormulaVal::FromErr("#NUM!");
          f += nums[t] / denom;
          if (t > 0) df -= static_cast<double>(t) * nums[t] / (denom * (1.0 + r));
        }
        if (std::fabs(f) < 1e-9) break;
        if (!std::isfinite(df) || std::fabs(df) < 1e-15) return FormulaVal::FromErr("#NUM!");
        r -= f / df;
      }
      return std::isfinite(r) ? FormulaVal::FromNum(r) : FormulaVal::FromErr("#NUM!");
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
      if (depth_ >= 64) {
        error_ = "#VALUE!";
        return FormulaVal::FromErr("#VALUE!");
      }
      ++pos_;
      ++depth_;
      const FormulaVal v = ParseComparison();
      --depth_;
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
        return EvalCellRef(spec.sheet, spec.r1, spec.c1);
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

    // Identifier: function name, boolean literal, local cell ref, DefinedName, Table[Col], or Sheet2!A1
    const std::size_t start = pos_;
    while (pos_ < src_.size() &&
           (std::isalnum(static_cast<unsigned char>(src_[pos_])) || src_[pos_] == '$' ||
            src_[pos_] == '_' || src_[pos_] == '.')) {
      ++pos_;
    }
    const std::string_view ident = src_.substr(start, pos_ - start);
    if (ident.empty()) {
      error_ = "#VALUE!";
      return FormulaVal::FromErr("#VALUE!");
    }
    // Check structured table reference: Table1[Col] or Table1[@Col]
    if (pos_ < src_.size() && src_[pos_] == '[') {
      int bdepth = 0;
      while (pos_ < src_.size()) {
        if (src_[pos_] == '[') ++bdepth;
        else if (src_[pos_] == ']') { --bdepth; ++pos_; if (bdepth <= 0) break; continue; }
        ++pos_;
      }
      const std::string_view full = src_.substr(start, pos_ - start);
      const CellRangeSpec spec = ResolveStructuredTableRef(full);
      if (!spec.valid || !spec.sheet) return FormulaVal::FromErr("#REF!");
      return EvalCellRef(spec.sheet, spec.r1, spec.c1);
    }
    // Check unquoted cross-sheet ref: Sheet2!A1
    if (pos_ < src_.size() && src_[pos_] == '!') {
      ++pos_;
      while (pos_ < src_.size() && (std::isalnum(static_cast<unsigned char>(src_[pos_])) || src_[pos_] == '$')) ++pos_;
      const std::string_view full = src_.substr(start, pos_ - start);
      const CellRangeSpec spec = ParseRangeSpec(full);
      if (!spec.valid || !spec.sheet) return FormulaVal::FromErr("#REF!");
      return EvalCellRef(spec.sheet, spec.r1, spec.c1);
    }
    SkipWs();
    if (pos_ < src_.size() && src_[pos_] == '(') {
      return ParseFunction(ident);
    }
    const std::string lo = ToLowerAscii(ident);
    if (lo == "true") return FormulaVal::FromBool(true);
    if (lo == "false") return FormulaVal::FromBool(false);
    if (locals_) {
      if (auto it = locals_->find(lo); it != locals_->end()) {
        return it->second;
      }
    }
    if (auto rc = CellAddress::Parse(ident)) {
      return EvalCellRef(&sheet_, rc->row, rc->col);
    }
    if (depth_ < 8) {
      if (const DefinedName* dn = LookupDefinedName(ident)) {
        std::string_view f = TrimSv(dn->formula);
        if (!f.empty() && f.front() == '=') f.remove_prefix(1);
        return EvalSub(f);
      }
    }
    error_ = "#NAME?";
    return FormulaVal::FromErr("#NAME?");
  }

  const Worksheet& sheet_;
  const Workbook* workbook_ = nullptr;
  FormulaEvalCache* cache_ = nullptr;
  std::uint32_t cur_row_ = 0;
  std::uint32_t cur_col_ = 0;
  int depth_ = 0;
  const std::unordered_map<std::string, FormulaVal>* locals_ = nullptr;
  const std::unordered_map<std::string, CellRangeSpec>* local_ranges_ = nullptr;
  std::string_view src_;
  std::size_t pos_ = 0;
  std::string error_;
};

void ApplyFormulaResult(OfficeCell& cell, const FormulaVal& result, std::string_view number_format = {}) {
  cell.type = result.IsError() ? CellValueType::Error : CellValueType::Formula;
  cell.numeric_value.reset();
  cell.bool_value.reset();
  switch (result.kind) {
    case FormulaVal::Kind::Number:
      cell.numeric_value = result.num;
      cell.raw_value = FormatCleanDouble(result.num);
      break;
    case FormulaVal::Kind::Bool:
      cell.bool_value = result.boolean;
      cell.raw_value = result.boolean ? "TRUE" : "FALSE";
      break;
    case FormulaVal::Kind::String:
    case FormulaVal::Kind::Error:
      cell.raw_value = result.str;
      break;
    case FormulaVal::Kind::Lambda:
      cell.type = CellValueType::Error;
      cell.raw_value = "#CALC!";
      break;
  }
  cell.formatted_value = cell.numeric_value && !number_format.empty()
                             ? internal::FormatExcelNumber(*cell.numeric_value, 0, number_format, false)
                             : cell.raw_value;
}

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
    case SlideTransitionEffect::Morph: return "morph";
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
    if (r.page_field || !r.text.empty()) return false;
  }
  return true;
}

std::string OfficeTableCell::PlainText(bool include_deletions) const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText(include_deletions));
  }
  for (const auto& nested : nested_tables) {
    for (const auto& row : nested.rows) {
      std::string line;
      for (std::size_t c = 0; c < row.cells.size(); ++c) {
        if (row.cells[c].is_merged_continuation) continue;
        if (!line.empty()) line.append(" | ");
        line.append(row.cells[c].PlainText(include_deletions));
      }
      if (!line.empty()) {
        if (!out.empty()) out.push_back('\n');
        out.append(line);
      }
    }
  }
  return out;
}

bool OfficeTableCell::operator==(const OfficeTableCell&) const = default;

std::size_t OfficeTable::ColCount() const noexcept {
  std::size_t cols = 0;
  for (const auto& row : rows) {
    std::size_t c = 0;
    for (std::size_t i = 0; i < row.cells.size(); ++i) {
      const auto span = std::max<std::uint32_t>(1, row.cells[i].col_span);
      c += span;
      for (std::uint32_t n = 1; n < span && i + 1 < row.cells.size() && row.cells[i + 1].is_merged_continuation; ++n) ++i;
    }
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
  auto rit = std::lower_bound(rows.begin(), rows.end(), row,
                              [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (rit == rows.end() || rit->row_index != row) return nullptr;
  auto cit = std::lower_bound(rit->cells.begin(), rit->cells.end(), col,
                              [](const OfficeCell& c, std::uint32_t idx) { return c.col < idx; });
  if (cit != rit->cells.end() && cit->col == col) return &(*cit);
  return nullptr;
}

OfficeCell* Worksheet::MutableCellAt(std::uint32_t row, std::uint32_t col) noexcept {
  auto rit = std::lower_bound(rows.begin(), rows.end(), row,
                              [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (rit == rows.end() || rit->row_index != row) return nullptr;
  auto cit = std::lower_bound(rit->cells.begin(), rit->cells.end(), col,
                              [](const OfficeCell& c, std::uint32_t idx) { return c.col < idx; });
  if (cit != rit->cells.end() && cit->col == col) return &(*cit);
  return nullptr;
}

const OfficeCell* Worksheet::CellByRef(std::string_view a1_ref) const noexcept {
  if (auto rc = CellAddress::Parse(a1_ref)) return CellAt(rc->row, rc->col);
  return nullptr;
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
  cell.is_spilled = false;

  if (input.front() == '=') {
    cell.type = CellValueType::Formula;
    cell.formula = std::string(input.substr(1));
    FormulaEvaluator eval(*this, input);
    ApplyFormulaResult(cell, eval.Run());
    cell.has_cached_value = true;
  } else {
    internal::UpdateCellLiteral(cell, input);
  }

  max_row = std::max(max_row, row);
  max_col = std::max(max_col, col);
  RecalculateFormulas();
  return true;
}

void ClearSpilledCells(Worksheet& ws) {
  for (auto rit = ws.rows.begin(); rit != ws.rows.end();) {
    auto& cells = rit->cells;
    cells.erase(std::remove_if(cells.begin(), cells.end(), [](const OfficeCell& c) {
                  return c.is_spilled && c.formula.empty();
                }),
                cells.end());
    if (cells.empty()) rit = ws.rows.erase(rit);
    else ++rit;
  }
}

void WriteSpilledCell(Worksheet& ws, std::uint32_t row, std::uint32_t col, const FormulaVal& v) {
  auto row_it = std::lower_bound(ws.rows.begin(), ws.rows.end(), row,
                                 [](const SheetRow& r, std::uint32_t ri) { return r.row_index < ri; });
  if (row_it == ws.rows.end() || row_it->row_index != row) {
    row_it = ws.rows.insert(row_it, SheetRow{.row_index = row});
  }
  auto& cells = row_it->cells;
  auto cell_it = std::lower_bound(cells.begin(), cells.end(), col,
                                  [](const OfficeCell& c, std::uint32_t ci) { return c.col < ci; });
  if (cell_it == cells.end() || cell_it->col != col) {
    cell_it = cells.insert(cell_it, OfficeCell{.row = row, .col = col, .ref = CellAddress::Format(row, col)});
  }
  cell_it->formula.clear();
  cell_it->is_spilled = true;
  ApplyFormulaResult(*cell_it, v);
  cell_it->has_cached_value = !v.IsError();
  ws.max_row = std::max(ws.max_row, row);
  ws.max_col = std::max(ws.max_col, col);
}

void RecalculateSheetWithCache(Worksheet& ws, const Workbook* workbook, FormulaEvalCache& cache) {
  ClearSpilledCells(ws);
  ws.formula_count = 0;
  ws.formula_error_count = 0;

  struct PendingSpill {
    std::uint32_t anchor_r = 0;
    std::uint32_t anchor_c = 0;
    std::vector<std::vector<FormulaVal>> matrix;
  };
  std::vector<PendingSpill> pending_spills;

  for (auto& r : ws.rows) {
    for (auto& c : r.cells) {
      if (!c.formula.empty()) {
        ++ws.formula_count;
        const FormulaEvalCache::Key key{&ws, r.row_index, c.col};
        FormulaVal result;
        if (auto vit = cache.values.find(key); vit != cache.values.end()) {
          result = vit->second;
        } else {
          cache.state[key] = FormulaEvalCache::State::Visiting;
          FormulaEvaluator eval(ws, c.formula, workbook, &cache, r.row_index, c.col, 0);
          result = eval.Run();
          cache.values[key] = result;
          cache.state[key] = FormulaEvalCache::State::Done;
        }
        if (result.IsArray()) {
          pending_spills.push_back(PendingSpill{r.row_index, c.col, result.matrix});
        }
        ApplyFormulaResult(c, result, c.number_format);
        if (result.IsError()) {
          ++ws.formula_error_count;
        } else {
          c.has_cached_value = true;
        }
      } else if (c.type == CellValueType::Error) {
        ++ws.formula_error_count;
      }
    }
  }

  bool any_spilled = false;
  for (const auto& sp : pending_spills) {
    bool blocked = false;
    for (std::size_t dr = 0; dr < sp.matrix.size() && !blocked; ++dr) {
      for (std::size_t dc = 0; dc < sp.matrix[dr].size(); ++dc) {
        if (dr == 0 && dc == 0) continue;
        const std::uint32_t tr = sp.anchor_r + static_cast<std::uint32_t>(dr);
        const std::uint32_t tc = sp.anchor_c + static_cast<std::uint32_t>(dc);
        if (const OfficeCell* ex = ws.CellAt(tr, tc)) {
          if (!ex->is_spilled && (!ex->formula.empty() || !ex->DisplayText().empty())) {
            blocked = true;
            break;
          }
        }
      }
    }
    if (blocked) {
      if (OfficeCell* anchor = ws.MutableCellAt(sp.anchor_r, sp.anchor_c)) {
        ApplyFormulaResult(*anchor, FormulaVal::FromErr("#SPILL!"), anchor->number_format);
        ++ws.formula_error_count;
      }
      continue;
    }
    for (std::size_t dr = 0; dr < sp.matrix.size(); ++dr) {
      for (std::size_t dc = 0; dc < sp.matrix[dr].size(); ++dc) {
        if (dr == 0 && dc == 0) continue;
        WriteSpilledCell(ws, sp.anchor_r + static_cast<std::uint32_t>(dr),
                         sp.anchor_c + static_cast<std::uint32_t>(dc), sp.matrix[dr][dc]);
        any_spilled = true;
      }
    }
  }

  if (any_spilled) {
    // Second wave: refresh downstream formulas (including chained dynamic arrays like TRANSPOSE(SEQUENCE(...)))
    FormulaEvalCache spill_cache;
    std::vector<PendingSpill> wave2_spills;
    for (auto& r : ws.rows) {
      for (auto& c : r.cells) {
        if (c.formula.empty()) continue;
        FormulaEvaluator eval(ws, c.formula, workbook, &spill_cache, r.row_index, c.col, 0);
        const FormulaVal res = eval.Run();
        if (res.IsArray()) {
          wave2_spills.push_back(PendingSpill{r.row_index, c.col, res.matrix});
        }
        ApplyFormulaResult(c, res, c.number_format);
        c.has_cached_value = !res.IsError();
      }
    }
    for (const auto& sp : wave2_spills) {
      bool blocked = false;
      for (std::size_t dr = 0; dr < sp.matrix.size() && !blocked; ++dr) {
        for (std::size_t dc = 0; dc < sp.matrix[dr].size(); ++dc) {
          if (dr == 0 && dc == 0) continue;
          const std::uint32_t tr = sp.anchor_r + static_cast<std::uint32_t>(dr);
          const std::uint32_t tc = sp.anchor_c + static_cast<std::uint32_t>(dc);
          if (const OfficeCell* ex = ws.CellAt(tr, tc)) {
            if (!ex->is_spilled && (!ex->formula.empty() || !ex->DisplayText().empty())) {
              blocked = true;
              break;
            }
          }
        }
      }
      if (blocked) {
        if (OfficeCell* anchor = ws.MutableCellAt(sp.anchor_r, sp.anchor_c)) {
          ApplyFormulaResult(*anchor, FormulaVal::FromErr("#SPILL!"), anchor->number_format);
        }
        continue;
      }
      for (std::size_t dr = 0; dr < sp.matrix.size(); ++dr) {
        for (std::size_t dc = 0; dc < sp.matrix[dr].size(); ++dc) {
          if (dr == 0 && dc == 0) continue;
          WriteSpilledCell(ws, sp.anchor_r + static_cast<std::uint32_t>(dr),
                           sp.anchor_c + static_cast<std::uint32_t>(dc), sp.matrix[dr][dc]);
        }
      }
    }
  }

  auto refresh_charts = [&]() {
    for (auto& ch : ws.charts) {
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
        const OfficeCell* vc = ws.CellAt(r, val_col);
        if (!vc || !vc->numeric_value.has_value()) continue;
        const OfficeCell* lc = ws.CellAt(r, label_col);
        cats.push_back((lc && !lc->DisplayText().empty()) ? std::string(lc->DisplayText())
                                                          : ("R" + std::to_string(r)));
        vals.push_back(*vc->numeric_value);
      }
      if (!vals.empty()) {
        ch.categories = std::move(cats);
        ch.values = std::move(vals);
      }
    }
  };
  refresh_charts();
}

static void RefreshWorksheetBoundCharts(Worksheet& ws) {
  for (auto& ch : ws.charts) {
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
      const OfficeCell* vc = ws.CellAt(r, val_col);
      if (!vc || !vc->numeric_value.has_value()) continue;
      const OfficeCell* lc = ws.CellAt(r, label_col);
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

void Worksheet::RecalculateFormulas(const Workbook* workbook) {
  FormulaEvalCache cache;
  RecalculateSheetWithCache(*this, workbook, cache);
}

std::size_t Worksheet::RecalculateCellDependents(std::uint32_t edited_row, std::uint32_t edited_col,
                                                 const Workbook* workbook) {
  auto pack_rc = [](std::uint32_t r, std::uint32_t c) -> std::uint64_t {
    return (static_cast<std::uint64_t>(r) << 32) | static_cast<std::uint64_t>(c);
  };
  struct RangeDep {
    std::uint32_t r1, c1, r2, c2;
    std::uint64_t dependent;
  };
  std::unordered_map<std::uint64_t, std::vector<std::uint64_t>> cell_deps;
  std::vector<RangeDep> range_deps;
  std::vector<std::uint64_t> always_dirty;

  auto scan_formula = [&](std::uint64_t dep_key, std::string_view formula) {
    const std::string lo = ToLowerAscii(formula);
    if (lo.find("today(") != std::string::npos || lo.find("now(") != std::string::npos ||
        lo.find("indirect(") != std::string::npos || lo.find("offset(") != std::string::npos ||
        lo.find("sequence(") != std::string::npos || lo.find("transpose(") != std::string::npos ||
        lo.find("unique(") != std::string::npos || lo.find("sort(") != std::string::npos ||
        lo.find("filter(") != std::string::npos || lo.find("textsplit(") != std::string::npos ||
        lo.find("regexextract(") != std::string::npos ||
        lo.find("let(") != std::string::npos || lo.find("lambda(") != std::string::npos ||
        lo.find("map(") != std::string::npos || lo.find("reduce(") != std::string::npos ||
        lo.find("scan(") != std::string::npos || lo.find("byrow(") != std::string::npos ||
        lo.find("bycol(") != std::string::npos || lo.find("vstack(") != std::string::npos ||
        lo.find("hstack(") != std::string::npos || lo.find("take(") != std::string::npos ||
        lo.find("drop(") != std::string::npos || lo.find("choosecols(") != std::string::npos ||
        lo.find("chooserows(") != std::string::npos || lo.find("tocol(") != std::string::npos ||
        lo.find("torow(") != std::string::npos ||
        formula.find('[') != std::string_view::npos || formula.find('!') != std::string_view::npos) {
      always_dirty.push_back(dep_key);
      return;
    }
    std::size_t i = 0;
    while (i < formula.size()) {
      if (formula[i] == '"') {
        ++i;
        while (i < formula.size() && formula[i] != '"') ++i;
        if (i < formula.size()) ++i;
        continue;
      }
      if (std::isalpha(static_cast<unsigned char>(formula[i])) || formula[i] == '$') {
        const std::size_t st = i;
        while (i < formula.size() &&
               (std::isalnum(static_cast<unsigned char>(formula[i])) || formula[i] == '$' || formula[i] == ':')) {
          ++i;
        }
        const std::string_view tok = formula.substr(st, i - st);
        if (i < formula.size() && formula[i] == '(') continue;
        if (const std::size_t col_p = tok.find(':'); col_p != std::string_view::npos) {
          auto a = CellAddress::Parse(tok.substr(0, col_p));
          auto b = CellAddress::Parse(tok.substr(col_p + 1));
          if (a && b) {
            range_deps.push_back(RangeDep{
                std::min(a->row, b->row), std::min(a->col, b->col),
                std::max(a->row, b->row), std::max(a->col, b->col), dep_key});
          }
        } else if (auto rc = CellAddress::Parse(tok)) {
          cell_deps[pack_rc(rc->row, rc->col)].push_back(dep_key);
        } else if (workbook && !workbook->defined_names.empty()) {
          always_dirty.push_back(dep_key);
        }
        continue;
      }
      ++i;
    }
  };

  for (const auto& r : rows) {
    for (const auto& c : r.cells) {
      if (!c.formula.empty()) scan_formula(pack_rc(r.row_index, c.col), c.formula);
    }
  }

  std::unordered_set<std::uint64_t> dirty;
  std::vector<std::uint64_t> queue;
  auto enqueue = [&](std::uint64_t k) {
    if (dirty.insert(k).second) queue.push_back(k);
  };
  enqueue(pack_rc(edited_row, edited_col));
  for (std::uint64_t k : always_dirty) enqueue(k);

  for (std::size_t qi = 0; qi < queue.size(); ++qi) {
    const std::uint64_t cur = queue[qi];
    const std::uint32_t cr = static_cast<std::uint32_t>(cur >> 32);
    const std::uint32_t cc = static_cast<std::uint32_t>(cur & 0xFFFFFFFFU);
    if (auto it = cell_deps.find(cur); it != cell_deps.end()) {
      for (std::uint64_t dep : it->second) enqueue(dep);
    }
    for (const auto& rd : range_deps) {
      if (cr >= rd.r1 && cr <= rd.r2 && cc >= rd.c1 && cc <= rd.c2) {
        enqueue(rd.dependent);
      }
    }
  }

  if (!always_dirty.empty()) {
    RecalculateFormulas(workbook);
    return dirty.size();
  }

  FormulaEvalCache cache;
  std::size_t eval_count = 0;
  for (std::uint64_t k : dirty) {
    const std::uint32_t r = static_cast<std::uint32_t>(k >> 32);
    const std::uint32_t c = static_cast<std::uint32_t>(k & 0xFFFFFFFFU);
    OfficeCell* cell = MutableCellAt(r, c);
    if (!cell || cell->formula.empty()) continue;
    const FormulaEvalCache::Key ck{this, r, c};
    FormulaVal result;
    if (auto vit = cache.values.find(ck); vit != cache.values.end()) {
      result = vit->second;
    } else {
      cache.state[ck] = FormulaEvalCache::State::Visiting;
      FormulaEvaluator eval(*this, cell->formula, workbook, &cache, r, c, 0);
      result = eval.Run();
      cache.values[ck] = result;
      cache.state[ck] = FormulaEvalCache::State::Done;
    }
    ApplyFormulaResult(*cell, result, cell->number_format);
    cell->has_cached_value = !result.IsError();
    ++eval_count;
  }
  formula_count = 0;
  formula_error_count = 0;
  for (const auto& r : rows) {
    for (const auto& c : r.cells) {
      if (!c.formula.empty()) {
        ++formula_count;
        if (c.type == CellValueType::Error) ++formula_error_count;
      }
    }
  }
  RefreshWorksheetBoundCharts(*this);
  return eval_count;
}

namespace {

std::vector<CellPosition> ExtractLocalFormulaRefs(std::string_view formula) {
  std::vector<CellPosition> out;
  std::unordered_set<std::uint64_t> seen;
  auto push_pos = [&](std::uint32_t r, std::uint32_t c) {
    if (r == 0 || c == 0) return;
    const std::uint64_t k = (static_cast<std::uint64_t>(r) << 32) | c;
    if (seen.insert(k).second) out.push_back(CellPosition{r, c});
  };
  bool in_str = false;
  bool in_quoted_sheet = false;
  std::size_t i = 0;
  while (i < formula.size()) {
    const char ch = formula[i];
    if (ch == '"' && !in_quoted_sheet) {
      in_str = !in_str;
      ++i;
      continue;
    }
    if (in_str) {
      ++i;
      continue;
    }
    if (ch == '\'') {
      in_quoted_sheet = !in_quoted_sheet;
      ++i;
      continue;
    }
    if (in_quoted_sheet) {
      ++i;
      continue;
    }
    const bool prev_ok = (i == 0) ||
                         !(std::isalnum(static_cast<unsigned char>(formula[i - 1])) || formula[i - 1] == '_' ||
                           formula[i - 1] == '!');
    if (prev_ok && (ch == '$' || std::isalpha(static_cast<unsigned char>(ch)))) {
      std::size_t j = i;
      while (j < formula.size() &&
             (std::isalnum(static_cast<unsigned char>(formula[j])) || formula[j] == '$' || formula[j] == ':')) {
        ++j;
      }
      if (j < formula.size() && (formula[j] == '(' || formula[j] == '!')) {
        i = j + 1;
        continue;
      }
      const std::string_view tok = formula.substr(i, j - i);
      if (tok.find(':') != std::string_view::npos) {
        if (auto rng = CellAddress::ParseRange(tok)) {
          const std::uint32_t r0 = std::min(rng->start.row, rng->end.row);
          const std::uint32_t r1 = std::min<std::uint32_t>(std::max(rng->start.row, rng->end.row), r0 + 500);
          const std::uint32_t c0 = std::min(rng->start.col, rng->end.col);
          const std::uint32_t c1 = std::min<std::uint32_t>(std::max(rng->start.col, rng->end.col), c0 + 100);
          for (std::uint32_t r = r0; r <= r1; ++r) {
            for (std::uint32_t c = c0; c <= c1; ++c) push_pos(r, c);
          }
        }
      } else if (auto pos = CellAddress::Parse(tok)) {
        push_pos(pos->row, pos->col);
      }
      i = j;
      continue;
    }
    ++i;
  }
  return out;
}

} // namespace

std::vector<CellPosition> Worksheet::FormulaPrecedents(std::uint32_t row, std::uint32_t col) const {
  if (row == 0 || col == 0) return {};
  const OfficeCell* cell = CellAt(row, col);
  if (!cell || cell->formula.empty()) return {};
  return ExtractLocalFormulaRefs(cell->formula);
}

std::vector<CellPosition> Worksheet::FormulaDependents(std::uint32_t row, std::uint32_t col) const {
  if (row == 0 || col == 0) return {};
  std::vector<CellPosition> deps;
  for (const auto& sr : rows) {
    for (const auto& c : sr.cells) {
      if (c.formula.empty()) continue;
      if (c.row == row && c.col == col) continue;
      const auto refs = ExtractLocalFormulaRefs(c.formula);
      for (const auto& p : refs) {
        if (p.row == row && p.col == col) {
          deps.push_back(CellPosition{c.row, c.col});
          break;
        }
      }
    }
  }
  return deps;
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
  FormulaEvalCache cache;
  for (auto& ws : sheets) {
    RecalculateSheetWithCache(ws, this, cache);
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

void SlideElement::RebuildSmartArtChildren() {
  if (!smart_art.has_value()) return;
  children.clear();
  const auto& nodes = smart_art->nodes;
  if (nodes.empty()) return;

  const double ew = (width_pt > 10.0) ? width_pt : 680.0;
  const double eh = (height_pt > 10.0) ? height_pt : 220.0;
  child_x_pt = 0.0;
  child_y_pt = 0.0;
  child_width_pt = ew;
  child_height_pt = eh;

  static constexpr const char* kPalette[6] = {"2B579A", "217346", "D24726", "7C3AED", "0284C7", "D97706"};
  const std::size_t n = nodes.size();
  auto make_node = [&](std::size_t idx, SlideShapeKind sk, double x, double y, double w, double h) {
    SlideElement el;
    el.kind = SlideElementKind::Shape;
    el.shape_kind = sk;
    el.name = "SmartArtNode" + std::to_string(idx + 1);
    el.x_pt = x;
    el.y_pt = y;
    el.width_pt = std::max(24.0, w);
    el.height_pt = std::max(20.0, h);
    el.fill_rgb = nodes[idx].fill_rgb.empty() ? std::string(kPalette[idx % 6]) : nodes[idx].fill_rgb;
    el.text_rgb = "FFFFFF";
    el.align = ParagraphAlign::Center;
    el.font_size_pt = std::clamp(std::min(el.height_pt * 0.28, 15.0), 10.0, 15.0);
    el.paragraphs.push_back(OfficeParagraph{
        .runs = {OfficeRun{.text = nodes[idx].text, .bold = true, .color_rgb = "FFFFFF"}},
        .align = ParagraphAlign::Center,
    });
    return el;
  };
  auto make_conn = [&](std::size_t idx, SlideShapeKind sk, double x, double y, double w, double h) {
    SlideElement el;
    el.kind = SlideElementKind::Shape;
    el.shape_kind = sk;
    el.name = "SmartArtConn" + std::to_string(idx + 1);
    el.x_pt = x;
    el.y_pt = y;
    el.width_pt = std::max(6.0, w);
    el.height_pt = std::max(6.0, h);
    el.fill_rgb = "94A3B8";
    el.stroke_rgb = "94A3B8";
    return el;
  };

  if (smart_art->layout == SmartArtLayout::List) {
    const double gap = 10.0;
    const double rh = std::max(24.0, (eh - gap * static_cast<double>(n - 1)) / static_cast<double>(n));
    for (std::size_t i = 0; i < n; ++i) {
      children.push_back(make_node(i, SlideShapeKind::RoundedRect, 0.0, static_cast<double>(i) * (rh + gap), ew, rh));
    }
    return;
  }

  if (smart_art->layout == SmartArtLayout::Pyramid) {
    const double gap = 6.0;
    const double rh = std::max(24.0, (eh - gap * static_cast<double>(n - 1)) / static_cast<double>(n));
    for (std::size_t i = 0; i < n; ++i) {
      const double frac = 0.34 + 0.66 * (static_cast<double>(i + 1) / static_cast<double>(n));
      const double w = ew * frac;
      children.push_back(make_node(i, SlideShapeKind::RoundedRect, (ew - w) * 0.5, static_cast<double>(i) * (rh + gap), w, rh));
    }
    return;
  }

  if (smart_art->layout == SmartArtLayout::Hierarchy) {
    if (n == 1) {
      children.push_back(make_node(0, SlideShapeKind::RoundedRect, ew * 0.25, eh * 0.25, ew * 0.5, eh * 0.5));
      return;
    }
    const double top_w = std::min(ew * 0.44, 240.0);
    const double top_h = std::max(36.0, eh * 0.34);
    const double top_x = (ew - top_w) * 0.5;
    const double bot_y = top_h + std::max(28.0, eh * 0.26);
    const double bot_h = std::max(36.0, eh - bot_y);
    const std::size_t child_cnt = n - 1;
    const double gap = 12.0;
    const double cw = std::max(44.0, (ew - gap * static_cast<double>(child_cnt - 1)) / static_cast<double>(child_cnt));
    const double mid_y = top_h + (bot_y - top_h) * 0.5;
    // Vertical trunk + horizontal bar connecting root to children
    children.push_back(make_conn(0, SlideShapeKind::Rectangle, ew * 0.5 - 1.5, top_h, 3.0, mid_y - top_h));
    if (child_cnt > 1) {
      const double first_cx = cw * 0.5;
      const double last_cx = static_cast<double>(child_cnt - 1) * (cw + gap) + cw * 0.5;
      children.push_back(make_conn(1, SlideShapeKind::Rectangle, first_cx, mid_y - 1.5, last_cx - first_cx, 3.0));
    }
    for (std::size_t ci = 0; ci < child_cnt; ++ci) {
      const double cx = static_cast<double>(ci) * (cw + gap) + cw * 0.5;
      children.push_back(make_conn(ci + 2, SlideShapeKind::Rectangle, cx - 1.5, mid_y, 3.0, bot_y - mid_y));
    }
    children.push_back(make_node(0, SlideShapeKind::RoundedRect, top_x, 0.0, top_w, top_h));
    for (std::size_t ci = 0; ci < child_cnt; ++ci) {
      children.push_back(make_node(ci + 1, SlideShapeKind::RoundedRect, static_cast<double>(ci) * (cw + gap), bot_y, cw, bot_h));
    }
    return;
  }

  if (smart_art->layout == SmartArtLayout::Cycle) {
    const double cx = ew * 0.5;
    const double cy = eh * 0.5;
    const double nw = std::clamp(ew / (static_cast<double>(n) * 0.85 + 1.2), 72.0, 148.0);
    const double nh = std::clamp(eh * 0.28, 36.0, 66.0);
    const double rx = std::max(24.0, ew * 0.5 - nw * 0.56);
    const double ry = std::max(18.0, eh * 0.5 - nh * 0.56);
    constexpr double kPi = 3.14159265358979323846;
    for (std::size_t i = 0; i < n; ++i) {
      const double ang = -kPi * 0.5 + (2.0 * kPi * static_cast<double>(i)) / static_cast<double>(n);
      const double nx = cx + std::cos(ang) * rx - nw * 0.5;
      const double ny = cy + std::sin(ang) * ry - nh * 0.5;
      children.push_back(make_node(i, SlideShapeKind::Ellipse, nx, ny, nw, nh));
    }
    return;
  }

  // Default: Process (horizontal rounded cards with ArrowRight connectors between steps)
  const double arrow_w = (n > 1) ? std::clamp(ew * 0.035, 14.0, 26.0) : 0.0;
  const double gap = (n > 1) ? 8.0 : 0.0;
  const double total_conns = (n > 1) ? static_cast<double>(n - 1) * (arrow_w + gap * 2.0) : 0.0;
  const double nw = std::max(44.0, (ew - total_conns) / static_cast<double>(n));
  const double nh = eh * 0.68;
  const double ny = (eh - nh) * 0.5;
  double cursor = 0.0;
  for (std::size_t i = 0; i < n; ++i) {
    children.push_back(make_node(i, SlideShapeKind::RoundedRect, cursor, ny, nw, nh));
    cursor += nw;
    if (i + 1 < n) {
      cursor += gap;
      children.push_back(make_conn(i, SlideShapeKind::ArrowRight, cursor, eh * 0.5 - 10.0, arrow_w, 20.0));
      cursor += arrow_w + gap;
    }
  }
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

namespace {

char DetectCsvDelimiter(std::string_view text) {
  bool in_quotes = false;
  std::size_t commas = 0, tabs = 0, semis = 0;
  for (std::size_t i = 0; i < text.size(); ++i) {
    const char ch = text[i];
    if (ch == '"') {
      if (in_quotes && i + 1 < text.size() && text[i + 1] == '"') {
        ++i;
      } else {
        in_quotes = !in_quotes;
      }
      continue;
    }
    if (!in_quotes) {
      if (ch == '\n' || ch == '\r') {
        if (commas > 0 || tabs > 0 || semis > 0) break;
        continue;
      }
      if (ch == ',') ++commas;
      else if (ch == '\t') ++tabs;
      else if (ch == ';') ++semis;
    }
  }
  if (tabs > commas && tabs >= semis) return '\t';
  if (semis > commas && semis > tabs) return ';';
  return ',';
}

std::string NormalizeCsvText(std::string_view raw) {
  if (raw.size() >= 3 && static_cast<unsigned char>(raw[0]) == 0xEF &&
      static_cast<unsigned char>(raw[1]) == 0xBB && static_cast<unsigned char>(raw[2]) == 0xBF) {
    raw.remove_prefix(3);
  }
  std::string out;
  out.reserve(raw.size());
  for (std::size_t i = 0; i < raw.size(); ++i) {
    if (raw[i] == '\r') {
      if (i + 1 < raw.size() && raw[i + 1] == '\n') continue;
      out.push_back('\n');
    } else {
      out.push_back(raw[i]);
    }
  }
  return out;
}

} // namespace

OfficeResult<OfficeDocument> OfficeDocument::OpenCsv(std::string_view csv_text, CsvImportOptions options) {
  const std::string normalized = NormalizeCsvText(csv_text);
  const char delim = (options.delimiter != '\0') ? options.delimiter : DetectCsvDelimiter(normalized);

  OfficeDocument doc = OfficeDocument::CreateWorkbook(
      options.sheet_name.empty() ? std::string("CSV Import") : options.sheet_name);
  auto& wb = *doc.AsWorkbook();
  auto& ws = wb.sheets[0];
  if (!options.sheet_name.empty()) ws.name = options.sheet_name;

  if (normalized.empty()) {
    return OfficeResult<OfficeDocument>::Success(std::move(doc));
  }

  try {
    std::istringstream iss(normalized);
    const rapidcsv::Document rdoc(
        iss,
        rapidcsv::LabelParams(-1, -1),
        rapidcsv::SeparatorParams(delim, options.trim_whitespace, false, true, true));

    const std::size_t row_count = rdoc.GetRowCount();
    ws.rows.reserve(row_count);
    bool has_formulas = false;
    for (std::size_t ri = 0; ri < row_count; ++ri) {
      const std::vector<std::string> fields = rdoc.GetRow<std::string>(ri);
      const std::uint32_t row_idx = static_cast<std::uint32_t>(ri + 1);
      SheetRow sr;
      sr.row_index = row_idx;
      sr.cells.reserve(fields.size());
      for (std::size_t ci = 0; ci < fields.size(); ++ci) {
        const std::string& val = fields[ci];
        if (val.empty()) continue;
        const std::uint32_t col_idx = static_cast<std::uint32_t>(ci + 1);
        OfficeCell cell;
        cell.row = row_idx;
        cell.col = col_idx;
        cell.ref = CellAddress::Format(row_idx, col_idx);
        if (options.interpret_formulas && val.front() == '=' && val.size() > 1) {
          has_formulas = true;
          cell.type = CellValueType::Formula;
          cell.formula = val.substr(1);
          cell.raw_value = val;
          cell.formatted_value = val;
        } else {
          const std::string lo = ToLowerAscii(val);
          if (lo == "true" || lo == "false") {
            cell.type = CellValueType::Boolean;
            cell.bool_value = (lo == "true");
            cell.raw_value = *cell.bool_value ? "TRUE" : "FALSE";
            cell.formatted_value = cell.raw_value;
          } else {
            char* endp = nullptr;
            const double dv = std::strtod(val.c_str(), &endp);
            if (endp != val.c_str() && endp && *endp == '\0' && std::isfinite(dv)) {
              cell.type = CellValueType::Number;
              cell.numeric_value = dv;
              cell.raw_value = val;
              cell.formatted_value = val;
            } else {
              cell.type = CellValueType::String;
              cell.raw_value = val;
              cell.formatted_value = val;
            }
          }
        }
        ws.max_row = std::max(ws.max_row, row_idx);
        ws.max_col = std::max(ws.max_col, col_idx);
        sr.cells.push_back(std::move(cell));
      }
      if (!sr.cells.empty()) ws.rows.push_back(std::move(sr));
    }
    if (has_formulas) ws.RecalculateFormulas(&wb);
  } catch (const std::exception& ex) {
    return OfficeResult<OfficeDocument>::Failure(
        {OfficeErrorCode::InvalidArchive, std::string("Failed to parse CSV: ") + ex.what(), {}, std::nullopt});
  }

  return OfficeResult<OfficeDocument>::Success(std::move(doc));
}

OfficeResult<OfficeDocument> OfficeDocument::OpenCsv(const File& file, CsvImportOptions options) {
  auto raw = file.ReadBytes();
  if (!raw.Succeeded()) {
    OfficeErrorCode code = OfficeErrorCode::IoError;
    if (raw.Error().code == IoErrorCode::NotFound) code = OfficeErrorCode::FileNotFound;
    else if (raw.Error().code == IoErrorCode::TooLarge) code = OfficeErrorCode::LimitExceeded;
    return OfficeResult<OfficeDocument>::Failure({code, raw.Error().message, {}, raw.Error()});
  }
  const std::string_view sv(reinterpret_cast<const char*>(raw.Value().data()), raw.Value().size());
  if (options.sheet_name.empty()) {
    const std::filesystem::path p = Utf8ToFsPath(file.Path());
    const auto stem = p.stem().u8string();
    if (!stem.empty()) options.sheet_name.assign(reinterpret_cast<const char*>(stem.data()), stem.size());
  }
  return OpenCsv(sv, std::move(options));
}

Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenCsvAsync(FileReference file,
                                                                CsvImportOptions options) {
  if (options.sheet_name.empty()) {
    std::string name = file.Name();
    if (const std::size_t dot = name.find_last_of('.'); dot != std::string::npos) name = name.substr(0, dot);
    if (!name.empty()) options.sheet_name = std::move(name);
  }
  auto bytes = co_await file.ReadBytesAsync();
  if (!bytes.Succeeded()) {
    OfficeErrorCode code = OfficeErrorCode::IoError;
    if (bytes.Error().code == IoErrorCode::NotFound) code = OfficeErrorCode::FileNotFound;
    else if (bytes.Error().code == IoErrorCode::TooLarge) code = OfficeErrorCode::LimitExceeded;
    co_return OfficeResult<OfficeDocument>::Failure({code, bytes.Error().message, {}, bytes.Error()});
  }
  co_return co_await RunWorker([b = std::move(bytes.Value()), opts = std::move(options)]() mutable {
    const std::string_view sv(reinterpret_cast<const char*>(b.data()), b.size());
    return OfficeDocument::OpenCsv(sv, std::move(opts));
  });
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
  wb.sheets.push_back(Worksheet{.name = DefaultSheetName(1), .sheet_id = "1"});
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
        const std::string snippet = (Utf8CodepointCount(text) > 100)
                                        ? (Utf8CodepointSubstr(text, 0, 100) + "...")
                                        : text;
        matches.push_back(SearchMatch{
            .locator = "docx:block=" + std::to_string(i + 1),
            .snippet = snippet,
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
            .snippet = !sl.title.empty() ? sl.title : Utf8CodepointSubstr(text, 0, 80),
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
  auto accept_para = [](OfficeParagraph& p) {
    auto& runs = p.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_deletion; }),
               runs.end());
    for (auto& r : runs) r.is_insertion = false;
  };
  auto accept_table = [&](auto&& self, OfficeTable& tbl) -> void {
    for (auto& row : tbl.rows) {
      for (auto& cell : row.cells) {
        for (auto& p : cell.paragraphs) accept_para(p);
        for (auto& nt : cell.nested_tables) self(self, nt);
      }
    }
  };
  for (auto& blk : word->blocks) {
    if (blk.kind == BlockKind::Paragraph) accept_para(blk.paragraph);
    else if (blk.kind == BlockKind::Table) accept_table(accept_table, blk.table);
    else if (blk.kind == BlockKind::TextBox) {
      for (auto& p : blk.textbox_paragraphs) accept_para(p);
    }
  }
  for (auto& hf : word->headers_footers) {
    for (auto& p : hf.paragraphs) accept_para(p);
    for (auto& t : hf.tables) accept_table(accept_table, t);
  }
  for (auto& fn : word->footnotes) for (auto& p : fn.paragraphs) accept_para(p);
  for (auto& en : word->endnotes) for (auto& p : en.paragraphs) accept_para(p);
  word->tracked_changes.clear();
  return true;
}

bool OfficeDocument::RejectAllTrackedChanges() {
  auto* word = AsWord();
  if (!word || word->tracked_changes.empty()) return false;
  auto reject_para = [](OfficeParagraph& p) {
    auto& runs = p.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_insertion; }),
               runs.end());
    for (auto& r : runs) r.is_deletion = false;
  };
  auto reject_table = [&](auto&& self, OfficeTable& tbl) -> void {
    for (auto& row : tbl.rows) {
      for (auto& cell : row.cells) {
        for (auto& p : cell.paragraphs) reject_para(p);
        for (auto& nt : cell.nested_tables) self(self, nt);
      }
    }
  };
  for (auto& blk : word->blocks) {
    if (blk.kind == BlockKind::Paragraph) reject_para(blk.paragraph);
    else if (blk.kind == BlockKind::Table) reject_table(reject_table, blk.table);
    else if (blk.kind == BlockKind::TextBox) {
      for (auto& p : blk.textbox_paragraphs) reject_para(p);
    }
  }
  for (auto& hf : word->headers_footers) {
    for (auto& p : hf.paragraphs) reject_para(p);
    for (auto& t : hf.tables) reject_table(reject_table, t);
  }
  for (auto& fn : word->footnotes) for (auto& p : fn.paragraphs) reject_para(p);
  for (auto& en : word->endnotes) for (auto& p : en.paragraphs) reject_para(p);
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
  if (name.empty()) name = DefaultSheetName(wb.sheets.size() + 1);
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
  s.title = title.empty() ? DocumentText(StringVariant::Format(strings::ppt_numbered_slide, s.index),
                                         "Slide " + std::to_string(s.index))
                          : std::move(title);
  s.elements.push_back(SlideElement{
      .kind = SlideElementKind::Title,
      .id = "1",
      .name = DocumentText(strings::ppt_title_name, "Title"),
      .x_pt = 56.0,
      .y_pt = 36.0,
      .width_pt = std::max(320.0, pres.slide_width_pt - 112.0),
      .height_pt = 64.0,
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = s.title, .bold = true}}}}});
  if (!body.empty()) {
    s.elements.push_back(SlideElement{
        .kind = SlideElementKind::Body,
        .id = "2",
        .name = DocumentText(strings::ppt_body_name, "Body"),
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
  sl.elements.push_back(SlideElement{.kind = SlideElementKind::Body,
                                     .name = DocumentText(strings::ppt_body_name, "Body"),
                                     .paragraphs = std::move(paras)});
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

namespace {

bool ParseHex6Rgb(std::string_view hex, int& r, int& g, int& b) {
  if (hex.size() == 7 && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() != 6) return false;
  auto hv = [](char ch) -> int {
    if (ch >= '0' && ch <= '9') return ch - '0';
    if (ch >= 'A' && ch <= 'F') return 10 + (ch - 'A');
    if (ch >= 'a' && ch <= 'f') return 10 + (ch - 'a');
    return -1;
  };
  const int r0 = hv(hex[0]), r1 = hv(hex[1]);
  const int g0 = hv(hex[2]), g1 = hv(hex[3]);
  const int b0 = hv(hex[4]), b1 = hv(hex[5]);
  if (r0 < 0 || r1 < 0 || g0 < 0 || g1 < 0 || b0 < 0 || b1 < 0) return false;
  r = (r0 << 4) | r1;
  g = (g0 << 4) | g1;
  b = (b0 << 4) | b1;
  return true;
}

std::string LerpRgbHex(std::string_view a, std::string_view b, double t) {
  int ar = 0, ag = 0, ab = 0, br = 0, bg = 0, bb = 0;
  const bool ok_a = ParseHex6Rgb(a, ar, ag, ab);
  const bool ok_b = ParseHex6Rgb(b, br, bg, bb);
  if (!ok_a && !ok_b) return {};
  if (!ok_a) return std::string(b);
  if (!ok_b) return std::string(a);
  const int rr = std::clamp(static_cast<int>(std::llround(ar + (br - ar) * t)), 0, 255);
  const int rg = std::clamp(static_cast<int>(std::llround(ag + (bg - ag) * t)), 0, 255);
  const int rb = std::clamp(static_cast<int>(std::llround(ab + (bb - ab) * t)), 0, 255);
  char buf[8];
  std::snprintf(buf, sizeof(buf), "%02X%02X%02X", rr, rg, rb);
  return std::string(buf);
}

double LerpAngleShortest(double a, double b, double t) {
  double diff = std::fmod(b - a, 360.0);
  if (diff > 180.0) diff -= 360.0;
  else if (diff < -180.0) diff += 360.0;
  double out = std::fmod(a + diff * t, 360.0);
  if (out < 0.0) out += 360.0;
  return out;
}

std::optional<std::size_t> FindMorphMatch(const Slide& from, const SlideElement& target,
                                          const std::vector<bool>& used) {
  // 1. PowerPoint official "!!" naming convention (matches across kinds)
  if (target.name.size() > 2 && target.name[0] == '!' && target.name[1] == '!') {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].name == target.name) return i;
    }
  }
  // 2. Same non-empty name and same element kind
  if (!target.name.empty()) {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].kind == target.kind && from.elements[i].name == target.name) return i;
    }
  }
  // 3. Same non-empty shape id and same kind
  if (!target.id.empty()) {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].kind == target.kind && from.elements[i].id == target.id) return i;
    }
  }
  // 4. Same placeholder role (Title / Subtitle / Body)
  if (target.kind == SlideElementKind::Title || target.kind == SlideElementKind::Subtitle ||
      target.kind == SlideElementKind::Body) {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].kind == target.kind) return i;
    }
  }
  return std::nullopt;
}

} // namespace

Slide Slide::InterpolateMorph(const Slide& from, const Slide& to, double progress) {
  const double t = std::clamp(progress, 0.0, 1.0);
  if (t <= 0.0001) return from;
  if (t >= 0.9999) return to;

  Slide out = to;
  out.elements.clear();
  if (!from.background_rgb.empty() && !to.background_rgb.empty()) {
    out.background_rgb = LerpRgbHex(from.background_rgb, to.background_rgb, t);
  }

  std::vector<bool> used_from(from.elements.size(), false);
  std::vector<SlideElement> morphed_in;
  morphed_in.reserve(to.elements.size());

  for (const auto& dst : to.elements) {
    if (auto mi = FindMorphMatch(from, dst, used_from)) {
      used_from[*mi] = true;
      const auto& src = from.elements[*mi];
      SlideElement el = dst;
      el.x_pt = src.x_pt + (dst.x_pt - src.x_pt) * t;
      el.y_pt = src.y_pt + (dst.y_pt - src.y_pt) * t;
      el.width_pt = src.width_pt + (dst.width_pt - src.width_pt) * t;
      el.height_pt = src.height_pt + (dst.height_pt - src.height_pt) * t;
      el.rotation_deg = LerpAngleShortest(src.rotation_deg, dst.rotation_deg, t);
      el.opacity = std::clamp(src.opacity + (dst.opacity - src.opacity) * t, 0.05, 1.0);
      el.gradient_angle_deg = LerpAngleShortest(src.gradient_angle_deg, dst.gradient_angle_deg, t);
      if (src.font_size_pt && dst.font_size_pt) {
        el.font_size_pt = *src.font_size_pt + (*dst.font_size_pt - *src.font_size_pt) * t;
      }
      if (!src.fill_rgb.empty() && !dst.fill_rgb.empty()) {
        el.fill_rgb = LerpRgbHex(src.fill_rgb, dst.fill_rgb, t);
      }
      if (!src.gradient_end_rgb.empty() && !dst.gradient_end_rgb.empty()) {
        el.gradient_end_rgb = LerpRgbHex(src.gradient_end_rgb, dst.gradient_end_rgb, t);
      }
      if (!src.stroke_rgb.empty() && !dst.stroke_rgb.empty()) {
        el.stroke_rgb = LerpRgbHex(src.stroke_rgb, dst.stroke_rgb, t);
      }
      if (!src.text_rgb.empty() && !dst.text_rgb.empty()) {
        el.text_rgb = LerpRgbHex(src.text_rgb, dst.text_rgb, t);
      }
      if (el.smart_art.has_value()) el.RebuildSmartArtChildren();
      morphed_in.push_back(std::move(el));
    } else {
      // Unmatched incoming element fades in smoothly
      SlideElement entering = dst;
      entering.opacity = std::clamp(dst.opacity * t, 0.05, 1.0);
      morphed_in.push_back(std::move(entering));
    }
  }

  // Unmatched outgoing elements fade out underneath incoming elements
  for (std::size_t i = 0; i < from.elements.size(); ++i) {
    if (used_from[i]) continue;
    SlideElement exiting = from.elements[i];
    exiting.opacity = std::clamp(exiting.opacity * (1.0 - t), 0.05, 1.0);
    out.elements.push_back(std::move(exiting));
  }
  for (auto& el : morphed_in) {
    out.elements.push_back(std::move(el));
  }
  return out;
}

OfficeResult<void> OfficeDocument::Save(const File& destination, WriteOptions options) const {
  auto bytes = SaveToBytes(options);
  if (!bytes.Succeeded()) return OfficeResult<void>::Failure(std::move(bytes.Error()));
  if (!AtomicWriteBytes(destination, bytes.Value())) {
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
  const std::string dest_path = destination.Path();
  const std::string tmp_path = MakeTempSiblingPath(dest_path);
  bool ok = false;
  if (!dest_path.empty()) {
    File tmp_file(tmp_path);
    if (co_await tmp_file.WriteBytesAsync(bytes.Value())) {
      std::error_code ec;
      std::filesystem::rename(Utf8ToFsPath(tmp_path), Utf8ToFsPath(dest_path), ec);
      if (!ec) {
        ok = true;
      } else {
        std::error_code rm_ec;
        std::filesystem::remove(Utf8ToFsPath(tmp_path), rm_ec);
      }
    }
  }
  if (!ok) ok = co_await destination.WriteBytesAsync(bytes.Value());
  if (!ok) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed writing OOXML file asynchronously: " + destination.Path(),
         {}, std::nullopt});
  }
  co_return OfficeResult<void>::Success();
}

} // namespace huxerui::office
