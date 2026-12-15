#include "internal/formula_engine.h"

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdint>
#include <map>
#include <numeric>
#include <random>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace huxerui::office::internal {

namespace {

std::string_view TrimSv(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t')) s.remove_prefix(1);
  while (!s.empty() && (s.back() == ' ' || s.back() == '\t')) s.remove_suffix(1);
  return s;
}

int SafeDoubleToInt(double v, int min_v, int max_v, bool& ok) {
  if (!std::isfinite(v) || v < static_cast<double>(min_v) || v > static_cast<double>(max_v)) {
    ok = false;
    return 0;
  }
  ok = true;
  return static_cast<int>(v);
}

std::mt19937_64& FormulaRng() {
  thread_local std::mt19937_64 rng{std::random_device{}()};
  return rng;
}

std::vector<FormulaVal> Flatten1D(const std::vector<std::vector<FormulaVal>>& m, bool& is_1d) {
  std::vector<FormulaVal> out;
  if (m.empty() || m.front().empty()) {
    is_1d = false;
    return out;
  }
  if (m.size() == 1) {
    is_1d = true;
    return m[0];
  }
  if (m.front().size() == 1) {
    is_1d = true;
    out.reserve(m.size());
    for (const auto& r : m) out.push_back(r.empty() ? FormulaVal::FromStr({}) : r[0]);
    return out;
  }
  is_1d = false;
  return out;
}

FormulaVal ComputeAggregateOp(int op, std::vector<double> vals, std::size_t non_empty,
                              std::optional<double> k_opt) {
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
  if (vals.empty()) {
    if (op == 4 || op == 5) return FormulaVal::FromNum(0.0);
    return (op == 1 || op == 7 || op == 8 || op == 10 || op == 11)
               ? FormulaVal::FromErr("#DIV/0!")
               : FormulaVal::FromErr("#NUM!");
  }
  if (op == 4) return FormulaVal::FromNum(*std::max_element(vals.begin(), vals.end()));
  if (op == 5) return FormulaVal::FromNum(*std::min_element(vals.begin(), vals.end()));
  if (op == 1 || op == 7 || op == 8 || op == 10 || op == 11) {
    double mean = 0.0;
    for (double v : vals) mean += v;
    mean /= static_cast<double>(vals.size());
    if (op == 1) return FormulaVal::FromNum(mean);
    if ((op == 7 || op == 10) && vals.size() < 2) return FormulaVal::FromErr("#DIV/0!");
    double sq = 0.0;
    for (double v : vals) sq += (v - mean) * (v - mean);
    const double denom =
        (op == 7 || op == 10) ? static_cast<double>(vals.size() - 1) : static_cast<double>(vals.size());
    const double var = sq / denom;
    return FormulaVal::FromNum((op == 7 || op == 8) ? std::sqrt(var) : var);
  }
  std::sort(vals.begin(), vals.end());
  const std::size_t n = vals.size();
  if (op == 12) {
    return FormulaVal::FromNum((n % 2 == 1) ? vals[n / 2] : 0.5 * (vals[n / 2 - 1] + vals[n / 2]));
  }
  if (op == 13) {
    // MODE.SNGL
    std::size_t best_cnt = 1, cur_cnt = 1;
    double best_val = vals[0];
    for (std::size_t i = 1; i < n; ++i) {
      if (std::fabs(vals[i] - vals[i - 1]) < 1e-12) {
        ++cur_cnt;
        if (cur_cnt > best_cnt) {
          best_cnt = cur_cnt;
          best_val = vals[i];
        }
      } else {
        cur_cnt = 1;
      }
    }
    return (best_cnt >= 2) ? FormulaVal::FromNum(best_val) : FormulaVal::FromErr("#N/A");
  }
  if (!k_opt.has_value() || !std::isfinite(*k_opt)) return FormulaVal::FromErr("#VALUE!");
  const double k = *k_opt;
  if (op == 14 || op == 15) {
    const int ki = static_cast<int>(std::llround(k));
    if (ki < 1 || static_cast<std::size_t>(ki) > n) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromNum(op == 15 ? vals[static_cast<std::size_t>(ki - 1)]
                                        : vals[n - static_cast<std::size_t>(ki)]);
  }
  if (op == 16 || op == 17) {
    double p = k;
    if (op == 17) {
      const int q = static_cast<int>(std::trunc(k));
      if (q < 0 || q > 4) return FormulaVal::FromErr("#NUM!");
      p = static_cast<double>(q) * 0.25;
    } else if (p < 0.0 || p > 1.0) {
      return FormulaVal::FromErr("#NUM!");
    }
    const double pos = p * static_cast<double>(n - 1);
    const std::size_t lo = static_cast<std::size_t>(std::floor(pos));
    const std::size_t hi = std::min(n - 1, lo + 1);
    const double frac = pos - static_cast<double>(lo);
    return FormulaVal::FromNum(vals[lo] * (1.0 - frac) + vals[hi] * frac);
  }
  if (op == 18 || op == 19) {
    double p = k;
    if (op == 19) {
      const int q = static_cast<int>(std::trunc(k));
      if (q < 1 || q > 3) return FormulaVal::FromErr("#NUM!");
      p = static_cast<double>(q) * 0.25;
    }
    const double pos = p * static_cast<double>(n + 1);
    if (pos < 1.0 || pos > static_cast<double>(n)) return FormulaVal::FromErr("#NUM!");
    const std::size_t lo = static_cast<std::size_t>(std::floor(pos)) - 1;
    const std::size_t hi = std::min(n - 1, lo + 1);
    const double frac = pos - std::floor(pos);
    return FormulaVal::FromNum(vals[lo] * (1.0 - frac) + vals[hi] * frac);
  }
  return FormulaVal::FromErr("#VALUE!");
}

FormulaVal ApplyEtaAggregate(std::string_view fn_arg, const std::vector<FormulaVal>& items,
                             const FormulaEvalContext& ctx) {
  std::string_view tok = TrimSv(fn_arg);
  if (tok.size() >= 2 && tok.front() == '"' && tok.back() == '"') {
    tok = tok.substr(1, tok.size() - 2);
  }
  std::string lo = ToLowerAscii(tok);
  if (lo.starts_with("_xlfn.")) lo.erase(0, 6);

  auto collect_nums = [&]() {
    std::vector<double> nums;
    for (const auto& v : items) {
      if (v.kind == FormulaVal::Kind::Number && std::isfinite(v.num)) nums.push_back(v.num);
    }
    return nums;
  };
  auto count_non_empty = [&]() {
    std::size_t c = 0;
    for (const auto& v : items) {
      if (!v.AsString().empty()) ++c;
    }
    return c;
  };

  if (lo == "sum") return ComputeAggregateOp(9, collect_nums(), 0, std::nullopt);
  if (lo == "average" || lo == "avg") return ComputeAggregateOp(1, collect_nums(), 0, std::nullopt);
  if (lo == "count") return ComputeAggregateOp(2, collect_nums(), 0, std::nullopt);
  if (lo == "counta") return ComputeAggregateOp(3, {}, count_non_empty(), std::nullopt);
  if (lo == "max") return ComputeAggregateOp(4, collect_nums(), 0, std::nullopt);
  if (lo == "min") return ComputeAggregateOp(5, collect_nums(), 0, std::nullopt);
  if (lo == "product") return ComputeAggregateOp(6, collect_nums(), 0, std::nullopt);
  if (lo == "stdev" || lo == "stdev.s") return ComputeAggregateOp(7, collect_nums(), 0, std::nullopt);
  if (lo == "stdevp" || lo == "stdev.p") return ComputeAggregateOp(8, collect_nums(), 0, std::nullopt);
  if (lo == "var" || lo == "var.s") return ComputeAggregateOp(10, collect_nums(), 0, std::nullopt);
  if (lo == "varp" || lo == "var.p") return ComputeAggregateOp(11, collect_nums(), 0, std::nullopt);
  if (lo == "median") return ComputeAggregateOp(12, collect_nums(), 0, std::nullopt);
  if (lo == "mode" || lo == "mode.sngl") return ComputeAggregateOp(13, collect_nums(), 0, std::nullopt);
  if (lo == "concat") {
    std::string out;
    for (const auto& v : items) out += v.AsString();
    return FormulaVal::FromStr(std::move(out));
  }
  if (lo == "arraytotext") {
    std::string out;
    for (std::size_t i = 0; i < items.size(); ++i) {
      if (i > 0) out += ", ";
      out += items[i].AsString();
    }
    return FormulaVal::FromStr(std::move(out));
  }

  const FormulaVal fval = ctx.eval_arg(fn_arg);
  if (fval.kind == FormulaVal::Kind::Lambda && fval.lambda) {
    std::vector<std::vector<FormulaVal>> col_mat;
    col_mat.reserve(items.size());
    for (const auto& v : items) col_mat.push_back({v});
    const FormulaVal arr = col_mat.empty() ? FormulaVal::FromStr({}) : FormulaVal::FromMatrix(std::move(col_mat));
    return ctx.invoke_lambda(*fval.lambda, {arr});
  }
  return FormulaVal::FromErr("#VALUE!");
}

std::string MakeGroupKey(const std::vector<FormulaVal>& row) {
  std::string key;
  for (std::size_t i = 0; i < row.size(); ++i) {
    if (i > 0) key.push_back('\x1F');
    key += ToLowerAscii(row[i].AsString());
  }
  return key;
}

bool HasNestedAggregate(const OfficeCell& cell) {
  if (cell.formula.empty()) return false;
  const std::string lo = ToLowerAscii(cell.formula);
  return lo.find("subtotal(") != std::string::npos || lo.find("aggregate(") != std::string::npos;
}

} // namespace

std::optional<FormulaVal> TryEvalLookupArrayFunction(std::string_view fn,
                                                     const std::vector<std::string_view>& raw_args,
                                                     const FormulaEvalContext& ctx) {
  // XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])
  if (fn == "xmatch") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal needle = ctx.eval_arg(raw_args[0]);
    if (needle.IsScalarError()) return needle;
    bool is_1d = false;
    const auto arr = Flatten1D(ctx.arg_to_matrix(raw_args[1]), is_1d);
    if (!is_1d || arr.empty()) return FormulaVal::FromErr("#VALUE!");

    int match_mode = 0;
    if (raw_args.size() >= 3 && !raw_args[2].empty()) {
      const FormulaVal mv = ctx.eval_arg(raw_args[2]);
      if (mv.IsError()) return mv;
      bool ok = false;
      match_mode = SafeDoubleToInt(std::trunc(mv.AsNumber(ok)), -1, 2, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    int search_mode = 1;
    if (raw_args.size() >= 4 && !raw_args[3].empty()) {
      const FormulaVal sv = ctx.eval_arg(raw_args[3]);
      if (sv.IsError()) return sv;
      bool ok = false;
      search_mode = SafeDoubleToInt(std::trunc(sv.AsNumber(ok)), -2, 2, ok);
      if (!ok || search_mode == 0) return FormulaVal::FromErr("#VALUE!");
    }

    const std::size_t n = arr.size();
    if (match_mode == 2) {
      const std::string pat = needle.AsString();
      if (search_mode == -1) {
        for (std::size_t i = n; i-- > 0;) {
          if (!arr[i].IsError() && MatchWildcardAsciiCi(arr[i].AsString(), pat)) {
            return FormulaVal::FromNum(static_cast<double>(i + 1));
          }
        }
      } else {
        for (std::size_t i = 0; i < n; ++i) {
          if (!arr[i].IsError() && MatchWildcardAsciiCi(arr[i].AsString(), pat)) {
            return FormulaVal::FromNum(static_cast<double>(i + 1));
          }
        }
      }
      return FormulaVal::FromErr("#N/A");
    }

    if (search_mode == 2 || search_mode == -2) {
      const bool asc = (search_mode == 2);
      std::size_t lo = 0, hi = n;
      while (lo < hi) {
        const std::size_t mid = lo + (hi - lo) / 2;
        const int cmp = ctx.compare_vals(arr[mid], needle);
        if (cmp == 0) return FormulaVal::FromNum(static_cast<double>(mid + 1));
        const bool go_right = asc ? (cmp < 0) : (cmp > 0);
        if (go_right) lo = mid + 1;
        else hi = mid;
      }
      if (match_mode == 0) return FormulaVal::FromErr("#N/A");
      if (match_mode == -1) {
        if (asc) return (lo > 0) ? FormulaVal::FromNum(static_cast<double>(lo)) : FormulaVal::FromErr("#N/A");
        return (lo < n) ? FormulaVal::FromNum(static_cast<double>(lo + 1)) : FormulaVal::FromErr("#N/A");
      }
      if (match_mode == 1) {
        if (asc) return (lo < n) ? FormulaVal::FromNum(static_cast<double>(lo + 1)) : FormulaVal::FromErr("#N/A");
        return (lo > 0) ? FormulaVal::FromNum(static_cast<double>(lo)) : FormulaVal::FromErr("#N/A");
      }
    }

    std::optional<std::size_t> best_idx;
    auto consider = [&](std::size_t idx) -> bool {
      if (arr[idx].IsError()) return false;
      const int cmp = ctx.compare_vals(arr[idx], needle);
      if (cmp == 0) {
        best_idx = idx;
        return true;
      }
      if (match_mode == -1 && cmp < 0) {
        if (!best_idx.has_value() || ctx.compare_vals(arr[idx], arr[*best_idx]) > 0) best_idx = idx;
      } else if (match_mode == 1 && cmp > 0) {
        if (!best_idx.has_value() || ctx.compare_vals(arr[idx], arr[*best_idx]) < 0) best_idx = idx;
      }
      return false;
    };
    if (search_mode == -1) {
      for (std::size_t i = n; i-- > 0;) {
        if (consider(i)) break;
      }
    } else {
      for (std::size_t i = 0; i < n; ++i) {
        if (consider(i)) break;
      }
    }
    return best_idx.has_value() ? FormulaVal::FromNum(static_cast<double>(*best_idx + 1))
                                : FormulaVal::FromErr("#N/A");
  }

  // SORTBY(array, by_array1, [sort_order1], [by_array2, [sort_order2]], ...)
  if (fn == "sortby") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    const auto arr = ctx.arg_to_matrix(raw_args[0]);
    if (arr.empty() || arr.front().empty()) return FormulaVal::FromErr("#VALUE!");
    const std::size_t nr = arr.size();
    const std::size_t nc = arr.front().size();

    struct KeySpec {
      std::vector<FormulaVal> keys;
      int order = 1;
    };
    std::vector<KeySpec> key_specs;
    bool sort_cols = false;
    for (std::size_t i = 1; i < raw_args.size(); i += 2) {
      bool is_1d = false;
      const auto km = ctx.arg_to_matrix(raw_args[i]);
      const auto kv = Flatten1D(km, is_1d);
      if (!is_1d || kv.empty()) return FormulaVal::FromErr("#VALUE!");
      if (key_specs.empty()) {
        if (km.size() == nr && km.front().size() == 1) sort_cols = false;
        else if (km.size() == 1 && km.front().size() == nc) sort_cols = true;
        else if (kv.size() == nr) sort_cols = false;
        else if (kv.size() == nc) sort_cols = true;
        else return FormulaVal::FromErr("#VALUE!");
      } else {
        const std::size_t expected = sort_cols ? nc : nr;
        if (kv.size() != expected) return FormulaVal::FromErr("#VALUE!");
      }
      int order = 1;
      if (i + 1 < raw_args.size() && !raw_args[i + 1].empty()) {
        const FormulaVal ov = ctx.eval_arg(raw_args[i + 1]);
        if (ov.IsError()) return ov;
        bool ok = false;
        order = SafeDoubleToInt(std::trunc(ov.AsNumber(ok)), -1, 1, ok);
        if (!ok || order == 0) return FormulaVal::FromErr("#VALUE!");
      }
      key_specs.push_back(KeySpec{kv, order});
    }
    if (key_specs.empty()) return FormulaVal::FromErr("#VALUE!");

    const std::size_t count = sort_cols ? nc : nr;
    std::vector<std::size_t> idx(count);
    std::iota(idx.begin(), idx.end(), 0);
    std::stable_sort(idx.begin(), idx.end(), [&](std::size_t a, std::size_t b) {
      for (const auto& ks : key_specs) {
        const int cmp = ctx.compare_vals_strict(ks.keys[a], ks.keys[b]);
        if (cmp != 0) return (ks.order > 0) ? (cmp < 0) : (cmp > 0);
      }
      return false;
    });

    if (!sort_cols) {
      std::vector<std::vector<FormulaVal>> out;
      out.reserve(nr);
      for (std::size_t r : idx) out.push_back(arr[r]);
      return FormulaVal::FromMatrix(std::move(out));
    }
    std::vector<std::vector<FormulaVal>> out(nr, std::vector<FormulaVal>(nc));
    for (std::size_t r = 0; r < nr; ++r) {
      for (std::size_t c = 0; c < nc; ++c) out[r][c] = arr[r][idx[c]];
    }
    return FormulaVal::FromMatrix(std::move(out));
  }

  // EXPAND(array, rows, [columns], [pad_with])
  if (fn == "expand") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    const auto arr = ctx.arg_to_matrix(raw_args[0]);
    if (arr.empty() || arr.front().empty()) return FormulaVal::FromErr("#VALUE!");
    const std::size_t cur_r = arr.size();
    const std::size_t cur_c = arr.front().size();
    std::size_t target_r = cur_r;
    if (!raw_args[1].empty()) {
      const FormulaVal rv = ctx.eval_arg(raw_args[1]);
      if (rv.IsError()) return rv;
      bool ok = false;
      const int r = SafeDoubleToInt(std::trunc(rv.AsNumber(ok)), 1, 50000, ok);
      if (!ok || static_cast<std::size_t>(r) < cur_r) return FormulaVal::FromErr("#VALUE!");
      target_r = static_cast<std::size_t>(r);
    }
    std::size_t target_c = cur_c;
    if (raw_args.size() >= 3 && !raw_args[2].empty()) {
      const FormulaVal cv = ctx.eval_arg(raw_args[2]);
      if (cv.IsError()) return cv;
      bool ok = false;
      const int c = SafeDoubleToInt(std::trunc(cv.AsNumber(ok)), 1, 50000, ok);
      if (!ok || static_cast<std::size_t>(c) < cur_c) return FormulaVal::FromErr("#VALUE!");
      target_c = static_cast<std::size_t>(c);
    }
    if (target_r > 50000 / std::max<std::size_t>(1, target_c)) return FormulaVal::FromErr("#VALUE!");
    FormulaVal pad = FormulaVal::FromErr("#N/A");
    if (raw_args.size() >= 4 && !raw_args[3].empty()) pad = ctx.eval_arg(raw_args[3]);

    std::vector<std::vector<FormulaVal>> out(target_r, std::vector<FormulaVal>(target_c, pad));
    for (std::size_t r = 0; r < cur_r; ++r) {
      for (std::size_t c = 0; c < cur_c && c < arr[r].size(); ++c) out[r][c] = arr[r][c];
    }
    return FormulaVal::FromMatrix(std::move(out));
  }

  // WRAPROWS(vector, wrap_count, [pad_with]) / WRAPCOLS(vector, wrap_count, [pad_with])
  if (fn == "wraprows" || fn == "wrapcols") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    bool is_1d = false;
    const auto vec = Flatten1D(ctx.arg_to_matrix(raw_args[0]), is_1d);
    if (!is_1d || vec.empty()) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal wv = ctx.eval_arg(raw_args[1]);
    if (wv.IsError()) return wv;
    bool ok = false;
    const int wrap = SafeDoubleToInt(std::trunc(wv.AsNumber(ok)), 1, 50000, ok);
    if (!ok) return FormulaVal::FromErr("#NUM!");
    FormulaVal pad = FormulaVal::FromErr("#N/A");
    if (raw_args.size() >= 3 && !raw_args[2].empty()) pad = ctx.eval_arg(raw_args[2]);

    const std::size_t w = static_cast<std::size_t>(wrap);
    const std::size_t blocks = (vec.size() + w - 1) / w;
    if (blocks > 50000 / w) return FormulaVal::FromErr("#VALUE!");
    if (fn == "wraprows") {
      std::vector<std::vector<FormulaVal>> out(blocks, std::vector<FormulaVal>(w, pad));
      for (std::size_t i = 0; i < vec.size(); ++i) out[i / w][i % w] = vec[i];
      return FormulaVal::FromMatrix(std::move(out));
    }
    std::vector<std::vector<FormulaVal>> out(w, std::vector<FormulaVal>(blocks, pad));
    for (std::size_t i = 0; i < vec.size(); ++i) out[i % w][i / w] = vec[i];
    return FormulaVal::FromMatrix(std::move(out));
  }

  // GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array])
  if (fn == "groupby") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    const auto rf = ctx.arg_to_matrix(raw_args[0]);
    const auto vf = ctx.arg_to_matrix(raw_args[1]);
    if (rf.empty() || vf.empty() || rf.size() != vf.size()) return FormulaVal::FromErr("#VALUE!");
    const std::size_t total_rows = rf.size();
    const std::size_t r_cols = rf.front().size();
    const std::size_t v_cols = vf.front().size();

    int field_headers = 0;
    if (raw_args.size() >= 4 && !raw_args[3].empty()) {
      bool ok = false;
      field_headers = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[3]).AsNumber(ok)), 0, 3, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    int total_depth = 1;
    if (raw_args.size() >= 5 && !raw_args[4].empty()) {
      bool ok = false;
      total_depth = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[4]).AsNumber(ok)), -2, 2, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    int sort_order = 0;
    if (raw_args.size() >= 6 && !raw_args[5].empty()) {
      bool ok = false;
      sort_order = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[5]).AsNumber(ok)), -1000, 1000, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    std::vector<bool> keep_row(total_rows, true);
    if (raw_args.size() >= 7 && !raw_args[6].empty()) {
      bool is_1d = false;
      const auto flt = Flatten1D(ctx.arg_to_matrix(raw_args[6]), is_1d);
      if (!is_1d || flt.size() != total_rows) return FormulaVal::FromErr("#VALUE!");
      for (std::size_t i = 0; i < total_rows; ++i) keep_row[i] = flt[i].AsBool();
    }

    const bool has_headers = (field_headers == 1 || field_headers == 3);
    const bool show_headers = (field_headers == 2 || field_headers == 3);
    const std::size_t data_start = has_headers ? 1 : 0;

    struct GroupBucket {
      std::vector<FormulaVal> key_vals;
      std::vector<std::vector<FormulaVal>> col_items;
    };
    std::vector<GroupBucket> groups;
    std::unordered_map<std::string, std::size_t> key_to_idx;
    std::vector<std::vector<FormulaVal>> all_items(v_cols);

    for (std::size_t r = data_start; r < total_rows; ++r) {
      if (!keep_row[r]) continue;
      const std::string k = MakeGroupKey(rf[r]);
      auto it = key_to_idx.find(k);
      std::size_t gi = 0;
      if (it == key_to_idx.end()) {
        gi = groups.size();
        key_to_idx[k] = gi;
        groups.push_back(GroupBucket{rf[r], std::vector<std::vector<FormulaVal>>(v_cols)});
      } else {
        gi = it->second;
      }
      for (std::size_t c = 0; c < v_cols; ++c) {
        const FormulaVal& cell_v = (c < vf[r].size()) ? vf[r][c] : FormulaVal::FromStr({});
        groups[gi].col_items[c].push_back(cell_v);
        all_items[c].push_back(cell_v);
      }
    }

    std::vector<std::vector<FormulaVal>> data_rows;
    data_rows.reserve(groups.size());
    for (const auto& g : groups) {
      std::vector<FormulaVal> row = g.key_vals;
      for (std::size_t c = 0; c < v_cols; ++c) {
        row.push_back(ApplyEtaAggregate(raw_args[2], g.col_items[c], ctx));
      }
      data_rows.push_back(std::move(row));
    }

    if (sort_order != 0) {
      const std::size_t sc = static_cast<std::size_t>(std::abs(sort_order) - 1);
      const bool asc = (sort_order > 0);
      if (sc < r_cols + v_cols) {
        std::stable_sort(data_rows.begin(), data_rows.end(), [&](const auto& a, const auto& b) {
          const int cmp = ctx.compare_vals_strict(a[sc], b[sc]);
          return asc ? (cmp < 0) : (cmp > 0);
        });
      }
    }

    std::vector<std::vector<FormulaVal>> out;
    if (show_headers) {
      std::vector<FormulaVal> hdr;
      if (has_headers) {
        for (std::size_t c = 0; c < r_cols; ++c) hdr.push_back(rf[0][c]);
        for (std::size_t c = 0; c < v_cols; ++c) hdr.push_back(vf[0][c]);
      } else {
        for (std::size_t c = 0; c < r_cols; ++c) hdr.push_back(FormulaVal::FromStr("Row Field " + std::to_string(c + 1)));
        for (std::size_t c = 0; c < v_cols; ++c) hdr.push_back(FormulaVal::FromStr("Value " + std::to_string(c + 1)));
      }
      out.push_back(std::move(hdr));
    }

    auto make_total_row = [&]() {
      std::vector<FormulaVal> tot(r_cols, FormulaVal::FromStr({}));
      if (!tot.empty()) tot[0] = FormulaVal::FromStr("Total");
      for (std::size_t c = 0; c < v_cols; ++c) {
        tot.push_back(ApplyEtaAggregate(raw_args[2], all_items[c], ctx));
      }
      return tot;
    };

    if (total_depth < 0) out.push_back(make_total_row());
    for (auto& dr : data_rows) out.push_back(std::move(dr));
    if (total_depth > 0) out.push_back(make_total_row());

    if (out.empty()) return FormulaVal::FromErr("#CALC!");
    return FormulaVal::FromMatrix(std::move(out));
  }

  // PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth],
  //         [row_sort_order], [col_total_depth], [col_sort_order], [filter_array])
  if (fn == "pivotby") {
    if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
    const auto rf = ctx.arg_to_matrix(raw_args[0]);
    const auto cf = ctx.arg_to_matrix(raw_args[1]);
    const auto vf = ctx.arg_to_matrix(raw_args[2]);
    if (rf.empty() || cf.empty() || vf.empty() || rf.size() != cf.size() || rf.size() != vf.size()) {
      return FormulaVal::FromErr("#VALUE!");
    }
    const std::size_t total_rows = rf.size();
    const std::size_t r_cols = rf.front().size();

    int field_headers = 0;
    if (raw_args.size() >= 5 && !raw_args[4].empty()) {
      bool ok = false;
      field_headers = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[4]).AsNumber(ok)), 0, 3, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    int row_total_depth = 1;
    if (raw_args.size() >= 6 && !raw_args[5].empty()) {
      bool ok = false;
      row_total_depth = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[5]).AsNumber(ok)), -2, 2, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    int col_total_depth = 1;
    if (raw_args.size() >= 8 && !raw_args[7].empty()) {
      bool ok = false;
      col_total_depth = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[7]).AsNumber(ok)), -2, 2, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    std::vector<bool> keep_row(total_rows, true);
    if (raw_args.size() >= 10 && !raw_args[9].empty()) {
      bool is_1d = false;
      const auto flt = Flatten1D(ctx.arg_to_matrix(raw_args[9]), is_1d);
      if (!is_1d || flt.size() != total_rows) return FormulaVal::FromErr("#VALUE!");
      for (std::size_t i = 0; i < total_rows; ++i) keep_row[i] = flt[i].AsBool();
    }

    const bool has_headers = (field_headers == 1 || field_headers == 3);
    const std::size_t data_start = has_headers ? 1 : 0;

    std::vector<std::vector<FormulaVal>> r_keys;
    std::unordered_map<std::string, std::size_t> r_map;
    std::vector<std::string> c_labels;
    std::unordered_map<std::string, std::size_t> c_map;
    std::map<std::pair<std::size_t, std::size_t>, std::vector<FormulaVal>> buckets;
    std::unordered_map<std::size_t, std::vector<FormulaVal>> row_all;
    std::unordered_map<std::size_t, std::vector<FormulaVal>> col_all;
    std::vector<FormulaVal> grand_all;

    for (std::size_t r = data_start; r < total_rows; ++r) {
      if (!keep_row[r]) continue;
      const std::string rk = MakeGroupKey(rf[r]);
      std::size_t ri = 0;
      if (auto it = r_map.find(rk); it == r_map.end()) {
        ri = r_keys.size();
        r_map[rk] = ri;
        r_keys.push_back(rf[r]);
      } else {
        ri = it->second;
      }
      std::string clabel;
      for (std::size_t c = 0; c < cf[r].size(); ++c) {
        if (c > 0) clabel += " / ";
        clabel += cf[r][c].AsString();
      }
      const std::string ck = ToLowerAscii(clabel);
      std::size_t ci = 0;
      if (auto it = c_map.find(ck); it == c_map.end()) {
        ci = c_labels.size();
        c_map[ck] = ci;
        c_labels.push_back(clabel);
      } else {
        ci = it->second;
      }
      const FormulaVal& val = vf[r][0];
      buckets[{ri, ci}].push_back(val);
      row_all[ri].push_back(val);
      col_all[ci].push_back(val);
      grand_all.push_back(val);
    }

    std::vector<std::vector<FormulaVal>> out;
    // Header row
    std::vector<FormulaVal> hdr;
    for (std::size_t c = 0; c < r_cols; ++c) {
      hdr.push_back(has_headers ? rf[0][c] : FormulaVal::FromStr({}));
    }
    if (col_total_depth < 0) hdr.push_back(FormulaVal::FromStr("Total"));
    for (const auto& cl : c_labels) hdr.push_back(FormulaVal::FromStr(cl));
    if (col_total_depth > 0) hdr.push_back(FormulaVal::FromStr("Total"));
    out.push_back(std::move(hdr));

    auto make_grand_row = [&]() {
      std::vector<FormulaVal> row(r_cols, FormulaVal::FromStr({}));
      if (!row.empty()) row[0] = FormulaVal::FromStr("Total");
      if (col_total_depth < 0) row.push_back(ApplyEtaAggregate(raw_args[3], grand_all, ctx));
      for (std::size_t ci = 0; ci < c_labels.size(); ++ci) {
        row.push_back(ApplyEtaAggregate(raw_args[3], col_all[ci], ctx));
      }
      if (col_total_depth > 0) row.push_back(ApplyEtaAggregate(raw_args[3], grand_all, ctx));
      return row;
    };

    if (row_total_depth < 0) out.push_back(make_grand_row());
    for (std::size_t ri = 0; ri < r_keys.size(); ++ri) {
      std::vector<FormulaVal> row = r_keys[ri];
      if (col_total_depth < 0) row.push_back(ApplyEtaAggregate(raw_args[3], row_all[ri], ctx));
      for (std::size_t ci = 0; ci < c_labels.size(); ++ci) {
        auto bit = buckets.find({ri, ci});
        if (bit == buckets.end() || bit->second.empty()) {
          row.push_back(FormulaVal::FromStr({}));
        } else {
          row.push_back(ApplyEtaAggregate(raw_args[3], bit->second, ctx));
        }
      }
      if (col_total_depth > 0) row.push_back(ApplyEtaAggregate(raw_args[3], row_all[ri], ctx));
      out.push_back(std::move(row));
    }
    if (row_total_depth > 0) out.push_back(make_grand_row());
    return FormulaVal::FromMatrix(std::move(out));
  }

  // AGGREGATE(function_num, options, ref1/array, [ref2.../k])
  if (fn == "aggregate") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    bool ok_fn = false, ok_opt = false;
    const FormulaVal fn_v = ctx.eval_arg(raw_args[0]);
    if (fn_v.IsError()) return fn_v;
    const FormulaVal opt_v = ctx.eval_arg(raw_args[1]);
    if (opt_v.IsError()) return opt_v;
    const int op = SafeDoubleToInt(std::trunc(fn_v.AsNumber(ok_fn)), 1, 19, ok_fn);
    const int options = SafeDoubleToInt(std::trunc(opt_v.AsNumber(ok_opt)), 0, 7, ok_opt);
    if (!ok_fn || !ok_opt) return FormulaVal::FromErr("#VALUE!");

    const bool skip_nested = (options == 0 || options == 1 || options == 2 || options == 3);
    const bool skip_hidden = (options == 1 || options == 3 || options == 5 || options == 7);
    const bool skip_errors = (options == 2 || options == 3 || options == 6 || options == 7);
    const bool needs_k = (op >= 14 && op <= 19);

    std::optional<double> k_opt;
    std::size_t ref_end = raw_args.size();
    if (needs_k) {
      if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
      const FormulaVal kv = ctx.eval_arg(raw_args[3]);
      if (kv.IsError()) return kv;
      bool ok_k = false;
      const double k = kv.AsNumber(ok_k);
      if (!ok_k) return FormulaVal::FromErr("#VALUE!");
      k_opt = k;
      ref_end = 3;
    }

    std::vector<double> vals;
    std::size_t non_empty = 0;
    for (std::size_t ai = 2; ai < ref_end; ++ai) {
      const auto rngs = ctx.parse_ranges_3d(raw_args[ai]);
      if (!rngs.empty()) {
        for (const auto& rng : rngs) {
          for (const auto& sr : rng.sheet->rows) {
            if (sr.row_index < rng.r1 || sr.row_index > rng.r2) continue;
            if (skip_hidden && sr.hidden) continue;
            for (const auto& cell : sr.cells) {
              if (cell.col < rng.c1 || cell.col > rng.c2) continue;
              if (skip_nested && HasNestedAggregate(cell)) continue;
              const FormulaVal cv = ctx.eval_cell_ref(rng.sheet, sr.row_index, cell.col);
              if (cv.IsError()) {
                if (skip_errors) continue;
                return cv;
              }
              if (!cv.AsString().empty()) ++non_empty;
              if (cv.kind == FormulaVal::Kind::Number && std::isfinite(cv.num)) vals.push_back(cv.num);
            }
          }
        }
      } else {
        const auto mat = ctx.arg_to_matrix(raw_args[ai]);
        for (const auto& row : mat) {
          for (const auto& cv : row) {
            if (cv.IsError()) {
              if (skip_errors) continue;
              return cv;
            }
            if (!cv.AsString().empty()) ++non_empty;
            if (cv.kind == FormulaVal::Kind::Number && std::isfinite(cv.num)) vals.push_back(cv.num);
          }
        }
      }
    }
    return ComputeAggregateOp(op, std::move(vals), non_empty, k_opt);
  }

  // ADDRESS(row_num, column_num, [abs_num], [a1], [sheet_text])
  if (fn == "address") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    bool ok_r = false, ok_c = false;
    const FormulaVal rv = ctx.eval_arg(raw_args[0]);
    if (rv.IsError()) return rv;
    const FormulaVal cv = ctx.eval_arg(raw_args[1]);
    if (cv.IsError()) return cv;
    const int row = SafeDoubleToInt(std::trunc(rv.AsNumber(ok_r)), 1, 1048576, ok_r);
    const int col = SafeDoubleToInt(std::trunc(cv.AsNumber(ok_c)), 1, 16384, ok_c);
    if (!ok_r || !ok_c) return FormulaVal::FromErr("#VALUE!");

    int abs_num = 1;
    if (raw_args.size() >= 3 && !raw_args[2].empty()) {
      const FormulaVal av = ctx.eval_arg(raw_args[2]);
      if (av.IsError()) return av;
      bool ok = false;
      abs_num = SafeDoubleToInt(std::trunc(av.AsNumber(ok)), 1, 4, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    bool a1_style = true;
    if (raw_args.size() >= 4 && !raw_args[3].empty()) {
      const FormulaVal sv = ctx.eval_arg(raw_args[3]);
      if (sv.IsError()) return sv;
      a1_style = sv.AsBool();
    }
    std::string prefix;
    if (raw_args.size() >= 5 && !raw_args[4].empty()) {
      const FormulaVal shv = ctx.eval_arg(raw_args[4]);
      if (shv.IsError()) return shv;
      const std::string sh = shv.AsString();
      if (!sh.empty()) {
        bool need_quote = false;
        for (char ch : sh) {
          if (!std::isalnum(static_cast<unsigned char>(ch)) && ch != '_') {
            need_quote = true;
            break;
          }
        }
        prefix = need_quote ? ("'" + sh + "'!") : (sh + "!");
      }
    }

    std::string ref;
    if (a1_style) {
      const std::string col_s = CellAddress::ColumnToLetters(static_cast<std::uint32_t>(col));
      const std::string row_s = std::to_string(row);
      if (abs_num == 1) ref = "$" + col_s + "$" + row_s;
      else if (abs_num == 2) ref = col_s + "$" + row_s;
      else if (abs_num == 3) ref = "$" + col_s + row_s;
      else ref = col_s + row_s;
    } else {
      const bool row_abs = (abs_num == 1 || abs_num == 2);
      const bool col_abs = (abs_num == 1 || abs_num == 3);
      ref = "R" + (row_abs ? std::to_string(row) : ("[" + std::to_string(row) + "]")) +
            "C" + (col_abs ? std::to_string(col) : ("[" + std::to_string(col) + "]"));
    }
    return FormulaVal::FromStr(prefix + ref);
  }

  // FORMULATEXT(reference)
  if (fn == "formulatext") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    const CellRangeSpec rng = ctx.parse_range(raw_args[0]);
    if (!rng.valid || !rng.sheet) return FormulaVal::FromErr("#N/A");
    const OfficeCell* c = rng.sheet->CellAt(rng.r1, rng.c1);
    if (!c || c->formula.empty()) return FormulaVal::FromErr("#N/A");
    return FormulaVal::FromStr("=" + c->formula);
  }

  // SHEET([value])
  if (fn == "sheet") {
    auto index_of = [&](const Worksheet* target) -> std::optional<std::size_t> {
      if (!ctx.workbook) return (target == &ctx.sheet) ? std::optional<std::size_t>{1} : std::nullopt;
      for (std::size_t i = 0; i < ctx.workbook->sheets.size(); ++i) {
        if (&ctx.workbook->sheets[i] == target) return i + 1;
      }
      return std::nullopt;
    };
    if (raw_args.empty() || raw_args[0].empty()) {
      auto idx = index_of(&ctx.sheet);
      return idx ? FormulaVal::FromNum(static_cast<double>(*idx)) : FormulaVal::FromErr("#REF!");
    }
    const CellRangeSpec rng = ctx.parse_range(raw_args[0]);
    if (rng.valid && rng.sheet) {
      auto idx = index_of(rng.sheet);
      return idx ? FormulaVal::FromNum(static_cast<double>(*idx)) : FormulaVal::FromErr("#REF!");
    }
    const FormulaVal v = ctx.eval_arg(raw_args[0]);
    if (v.IsError()) return v;
    const std::string name_lo = ToLowerAscii(v.AsString());
    if (ctx.workbook) {
      for (std::size_t i = 0; i < ctx.workbook->sheets.size(); ++i) {
        if (ToLowerAscii(ctx.workbook->sheets[i].name) == name_lo) {
          return FormulaVal::FromNum(static_cast<double>(i + 1));
        }
      }
    } else if (ToLowerAscii(ctx.sheet.name) == name_lo) {
      return FormulaVal::FromNum(1.0);
    }
    return FormulaVal::FromErr("#N/A");
  }

  // SHEETS([reference])
  if (fn == "sheets") {
    if (raw_args.empty() || raw_args[0].empty()) {
      const std::size_t n = ctx.workbook ? ctx.workbook->sheets.size() : 1;
      return FormulaVal::FromNum(static_cast<double>(n));
    }
    const auto rngs = ctx.parse_ranges_3d(raw_args[0]);
    if (rngs.empty()) return FormulaVal::FromErr("#REF!");
    return FormulaVal::FromNum(static_cast<double>(rngs.size()));
  }

  // HYPERLINK(link_location, [friendly_name])
  if (fn == "hyperlink") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      const FormulaVal fn_v = ctx.eval_arg(raw_args[1]);
      return fn_v.IsError() ? fn_v : FormulaVal::FromStr(fn_v.AsString());
    }
    const FormulaVal lv = ctx.eval_arg(raw_args[0]);
    return lv.IsError() ? lv : FormulaVal::FromStr(lv.AsString());
  }

  // AREAS(reference)
  if (fn == "areas") {
    if (raw_args.empty() || raw_args[0].empty()) return FormulaVal::FromErr("#VALUE!");
    std::string_view s = TrimSv(raw_args[0]);
    if (s.size() >= 2 && s.front() == '(' && s.back() == ')') {
      s = TrimSv(s.substr(1, s.size() - 2));
      std::size_t count = 0;
      int depth = 0;
      std::size_t seg_start = 0;
      for (std::size_t i = 0; i <= s.size(); ++i) {
        if (i < s.size() && (s[i] == '(' || s[i] == '[')) ++depth;
        else if (i < s.size() && (s[i] == ')' || s[i] == ']')) --depth;
        else if ((i == s.size() || s[i] == ',') && depth == 0) {
          const std::string_view part = TrimSv(s.substr(seg_start, i - seg_start));
          if (part.empty() || !ctx.parse_range(part).valid) return FormulaVal::FromErr("#VALUE!");
          ++count;
          seg_start = i + 1;
        }
      }
      return count > 0 ? FormulaVal::FromNum(static_cast<double>(count)) : FormulaVal::FromErr("#VALUE!");
    }
    return ctx.parse_range(s).valid ? FormulaVal::FromNum(1.0) : FormulaVal::FromErr("#VALUE!");
  }

  // RAND()
  if (fn == "rand") {
    std::uniform_real_distribution<double> dist(0.0, 1.0);
    return FormulaVal::FromNum(dist(FormulaRng()));
  }

  // RANDBETWEEN(bottom, top)
  if (fn == "randbetween") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    const FormulaVal bv = ctx.eval_arg(raw_args[0]);
    const FormulaVal tv = ctx.eval_arg(raw_args[1]);
    if (bv.IsError()) return bv;
    if (tv.IsError()) return tv;
    bool ok1 = false, ok2 = false;
    const double lo_d = std::ceil(bv.AsNumber(ok1));
    const double hi_d = std::floor(tv.AsNumber(ok2));
    if (!ok1 || !ok2 || !std::isfinite(lo_d) || !std::isfinite(hi_d)) return FormulaVal::FromErr("#VALUE!");
    if (lo_d > hi_d) return FormulaVal::FromErr("#NUM!");
    std::uniform_int_distribution<std::int64_t> dist(static_cast<std::int64_t>(lo_d),
                                                     static_cast<std::int64_t>(hi_d));
    return FormulaVal::FromNum(static_cast<double>(dist(FormulaRng())));
  }

  // RANDARRAY([rows], [columns], [min], [max], [whole_number])
  if (fn == "randarray") {
    int rows = 1, cols = 1;
    double min_v = 0.0, max_v = 1.0;
    bool whole = false;
    if (raw_args.size() >= 1 && !raw_args[0].empty()) {
      bool ok = false;
      rows = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[0]).AsNumber(ok)), 1, 5000, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      bool ok = false;
      cols = SafeDoubleToInt(std::trunc(ctx.eval_arg(raw_args[1]).AsNumber(ok)), 1, 5000, ok);
      if (!ok) return FormulaVal::FromErr("#VALUE!");
    }
    if (static_cast<std::size_t>(rows) * static_cast<std::size_t>(cols) > 5000) {
      return FormulaVal::FromErr("#VALUE!");
    }
    if (raw_args.size() >= 3 && !raw_args[2].empty()) {
      bool ok = false;
      min_v = ctx.eval_arg(raw_args[2]).AsNumber(ok);
      if (!ok || !std::isfinite(min_v)) return FormulaVal::FromErr("#VALUE!");
    }
    if (raw_args.size() >= 4 && !raw_args[3].empty()) {
      bool ok = false;
      max_v = ctx.eval_arg(raw_args[3]).AsNumber(ok);
      if (!ok || !std::isfinite(max_v)) return FormulaVal::FromErr("#VALUE!");
    }
    if (min_v > max_v) return FormulaVal::FromErr("#VALUE!");
    if (raw_args.size() >= 5 && !raw_args[4].empty()) {
      whole = ctx.eval_arg(raw_args[4]).AsBool();
    }
    std::vector<std::vector<FormulaVal>> mat(static_cast<std::size_t>(rows),
                                             std::vector<FormulaVal>(static_cast<std::size_t>(cols)));
    if (whole) {
      const double lo = std::ceil(min_v), hi = std::floor(max_v);
      if (lo > hi) return FormulaVal::FromErr("#VALUE!");
      std::uniform_int_distribution<std::int64_t> dist(static_cast<std::int64_t>(lo),
                                                       static_cast<std::int64_t>(hi));
      for (int r = 0; r < rows; ++r) {
        for (int c = 0; c < cols; ++c) {
          mat[static_cast<std::size_t>(r)][static_cast<std::size_t>(c)] =
              FormulaVal::FromNum(static_cast<double>(dist(FormulaRng())));
        }
      }
    } else {
      std::uniform_real_distribution<double> dist(min_v, max_v);
      for (int r = 0; r < rows; ++r) {
        for (int c = 0; c < cols; ++c) {
          mat[static_cast<std::size_t>(r)][static_cast<std::size_t>(c)] = FormulaVal::FromNum(dist(FormulaRng()));
        }
      }
    }
    return FormulaVal::FromMatrix(std::move(mat));
  }

  return std::nullopt;
}

} // namespace huxerui::office::internal
