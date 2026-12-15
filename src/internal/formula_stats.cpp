#include "internal/formula_engine.h"

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <limits>
#include <numeric>
#include <string>
#include <string_view>
#include <vector>

namespace huxerui::office::internal {

namespace {

constexpr double kPi = 3.1415926535897932384626433832795;
constexpr double kSqrt2 = 1.4142135623730950488016887242097;
constexpr double kInvSqrt2Pi = 0.3989422804014326779399460599344;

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

bool MatrixToDoubleGrid(const std::vector<std::vector<FormulaVal>>& m,
                        std::vector<std::vector<double>>& out, FormulaVal& err_out) {
  if (m.empty() || m.front().empty()) {
    err_out = FormulaVal::FromErr("#VALUE!");
    return false;
  }
  const std::size_t rows = m.size(), cols = m.front().size();
  out.assign(rows, std::vector<double>(cols, 0.0));
  for (std::size_t r = 0; r < rows; ++r) {
    if (m[r].size() != cols) {
      err_out = FormulaVal::FromErr("#VALUE!");
      return false;
    }
    for (std::size_t c = 0; c < cols; ++c) {
      if (m[r][c].IsError()) {
        err_out = m[r][c];
        return false;
      }
      if (m[r][c].kind != FormulaVal::Kind::Number || !std::isfinite(m[r][c].num)) {
        err_out = FormulaVal::FromErr("#VALUE!");
        return false;
      }
      out[r][c] = m[r][c].num;
    }
  }
  return true;
}

double NormSCdf(double z) {
  return 0.5 * std::erfc(-z / kSqrt2);
}

double NormSPdf(double z) {
  return kInvSqrt2Pi * std::exp(-0.5 * z * z);
}

// Peter John Acklam rational approximation + Halley refinement for full IEEE-754 double precision
double NormSInv(double p) {
  static constexpr double a[6] = {
      -3.969683028665376e+01, 2.209460984245205e+02, -2.759285104469687e+02,
      1.383577518672690e+02, -3.066479806614716e+01, 2.506628277459239e+00};
  static constexpr double b[5] = {
      -5.447609879822406e+01, 1.615858368580409e+02, -1.556989798598866e+02,
      6.680131188771972e+01, -1.328068155288572e+01};
  static constexpr double c[6] = {
      -7.784894002430293e-03, -3.223964580411365e-01, -2.400758277161838e+00,
      -2.549732539343734e+00, 4.374664141464968e+00, 2.938163982698783e+00};
  static constexpr double d[4] = {
      7.784695709041462e-03, 3.224671290700398e-01, 2.445134137142996e+00, 3.754408661907416e+00};

  constexpr double p_low = 0.02425;
  constexpr double p_high = 1.0 - p_low;
  double x = 0.0;
  if (p < p_low) {
    const double q = std::sqrt(-2.0 * std::log(p));
    x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) /
        ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1.0);
  } else if (p <= p_high) {
    const double q = p - 0.5;
    const double r = q * q;
    x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q /
        (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1.0);
  } else {
    const double q = std::sqrt(-2.0 * std::log(1.0 - p));
    x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) /
        ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1.0);
  }
  // 2 Halley steps for machine precision
  for (int i = 0; i < 2; ++i) {
    const double e = NormSCdf(x) - p;
    const double pdf = NormSPdf(x);
    if (pdf > 1e-300) {
      const double u = e / pdf;
      x -= u / (1.0 + 0.5 * x * u);
    }
  }
  return x;
}

// Regularized incomplete beta I_x(a, b) via Lentz continued fraction
double BetaCf(double a, double b, double x) {
  constexpr double kEps = 3e-15;
  constexpr double kFpMin = 1e-300;
  const double qab = a + b;
  const double qap = a + 1.0;
  const double qam = a - 1.0;
  double c = 1.0;
  double d = 1.0 - qab * x / qap;
  if (std::fabs(d) < kFpMin) d = kFpMin;
  d = 1.0 / d;
  double h = d;
  for (int m = 1; m <= 200; ++m) {
    const double m2 = static_cast<double>(2 * m);
    double aa = static_cast<double>(m) * (b - static_cast<double>(m)) * x / ((qam + m2) * (a + m2));
    d = 1.0 + aa * d;
    if (std::fabs(d) < kFpMin) d = kFpMin;
    c = 1.0 + aa / c;
    if (std::fabs(c) < kFpMin) c = kFpMin;
    d = 1.0 / d;
    h *= d * c;
    aa = -(a + static_cast<double>(m)) * (qab + static_cast<double>(m)) * x / ((a + m2) * (qap + m2));
    d = 1.0 + aa * d;
    if (std::fabs(d) < kFpMin) d = kFpMin;
    c = 1.0 + aa / c;
    if (std::fabs(c) < kFpMin) c = kFpMin;
    d = 1.0 / d;
    const double del = d * c;
    h *= del;
    if (std::fabs(del - 1.0) < kEps) break;
  }
  return h;
}

double RegIncBeta(double a, double b, double x) {
  if (x <= 0.0) return 0.0;
  if (x >= 1.0) return 1.0;
  const double bt = std::exp(std::lgamma(a + b) - std::lgamma(a) - std::lgamma(b) +
                             a * std::log(x) + b * std::log(1.0 - x));
  if (x < (a + 1.0) / (a + b + 2.0)) return bt * BetaCf(a, b, x) / a;
  return 1.0 - bt * BetaCf(b, a, 1.0 - x) / b;
}

double StudentTCdf(double x, double df) {
  if (x == 0.0) return 0.5;
  const double ib = RegIncBeta(0.5 * df, 0.5, df / (df + x * x));
  return (x > 0.0) ? (1.0 - 0.5 * ib) : (0.5 * ib);
}

double StudentTPdf(double x, double df) {
  const double log_p = std::lgamma(0.5 * (df + 1.0)) - std::lgamma(0.5 * df) -
                       0.5 * std::log(df * kPi) - 0.5 * (df + 1.0) * std::log(1.0 + (x * x) / df);
  return std::exp(log_p);
}

double StudentTInv(double p, double df) {
  if (std::fabs(p - 0.5) < 1e-15) return 0.0;
  const bool neg = (p < 0.5);
  const double target = neg ? (1.0 - p) : p;
  double lo = 0.0;
  double hi = std::max(1.0, std::fabs(NormSInv(target)));
  while (StudentTCdf(hi, df) < target && hi < 1e12) hi *= 2.0;
  for (int i = 0; i < 100; ++i) {
    const double mid = 0.5 * (lo + hi);
    const double c = StudentTCdf(mid, df);
    if (std::fabs(c - target) < 1e-13 || (hi - lo) < 1e-12 * std::max(1.0, mid)) {
      return neg ? -mid : mid;
    }
    if (c < target) lo = mid;
    else hi = mid;
  }
  const double mid = 0.5 * (lo + hi);
  return neg ? -mid : mid;
}

// Regularized lower incomplete gamma P(a, x)
double RegGammaP(double a, double x) {
  if (x <= 0.0) return 0.0;
  constexpr double kEps = 3e-15;
  constexpr double kFpMin = 1e-300;
  const double lga = std::lgamma(a);
  if (x < a + 1.0) {
    double ap = a;
    double sum = 1.0 / a;
    double del = sum;
    for (int n = 1; n <= 300; ++n) {
      ap += 1.0;
      del *= x / ap;
      sum += del;
      if (std::fabs(del) < std::fabs(sum) * kEps) break;
    }
    return sum * std::exp(-x + a * std::log(x) - lga);
  }
  double b = x + 1.0 - a;
  double c = 1.0 / kFpMin;
  double d = 1.0 / b;
  double h = d;
  for (int i = 1; i <= 300; ++i) {
    const double an = -static_cast<double>(i) * (static_cast<double>(i) - a);
    b += 2.0;
    d = an * d + b;
    if (std::fabs(d) < kFpMin) d = kFpMin;
    c = b + an / c;
    if (std::fabs(c) < kFpMin) c = kFpMin;
    d = 1.0 / d;
    const double del = d * c;
    h *= del;
    if (std::fabs(del - 1.0) < kEps) break;
  }
  const double q = std::exp(-x + a * std::log(x) - lga) * h;
  return std::clamp(1.0 - q, 0.0, 1.0);
}

// Solve linear system A * x = b via Gaussian elimination with partial pivoting
bool SolveLinearSystem(std::vector<std::vector<double>> a, std::vector<double> b, std::vector<double>& x) {
  const std::size_t n = b.size();
  if (n == 0 || a.size() != n) return false;
  for (std::size_t col = 0; col < n; ++col) {
    std::size_t piv = col;
    double max_v = std::fabs(a[col][col]);
    for (std::size_t r = col + 1; r < n; ++r) {
      if (std::fabs(a[r][col]) > max_v) {
        max_v = std::fabs(a[r][col]);
        piv = r;
      }
    }
    if (max_v < 1e-14) return false;
    if (piv != col) {
      std::swap(a[col], a[piv]);
      std::swap(b[col], b[piv]);
    }
    const double diag = a[col][col];
    for (std::size_t r = col + 1; r < n; ++r) {
      const double f = a[r][col] / diag;
      for (std::size_t c = col; c < n; ++c) a[r][c] -= f * a[col][c];
      b[r] -= f * b[col];
    }
  }
  x.assign(n, 0.0);
  for (std::size_t i = n; i-- > 0;) {
    double s = b[i];
    for (std::size_t c = i + 1; c < n; ++c) s -= a[i][c] * x[c];
    x[i] = s / a[i][i];
    if (!std::isfinite(x[i])) return false;
  }
  return true;
}

} // namespace

std::optional<FormulaVal> TryEvalStatsMatrixFunction(std::string_view fn,
                                                     const std::vector<std::string_view>& raw_args,
                                                     const FormulaEvalContext& ctx) {
  // Dot-notation & legacy variance / standard deviation
  if (fn == "stdev.s" || fn == "stdev.p" || fn == "var.s" || fn == "var.p" || fn == "varp") {
    FormulaVal err;
    std::vector<double> nums;
    if (!CollectAllNumbers(raw_args, 0, ctx, nums, err)) return err;
    const bool sample = (fn == "stdev.s" || fn == "var.s");
    if (sample ? (nums.size() < 2) : nums.empty()) return FormulaVal::FromErr("#DIV/0!");
    double mean = 0.0;
    for (double v : nums) mean += v;
    mean /= static_cast<double>(nums.size());
    double ss = 0.0;
    for (double v : nums) ss += (v - mean) * (v - mean);
    const double var = ss / static_cast<double>(sample ? (nums.size() - 1) : nums.size());
    return FormulaVal::FromNum((fn == "stdev.s" || fn == "stdev.p") ? std::sqrt(var) : var);
  }

  // PERCENTILE.INC / PERCENTILE.EXC / QUARTILE / QUARTILE.INC / QUARTILE.EXC
  if (fn == "percentile.inc" || fn == "percentile.exc" ||
      fn == "quartile" || fn == "quartile.inc" || fn == "quartile.exc") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<double> vals;
    if (!CollectAllNumbers({raw_args[0]}, 0, ctx, vals, err)) return err;
    if (vals.empty()) return FormulaVal::FromErr("#NUM!");
    double k = 0.0;
    if (!EvalNumArg(raw_args, 1, ctx, k, err)) return err;
    std::sort(vals.begin(), vals.end());
    const std::size_t n = vals.size();
    const bool exc = (fn == "percentile.exc" || fn == "quartile.exc");
    double p = k;
    if (fn == "quartile" || fn == "quartile.inc") {
      const int q = static_cast<int>(std::trunc(k));
      if (q < 0 || q > 4) return FormulaVal::FromErr("#NUM!");
      p = static_cast<double>(q) * 0.25;
    } else if (fn == "quartile.exc") {
      const int q = static_cast<int>(std::trunc(k));
      if (q < 1 || q > 3) return FormulaVal::FromErr("#NUM!");
      p = static_cast<double>(q) * 0.25;
    }
    if (!exc) {
      if (p < 0.0 || p > 1.0) return FormulaVal::FromErr("#NUM!");
      const double pos = p * static_cast<double>(n - 1);
      const std::size_t lo = static_cast<std::size_t>(std::floor(pos));
      const std::size_t hi = std::min(n - 1, lo + 1);
      const double frac = pos - static_cast<double>(lo);
      return FormulaVal::FromNum(vals[lo] * (1.0 - frac) + vals[hi] * frac);
    }
    const double pos = p * static_cast<double>(n + 1);
    if (pos < 1.0 || pos > static_cast<double>(n)) return FormulaVal::FromErr("#NUM!");
    const std::size_t lo = static_cast<std::size_t>(std::floor(pos)) - 1;
    const std::size_t hi = std::min(n - 1, lo + 1);
    const double frac = pos - std::floor(pos);
    return FormulaVal::FromNum(vals[lo] * (1.0 - frac) + vals[hi] * frac);
  }

  // PERCENTRANK / PERCENTRANK.INC / PERCENTRANK.EXC(array, x, [significance=3])
  if (fn == "percentrank" || fn == "percentrank.inc" || fn == "percentrank.exc") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<double> vals;
    if (!CollectAllNumbers({raw_args[0]}, 0, ctx, vals, err)) return err;
    if (vals.empty()) return FormulaVal::FromErr("#NUM!");
    double x = 0.0, sig_d = 3.0;
    if (!EvalNumArg(raw_args, 1, ctx, x, err) || !EvalNumArg(raw_args, 2, ctx, sig_d, err, 3.0)) return err;
    const int sig = static_cast<int>(std::trunc(sig_d));
    if (sig < 1) return FormulaVal::FromErr("#NUM!");
    std::sort(vals.begin(), vals.end());
    if (x < vals.front() || x > vals.back()) return FormulaVal::FromErr("#N/A");
    const std::size_t n = vals.size();
    const bool exc = (fn == "percentrank.exc");
    double raw_rank = 0.0;
    auto it = std::lower_bound(vals.begin(), vals.end(), x);
    const std::size_t idx = static_cast<std::size_t>(it - vals.begin());
    if (idx < n && std::fabs(vals[idx] - x) < 1e-12) {
      raw_rank = exc ? (static_cast<double>(idx + 1) / static_cast<double>(n + 1))
                     : ((n == 1) ? 1.0 : (static_cast<double>(idx) / static_cast<double>(n - 1)));
    } else {
      const std::size_t lo = idx - 1;
      const std::size_t hi = idx;
      const double frac = (x - vals[lo]) / (vals[hi] - vals[lo]);
      const double pos = static_cast<double>(lo) + frac;
      raw_rank = exc ? ((pos + 1.0) / static_cast<double>(n + 1))
                     : (pos / static_cast<double>(n - 1));
    }
    const double mult = std::pow(10.0, sig);
    return FormulaVal::FromNum(std::trunc(raw_rank * mult + 1e-12) / mult);
  }

  // RANK.EQ / RANK.AVG(number, ref, [order=0])
  if (fn == "rank.eq" || fn == "rank.avg") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double target = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, target, err)) return err;
    std::vector<double> vals;
    if (!CollectAllNumbers({raw_args[1]}, 0, ctx, vals, err)) return err;
    bool ascending = false;
    if (raw_args.size() >= 3 && !raw_args[2].empty()) ascending = ctx.eval_arg(raw_args[2]).AsBool();
    std::size_t before = 0, ties = 0;
    for (double v : vals) {
      if (std::fabs(v - target) < 1e-12) ++ties;
      else if (ascending ? (v < target) : (v > target)) ++before;
    }
    if (ties == 0) return FormulaVal::FromErr("#N/A");
    if (fn == "rank.eq") return FormulaVal::FromNum(static_cast<double>(before + 1));
    return FormulaVal::FromNum(static_cast<double>(before) + 0.5 * static_cast<double>(ties + 1));
  }

  // MODE / MODE.SNGL
  if (fn == "mode" || fn == "mode.sngl") {
    FormulaVal err;
    std::vector<double> vals;
    if (!CollectAllNumbers(raw_args, 0, ctx, vals, err)) return err;
    if (vals.size() < 2) return FormulaVal::FromErr("#N/A");
    std::size_t best_cnt = 1;
    double best_val = vals[0];
    for (std::size_t i = 0; i < vals.size(); ++i) {
      std::size_t cnt = 0;
      for (std::size_t j = i; j < vals.size(); ++j) {
        if (std::fabs(vals[j] - vals[i]) < 1e-12) ++cnt;
      }
      if (cnt > best_cnt) {
        best_cnt = cnt;
        best_val = vals[i];
      }
    }
    return (best_cnt >= 2) ? FormulaVal::FromNum(best_val) : FormulaVal::FromErr("#N/A");
  }

  // GEOMEAN / HARMEAN / DEVSQ / AVEDEV / SKEW / KURT
  if (fn == "geomean" || fn == "harmean" || fn == "devsq" || fn == "avedev" || fn == "skew" || fn == "kurt") {
    FormulaVal err;
    std::vector<double> vals;
    if (!CollectAllNumbers(raw_args, 0, ctx, vals, err)) return err;
    if (vals.empty()) return FormulaVal::FromErr("#NUM!");
    const std::size_t n = vals.size();
    const double nd = static_cast<double>(n);
    if (fn == "geomean") {
      double log_sum = 0.0;
      for (double v : vals) {
        if (v <= 0.0) return FormulaVal::FromErr("#NUM!");
        log_sum += std::log(v);
      }
      return FormulaVal::FromNum(std::exp(log_sum / nd));
    }
    if (fn == "harmean") {
      double inv_sum = 0.0;
      for (double v : vals) {
        if (v <= 0.0) return FormulaVal::FromErr("#NUM!");
        inv_sum += 1.0 / v;
      }
      return FormulaVal::FromNum(nd / inv_sum);
    }
    double mean = 0.0;
    for (double v : vals) mean += v;
    mean /= nd;
    if (fn == "devsq") {
      double ss = 0.0;
      for (double v : vals) ss += (v - mean) * (v - mean);
      return FormulaVal::FromNum(ss);
    }
    if (fn == "avedev") {
      double ad = 0.0;
      for (double v : vals) ad += std::fabs(v - mean);
      return FormulaVal::FromNum(ad / nd);
    }
    if (fn == "skew") {
      if (n < 3) return FormulaVal::FromErr("#DIV/0!");
      double m2 = 0.0;
      for (double v : vals) m2 += (v - mean) * (v - mean);
      const double sd = std::sqrt(m2 / (nd - 1.0));
      if (sd < 1e-15) return FormulaVal::FromErr("#DIV/0!");
      double sum3 = 0.0;
      for (double v : vals) {
        const double z = (v - mean) / sd;
        sum3 += z * z * z;
      }
      return FormulaVal::FromNum((nd / ((nd - 1.0) * (nd - 2.0))) * sum3);
    }
    if (n < 4) return FormulaVal::FromErr("#DIV/0!");
    double m2 = 0.0;
    for (double v : vals) m2 += (v - mean) * (v - mean);
    const double sd = std::sqrt(m2 / (nd - 1.0));
    if (sd < 1e-15) return FormulaVal::FromErr("#DIV/0!");
    double sum4 = 0.0;
    for (double v : vals) {
      const double z = (v - mean) / sd;
      sum4 += z * z * z * z;
    }
    const double k1 = (nd * (nd + 1.0)) / ((nd - 1.0) * (nd - 2.0) * (nd - 3.0)) * sum4;
    const double k2 = (3.0 * (nd - 1.0) * (nd - 1.0)) / ((nd - 2.0) * (nd - 3.0));
    return FormulaVal::FromNum(k1 - k2);
  }

  // TRIMMEAN(array, percent)
  if (fn == "trimmean") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<double> vals;
    if (!CollectAllNumbers({raw_args[0]}, 0, ctx, vals, err)) return err;
    double pct = 0.0;
    if (!EvalNumArg(raw_args, 1, ctx, pct, err)) return err;
    if (vals.empty() || pct < 0.0 || pct >= 1.0) return FormulaVal::FromErr("#NUM!");
    std::sort(vals.begin(), vals.end());
    const std::size_t trim = static_cast<std::size_t>(std::floor(static_cast<double>(vals.size()) * pct * 0.5));
    if (trim * 2 >= vals.size()) return FormulaVal::FromErr("#NUM!");
    double sum = 0.0;
    for (std::size_t i = trim; i < vals.size() - trim; ++i) sum += vals[i];
    return FormulaVal::FromNum(sum / static_cast<double>(vals.size() - 2 * trim));
  }

  // FREQUENCY(data_array, bins_array)
  if (fn == "frequency") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<double> data, bins;
    if (!CollectAllNumbers({raw_args[0]}, 0, ctx, data, err) ||
        !CollectAllNumbers({raw_args[1]}, 0, ctx, bins, err)) {
      return err;
    }
    std::vector<std::size_t> order(bins.size());
    std::iota(order.begin(), order.end(), 0);
    std::stable_sort(order.begin(), order.end(), [&](std::size_t a, std::size_t b) { return bins[a] < bins[b]; });
    std::vector<std::size_t> counts(bins.size() + 1, 0);
    for (double d : data) {
      bool placed = false;
      for (std::size_t k = 0; k < order.size(); ++k) {
        if (d <= bins[order[k]] + 1e-12) {
          ++counts[order[k]];
          placed = true;
          break;
        }
      }
      if (!placed) ++counts[bins.size()];
    }
    std::vector<std::vector<FormulaVal>> out;
    out.reserve(counts.size());
    for (std::size_t c : counts) out.push_back({FormulaVal::FromNum(static_cast<double>(c))});
    return FormulaVal::FromMatrix(std::move(out));
  }

  // SLOPE / INTERCEPT / RSQ / STEYX / COVARIANCE.P / COVAR / COVARIANCE.S
  if (fn == "slope" || fn == "intercept" || fn == "rsq" || fn == "steyx" ||
      fn == "covariance.p" || fn == "covar" || fn == "covariance.s") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<double> ys, xs;
    if (!CollectPairedNumbers(raw_args[0], raw_args[1], ctx, ys, xs, err)) return err;
    const std::size_t n = xs.size();
    const bool is_cov_p = (fn == "covariance.p" || fn == "covar");
    if (fn == "steyx" && n < 3) return FormulaVal::FromErr("#DIV/0!");
    if (!is_cov_p && n < 2) return FormulaVal::FromErr("#DIV/0!");
    if (is_cov_p && n == 0) return FormulaVal::FromErr("#DIV/0!");
    const double nd = static_cast<double>(n);
    double mx = 0.0, my = 0.0;
    for (std::size_t i = 0; i < n; ++i) { mx += xs[i]; my += ys[i]; }
    mx /= nd; my /= nd;
    double sxy = 0.0, sxx = 0.0, syy = 0.0;
    for (std::size_t i = 0; i < n; ++i) {
      const double dx = xs[i] - mx, dy = ys[i] - my;
      sxy += dx * dy; sxx += dx * dx; syy += dy * dy;
    }
    if (is_cov_p) return FormulaVal::FromNum(sxy / nd);
    if (fn == "covariance.s") return FormulaVal::FromNum(sxy / (nd - 1.0));
    if (sxx < 1e-15) return FormulaVal::FromErr("#DIV/0!");
    const double slope = sxy / sxx;
    if (fn == "slope") return FormulaVal::FromNum(slope);
    if (fn == "intercept") return FormulaVal::FromNum(my - slope * mx);
    if (fn == "rsq") {
      if (syy < 1e-15) return FormulaVal::FromErr("#DIV/0!");
      return FormulaVal::FromNum((sxy * sxy) / (sxx * syy));
    }
    // STEYX
    const double ss_res = std::max(0.0, syy - (sxy * sxy) / sxx);
    return FormulaVal::FromNum(std::sqrt(ss_res / (nd - 2.0)));
  }

  // LINEST / TREND / GROWTH
  if (fn == "linest" || fn == "trend" || fn == "growth") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<std::vector<double>> y_grid;
    if (!MatrixToDoubleGrid(ctx.arg_to_matrix(raw_args[0]), y_grid, err)) return err;
    const bool row_vec = (y_grid.size() == 1 && y_grid[0].size() > 1);
    std::vector<double> y;
    if (row_vec) {
      y = y_grid[0];
    } else {
      for (const auto& r : y_grid) {
        for (double v : r) y.push_back(v);
      }
    }
    const std::size_t n = y.size();
    if (n < 2) return FormulaVal::FromErr("#VALUE!");
    if (fn == "growth") {
      for (double& v : y) {
        if (v <= 0.0) return FormulaVal::FromErr("#NUM!");
        v = std::log(v);
      }
    }

    // Build X matrix (n rows x p predictors)
    std::vector<std::vector<double>> X(n);
    std::size_t p = 1;
    if (raw_args.size() >= 2 && !raw_args[1].empty()) {
      std::vector<std::vector<double>> xg;
      if (!MatrixToDoubleGrid(ctx.arg_to_matrix(raw_args[1]), xg, err)) return err;
      if (row_vec && xg.front().size() == n) {
        p = xg.size();
        for (std::size_t i = 0; i < n; ++i) {
          X[i].resize(p);
          for (std::size_t j = 0; j < p; ++j) X[i][j] = xg[j][i];
        }
      } else if (xg.size() == n) {
        p = xg.front().size();
        X = std::move(xg);
      } else {
        return FormulaVal::FromErr("#REF!");
      }
    } else {
      for (std::size_t i = 0; i < n; ++i) X[i] = {static_cast<double>(i + 1)};
    }

    bool include_const = true;
    bool include_stats = false;
    if (fn == "linest") {
      if (raw_args.size() >= 3 && !raw_args[2].empty()) include_const = ctx.eval_arg(raw_args[2]).AsBool();
      if (raw_args.size() >= 4 && !raw_args[3].empty()) include_stats = ctx.eval_arg(raw_args[3]).AsBool();
    } else {
      if (raw_args.size() >= 4 && !raw_args[3].empty()) include_const = ctx.eval_arg(raw_args[3]).AsBool();
    }

    const std::size_t k = p + (include_const ? 1 : 0);
    if (k > 32 || n < k) return FormulaVal::FromErr("#VALUE!");
    // Normal equations: (A^T A) beta = A^T y, where A columns are [X_0..X_{p-1}, (1)]
    std::vector<std::vector<double>> ata(k, std::vector<double>(k, 0.0));
    std::vector<double> aty(k, 0.0);
    for (std::size_t i = 0; i < n; ++i) {
      std::vector<double> row_a(k);
      for (std::size_t j = 0; j < p; ++j) row_a[j] = X[i][j];
      if (include_const) row_a[p] = 1.0;
      for (std::size_t r = 0; r < k; ++r) {
        aty[r] += row_a[r] * y[i];
        for (std::size_t c = 0; c < k; ++c) ata[r][c] += row_a[r] * row_a[c];
      }
    }
    std::vector<double> beta;
    if (!SolveLinearSystem(ata, aty, beta)) return FormulaVal::FromErr("#NUM!");

    if (fn == "trend" || fn == "growth") {
      std::vector<std::vector<double>> new_X = X;
      bool new_row_vec = row_vec;
      if (raw_args.size() >= 3 && !raw_args[2].empty()) {
        std::vector<std::vector<double>> nxg;
        if (!MatrixToDoubleGrid(ctx.arg_to_matrix(raw_args[2]), nxg, err)) return err;
        if (p == 1 && nxg.size() == 1 && nxg[0].size() > 1) {
          new_row_vec = true;
          new_X.assign(nxg[0].size(), std::vector<double>(1));
          for (std::size_t i = 0; i < nxg[0].size(); ++i) new_X[i][0] = nxg[0][i];
        } else if (nxg.front().size() == p) {
          new_row_vec = false;
          new_X = std::move(nxg);
        } else if (nxg.size() == p) {
          new_row_vec = true;
          const std::size_t m = nxg.front().size();
          new_X.assign(m, std::vector<double>(p));
          for (std::size_t i = 0; i < m; ++i) {
            for (std::size_t j = 0; j < p; ++j) new_X[i][j] = nxg[j][i];
          }
        } else {
          return FormulaVal::FromErr("#REF!");
        }
      }
      std::vector<FormulaVal> preds;
      preds.reserve(new_X.size());
      for (const auto& xr : new_X) {
        double yhat = include_const ? beta[p] : 0.0;
        for (std::size_t j = 0; j < p; ++j) yhat += beta[j] * xr[j];
        preds.push_back(FormulaVal::FromNum(fn == "growth" ? std::exp(yhat) : yhat));
      }
      if (new_row_vec) return FormulaVal::FromMatrix({std::move(preds)});
      std::vector<std::vector<FormulaVal>> col_mat;
      col_mat.reserve(preds.size());
      for (auto& pv : preds) col_mat.push_back({std::move(pv)});
      return FormulaVal::FromMatrix(std::move(col_mat));
    }

    // LINEST output: Excel reverses slope order: [m_p, ..., m_1, b]
    const std::size_t out_cols = p + 1;
    std::vector<FormulaVal> row0(out_cols);
    for (std::size_t j = 0; j < p; ++j) row0[j] = FormulaVal::FromNum(beta[p - 1 - j]);
    row0[p] = FormulaVal::FromNum(include_const ? beta[p] : 0.0);
    if (!include_stats) return FormulaVal::FromMatrix({std::move(row0)});

    double y_mean = 0.0;
    for (double v : y) y_mean += v;
    y_mean /= static_cast<double>(n);
    double ss_res = 0.0, ss_tot = 0.0;
    for (std::size_t i = 0; i < n; ++i) {
      double yhat = include_const ? beta[p] : 0.0;
      for (std::size_t j = 0; j < p; ++j) yhat += beta[j] * X[i][j];
      ss_res += (y[i] - yhat) * (y[i] - yhat);
      ss_tot += include_const ? (y[i] - y_mean) * (y[i] - y_mean) : y[i] * y[i];
    }
    const double ss_reg = std::max(0.0, ss_tot - ss_res);
    const double df = static_cast<double>(n - k);
    const double r2 = (ss_tot > 1e-18) ? (ss_reg / ss_tot) : 1.0;
    const double se_y = (df > 0.0) ? std::sqrt(ss_res / df) : 0.0;
    const double f_stat = (df > 0.0 && ss_res > 1e-18) ? ((ss_reg / static_cast<double>(p)) / (ss_res / df)) : 0.0;

    // Standard errors of coefficients from diagonal of (A^T A)^{-1} * (ss_res / df)
    std::vector<FormulaVal> row1(out_cols, FormulaVal::FromErr("#N/A"));
    if (df > 0.0) {
      const double s2 = ss_res / df;
      for (std::size_t j = 0; j < k; ++j) {
        std::vector<double> ej(k, 0.0);
        ej[j] = 1.0;
        std::vector<double> col_inv;
        if (SolveLinearSystem(ata, ej, col_inv) && col_inv[j] >= 0.0) {
          const double se = std::sqrt(s2 * col_inv[j]);
          if (j < p) row1[p - 1 - j] = FormulaVal::FromNum(se);
          else row1[p] = FormulaVal::FromNum(se);
        }
      }
    }
    std::vector<FormulaVal> row2(out_cols, FormulaVal::FromErr("#N/A"));
    std::vector<FormulaVal> row3(out_cols, FormulaVal::FromErr("#N/A"));
    std::vector<FormulaVal> row4(out_cols, FormulaVal::FromErr("#N/A"));
    row2[0] = FormulaVal::FromNum(r2);
    row2[1] = FormulaVal::FromNum(se_y);
    row3[0] = FormulaVal::FromNum(f_stat);
    row3[1] = FormulaVal::FromNum(df);
    row4[0] = FormulaVal::FromNum(ss_reg);
    row4[1] = FormulaVal::FromNum(ss_res);
    return FormulaVal::FromMatrix({std::move(row0), std::move(row1), std::move(row2), std::move(row3), std::move(row4)});
  }

  // Normal distributions: NORM.S.DIST / NORMSDIST / NORM.DIST / NORMDIST / NORM.S.INV / NORMSINV / NORM.INV / NORMINV / CONFIDENCE.NORM / CONFIDENCE
  if (fn == "norm.s.dist" || fn == "normsdist") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double z = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, z, err)) return err;
    bool cumulative = true;
    if (fn == "norm.s.dist") {
      if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
      cumulative = ctx.eval_arg(raw_args[1]).AsBool();
    }
    return FormulaVal::FromNum(cumulative ? NormSCdf(z) : NormSPdf(z));
  }
  if (fn == "norm.dist" || fn == "normdist") {
    if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double x = 0.0, mean = 0.0, sd = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, x, err) || !EvalNumArg(raw_args, 1, ctx, mean, err) ||
        !EvalNumArg(raw_args, 2, ctx, sd, err)) {
      return err;
    }
    if (sd <= 0.0) return FormulaVal::FromErr("#NUM!");
    const bool cumulative = ctx.eval_arg(raw_args[3]).AsBool();
    const double z = (x - mean) / sd;
    return FormulaVal::FromNum(cumulative ? NormSCdf(z) : (NormSPdf(z) / sd));
  }
  if (fn == "norm.s.inv" || fn == "normsinv") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double p = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, p, err)) return err;
    if (p <= 0.0 || p >= 1.0) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromNum(NormSInv(p));
  }
  if (fn == "norm.inv" || fn == "norminv") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double p = 0.0, mean = 0.0, sd = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, p, err) || !EvalNumArg(raw_args, 1, ctx, mean, err) ||
        !EvalNumArg(raw_args, 2, ctx, sd, err)) {
      return err;
    }
    if (p <= 0.0 || p >= 1.0 || sd <= 0.0) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromNum(mean + sd * NormSInv(p));
  }
  if (fn == "confidence.norm" || fn == "confidence") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double alpha = 0.0, sd = 0.0, sz = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, alpha, err) || !EvalNumArg(raw_args, 1, ctx, sd, err) ||
        !EvalNumArg(raw_args, 2, ctx, sz, err)) {
      return err;
    }
    const double size = std::trunc(sz);
    if (alpha <= 0.0 || alpha >= 1.0 || sd <= 0.0 || size < 1.0) return FormulaVal::FromErr("#NUM!");
    return FormulaVal::FromNum(NormSInv(1.0 - 0.5 * alpha) * sd / std::sqrt(size));
  }

  // Student-t distributions: T.DIST / T.DIST.2T / T.DIST.RT / TDIST / T.INV / T.INV.2T / TINV
  if (fn == "t.dist") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double x = 0.0, df_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, x, err) || !EvalNumArg(raw_args, 1, ctx, df_d, err)) return err;
    const double df = std::trunc(df_d);
    if (df < 1.0) return FormulaVal::FromErr("#NUM!");
    const bool cumulative = ctx.eval_arg(raw_args[2]).AsBool();
    return FormulaVal::FromNum(cumulative ? StudentTCdf(x, df) : StudentTPdf(x, df));
  }
  if (fn == "t.dist.2t" || fn == "t.dist.rt" || fn == "tdist") {
    if (raw_args.size() < (fn == "tdist" ? 3U : 2U)) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double x = 0.0, df_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, x, err) || !EvalNumArg(raw_args, 1, ctx, df_d, err)) return err;
    const double df = std::trunc(df_d);
    if (df < 1.0) return FormulaVal::FromErr("#NUM!");
    if (fn == "t.dist.rt") return FormulaVal::FromNum(1.0 - StudentTCdf(x, df));
    if (x < 0.0) return FormulaVal::FromErr("#NUM!");
    int tails = 2;
    if (fn == "tdist") {
      double t_d = 0.0;
      if (!EvalNumArg(raw_args, 2, ctx, t_d, err)) return err;
      tails = static_cast<int>(std::trunc(t_d));
      if (tails != 1 && tails != 2) return FormulaVal::FromErr("#NUM!");
    }
    const double ib = RegIncBeta(0.5 * df, 0.5, df / (df + x * x));
    return FormulaVal::FromNum(tails == 2 ? ib : 0.5 * ib);
  }
  if (fn == "t.inv" || fn == "t.inv.2t" || fn == "tinv") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double p = 0.0, df_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, p, err) || !EvalNumArg(raw_args, 1, ctx, df_d, err)) return err;
    const double df = std::trunc(df_d);
    if (p <= 0.0 || p >= 1.0 || df < 1.0) return FormulaVal::FromErr("#NUM!");
    if (fn == "t.inv") return FormulaVal::FromNum(StudentTInv(p, df));
    return FormulaVal::FromNum(StudentTInv(1.0 - 0.5 * p, df));
  }

  // Chi-squared: CHISQ.DIST / CHISQ.DIST.RT / CHIDIST
  if (fn == "chisq.dist" || fn == "chisq.dist.rt" || fn == "chidist") {
    if (raw_args.size() < (fn == "chisq.dist" ? 3U : 2U)) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double x = 0.0, df_d = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, x, err) || !EvalNumArg(raw_args, 1, ctx, df_d, err)) return err;
    const double df = std::trunc(df_d);
    if (x < 0.0 || df < 1.0) return FormulaVal::FromErr("#NUM!");
    if (fn == "chisq.dist.rt" || fn == "chidist") {
      return FormulaVal::FromNum(1.0 - RegGammaP(0.5 * df, 0.5 * x));
    }
    const bool cumulative = ctx.eval_arg(raw_args[2]).AsBool();
    if (cumulative) return FormulaVal::FromNum(RegGammaP(0.5 * df, 0.5 * x));
    if (x == 0.0) return (df == 2.0) ? FormulaVal::FromNum(0.5) : FormulaVal::FromNum(0.0);
    const double log_pdf = (0.5 * df - 1.0) * std::log(x) - 0.5 * x - 0.5 * df * std::log(2.0) - std::lgamma(0.5 * df);
    return FormulaVal::FromNum(std::exp(log_pdf));
  }

  // BINOM.DIST / BINOMDIST(number_s, trials, probability_s, cumulative)
  if (fn == "binom.dist" || fn == "binomdist") {
    if (raw_args.size() < 4) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double s_d = 0.0, n_d = 0.0, p = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, s_d, err) || !EvalNumArg(raw_args, 1, ctx, n_d, err) ||
        !EvalNumArg(raw_args, 2, ctx, p, err)) {
      return err;
    }
    const int k = static_cast<int>(std::trunc(s_d));
    const int n = static_cast<int>(std::trunc(n_d));
    if (k < 0 || n < 0 || k > n || p < 0.0 || p > 1.0 || n > 100000) return FormulaVal::FromErr("#NUM!");
    const bool cumulative = ctx.eval_arg(raw_args[3]).AsBool();
    auto pmf = [&](int i) -> double {
      if (p == 0.0) return (i == 0) ? 1.0 : 0.0;
      if (p == 1.0) return (i == n) ? 1.0 : 0.0;
      const double log_c = std::lgamma(n + 1.0) - std::lgamma(i + 1.0) - std::lgamma(n - i + 1.0);
      return std::exp(log_c + i * std::log(p) + (n - i) * std::log(1.0 - p));
    };
    if (!cumulative) return FormulaVal::FromNum(pmf(k));
    double acc = 0.0;
    for (int i = 0; i <= k; ++i) acc += pmf(i);
    return FormulaVal::FromNum(std::min(1.0, acc));
  }

  // POISSON.DIST / POISSON(x, mean, cumulative)
  if (fn == "poisson.dist" || fn == "poisson") {
    if (raw_args.size() < 3) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    double x_d = 0.0, mean = 0.0;
    if (!EvalNumArg(raw_args, 0, ctx, x_d, err) || !EvalNumArg(raw_args, 1, ctx, mean, err)) return err;
    const int k = static_cast<int>(std::trunc(x_d));
    if (k < 0 || mean < 0.0 || k > 100000) return FormulaVal::FromErr("#NUM!");
    const bool cumulative = ctx.eval_arg(raw_args[2]).AsBool();
    auto pmf = [&](int i) -> double {
      if (mean == 0.0) return (i == 0) ? 1.0 : 0.0;
      return std::exp(i * std::log(mean) - mean - std::lgamma(i + 1.0));
    };
    if (!cumulative) return FormulaVal::FromNum(pmf(k));
    double acc = 0.0;
    for (int i = 0; i <= k; ++i) acc += pmf(i);
    return FormulaVal::FromNum(std::min(1.0, acc));
  }

  // Matrix operations: MMULT / MDETERM / MINVERSE
  if (fn == "mmult") {
    if (raw_args.size() < 2) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<std::vector<double>> a, b;
    if (!MatrixToDoubleGrid(ctx.arg_to_matrix(raw_args[0]), a, err) ||
        !MatrixToDoubleGrid(ctx.arg_to_matrix(raw_args[1]), b, err)) {
      return err;
    }
    const std::size_t m = a.size(), k = a.front().size(), n = b.front().size();
    if (b.size() != k || m > 128 || n > 128 || k > 256) return FormulaVal::FromErr("#VALUE!");
    std::vector<std::vector<FormulaVal>> out(m, std::vector<FormulaVal>(n));
    for (std::size_t r = 0; r < m; ++r) {
      for (std::size_t c = 0; c < n; ++c) {
        double s = 0.0;
        for (std::size_t j = 0; j < k; ++j) s += a[r][j] * b[j][c];
        out[r][c] = FormulaVal::FromNum(s);
      }
    }
    return FormulaVal::FromMatrix(std::move(out));
  }
  if (fn == "mdeterm") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<std::vector<double>> a;
    if (!MatrixToDoubleGrid(ctx.arg_to_matrix(raw_args[0]), a, err)) return err;
    const std::size_t n = a.size();
    if (n == 0 || a.front().size() != n || n > 128) return FormulaVal::FromErr("#VALUE!");
    double det = 1.0;
    for (std::size_t col = 0; col < n; ++col) {
      std::size_t piv = col;
      double max_v = std::fabs(a[col][col]);
      for (std::size_t r = col + 1; r < n; ++r) {
        if (std::fabs(a[r][col]) > max_v) {
          max_v = std::fabs(a[r][col]);
          piv = r;
        }
      }
      if (max_v < 1e-15) return FormulaVal::FromNum(0.0);
      if (piv != col) {
        std::swap(a[col], a[piv]);
        det = -det;
      }
      det *= a[col][col];
      for (std::size_t r = col + 1; r < n; ++r) {
        const double f = a[r][col] / a[col][col];
        for (std::size_t c = col + 1; c < n; ++c) a[r][c] -= f * a[col][c];
      }
    }
    return std::isfinite(det) ? FormulaVal::FromNum(det) : FormulaVal::FromErr("#NUM!");
  }
  if (fn == "minverse") {
    if (raw_args.empty()) return FormulaVal::FromErr("#VALUE!");
    FormulaVal err;
    std::vector<std::vector<double>> a;
    if (!MatrixToDoubleGrid(ctx.arg_to_matrix(raw_args[0]), a, err)) return err;
    const std::size_t n = a.size();
    if (n == 0 || a.front().size() != n || n > 64) return FormulaVal::FromErr("#VALUE!");
    std::vector<std::vector<double>> aug(n, std::vector<double>(2 * n, 0.0));
    for (std::size_t r = 0; r < n; ++r) {
      for (std::size_t c = 0; c < n; ++c) aug[r][c] = a[r][c];
      aug[r][n + r] = 1.0;
    }
    for (std::size_t col = 0; col < n; ++col) {
      std::size_t piv = col;
      double max_v = std::fabs(aug[col][col]);
      for (std::size_t r = col + 1; r < n; ++r) {
        if (std::fabs(aug[r][col]) > max_v) {
          max_v = std::fabs(aug[r][col]);
          piv = r;
        }
      }
      if (max_v < 1e-14) return FormulaVal::FromErr("#NUM!");
      if (piv != col) std::swap(aug[col], aug[piv]);
      const double diag = aug[col][col];
      for (std::size_t c = 0; c < 2 * n; ++c) aug[col][c] /= diag;
      for (std::size_t r = 0; r < n; ++r) {
        if (r == col) continue;
        const double f = aug[r][col];
        for (std::size_t c = 0; c < 2 * n; ++c) aug[r][c] -= f * aug[col][c];
      }
    }
    std::vector<std::vector<FormulaVal>> out(n, std::vector<FormulaVal>(n));
    for (std::size_t r = 0; r < n; ++r) {
      for (std::size_t c = 0; c < n; ++c) out[r][c] = FormulaVal::FromNum(aug[r][n + c]);
    }
    return FormulaVal::FromMatrix(std::move(out));
  }

  return std::nullopt;
}

} // namespace huxerui::office::internal
