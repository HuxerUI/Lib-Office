#include <huxerui/office/export.h>

#include "internal/microtex_backend.h"
#include "internal/opc.h"
#include "internal/pdf_assets.h"

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <filesystem>
#include <fstream>
#include <iomanip>
#include <sstream>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace huxerui::office {

namespace {

constexpr double kPi = 3.14159265358979323846;

struct PdfRgb {
  double r = 0.0;
  double g = 0.0;
  double b = 0.0;
};

PdfRgb ParseRgbHex(std::string_view hex, PdfRgb fallback = {0.12, 0.14, 0.16}) {
  if (!hex.empty() && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() == 8) hex.remove_prefix(2); // AARRGGBB -> RRGGBB
  if (hex.size() != 6) return fallback;
  auto hex_nibble = [](char c) -> int {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return 10 + (c - 'a');
    if (c >= 'A' && c <= 'F') return 10 + (c - 'A');
    return -1;
  };
  int v[6];
  for (int i = 0; i < 6; ++i) {
    v[i] = hex_nibble(hex[static_cast<std::size_t>(i)]);
    if (v[i] < 0) return fallback;
  }
  return PdfRgb{
      static_cast<double>(v[0] * 16 + v[1]) / 255.0,
      static_cast<double>(v[2] * 16 + v[3]) / 255.0,
      static_cast<double>(v[4] * 16 + v[5]) / 255.0,
  };
}

std::string FmtNum(double v) {
  if (!std::isfinite(v) || std::fabs(v) < 1e-6) return "0";
  char buf[48];
  std::snprintf(buf, sizeof(buf), "%.2f", v);
  std::string s(buf);
  while (!s.empty() && s.back() == '0') s.pop_back();
  if (!s.empty() && s.back() == '.') s.pop_back();
  if (s.empty() || s == "-0") return "0";
  return s;
}

std::uint32_t NextUtf8Codepoint(std::string_view s, std::size_t& pos) {
  const unsigned char b0 = static_cast<unsigned char>(s[pos++]);
  if (b0 < 0x80) return b0;
  if ((b0 & 0xE0) == 0xC0 && pos < s.size()) {
    const unsigned char b1 = static_cast<unsigned char>(s[pos++]);
    return ((static_cast<std::uint32_t>(b0 & 0x1F) << 6) | static_cast<std::uint32_t>(b1 & 0x3F));
  }
  if ((b0 & 0xF0) == 0xE0 && pos + 1 < s.size()) {
    const unsigned char b1 = static_cast<unsigned char>(s[pos++]);
    const unsigned char b2 = static_cast<unsigned char>(s[pos++]);
    return ((static_cast<std::uint32_t>(b0 & 0x0F) << 12) |
            (static_cast<std::uint32_t>(b1 & 0x3F) << 6) |
            static_cast<std::uint32_t>(b2 & 0x3F));
  }
  if ((b0 & 0xF8) == 0xF0 && pos + 2 < s.size()) {
    const unsigned char b1 = static_cast<unsigned char>(s[pos++]);
    const unsigned char b2 = static_cast<unsigned char>(s[pos++]);
    const unsigned char b3 = static_cast<unsigned char>(s[pos++]);
    return ((static_cast<std::uint32_t>(b0 & 0x07) << 18) |
            (static_cast<std::uint32_t>(b1 & 0x3F) << 12) |
            (static_cast<std::uint32_t>(b2 & 0x3F) << 6) |
            static_cast<std::uint32_t>(b3 & 0x3F));
  }
  return '?';
}

bool HasNonAscii(std::string_view s) {
  for (unsigned char c : s) {
    if (c >= 0x80) return true;
  }
  return false;
}

std::string PdfUtf16BeHex(std::string_view utf8) {
  static constexpr char kHex[] = "0123456789ABCDEF";
  std::string out = "<FEFF";
  auto emit_u16 = [&](std::uint16_t u) {
    out.push_back(kHex[(u >> 12) & 0xF]);
    out.push_back(kHex[(u >> 8) & 0xF]);
    out.push_back(kHex[(u >> 4) & 0xF]);
    out.push_back(kHex[u & 0xF]);
  };
  std::size_t pos = 0;
  while (pos < utf8.size()) {
    const std::uint32_t cp = NextUtf8Codepoint(utf8, pos);
    if (cp <= 0xFFFF) {
      emit_u16(static_cast<std::uint16_t>(cp));
    } else if (cp <= 0x10FFFF) {
      const std::uint32_t adj = cp - 0x10000;
      emit_u16(static_cast<std::uint16_t>(0xD800 + (adj >> 10)));
      emit_u16(static_cast<std::uint16_t>(0xDC00 + (adj & 0x3FF)));
    }
  }
  out.push_back('>');
  return out;
}

std::string PdfWinAnsiLiteral(std::string_view utf8) {
  std::string out;
  out.reserve(utf8.size() + 8);
  out.push_back('(');
  auto emit_byte = [&](unsigned char ch) {
    if (ch == '(' || ch == ')' || ch == '\\') {
      out.push_back('\\');
      out.push_back(static_cast<char>(ch));
    } else if (ch >= 32 && ch <= 126) {
      out.push_back(static_cast<char>(ch));
    } else {
      char oct[8];
      std::snprintf(oct, sizeof(oct), "\\%03o", static_cast<unsigned>(ch));
      out += oct;
    }
  };
  std::size_t pos = 0;
  while (pos < utf8.size()) {
    const std::uint32_t cp = NextUtf8Codepoint(utf8, pos);
    if (cp >= 32 && cp <= 126) {
      emit_byte(static_cast<unsigned char>(cp));
    } else if (cp == '\t') {
      out += "    ";
    } else if (cp == 0x2022) {
      emit_byte(0x95);
    } else if (cp == 0x2013) {
      emit_byte(0x96);
    } else if (cp == 0x2014) {
      emit_byte(0x97);
    } else if (cp == 0x2018 || cp == 0x2019) {
      emit_byte('\'');
    } else if (cp == 0x201C || cp == 0x201D) {
      emit_byte('"');
    } else if (cp == 0x00A5 || cp == 0xFFE5) {
      emit_byte(0xA5);
    } else if (cp == 0x20AC) {
      emit_byte(0x80);
    } else if (cp >= 0xA0 && cp <= 0xFF) {
      emit_byte(static_cast<unsigned char>(cp));
    } else if (cp >= 0x20) {
      out.push_back('?');
    }
  }
  out.push_back(')');
  return out;
}

struct PdfRenderContext {
  const OfficeDocument& doc;
  internal::PdfTrueTypeFont cjk_font;
  std::map<std::string, std::pair<std::string, internal::PdfTrueTypeFont>> math_fonts;
  std::vector<internal::PdfImageAsset> images;
  std::unordered_map<std::string, std::size_t> media_to_index;

  std::pair<std::string, internal::PdfTrueTypeFont>* RegisterMathFont(
      std::string_view font_key, std::span<const std::uint8_t> font_bytes) {
    if (font_key.empty() || font_bytes.empty()) return nullptr;
    const std::string key(font_key);
    if (auto it = math_fonts.find(key); it != math_fonts.end()) {
      return it->second.second.Loaded() ? &it->second : nullptr;
    }
    internal::PdfTrueTypeFont ttf;
    if (!ttf.LoadFromBytes(font_bytes, 0)) return nullptr;
    const std::string alias = "FM" + std::to_string(math_fonts.size() + 1);
    auto [it, _] = math_fonts.emplace(key, std::make_pair(alias, std::move(ttf)));
    return &it->second;
  }

  const internal::PdfImageAsset* RegisterImage(std::string_view media_id) {
    if (media_id.empty()) return nullptr;
    const std::string key(media_id);
    if (auto it = media_to_index.find(key); it != media_to_index.end()) {
      return it->second < images.size() ? &images[it->second] : nullptr;
    }
    auto bytes = internal::PackageImpl::ReadMedia(doc, media_id);
    if (!bytes.Succeeded() || bytes.Value().empty()) {
      media_to_index[key] = static_cast<std::size_t>(-1);
      return nullptr;
    }
    const std::string xname = "Im" + std::to_string(images.size() + 1);
    auto decoded = internal::DecodeImageForPdf(bytes.Value(), xname);
    if (!decoded) {
      media_to_index[key] = static_cast<std::size_t>(-1);
      return nullptr;
    }
    const std::size_t idx = images.size();
    images.push_back(std::move(*decoded));
    media_to_index[key] = idx;
    return &images[idx];
  }

  double MeasureTextWidthPt(std::string_view text, double font_pt, bool bold = false) const {
    if (cjk_font.Loaded() && HasNonAscii(text)) {
      return cjk_font.MeasureTextPt(text, font_pt) * (bold ? 1.03 : 1.0);
    }
    std::size_t pos = 0;
    double units = 0.0;
    while (pos < text.size()) {
      const std::uint32_t cp = NextUtf8Codepoint(text, pos);
      if (cp == ' ' || cp == 'i' || cp == 'l' || cp == '!' || cp == '.' || cp == ',') units += 0.30;
      else if (cp == 'W' || cp == 'M' || cp == 'm' || cp == 'w' || cp > 0xFF) units += 0.88;
      else units += 0.54;
    }
    return units * font_pt * (bold ? 1.05 : 1.0);
  }
};

std::vector<std::string> WrapTextLines(const PdfRenderContext& ctx, std::string_view text,
                                       double max_width_pt, double font_pt, bool bold = false) {
  std::vector<std::string> lines;
  if (text.empty()) return lines;
  const double limit = std::max(36.0, max_width_pt);
  std::size_t start = 0;
  while (start <= text.size()) {
    const std::size_t nl = text.find('\n', start);
    const std::string_view para = (nl == std::string_view::npos) ? text.substr(start)
                                                                 : text.substr(start, nl - start);
    std::string cur;
    std::string word;
    auto flush_word = [&]() {
      if (word.empty()) return;
      const std::string candidate = cur.empty() ? word : (cur + " " + word);
      if (!cur.empty() && ctx.MeasureTextWidthPt(candidate, font_pt, bold) > limit) {
        lines.push_back(std::move(cur));
        cur = word;
      } else {
        cur = candidate;
      }
      word.clear();
    };
    std::size_t p = 0;
    while (p < para.size()) {
      const char ch = para[p];
      if (ch == ' ' || ch == '\r') {
        flush_word();
        ++p;
      } else {
        const std::size_t prev = p;
        const std::uint32_t cp = NextUtf8Codepoint(para, p);
        const std::string_view glyph_sv = para.substr(prev, p - prev);
        if (cp >= 0x2E80) {
          // CJK characters break cleanly per glyph boundary without inserting ASCII spaces
          flush_word();
          const std::string cand = cur + std::string(glyph_sv);
          if (!cur.empty() && ctx.MeasureTextWidthPt(cand, font_pt, bold) > limit) {
            lines.push_back(std::move(cur));
            cur.assign(glyph_sv);
          } else {
            cur = cand;
          }
        } else {
          word.append(glyph_sv);
          if (ctx.MeasureTextWidthPt(word, font_pt, bold) > limit && cur.empty()) {
            lines.push_back(std::move(word));
            word.clear();
          }
        }
      }
    }
    flush_word();
    if (!cur.empty() || para.empty()) lines.push_back(std::move(cur));
    if (nl == std::string_view::npos) break;
    start = nl + 1;
  }
  return lines;
}

struct PdfBookmark {
  std::string title;
  std::size_t page_index = 0;
  double y_top_pt = 0.0;
};

struct PdfPage {
  double width_pt = 595.3;
  double height_pt = 841.9;
  std::ostringstream stream;

  double Y(double y_td) const { return height_pt - y_td; }

  void SetFill(PdfRgb c) {
    stream << FmtNum(c.r) << ' ' << FmtNum(c.g) << ' ' << FmtNum(c.b) << " rg\n";
  }
  void SetStroke(PdfRgb c) {
    stream << FmtNum(c.r) << ' ' << FmtNum(c.g) << ' ' << FmtNum(c.b) << " RG\n";
  }
  void SetLineWidth(double w) {
    stream << FmtNum(w) << " w\n";
  }

  void FillRect(double x, double y_td, double w, double h, PdfRgb c) {
    if (w <= 0.0 || h <= 0.0) return;
    SetFill(c);
    stream << FmtNum(x) << ' ' << FmtNum(Y(y_td + h)) << ' '
           << FmtNum(w) << ' ' << FmtNum(h) << " re f\n";
  }

  void StrokeRect(double x, double y_td, double w, double h, PdfRgb c, double lw = 0.75, bool dashed = false) {
    if (w <= 0.0 || h <= 0.0) return;
    stream << "q\n";
    SetStroke(c);
    SetLineWidth(lw);
    if (dashed) stream << "[4 3] 0 d\n";
    stream << FmtNum(x) << ' ' << FmtNum(Y(y_td + h)) << ' '
           << FmtNum(w) << ' ' << FmtNum(h) << " re S\n";
    stream << "Q\n";
  }

  void DrawLine(double x1, double y1_td, double x2, double y2_td, PdfRgb c, double lw = 0.75, bool dashed = false) {
    stream << "q\n";
    SetStroke(c);
    SetLineWidth(lw);
    if (dashed) stream << "[4 3] 0 d\n";
    stream << FmtNum(x1) << ' ' << FmtNum(Y(y1_td)) << " m "
           << FmtNum(x2) << ' ' << FmtNum(Y(y2_td)) << " l S\n";
    stream << "Q\n";
  }

  void DrawMathGlyph(std::string_view font_alias, std::uint16_t gid, double x, double baseline_y_td,
                     double font_pt, double scale_x, double scale_y, PdfRgb c) {
    static constexpr char kHex[] = "0123456789ABCDEF";
    char hex[7] = {'<', kHex[(gid >> 12) & 0xF], kHex[(gid >> 8) & 0xF],
                   kHex[(gid >> 4) & 0xF], kHex[gid & 0xF], '>', '\0'};
    stream << "q\n";
    SetFill(c);
    stream << "BT /" << font_alias << ' ' << FmtNum(font_pt) << " Tf ";
    stream << FmtNum(scale_x) << " 0 0 " << FmtNum(scale_y) << ' '
           << FmtNum(x) << ' ' << FmtNum(Y(baseline_y_td)) << " Tm "
           << hex << " Tj ET\nQ\n";
  }

  void FillAndStrokePolygon(const std::vector<std::pair<double, double>>& pts,
                            std::optional<PdfRgb> fill, std::optional<PdfRgb> stroke, double lw = 1.0) {
    if (pts.size() < 3) return;
    stream << "q\n";
    if (fill) SetFill(*fill);
    if (stroke) { SetStroke(*stroke); SetLineWidth(lw); }
    stream << FmtNum(pts[0].first) << ' ' << FmtNum(Y(pts[0].second)) << " m\n";
    for (std::size_t i = 1; i < pts.size(); ++i) {
      stream << FmtNum(pts[i].first) << ' ' << FmtNum(Y(pts[i].second)) << " l\n";
    }
    stream << "h ";
    if (fill && stroke) stream << "B\n";
    else if (fill) stream << "f\n";
    else if (stroke) stream << "S\n";
    stream << "Q\n";
  }

  void DrawEllipse(double x, double y_td, double w, double h,
                   std::optional<PdfRgb> fill, std::optional<PdfRgb> stroke, double lw = 1.0) {
    constexpr double kKappa = 0.5522847498;
    const double cx = x + w * 0.5;
    const double cy = Y(y_td + h * 0.5);
    const double rx = w * 0.5;
    const double ry = h * 0.5;
    const double ox = rx * kKappa;
    const double oy = ry * kKappa;
    stream << "q\n";
    if (fill) SetFill(*fill);
    if (stroke) { SetStroke(*stroke); SetLineWidth(lw); }
    stream << FmtNum(cx) << ' ' << FmtNum(cy + ry) << " m\n"
           << FmtNum(cx + ox) << ' ' << FmtNum(cy + ry) << ' '
           << FmtNum(cx + rx) << ' ' << FmtNum(cy + oy) << ' '
           << FmtNum(cx + rx) << ' ' << FmtNum(cy) << " c\n"
           << FmtNum(cx + rx) << ' ' << FmtNum(cy - oy) << ' '
           << FmtNum(cx + ox) << ' ' << FmtNum(cy - ry) << ' '
           << FmtNum(cx) << ' ' << FmtNum(cy - ry) << " c\n"
           << FmtNum(cx - ox) << ' ' << FmtNum(cy - ry) << ' '
           << FmtNum(cx - rx) << ' ' << FmtNum(cy - oy) << ' '
           << FmtNum(cx - rx) << ' ' << FmtNum(cy) << " c\n"
           << FmtNum(cx - rx) << ' ' << FmtNum(cy + oy) << ' '
           << FmtNum(cx - ox) << ' ' << FmtNum(cy + ry) << ' '
           << FmtNum(cx) << ' ' << FmtNum(cy + ry) << " c\n";
    if (fill && stroke) stream << "B\n";
    else if (fill) stream << "f\n";
    else if (stroke) stream << "S\n";
    stream << "Q\n";
  }

  void DrawImage(const internal::PdfImageAsset& img, double x, double y_td, double box_w, double box_h) {
    if (img.width == 0 || img.height == 0 || box_w <= 1.0 || box_h <= 1.0) return;
    const double aspect = static_cast<double>(img.width) / static_cast<double>(img.height);
    double dw = box_w;
    double dh = dw / aspect;
    if (dh > box_h) {
      dh = box_h;
      dw = dh * aspect;
    }
    const double dx = x + (box_w - dw) * 0.5;
    const double dy_td = y_td + (box_h - dh) * 0.5;
    stream << "q " << FmtNum(dw) << " 0 0 " << FmtNum(dh) << ' '
           << FmtNum(dx) << ' ' << FmtNum(Y(dy_td + dh)) << " cm /"
           << img.name << " Do Q\n";
  }

  void DrawText(PdfRenderContext& ctx, double x, double baseline_td, std::string_view text, double font_pt,
                PdfRgb color, bool bold = false, bool italic = false, bool mono = false) {
    if (text.empty()) return;
    if (ctx.cjk_font.Loaded() && HasNonAscii(text)) {
      const std::string hex = ctx.cjk_font.EncodeHexString(text);
      stream << "q\n";
      SetFill(color);
      if (bold) {
        SetStroke(color);
        SetLineWidth(std::max(0.18, font_pt * 0.022));
      }
      stream << "BT /F5 " << FmtNum(font_pt) << " Tf "
             << (bold ? "2 Tr " : "0 Tr ")
             << FmtNum(x) << ' ' << FmtNum(Y(baseline_td)) << " Td "
             << hex << " Tj ET\nQ\n";
      return;
    }
    const char* font_ref = mono ? "/F4" : (bold ? "/F2" : (italic ? "/F3" : "/F1"));
    SetFill(color);
    stream << "BT " << font_ref << ' ' << FmtNum(font_pt) << " Tf "
           << FmtNum(x) << ' ' << FmtNum(Y(baseline_td)) << " Td "
           << PdfWinAnsiLiteral(text) << " Tj ET\n";
  }
};

void DrawVectorChart(PdfRenderContext& ctx, PdfPage& page, const OfficeChart& ch,
                     double x, double y, double w, double h) {
  static constexpr PdfRgb kSeriesPalette[6] = {
      {0.17, 0.34, 0.60}, {0.82, 0.28, 0.15}, {0.13, 0.45, 0.27},
      {0.85, 0.47, 0.02}, {0.49, 0.23, 0.93}, {0.08, 0.72, 0.65},
  };
  page.FillRect(x, y, w, h, {0.985, 0.99, 0.995});
  page.StrokeRect(x, y, w, h, {0.82, 0.85, 0.89}, 0.75);
  const std::string title = ch.title.empty() ? "Chart" : ch.title;
  page.DrawText(ctx, x + 12.0, y + 18.0, title, 11.0, {0.12, 0.14, 0.16}, true);

  std::vector<const std::vector<double>*> all_series;
  if (!ch.values.empty()) all_series.push_back(&ch.values);
  for (const auto& es : ch.extra_series) {
    if (!es.values.empty()) all_series.push_back(&es.values);
  }
  if (all_series.empty()) return;
  const double plot_x = x + 36.0;
  const double plot_y = y + 28.0;
  const double plot_w = std::max(40.0, w - 52.0);
  const double plot_h = std::max(40.0, h - 54.0);

  if (ch.kind == ChartKind::Pie) {
    const auto& vals = *all_series.front();
    double sum = 0.0;
    for (double v : vals) sum += std::max(0.0, v);
    if (sum <= 1e-9) return;
    const double r = std::min(plot_w, plot_h) * 0.42;
    const double cx = plot_x + plot_w * 0.38;
    const double cy = plot_y + plot_h * 0.5;
    double angle = -kPi * 0.5;
    for (std::size_t i = 0; i < vals.size(); ++i) {
      const double frac = std::max(0.0, vals[i]) / sum;
      const double span = frac * 2.0 * kPi;
      std::vector<std::pair<double, double>> poly;
      poly.emplace_back(cx, cy);
      const int steps = std::max(6, static_cast<int>(std::ceil(span / 0.2)));
      for (int s = 0; s <= steps; ++s) {
        const double a = angle + span * (static_cast<double>(s) / static_cast<double>(steps));
        poly.emplace_back(cx + std::cos(a) * r, cy + std::sin(a) * r);
      }
      page.FillAndStrokePolygon(poly, kSeriesPalette[i % 6], PdfRgb{1.0, 1.0, 1.0}, 0.8);
      if (i < ch.categories.size() && i < 6) {
        const double ly = plot_y + 12.0 + static_cast<double>(i) * 14.0;
        page.FillRect(cx + r + 16.0, ly - 7.0, 8.0, 8.0, kSeriesPalette[i % 6]);
        page.DrawText(ctx, cx + r + 28.0, ly, ch.categories[i], 8.5, {0.25, 0.28, 0.32});
      }
      angle += span;
    }
    return;
  }

  double max_val = 1.0;
  std::size_t cat_count = ch.categories.size();
  for (const auto* sv : all_series) {
    cat_count = std::max(cat_count, sv->size());
    for (double v : *sv) max_val = std::max(max_val, std::fabs(v));
  }
  if (cat_count == 0) return;

  for (int g = 0; g <= 4; ++g) {
    const double gy = plot_y + plot_h * (static_cast<double>(g) / 4.0);
    page.DrawLine(plot_x, gy, plot_x + plot_w, gy, {0.88, 0.90, 0.93}, 0.5);
  }
  page.DrawLine(plot_x, plot_y, plot_x, plot_y + plot_h, {0.55, 0.60, 0.66}, 0.8);
  page.DrawLine(plot_x, plot_y + plot_h, plot_x + plot_w, plot_y + plot_h, {0.55, 0.60, 0.66}, 0.8);

  const double slot_w = plot_w / static_cast<double>(cat_count);
  if (ch.kind == ChartKind::Line || ch.kind == ChartKind::Area) {
    for (std::size_t si = 0; si < all_series.size(); ++si) {
      const auto& vals = *all_series[si];
      const PdfRgb col = kSeriesPalette[si % 6];
      if (ch.kind == ChartKind::Area && vals.size() >= 2) {
        std::vector<std::pair<double, double>> poly;
        poly.reserve(vals.size() + 2);
        poly.emplace_back(plot_x + 0.5 * slot_w, plot_y + plot_h);
        for (std::size_t i = 0; i < vals.size(); ++i) {
          const double px = plot_x + (static_cast<double>(i) + 0.5) * slot_w;
          const double py = plot_y + plot_h * (1.0 - std::clamp(vals[i] / max_val, 0.0, 1.0));
          poly.emplace_back(px, py);
        }
        poly.emplace_back(plot_x + (static_cast<double>(vals.size() - 1) + 0.5) * slot_w, plot_y + plot_h);
        const PdfRgb tint{col.r * 0.25 + 0.75, col.g * 0.25 + 0.75, col.b * 0.25 + 0.75};
        page.FillAndStrokePolygon(poly, tint, std::nullopt);
      }
      for (std::size_t i = 0; i + 1 < vals.size(); ++i) {
        const double x1 = plot_x + (static_cast<double>(i) + 0.5) * slot_w;
        const double y1 = plot_y + plot_h * (1.0 - std::clamp(vals[i] / max_val, 0.0, 1.0));
        const double x2 = plot_x + (static_cast<double>(i + 1) + 0.5) * slot_w;
        const double y2 = plot_y + plot_h * (1.0 - std::clamp(vals[i + 1] / max_val, 0.0, 1.0));
        page.DrawLine(x1, y1, x2, y2, col, 1.8);
      }
    }
  } else if (ch.kind == ChartKind::Scatter) {
    for (std::size_t si = 0; si < all_series.size(); ++si) {
      const auto& vals = *all_series[si];
      const PdfRgb col = kSeriesPalette[si % 6];
      for (std::size_t i = 0; i < vals.size(); ++i) {
        const double px = plot_x + (static_cast<double>(i) + 0.5) * slot_w;
        const double py = plot_y + plot_h * (1.0 - std::clamp(vals[i] / max_val, 0.0, 1.0));
        page.DrawEllipse(px - 3.0, py - 3.0, 6.0, 6.0, col, PdfRgb{1.0, 1.0, 1.0}, 0.6);
      }
    }
  } else {
    const std::size_t scnt = std::max<std::size_t>(1, all_series.size());
    const double bar_w = std::max(4.0, (slot_w * 0.72) / static_cast<double>(scnt));
    for (std::size_t si = 0; si < all_series.size(); ++si) {
      const auto& vals = *all_series[si];
      const PdfRgb col = kSeriesPalette[si % 6];
      for (std::size_t i = 0; i < vals.size(); ++i) {
        const double bh = plot_h * std::clamp(vals[i] / max_val, 0.0, 1.0);
        const double bx = plot_x + static_cast<double>(i) * slot_w + slot_w * 0.14 + static_cast<double>(si) * bar_w;
        page.FillRect(bx, plot_y + plot_h - bh, bar_w - 1.5, bh, col);
      }
    }
  }
  for (std::size_t i = 0; i < ch.categories.size(); ++i) {
    const double lx = plot_x + static_cast<double>(i) * slot_w + 2.0;
    page.DrawText(ctx, lx, plot_y + plot_h + 12.0, ch.categories[i], 8.0, {0.35, 0.40, 0.46});
  }
}

void DrawSlideShapeToPdf(PdfPage& page, const SlideElement& el, double x, double y, double w, double h) {
  const std::optional<PdfRgb> fill = !el.fill_rgb.empty()
      ? std::optional<PdfRgb>(ParseRgbHex(el.fill_rgb))
      : std::nullopt;
  const std::optional<PdfRgb> stroke = !el.stroke_rgb.empty()
      ? std::optional<PdfRgb>(ParseRgbHex(el.stroke_rgb))
      : (!el.borderless ? std::optional<PdfRgb>(PdfRgb{0.55, 0.60, 0.68}) : std::nullopt);
  const double cx = x + w * 0.5;
  const double cy = y + h * 0.5;

  switch (el.shape_kind) {
    case SlideShapeKind::Ellipse:
      page.DrawEllipse(x, y, w, h, fill, stroke, 1.2);
      return;
    case SlideShapeKind::Line:
    case SlideShapeKind::Connector:
      page.DrawLine(x, cy, x + w, cy, stroke.value_or(PdfRgb{0.2, 0.25, 0.32}), 1.5, el.dashed_stroke);
      return;
    case SlideShapeKind::Triangle:
      page.FillAndStrokePolygon({{cx, y}, {x + w, y + h}, {x, y + h}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::Diamond:
      page.FillAndStrokePolygon({{cx, y}, {x + w, cy}, {cx, y + h}, {x, cy}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::Pentagon:
      page.FillAndStrokePolygon({{cx, y}, {x + w, y + h * 0.38}, {x + w * 0.82, y + h},
                                 {x + w * 0.18, y + h}, {x, y + h * 0.38}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::Hexagon:
      page.FillAndStrokePolygon({{x + w * 0.25, y}, {x + w * 0.75, y}, {x + w, cy},
                                 {x + w * 0.75, y + h}, {x + w * 0.25, y + h}, {x, cy}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::Star5: {
      std::vector<std::pair<double, double>> pts;
      const double rx = w * 0.5, ry = h * 0.5;
      for (int i = 0; i < 10; ++i) {
        const double a = -kPi * 0.5 + static_cast<double>(i) * (kPi / 5.0);
        const double sc = (i % 2 == 0) ? 1.0 : 0.42;
        pts.emplace_back(cx + std::cos(a) * rx * sc, cy + std::sin(a) * ry * sc);
      }
      page.FillAndStrokePolygon(pts, fill, stroke, 1.2);
      return;
    }
    case SlideShapeKind::ArrowRight:
      page.FillAndStrokePolygon({{x, y + h * 0.25}, {x + w * 0.65, y + h * 0.25}, {x + w * 0.65, y},
                                 {x + w, cy}, {x + w * 0.65, y + h}, {x + w * 0.65, y + h * 0.75},
                                 {x, y + h * 0.75}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::ArrowLeft:
      page.FillAndStrokePolygon({{x + w, y + h * 0.25}, {x + w * 0.35, y + h * 0.25}, {x + w * 0.35, y},
                                 {x, cy}, {x + w * 0.35, y + h}, {x + w * 0.35, y + h * 0.75},
                                 {x + w, y + h * 0.75}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::ArrowUp:
      page.FillAndStrokePolygon({{cx, y}, {x + w, y + h * 0.35}, {x + w * 0.75, y + h * 0.35},
                                 {x + w * 0.75, y + h}, {x + w * 0.25, y + h},
                                 {x + w * 0.25, y + h * 0.35}, {x, y + h * 0.35}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::ArrowDown:
      page.FillAndStrokePolygon({{x + w * 0.25, y}, {x + w * 0.75, y}, {x + w * 0.75, y + h * 0.65},
                                 {x + w, y + h * 0.65}, {cx, y + h}, {x, y + h * 0.65},
                                 {x + w * 0.25, y + h * 0.65}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::DoubleArrow:
      page.FillAndStrokePolygon({{x, cy}, {x + w * 0.22, y}, {x + w * 0.22, y + h * 0.28},
                                 {x + w * 0.78, y + h * 0.28}, {x + w * 0.78, y}, {x + w, cy},
                                 {x + w * 0.78, y + h}, {x + w * 0.78, y + h * 0.72},
                                 {x + w * 0.22, y + h * 0.72}, {x + w * 0.22, y + h}}, fill, stroke, 1.2);
      return;
    case SlideShapeKind::CalloutRect:
      page.FillAndStrokePolygon({{x, y}, {x + w, y}, {x + w, y + h * 0.8}, {x + w * 0.42, y + h * 0.8},
                                 {x + w * 0.24, y + h}, {x + w * 0.24, y + h * 0.8}, {x, y + h * 0.8}},
                                fill, stroke, 1.2);
      return;
    default:
      if (fill) page.FillRect(x, y, w, h, *fill);
      if (stroke) page.StrokeRect(x, y, w, h, *stroke, 1.0, el.dashed_stroke);
      return;
  }
}

void RenderWordToPdfPages(PdfRenderContext& ctx, const WordDocument& word, const PdfExportOptions& opt,
                          std::vector<PdfPage>& pages, std::vector<PdfBookmark>& bookmarks) {
  double pw = opt.page_width_pt;
  double ph = opt.page_height_pt;
  double ml = opt.margin_pt, mr = opt.margin_pt, mt = opt.margin_pt, mb = opt.margin_pt;
  if (!word.sections.empty()) {
    const auto& sec = word.sections.front();
    if (sec.width_pt > 100.0 && sec.height_pt > 100.0) {
      pw = sec.width_pt;
      ph = sec.height_pt;
    }
    if (sec.margin_left_pt > 0.0) ml = sec.margin_left_pt;
    if (sec.margin_right_pt > 0.0) mr = sec.margin_right_pt;
    if (sec.margin_top_pt > 0.0) mt = sec.margin_top_pt;
    if (sec.margin_bottom_pt > 0.0) mb = sec.margin_bottom_pt;
  }
  if (opt.landscape && ph > pw) std::swap(pw, ph);
  const double content_w = std::max(120.0, pw - ml - mr);

  auto start_page = [&]() -> PdfPage& {
    pages.emplace_back();
    auto& p = pages.back();
    p.width_pt = pw;
    p.height_pt = ph;
    if (!word.page_color_rgb.empty()) {
      p.FillRect(0.0, 0.0, pw, ph, ParseRgbHex(word.page_color_rgb, {1.0, 1.0, 1.0}));
    }
    if (!word.watermark_text.empty()) {
      p.DrawText(ctx, pw * 0.22, ph * 0.52, word.watermark_text, 44.0, {0.88, 0.90, 0.93}, true);
    }
    return p;
  };

  start_page();
  double cur_y = mt;

  auto ensure_space = [&](double needed) {
    if (cur_y + needed > ph - mb && cur_y > mt + 4.0) {
      start_page();
      cur_y = mt;
    }
  };

  for (const auto& blk : word.blocks) {
    if (blk.kind == BlockKind::PageBreak) {
      start_page();
      cur_y = mt;
      continue;
    }
    if (blk.kind == BlockKind::HorizontalRule) {
      ensure_space(16.0);
      pages.back().DrawLine(ml, cur_y + 6.0, ml + content_w, cur_y + 6.0, {0.78, 0.82, 0.86}, 0.8);
      cur_y += 14.0;
      continue;
    }
    if (blk.kind == BlockKind::Paragraph) {
      const auto& p = blk.paragraph;
      double font_pt = 11.0;
      bool bold = false;
      bool italic = false;
      PdfRgb col{0.12, 0.14, 0.16};
      if (p.heading_level > 0) {
        static constexpr double kHeadSizes[7] = {11.0, 20.0, 16.0, 13.5, 12.0, 11.0, 10.5};
        font_pt = kHeadSizes[std::min<std::uint32_t>(p.heading_level, 6U)];
        bold = true;
        col = {0.10, 0.24, 0.45};
      } else if (!p.runs.empty()) {
        if (p.runs.front().font_size_pt.has_value() && *p.runs.front().font_size_pt > 4.0) {
          font_pt = *p.runs.front().font_size_pt;
        }
        bold = p.runs.front().bold;
        italic = p.runs.front().italic;
        if (!p.runs.front().color_rgb.empty()) col = ParseRgbHex(p.runs.front().color_rgb, col);
      }
      const double before_pt = p.space_before_pt > 0.01 ? p.space_before_pt : (p.heading_level > 0 ? 10.0 : 3.0);
      const double after_pt = p.space_after_pt > 0.01 ? p.space_after_pt : (p.heading_level > 0 ? 6.0 : 5.0);
      cur_y += before_pt;
      const double list_ind = p.list.has_value() ? (18.0 * static_cast<double>(p.list->level + 1)) : 0.0;
      const double indent = std::clamp(p.indent_left_pt + list_ind, 0.0, content_w * 0.5);
      std::string text = p.PlainText();
      if (p.list.has_value()) {
        text = (p.list->marker.empty() ? std::string("\xE2\x80\xA2 ") : (p.list->marker + " ")) + text;
      }
      if (p.heading_level > 0 && opt.include_bookmarks && !text.empty()) {
        ensure_space(font_pt * 1.5);
        bookmarks.push_back(PdfBookmark{.title = text, .page_index = pages.size() - 1, .y_top_pt = cur_y});
      }
      const double line_h = font_pt * 1.42;
      auto lines = WrapTextLines(ctx, text, content_w - indent, font_pt, bold);
      if (lines.empty() && p.math_expressions.empty()) {
        cur_y += line_h * 0.6;
        continue;
      }
      if (!p.shading_rgb.empty() && !lines.empty()) {
        const double box_h = static_cast<double>(lines.size()) * line_h + 6.0;
        ensure_space(box_h);
        pages.back().FillRect(ml + indent - 4.0, cur_y - 2.0, content_w - indent + 8.0, box_h,
                              ParseRgbHex(p.shading_rgb, {0.95, 0.96, 0.98}));
      }
      for (const auto& line : lines) {
        ensure_space(line_h);
        double tx = ml + indent;
        const double lw = ctx.MeasureTextWidthPt(line, font_pt, bold);
        if (p.align == ParagraphAlign::Center) tx = ml + (content_w - lw) * 0.5;
        else if (p.align == ParagraphAlign::Right) tx = ml + content_w - lw;
        pages.back().DrawText(ctx, tx, cur_y + font_pt, line, font_pt, col, bold, italic);
        cur_y += line_h;
      }
      for (const auto& math_expr : p.math_expressions) {
        const float mfs = 13.5F;
        const double bx = ml + indent;
        const double bw = content_w - indent;
        // Mainstream Word/WPS PDF export: clean transparent paper background + crisp black math ink (no card box).
        const PdfRgb math_col{0.08, 0.10, 0.12};
        const auto mt_metrics = internal::MeasureMicroTeX(math_expr, mfs, static_cast<float>(bw - 12.0));
        if (mt_metrics.ok && mt_metrics.height > 1.0F) {
          const double pad_v = 8.0;
          const double box_h = std::max(24.0, static_cast<double>(mt_metrics.height) + pad_v * 2.0);
          ensure_space(box_h + 4.0);
          const double draw_x_d = (p.align == ParagraphAlign::Left)
                                      ? (bx + 4.0)
                                      : (p.align == ParagraphAlign::Right
                                             ? std::max(bx + 4.0, bx + bw - static_cast<double>(mt_metrics.width) - 4.0)
                                             : (bx + std::max(4.0, (bw - static_cast<double>(mt_metrics.width)) * 0.5)));
          const float draw_x = static_cast<float>(draw_x_d);
          const float draw_y = static_cast<float>(cur_y + pad_v);
          internal::MicroTeXVectorCallbacks mt_cb{
              .draw_glyph = [&](std::string_view font_key, std::span<const std::uint8_t> font_bytes,
                                std::uint32_t cp, float gx, float gy, float fpt, float sx, float sy) {
                if (auto* reg = ctx.RegisterMathFont(font_key, font_bytes)) {
                  const std::uint16_t gid = reg->second.MapCodepoint(cp);
                  pages.back().DrawMathGlyph(reg->first, gid, gx, gy, fpt, sx, sy, math_col);
                }
              },
              .draw_text = [&](std::string_view utf8, bool b, bool it, float tx, float ty, float fpt) {
                pages.back().DrawText(ctx, static_cast<double>(tx), static_cast<double>(ty), utf8,
                                      static_cast<double>(fpt), math_col, b, it);
              },
              .draw_line = [&](float x1, float y1, float x2, float y2, float th) {
                pages.back().DrawLine(x1, y1, x2, y2, math_col, th);
              },
              .fill_rect = [&](float rx, float ry, float rw, float rh) {
                pages.back().FillRect(rx, ry, rw, rh, math_col);
              },
              .stroke_rect = [&](float rx, float ry, float rw, float rh, float th) {
                pages.back().StrokeRect(rx, ry, rw, rh, math_col, th);
              },
          };
          internal::RenderMicroTeXVector(math_expr, mfs, static_cast<float>(bw - 12.0), draw_x, draw_y, mt_cb);
          cur_y += box_h + 2.0;
          continue;
        }
        // Clean plain-text fallback if user entered malformed/incomplete LaTeX
        ensure_space(24.0);
        pages.back().DrawText(ctx, bx + 8.0, cur_y + 15.0, math_expr, 11.0, math_col, false, true);
        cur_y += 24.0;
      }
      cur_y += after_pt;
      continue;
    }
    if (blk.kind == BlockKind::Table) {
      const auto& tbl = blk.table;
      std::size_t max_cols = 0;
      for (const auto& r : tbl.rows) max_cols = std::max(max_cols, r.cells.size());
      if (max_cols == 0) continue;
      const double col_w = content_w / static_cast<double>(max_cols);
      cur_y += 4.0;
      for (std::size_t ri = 0; ri < tbl.rows.size(); ++ri) {
        const auto& row = tbl.rows[ri];
        const bool is_hdr = row.is_header_row || (ri == 0);
        double row_h = 22.0;
        std::vector<std::vector<std::string>> cell_lines(row.cells.size());
        for (std::size_t ci = 0; ci < row.cells.size(); ++ci) {
          cell_lines[ci] = WrapTextLines(ctx, row.cells[ci].PlainText(), col_w - 10.0, 9.5, is_hdr);
          row_h = std::max(row_h, static_cast<double>(std::max<std::size_t>(1, cell_lines[ci].size())) * 13.0 + 8.0);
        }
        ensure_space(row_h);
        for (std::size_t ci = 0; ci < row.cells.size(); ++ci) {
          const double cx = ml + static_cast<double>(ci) * col_w;
          if (!row.cells[ci].background_rgb.empty()) {
            pages.back().FillRect(cx, cur_y, col_w, row_h, ParseRgbHex(row.cells[ci].background_rgb));
          } else if (is_hdr) {
            pages.back().FillRect(cx, cur_y, col_w, row_h, {0.93, 0.95, 0.98});
          }
          pages.back().StrokeRect(cx, cur_y, col_w, row_h, {0.75, 0.79, 0.84}, 0.6);
          double ly = cur_y + 13.0;
          for (const auto& cl : cell_lines[ci]) {
            pages.back().DrawText(ctx, cx + 5.0, ly, cl, 9.5, {0.14, 0.16, 0.19}, is_hdr);
            ly += 13.0;
          }
        }
        cur_y += row_h;
      }
      cur_y += 8.0;
      continue;
    }
    if (blk.kind == BlockKind::Chart) {
      const double ch_h = std::clamp(blk.chart.height_pt, 140.0, 240.0);
      ensure_space(ch_h + 10.0);
      DrawVectorChart(ctx, pages.back(), blk.chart, ml, cur_y, content_w, ch_h);
      cur_y += ch_h + 10.0;
      continue;
    }
    if (blk.kind == BlockKind::TextBox) {
      std::string txt;
      for (std::size_t i = 0; i < blk.textbox_paragraphs.size(); ++i) {
        if (i > 0) txt.push_back('\n');
        txt += blk.textbox_paragraphs[i].PlainText();
      }
      auto lines = WrapTextLines(ctx, txt, content_w - 20.0, 10.0);
      const double bh = static_cast<double>(std::max<std::size_t>(1, lines.size())) * 14.0 + 16.0;
      ensure_space(bh + 8.0);
      pages.back().FillRect(ml, cur_y, content_w, bh, {0.96, 0.97, 0.99});
      pages.back().StrokeRect(ml, cur_y, content_w, bh, {0.20, 0.42, 0.72}, 1.0);
      double ly = cur_y + 18.0;
      for (const auto& l : lines) {
        pages.back().DrawText(ctx, ml + 10.0, ly, l, 10.0, {0.14, 0.16, 0.19});
        ly += 14.0;
      }
      cur_y += bh + 8.0;
      continue;
    }
    if (blk.kind == BlockKind::Image) {
      const double iw = content_w * std::clamp(blk.image_width_percent, 25.0, 100.0) / 100.0;
      const auto* img = ctx.RegisterImage(blk.image_id);
      double ih = 150.0;
      if (img && img->width > 0 && img->height > 0) {
        ih = std::clamp(iw * (static_cast<double>(img->height) / static_cast<double>(img->width)), 60.0, 320.0);
      }
      const double cap_h = blk.image_caption.empty() ? 0.0 : 16.0;
      ensure_space(ih + cap_h + 10.0);
      const double ix = ml + (content_w - iw) * 0.5;
      if (img) {
        pages.back().DrawImage(*img, ix, cur_y, iw, ih);
      } else {
        pages.back().FillRect(ix, cur_y, iw, ih, {0.95, 0.96, 0.98});
        pages.back().StrokeRect(ix, cur_y, iw, ih, {0.75, 0.80, 0.86}, 0.8);
        const std::string cap = blk.image_caption.empty() ? "[Embedded Image]" : ("[Image: " + blk.image_caption + "]");
        pages.back().DrawText(ctx, ix + 10.0, cur_y + ih * 0.5, cap, 9.5, {0.40, 0.45, 0.52});
      }
      if (!blk.image_caption.empty()) {
        const double cw = ctx.MeasureTextWidthPt(blk.image_caption, 9.0);
        pages.back().DrawText(ctx, ml + (content_w - cw) * 0.5, cur_y + ih + 12.0,
                              blk.image_caption, 9.0, {0.40, 0.45, 0.52}, false, true);
      }
      cur_y += ih + cap_h + 10.0;
    }
  }

  if (opt.include_headers_footers) {
    const std::string& hdr_txt = word.header_text;
    const std::string& ftr_txt = word.footer_text;
    for (std::size_t pi = 0; pi < pages.size(); ++pi) {
      auto& p = pages[pi];
      if (!hdr_txt.empty()) {
        p.DrawText(ctx, ml, std::max(24.0, mt * 0.55), hdr_txt, 8.5, {0.45, 0.50, 0.56});
      }
      const std::string pg_num = "Page " + std::to_string(pi + 1) + " / " + std::to_string(pages.size());
      const double num_w = ctx.MeasureTextWidthPt(pg_num, 8.5);
      const double fy = ph - std::max(20.0, mb * 0.45);
      if (!ftr_txt.empty()) p.DrawText(ctx, ml, fy, ftr_txt, 8.5, {0.45, 0.50, 0.56});
      if (word.show_page_numbers) p.DrawText(ctx, pw - mr - num_w, fy, pg_num, 8.5, {0.45, 0.50, 0.56});
    }
  }
}

void RenderWorkbookToPdfPages(PdfRenderContext& ctx, const Workbook& wb, const PdfExportOptions& opt,
                              std::vector<PdfPage>& pages, std::vector<PdfBookmark>& bookmarks) {
  double pw = opt.page_width_pt;
  double ph = opt.page_height_pt;
  if (opt.landscape && ph > pw) std::swap(pw, ph);
  const double m = std::min(opt.margin_pt, 42.0);
  const double row_h = 18.0;
  const double hdr_col_w = 32.0;

  for (const auto& ws : wb.sheets) {
    if (ws.visibility != SheetVisibility::Visible) continue;
    const std::uint32_t max_r = std::max<std::uint32_t>(ws.max_row, 1);
    const std::uint32_t max_c = std::clamp<std::uint32_t>(std::max<std::uint32_t>(ws.max_col, 1), 1, 20);
    const double usable_w = std::max(120.0, pw - m * 2.0 - hdr_col_w);
    const std::uint32_t cols_per_page = std::max<std::uint32_t>(1, std::min<std::uint32_t>(max_c, 8));
    const double col_w = usable_w / static_cast<double>(cols_per_page);
    const std::uint32_t rows_per_page = std::max<std::uint32_t>(1, static_cast<std::uint32_t>((ph - m * 2.0 - 44.0) / row_h));

    bool bookmarked_sheet = false;
    for (std::uint32_t c0 = 1; c0 <= max_c; c0 += cols_per_page) {
      const std::uint32_t c1 = std::min(max_c, c0 + cols_per_page - 1);
      for (std::uint32_t r0 = 1; r0 <= max_r; r0 += rows_per_page) {
        const std::uint32_t r1 = std::min(max_r, r0 + rows_per_page - 1);
        pages.emplace_back();
        auto& p = pages.back();
        p.width_pt = pw;
        p.height_pt = ph;
        if (!bookmarked_sheet && opt.include_bookmarks) {
          bookmarks.push_back(PdfBookmark{.title = ws.name, .page_index = pages.size() - 1, .y_top_pt = m});
          bookmarked_sheet = true;
        }
        p.DrawText(ctx, m, m + 12.0, ws.name, 12.0, {0.13, 0.45, 0.27}, true);
        const double grid_top = m + 22.0;

        p.FillRect(m, grid_top, hdr_col_w, row_h, {0.93, 0.95, 0.97});
        if (opt.include_gridlines) p.StrokeRect(m, grid_top, hdr_col_w, row_h, {0.78, 0.82, 0.86}, 0.5);
        for (std::uint32_t c = c0; c <= c1; ++c) {
          const double cx = m + hdr_col_w + static_cast<double>(c - c0) * col_w;
          p.FillRect(cx, grid_top, col_w, row_h, {0.93, 0.95, 0.97});
          if (opt.include_gridlines) p.StrokeRect(cx, grid_top, col_w, row_h, {0.78, 0.82, 0.86}, 0.5);
          const std::string cl = CellAddress::ColumnToLetters(c);
          p.DrawText(ctx, cx + (col_w - ctx.MeasureTextWidthPt(cl, 8.5, true)) * 0.5, grid_top + 12.5,
                     cl, 8.5, {0.25, 0.30, 0.36}, true);
        }

        for (std::uint32_t r = r0; r <= r1; ++r) {
          const double ry = grid_top + static_cast<double>(r - r0 + 1) * row_h;
          p.FillRect(m, ry, hdr_col_w, row_h, {0.96, 0.97, 0.98});
          if (opt.include_gridlines) p.StrokeRect(m, ry, hdr_col_w, row_h, {0.82, 0.85, 0.89}, 0.5);
          p.DrawText(ctx, m + 6.0, ry + 12.5, std::to_string(r), 8.0, {0.40, 0.45, 0.50});
          for (std::uint32_t c = c0; c <= c1; ++c) {
            const double cx = m + hdr_col_w + static_cast<double>(c - c0) * col_w;
            const OfficeCell* cell = ws.CellAt(r, c);
            if (cell && !cell->fill_rgb.empty()) {
              p.FillRect(cx, ry, col_w, row_h, ParseRgbHex(cell->fill_rgb));
            }
            if (opt.include_gridlines) p.StrokeRect(cx, ry, col_w, row_h, {0.85, 0.88, 0.91}, 0.45);
            if (cell) {
              std::string txt(cell->DisplayText());
              if (!txt.empty()) {
                const PdfRgb fg = !cell->text_rgb.empty() ? ParseRgbHex(cell->text_rgb) : PdfRgb{0.12, 0.14, 0.16};
                const bool right_align = (cell->align == ParagraphAlign::Right) ||
                                         (cell->align == ParagraphAlign::Default && cell->numeric_value.has_value());
                const double tw = ctx.MeasureTextWidthPt(txt, 8.5, cell->bold);
                const double tx = right_align ? std::max(cx + 3.0, cx + col_w - tw - 4.0) : (cx + 4.0);
                p.DrawText(ctx, tx, ry + 12.5, txt, 8.5, fg, cell->bold, cell->italic);
              }
            }
          }
        }
        if (r1 == max_r && c0 == 1 && !ws.charts.empty()) {
          const double ch_y = grid_top + static_cast<double>(r1 - r0 + 2) * row_h + 12.0;
          if (ch_y + 150.0 < ph - m) {
            DrawVectorChart(ctx, p, ws.charts.front(), m, ch_y, std::min(420.0, pw - m * 2.0), 150.0);
          }
        }
      }
    }
  }
}

void RenderPresentationToPdfPages(PdfRenderContext& ctx, const Presentation& pres, const PdfExportOptions& opt,
                                  std::vector<PdfPage>& pages, std::vector<PdfBookmark>& bookmarks) {
  const double sw = pres.slide_width_pt > 100.0 ? pres.slide_width_pt : 960.0;
  const double sh = pres.slide_height_pt > 100.0 ? pres.slide_height_pt : 540.0;

  for (std::size_t si = 0; si < pres.slides.size(); ++si) {
    const auto& slide = pres.slides[si];
    if (slide.hidden) continue;
    pages.emplace_back();
    auto& p = pages.back();
    p.width_pt = sw;
    p.height_pt = sh;
    if (opt.include_bookmarks) {
      const std::string bm = slide.title.empty() ? ("Slide " + std::to_string(si + 1)) : slide.title;
      bookmarks.push_back(PdfBookmark{.title = bm, .page_index = pages.size() - 1, .y_top_pt = 0.0});
    }

    PdfRgb bg{1.0, 1.0, 1.0};
    if (!slide.background_rgb.empty()) bg = ParseRgbHex(slide.background_rgb, bg);
    else if (!pres.master.background_rgb.empty()) bg = ParseRgbHex(pres.master.background_rgb, bg);
    else if (pres.theme == SlideTheme::Midnight) bg = {0.07, 0.11, 0.19};
    p.FillRect(0.0, 0.0, sw, sh, bg);

    const PdfRgb accent = !pres.master.accent_rgb.empty()
        ? ParseRgbHex(pres.master.accent_rgb)
        : (pres.theme == SlideTheme::OfficeBlue ? PdfRgb{0.17, 0.34, 0.60} : PdfRgb{0.82, 0.28, 0.15});
    p.FillRect(0.0, 0.0, sw, 6.0, accent);

    const PdfRgb default_ink = (pres.theme == SlideTheme::Midnight && slide.background_rgb.empty())
        ? PdfRgb{0.94, 0.96, 0.98}
        : PdfRgb{0.12, 0.14, 0.16};

    for (const auto& el : slide.elements) {
      const double ex = el.x_pt;
      const double ey = el.y_pt;
      const double ew = el.width_pt > 1.0 ? el.width_pt : 320.0;
      const double eh = el.height_pt > 1.0 ? el.height_pt : 80.0;

      if (el.kind == SlideElementKind::Chart && el.chart) {
        DrawVectorChart(ctx, p, *el.chart, ex, ey, ew, eh);
        continue;
      }
      if (el.kind == SlideElementKind::Table && el.table) {
        const auto& tbl = *el.table;
        std::size_t cols = 0;
        for (const auto& r : tbl.rows) cols = std::max(cols, r.cells.size());
        if (cols > 0 && !tbl.rows.empty()) {
          const double cw = ew / static_cast<double>(cols);
          const double rh = eh / static_cast<double>(tbl.rows.size());
          for (std::size_t ri = 0; ri < tbl.rows.size(); ++ri) {
            for (std::size_t ci = 0; ci < tbl.rows[ri].cells.size(); ++ci) {
              const double cx = ex + static_cast<double>(ci) * cw;
              const double cy = ey + static_cast<double>(ri) * rh;
              const auto& cell = tbl.rows[ri].cells[ci];
              if (!cell.background_rgb.empty()) p.FillRect(cx, cy, cw, rh, ParseRgbHex(cell.background_rgb));
              else if (ri == 0) p.FillRect(cx, cy, cw, rh, {0.92, 0.94, 0.97});
              p.StrokeRect(cx, cy, cw, rh, {0.72, 0.76, 0.82}, 0.6);
              p.DrawText(ctx, cx + 6.0, cy + rh * 0.62, cell.PlainText(), 10.5, default_ink, ri == 0);
            }
          }
        }
        continue;
      }
      if (el.kind == SlideElementKind::Picture) {
        if (const auto* img = ctx.RegisterImage(el.image_id)) {
          p.DrawImage(*img, ex, ey, ew, eh);
          if (!el.stroke_rgb.empty()) p.StrokeRect(ex, ey, ew, eh, ParseRgbHex(el.stroke_rgb), 1.5);
        } else {
          p.FillRect(ex, ey, ew, eh, {0.94, 0.96, 0.98});
          p.StrokeRect(ex, ey, ew, eh, {0.76, 0.80, 0.86}, 0.8);
          p.DrawText(ctx, ex + 10.0, ey + eh * 0.5,
                     el.alt_text.empty() ? "[Slide Picture]" : el.alt_text, 10.0, {0.42, 0.46, 0.52});
        }
        continue;
      }
      if (el.kind == SlideElementKind::Shape || el.shape_kind != SlideShapeKind::None) {
        DrawSlideShapeToPdf(p, el, ex, ey, ew, eh);
      } else if (!el.fill_rgb.empty()) {
        p.FillRect(ex, ey, ew, eh, ParseRgbHex(el.fill_rgb));
      }
      if (!el.paragraphs.empty()) {
        const bool is_title = (el.kind == SlideElementKind::Title);
        const double base_pt = el.font_size_pt.value_or(is_title ? 28.0 : (el.kind == SlideElementKind::Subtitle ? 18.0 : 15.0));
        const PdfRgb fg = !el.text_rgb.empty() ? ParseRgbHex(el.text_rgb) : default_ink;
        double ty = ey + base_pt + 8.0;
        for (const auto& para : el.paragraphs) {
          std::string t = para.PlainText();
          if (para.list.has_value()) t = "\xE2\x80\xA2 " + t;
          const bool b = is_title || (!para.runs.empty() && para.runs.front().bold);
          const bool it = !para.runs.empty() && para.runs.front().italic;
          for (const auto& line : WrapTextLines(ctx, t, ew - 16.0, base_pt, b)) {
            if (ty > ey + eh) break;
            double lx = ex + 8.0;
            const ParagraphAlign al = (para.align != ParagraphAlign::Default) ? para.align : el.align;
            const double lw = ctx.MeasureTextWidthPt(line, base_pt, b);
            if (al == ParagraphAlign::Center) lx = ex + (ew - lw) * 0.5;
            else if (al == ParagraphAlign::Right) lx = ex + ew - lw - 8.0;
            p.DrawText(ctx, lx, ty, line, base_pt, fg, b, it);
            ty += base_pt * 1.38;
          }
        }
      }
    }

    if (opt.include_headers_footers) {
      if (!pres.master.logo_text.empty()) {
        p.DrawText(ctx, sw - 140.0, 26.0, pres.master.logo_text, 10.0, accent, true);
      }
      if (!pres.master.footer_text.empty()) {
        p.DrawText(ctx, 32.0, sh - 16.0, pres.master.footer_text, 9.5, {0.48, 0.52, 0.58});
      }
      if (pres.master.show_slide_number) {
        p.DrawText(ctx, sw - 48.0, sh - 16.0, std::to_string(si + 1), 9.5, {0.48, 0.52, 0.58}, true);
      }
    }
  }
}

Bytes SerializePdfDocument(PdfRenderContext& ctx,
                           const std::vector<PdfPage>& pages,
                           const std::vector<PdfBookmark>& bookmarks) {
  std::vector<std::string> objects;
  auto add_obj = [&](std::string body) -> std::size_t {
    objects.push_back(std::move(body));
    return objects.size();
  };

  const std::size_t catalog_id = add_obj("");
  const std::size_t pages_id = add_obj("");
  const std::size_t f1_id = add_obj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>");
  const std::size_t f2_id = add_obj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>");
  const std::size_t f3_id = add_obj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique /Encoding /WinAnsiEncoding >>");
  const std::size_t f4_id = add_obj("<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>");

  // Helper to emit a HarfBuzz-subsetted Type0 CIDFontType2 font object
  auto emit_subset_cid_font = [&](const internal::PdfTrueTypeFont& ttf, std::string_view ps_name) -> std::size_t {
    if (!ttf.HasUsedGlyphs()) return 0;
    auto subset = ttf.BuildSubset();
    if (!subset) return 0;
    const auto comp_ttf = internal::FlateCompress(subset->ttf_binary);
    const std::string& ttf_payload = comp_ttf ? *comp_ttf : subset->ttf_binary;
    std::ostringstream ff2;
    ff2 << "<< /Length " << ttf_payload.size()
        << " /Length1 " << subset->ttf_binary.size()
        << (comp_ttf ? " /Filter /FlateDecode" : "")
        << " >>\nstream\n" << ttf_payload << "\nendstream";
    const std::size_t ff2_id = add_obj(ff2.str());

    const auto comp_cmap = internal::FlateCompress(subset->tounicode_cmap);
    const std::string& cmap_payload = comp_cmap ? *comp_cmap : subset->tounicode_cmap;
    std::ostringstream tu;
    tu << "<< /Length " << cmap_payload.size()
       << (comp_cmap ? " /Filter /FlateDecode" : "")
       << " >>\nstream\n" << cmap_payload << "\nendstream";
    const std::size_t tu_id = add_obj(tu.str());

    std::ostringstream fd;
    fd << "<< /Type /FontDescriptor /FontName /" << ps_name << " /Flags 32"
       << " /FontBBox [" << subset->bbox[0] << ' ' << subset->bbox[1] << ' '
       << subset->bbox[2] << ' ' << subset->bbox[3] << "]"
       << " /ItalicAngle 0 /Ascent " << subset->ascent << " /Descent " << subset->descent
       << " /CapHeight " << subset->cap_height << " /StemV 80"
       << " /FontFile2 " << ff2_id << " 0 R >>";
    const std::size_t fd_id = add_obj(fd.str());

    std::ostringstream cid;
    cid << "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /" << ps_name
        << " /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >>"
        << " /FontDescriptor " << fd_id << " 0 R"
        << " /CIDToGIDMap /Identity /DW 1000 /W " << subset->widths_array << " >>";
    const std::size_t cid_id = add_obj(cid.str());

    std::ostringstream t0;
    t0 << "<< /Type /Font /Subtype /Type0 /BaseFont /" << ps_name
       << " /Encoding /Identity-H /DescendantFonts [" << cid_id << " 0 R]"
       << " /ToUnicode " << tu_id << " 0 R >>";
    return add_obj(t0.str());
  };

  // Optional /F5 CJK Type0 CIDFontType2 + /FM1..N MicroTeX Computer Modern Math CIDFontType2 subsets
  const std::size_t f5_id = emit_subset_cid_font(ctx.cjk_font, "HUXCJK+UnicodeSans");
  std::vector<std::pair<std::string, std::size_t>> math_font_ids;
  for (const auto& [fkey, entry] : ctx.math_fonts) {
    const std::size_t oid = emit_subset_cid_font(entry.second, "HUXMTH+" + entry.first);
    if (oid > 0) math_font_ids.emplace_back(entry.first, oid);
  }

  // Embedded Image XObjects (JPEG /DCTDecode & PNG /FlateDecode + optional /SMask)
  std::vector<std::pair<std::string, std::size_t>> xobj_entries;
  for (const auto& img : ctx.images) {
    std::size_t smask_id = 0;
    if (img.smask_stream) {
      std::ostringstream sm;
      sm << "<< /Type /XObject /Subtype /Image /Width " << img.width << " /Height " << img.height
         << " /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode"
         << " /Length " << img.smask_stream->size() << " >>\nstream\n"
         << *img.smask_stream << "\nendstream";
      smask_id = add_obj(sm.str());
    }
    std::ostringstream im;
    im << "<< /Type /XObject /Subtype /Image /Width " << img.width << " /Height " << img.height
       << " /ColorSpace " << img.color_space << " /BitsPerComponent " << img.bits_per_component
       << " /Filter " << img.filter;
    if (!img.decode_parms.empty()) im << " /DecodeParms " << img.decode_parms;
    if (smask_id > 0) im << " /SMask " << smask_id << " 0 R";
    im << " /Length " << img.stream_data.size() << " >>\nstream\n"
       << img.stream_data << "\nendstream";
    xobj_entries.emplace_back(img.name, add_obj(im.str()));
  }

  std::ostringstream res_dict;
  res_dict << "<< /Font << /F1 " << f1_id << " 0 R /F2 " << f2_id
           << " 0 R /F3 " << f3_id << " 0 R /F4 " << f4_id << " 0 R";
  if (f5_id > 0) res_dict << " /F5 " << f5_id << " 0 R";
  for (const auto& [alias, oid] : math_font_ids) res_dict << " /" << alias << ' ' << oid << " 0 R";
  res_dict << " >>";
  if (!xobj_entries.empty()) {
    res_dict << " /XObject <<";
    for (const auto& [name, oid] : xobj_entries) res_dict << " /" << name << ' ' << oid << " 0 R";
    res_dict << " >>";
  }
  res_dict << " >>";
  const std::string shared_resources = res_dict.str();

  std::vector<std::size_t> page_ids;
  page_ids.reserve(pages.size());
  for (const auto& pg : pages) {
    const std::string raw_content = pg.stream.str();
    const auto comp = (raw_content.size() > 128) ? internal::FlateCompress(raw_content) : std::nullopt;
    const bool use_comp = comp.has_value() && comp->size() < raw_content.size();
    const std::string& payload = use_comp ? *comp : raw_content;
    std::ostringstream cs;
    cs << "<< /Length " << payload.size() << (use_comp ? " /Filter /FlateDecode" : "")
       << " >>\nstream\n" << payload << (use_comp ? "\nendstream" : "endstream");
    const std::size_t content_id = add_obj(cs.str());

    std::ostringstream po;
    po << "<< /Type /Page /Parent " << pages_id << " 0 R"
       << " /MediaBox [0 0 " << FmtNum(pg.width_pt) << ' ' << FmtNum(pg.height_pt) << "]"
       << " /Resources " << shared_resources
       << " /Contents " << content_id << " 0 R >>";
    page_ids.push_back(add_obj(po.str()));
  }

  {
    std::ostringstream ps;
    ps << "<< /Type /Pages /Count " << page_ids.size() << " /Kids [";
    for (std::size_t pid : page_ids) ps << pid << " 0 R ";
    ps << "] >>";
    objects[pages_id - 1] = ps.str();
  }

  std::size_t outlines_id = 0;
  if (!bookmarks.empty() && !page_ids.empty()) {
    outlines_id = add_obj("");
    std::vector<std::size_t> item_ids;
    item_ids.reserve(bookmarks.size());
    for (std::size_t i = 0; i < bookmarks.size(); ++i) item_ids.push_back(add_obj(""));

    for (std::size_t i = 0; i < bookmarks.size(); ++i) {
      const auto& bm = bookmarks[i];
      const std::size_t pid = page_ids[std::min(bm.page_index, page_ids.size() - 1)];
      const double y_pdf = pages[std::min(bm.page_index, pages.size() - 1)].Y(bm.y_top_pt);
      std::ostringstream bo;
      bo << "<< /Title " << PdfUtf16BeHex(bm.title)
         << " /Parent " << outlines_id << " 0 R"
         << " /Dest [" << pid << " 0 R /XYZ 0 " << FmtNum(y_pdf) << " null]";
      if (i > 0) bo << " /Prev " << item_ids[i - 1] << " 0 R";
      if (i + 1 < bookmarks.size()) bo << " /Next " << item_ids[i + 1] << " 0 R";
      bo << " >>";
      objects[item_ids[i] - 1] = bo.str();
    }
    std::ostringstream ol;
    ol << "<< /Type /Outlines /First " << item_ids.front() << " 0 R /Last " << item_ids.back()
       << " 0 R /Count " << item_ids.size() << " >>";
    objects[outlines_id - 1] = ol.str();
  }

  std::ostringstream info;
  info << "<< /Producer " << PdfUtf16BeHex("HuxerUI::Office Vector PDF Engine")
       << " /Title " << PdfUtf16BeHex(ctx.doc.Metadata().title.empty() ? "Untitled" : ctx.doc.Metadata().title);
  if (!ctx.doc.Metadata().creator.empty()) {
    info << " /Author " << PdfUtf16BeHex(ctx.doc.Metadata().creator);
  }
  info << " >>";
  const std::size_t info_id = add_obj(info.str());

  {
    std::ostringstream cat;
    cat << "<< /Type /Catalog /Pages " << pages_id << " 0 R";
    if (outlines_id > 0) cat << " /Outlines " << outlines_id << " 0 R /PageMode /UseOutlines";
    cat << " >>";
    objects[catalog_id - 1] = cat.str();
  }

  std::string out = "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n";
  std::vector<std::size_t> offsets;
  offsets.reserve(objects.size() + 1);
  offsets.push_back(0);
  for (std::size_t i = 0; i < objects.size(); ++i) {
    offsets.push_back(out.size());
    out += std::to_string(i + 1) + " 0 obj\n" + objects[i] + "\nendobj\n";
  }

  const std::size_t xref_offset = out.size();
  out += "xref\n0 " + std::to_string(objects.size() + 1) + "\n";
  out += "0000000000 65535 f \n";
  for (std::size_t i = 1; i < offsets.size(); ++i) {
    char line[32];
    std::snprintf(line, sizeof(line), "%010zu 00000 n \n", offsets[i]);
    out += line;
  }
  out += "trailer\n<< /Size " + std::to_string(objects.size() + 1) +
         " /Root " + std::to_string(catalog_id) + " 0 R" +
         " /Info " + std::to_string(info_id) + " 0 R >>\n" +
         "startxref\n" + std::to_string(xref_offset) + "\n%%EOF\n";

  Bytes bytes(out.size());
  std::memcpy(bytes.data(), out.data(), out.size());
  return bytes;
}

} // namespace

OfficeResult<Bytes> OfficeExporter::ToPdf(const OfficeDocument& doc, PdfExportOptions options) {
  PdfRenderContext ctx{.doc = doc};
  if (options.embed_cjk_font) {
    (void)ctx.cjk_font.Load(options.font_path);
  }
  std::vector<PdfPage> pages;
  std::vector<PdfBookmark> bookmarks;

  if (const WordDocument* w = doc.AsWord()) {
    RenderWordToPdfPages(ctx, *w, options, pages, bookmarks);
  } else if (const Workbook* wb = doc.AsWorkbook()) {
    RenderWorkbookToPdfPages(ctx, *wb, options, pages, bookmarks);
  } else if (const Presentation* pres = doc.AsPresentation()) {
    RenderPresentationToPdfPages(ctx, *pres, options, pages, bookmarks);
  } else {
    return OfficeResult<Bytes>::Failure(OfficeError{
        .code = OfficeErrorCode::InvalidArgument,
        .message = "Unsupported document format for PDF export",
    });
  }

  if (pages.empty()) {
    pages.emplace_back();
    pages.back().width_pt = options.landscape ? options.page_height_pt : options.page_width_pt;
    pages.back().height_pt = options.landscape ? options.page_width_pt : options.page_height_pt;
  }
  return OfficeResult<Bytes>::Success(SerializePdfDocument(ctx, pages, bookmarks));
}

OfficeResult<void> OfficeExporter::ExportPdf(const OfficeDocument& doc,
                                             const File& destination,
                                             PdfExportOptions options) {
  auto pdf = ToPdf(doc, options);
  if (!pdf.Succeeded()) return OfficeResult<void>::Failure(pdf.Error());

  const std::filesystem::path target = destination.Path();
  std::error_code ec;
  if (target.has_parent_path()) std::filesystem::create_directories(target.parent_path(), ec);
  const auto tick = std::chrono::steady_clock::now().time_since_epoch().count();
  const std::filesystem::path tmp = target.parent_path() /
      (target.filename().string() + ".huxpdf." + std::to_string(tick) + ".tmp");
  {
    std::ofstream ofs(tmp, std::ios::binary | std::ios::trunc);
    if (!ofs) {
      return OfficeResult<void>::Failure(OfficeError{
          .code = OfficeErrorCode::IoError,
          .message = "Failed to open temporary file for PDF export",
      });
    }
    if (!pdf.Value().empty()) {
      ofs.write(reinterpret_cast<const char*>(pdf.Value().data()),
                static_cast<std::streamsize>(pdf.Value().size()));
    }
    ofs.flush();
    if (!ofs.good()) {
      std::filesystem::remove(tmp, ec);
      return OfficeResult<void>::Failure(OfficeError{
          .code = OfficeErrorCode::IoError,
          .message = "Failed writing PDF bytes",
      });
    }
  }
  std::filesystem::rename(tmp, target, ec);
  if (ec) {
    std::filesystem::copy_file(tmp, target, std::filesystem::copy_options::overwrite_existing, ec);
    std::error_code rm_ec;
    std::filesystem::remove(tmp, rm_ec);
    if (ec) {
      return OfficeResult<void>::Failure(OfficeError{
          .code = OfficeErrorCode::IoError,
          .message = "Failed committing exported PDF file: " + ec.message(),
      });
    }
  }
  return OfficeResult<void>::Success();
}

} // namespace huxerui::office
