#include <huxerui/office/export.h>

#include "internal/microtex_backend.h"
#include "internal/opc.h"
#include "internal/pdf_assets.h"
#include "internal/text_util.h"

#include <mbedtls/aes.h>
#include <mbedtls/ctr_drbg.h>
#include <mbedtls/entropy.h>
#include <mbedtls/md.h>
#include <mbedtls/platform_util.h>

#if defined(_MSC_VER)
#pragma warning(push)
#pragma warning(disable : 4996)
#endif
#define STB_IMAGE_WRITE_IMPLEMENTATION
#include <stb_image_write.h>
#if defined(_MSC_VER)
#pragma warning(pop)
#endif

#include <algorithm>
#include <array>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <filesystem>
#include <fstream>
#include <iomanip>
#include <random>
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
  internal::PdfTrueTypeFont latin_regular;
  internal::PdfTrueTypeFont latin_bold;
  internal::PdfTrueTypeFont latin_italic;
  internal::PdfTrueTypeFont latin_mono;
  std::map<std::string, std::pair<std::string, internal::PdfTrueTypeFont>> math_fonts;
  std::vector<internal::PdfImageAsset> images;
  std::unordered_map<std::string, std::size_t> media_to_index;

  internal::PdfTrueTypeFont* LatinFontFor(bool bold, bool italic, bool mono, const char*& out_alias) {
    if (mono && latin_mono.Loaded()) { out_alias = "/F9"; return &latin_mono; }
    if (bold && latin_bold.Loaded()) { out_alias = "/F7"; return &latin_bold; }
    if (italic && latin_italic.Loaded()) { out_alias = "/F8"; return &latin_italic; }
    if (latin_regular.Loaded()) { out_alias = "/F6"; return &latin_regular; }
    return nullptr;
  }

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

struct PdfLinkAnnot {
  double x1 = 0.0;
  double y1 = 0.0; // PDF bottom-up y
  double x2 = 0.0;
  double y2 = 0.0; // PDF bottom-up y
  std::string uri;
  std::string dest_title; // internal GoTo target matched against bookmarks
};

struct PdfPage {
  double width_pt = 595.3;
  double height_pt = 841.9;
  std::ostringstream stream;
  std::vector<PdfLinkAnnot> links;

  double Y(double y_td) const { return height_pt - y_td; }

  void AddUriLink(double x, double y_td, double w, double h, std::string uri) {
    if (uri.empty() || w <= 0.5 || h <= 0.5) return;
    links.push_back(PdfLinkAnnot{x, Y(y_td + h), x + w, Y(y_td), std::move(uri), {}});
  }

  void AddInternalLink(double x, double y_td, double w, double h, std::string dest_title) {
    if (dest_title.empty() || w <= 0.5 || h <= 0.5) return;
    links.push_back(PdfLinkAnnot{x, Y(y_td + h), x + w, Y(y_td), {}, std::move(dest_title)});
  }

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
    const char* latin_alias = nullptr;
    if (auto* lttf = ctx.LatinFontFor(bold, italic, mono, latin_alias)) {
      const std::string hex = lttf->EncodeHexString(text);
      SetFill(color);
      stream << "BT " << latin_alias << ' ' << FmtNum(font_pt) << " Tf "
             << FmtNum(x) << ' ' << FmtNum(Y(baseline_td)) << " Td "
             << hex << " Tj ET\n";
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
  const bool has_sec = ch.HasSecondaryAxis();
  const double plot_x = x + 36.0;
  const double plot_y = y + 28.0;
  const double plot_w = std::max(40.0, w - (has_sec ? 78.0 : 52.0));
  const double plot_h = std::max(40.0, h - 54.0);

  if ((ch.kind == ChartKind::Pie || ch.kind == ChartKind::Doughnut) && !ch.IsComboOrDualAxis()) {
    const auto& vals = *all_series.front();
    double sum = 0.0;
    for (double v : vals) if (std::isfinite(v) && v > 0.0) sum += v;
    if (!std::isfinite(sum) || sum <= 1e-9) return;
    const double r = std::min(plot_w, plot_h) * 0.42;
    const double cx = plot_x + plot_w * 0.38;
    const double cy = plot_y + plot_h * 0.5;
    double angle = -kPi * 0.5;
    for (std::size_t i = 0; i < vals.size(); ++i) {
      const double safe_v = (std::isfinite(vals[i]) && vals[i] > 0.0) ? vals[i] : 0.0;
      const double frac = std::clamp(safe_v / sum, 0.0, 1.0);
      const double span = frac * 2.0 * kPi;
      std::vector<std::pair<double, double>> poly;
      poly.emplace_back(cx, cy);
      const int steps = std::clamp(static_cast<int>(std::ceil(span / 0.2)), 6, 96);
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
    if (ch.kind == ChartKind::Doughnut) {
      const double hr = r * 0.52;
      page.DrawEllipse(cx - hr, cy - hr, hr * 2.0, hr * 2.0, PdfRgb{0.985, 0.99, 0.995}, std::nullopt);
    }
    return;
  }

  if (ch.kind == ChartKind::Radar && !ch.IsComboOrDualAxis()) {
    std::size_t n = std::max(ch.categories.size(), ch.values.size());
    for (const auto& es : ch.extra_series) n = std::max(n, es.values.size());
    if (n < 3) return;
    double rmax = 1.0;
    for (const auto* sv : all_series) {
      for (double v : *sv) if (std::isfinite(v)) rmax = std::max(rmax, std::fabs(v));
    }
    const double cx = plot_x + plot_w * 0.5;
    const double cy = plot_y + plot_h * 0.52;
    const double rad = std::min(plot_w, plot_h) * 0.38;
    for (int ring = 1; ring <= 4; ++ring) {
      const double rr = rad * (static_cast<double>(ring) / 4.0);
      std::vector<std::pair<double, double>> web;
      for (std::size_t i = 0; i < n; ++i) {
        const double a = -kPi * 0.5 + 2.0 * kPi * static_cast<double>(i) / static_cast<double>(n);
        web.emplace_back(cx + std::cos(a) * rr, cy + std::sin(a) * rr);
      }
      page.FillAndStrokePolygon(web, std::nullopt, PdfRgb{0.84, 0.87, 0.91}, 0.5);
    }
    for (std::size_t i = 0; i < n; ++i) {
      const double a = -kPi * 0.5 + 2.0 * kPi * static_cast<double>(i) / static_cast<double>(n);
      page.DrawLine(cx, cy, cx + std::cos(a) * rad, cy + std::sin(a) * rad, {0.84, 0.87, 0.91}, 0.5);
      if (i < ch.categories.size()) {
        page.DrawText(ctx, cx + std::cos(a) * (rad + 10.0) - 14.0, cy + std::sin(a) * (rad + 10.0) + 3.0,
                      ch.categories[i], 7.5, {0.35, 0.40, 0.46});
      }
    }
    for (std::size_t si = 0; si < all_series.size(); ++si) {
      const auto& vals = *all_series[si];
      std::vector<std::pair<double, double>> poly;
      for (std::size_t i = 0; i < n; ++i) {
        const double v = (i < vals.size() && std::isfinite(vals[i]) && vals[i] > 0.0) ? vals[i] : 0.0;
        const double rr = rad * std::clamp(v / rmax, 0.0, 1.0);
        const double a = -kPi * 0.5 + 2.0 * kPi * static_cast<double>(i) / static_cast<double>(n);
        poly.emplace_back(cx + std::cos(a) * rr, cy + std::sin(a) * rr);
      }
      const PdfRgb col = kSeriesPalette[si % 6];
      const PdfRgb tint{col.r * 0.22 + 0.78, col.g * 0.22 + 0.78, col.b * 0.22 + 0.78};
      page.FillAndStrokePolygon(poly, tint, col, 1.4);
    }
    return;
  }

  double max_val = 1.0;
  double max_sec_val = 1.0;
  std::size_t cat_count = ch.categories.size();
  struct PdfSeriesItem {
    const std::vector<double>* vals = nullptr;
    ChartKind kind = ChartKind::Bar;
    bool secondary = false;
    PdfRgb color{};
  };
  std::vector<PdfSeriesItem> pitems;
  if (!ch.values.empty()) {
    cat_count = std::max(cat_count, ch.values.size());
    for (double v : ch.values) max_val = std::max(max_val, std::fabs(v));
    pitems.push_back(PdfSeriesItem{&ch.values, ch.EffectivePrimaryKind(), false, kSeriesPalette[0]});
  }
  for (std::size_t i = 0; i < ch.extra_series.size(); ++i) {
    const auto& es = ch.extra_series[i];
    if (es.values.empty()) continue;
    cat_count = std::max(cat_count, es.values.size());
    for (double v : es.values) {
      if (es.secondary_axis) max_sec_val = std::max(max_sec_val, std::fabs(v));
      else max_val = std::max(max_val, std::fabs(v));
    }
    pitems.push_back(PdfSeriesItem{&es.values, ch.EffectiveExtraSeriesKind(i), es.secondary_axis,
                                   kSeriesPalette[(i + 1) % 6]});
  }
  if (cat_count == 0) return;

  for (int g = 0; g <= 4; ++g) {
    const double gy = plot_y + plot_h * (static_cast<double>(g) / 4.0);
    page.DrawLine(plot_x, gy, plot_x + plot_w, gy, {0.88, 0.90, 0.93}, 0.5);
  }
  page.DrawLine(plot_x, plot_y, plot_x, plot_y + plot_h, {0.55, 0.60, 0.66}, 0.8);
  page.DrawLine(plot_x, plot_y + plot_h, plot_x + plot_w, plot_y + plot_h, {0.55, 0.60, 0.66}, 0.8);
  if (has_sec) {
    page.DrawLine(plot_x + plot_w, plot_y, plot_x + plot_w, plot_y + plot_h, {0.55, 0.60, 0.66}, 0.8);
  }

  const double slot_w = plot_w / static_cast<double>(cat_count);
  auto scale_of = [&](bool sec) { return sec ? max_sec_val : max_val; };

  // Area series
  for (const auto& item : pitems) {
    if (item.kind != ChartKind::Area || item.vals->size() < 2) continue;
    const auto& vals = *item.vals;
    const double mv = scale_of(item.secondary);
    std::vector<std::pair<double, double>> poly;
    poly.reserve(vals.size() + 2);
    poly.emplace_back(plot_x + 0.5 * slot_w, plot_y + plot_h);
    for (std::size_t i = 0; i < vals.size(); ++i) {
      const double px = plot_x + (static_cast<double>(i) + 0.5) * slot_w;
      const double py = plot_y + plot_h * (1.0 - std::clamp(vals[i] / mv, 0.0, 1.0));
      poly.emplace_back(px, py);
    }
    poly.emplace_back(plot_x + (static_cast<double>(vals.size() - 1) + 0.5) * slot_w, plot_y + plot_h);
    const PdfRgb tint{item.color.r * 0.25 + 0.75, item.color.g * 0.25 + 0.75, item.color.b * 0.25 + 0.75};
    page.FillAndStrokePolygon(poly, tint, std::nullopt);
  }
  // Bar series
  std::vector<const PdfSeriesItem*> bars;
  for (const auto& item : pitems) {
    if (item.kind != ChartKind::Line && item.kind != ChartKind::Area && item.kind != ChartKind::Scatter) {
      bars.push_back(&item);
    }
  }
  if (!bars.empty()) {
    if (ch.horizontal_bars && !ch.IsComboOrDualAxis()) {
      const double cat_h = plot_h / static_cast<double>(cat_count);
      const double bh = std::max(4.0, (cat_h * 0.72) / static_cast<double>(bars.size()));
      for (std::size_t bi = 0; bi < bars.size(); ++bi) {
        const auto& vals = *bars[bi]->vals;
        for (std::size_t i = 0; i < vals.size(); ++i) {
          const double bw = plot_w * std::clamp(vals[i] / max_val, 0.0, 1.0);
          const double by = plot_y + static_cast<double>(i) * cat_h + cat_h * 0.14 + static_cast<double>(bi) * bh;
          page.FillRect(plot_x, by, bw, std::max(1.5, bh - 1.5), bars[bi]->color);
          if (ch.show_data_labels) {
            char dbuf[32];
            std::snprintf(dbuf, sizeof(dbuf), "%.4g", vals[i]);
            page.DrawText(ctx, plot_x + bw + 3.0, by + bh * 0.7, dbuf, 7.0, {0.25, 0.30, 0.36});
          }
        }
      }
    } else if (ch.stacked && !ch.IsComboOrDualAxis()) {
      double stack_max = 1.0;
      std::vector<double> totals(cat_count, 0.0);
      for (const auto* b : bars) {
        for (std::size_t i = 0; i < b->vals->size(); ++i) totals[i] += std::max(0.0, (*b->vals)[i]);
      }
      for (double t : totals) stack_max = std::max(stack_max, t);
      const double bw = std::max(6.0, slot_w * 0.64);
      std::vector<double> acc(cat_count, 0.0);
      for (const auto* b : bars) {
        const auto& vals = *b->vals;
        for (std::size_t i = 0; i < vals.size(); ++i) {
          const double v = std::max(0.0, vals[i]);
          const double denom = ch.percent_stacked ? std::max(1e-9, totals[i]) : stack_max;
          const double y0 = plot_y + plot_h * (1.0 - std::clamp(acc[i] / denom, 0.0, 1.0));
          acc[i] += v;
          const double y1 = plot_y + plot_h * (1.0 - std::clamp(acc[i] / denom, 0.0, 1.0));
          const double bx = plot_x + static_cast<double>(i) * slot_w + (slot_w - bw) * 0.5;
          page.FillRect(bx, y1, bw, std::max(1.0, y0 - y1), b->color);
        }
      }
    } else {
      const double bar_w = std::max(4.0, (slot_w * 0.72) / static_cast<double>(bars.size()));
      for (std::size_t bi = 0; bi < bars.size(); ++bi) {
        const auto& vals = *bars[bi]->vals;
        const double mv = scale_of(bars[bi]->secondary);
        for (std::size_t i = 0; i < vals.size(); ++i) {
          const double bh = plot_h * std::clamp(vals[i] / mv, 0.0, 1.0);
          const double bx = plot_x + static_cast<double>(i) * slot_w + slot_w * 0.14 + static_cast<double>(bi) * bar_w;
          page.FillRect(bx, plot_y + plot_h - bh, bar_w - 1.5, bh, bars[bi]->color);
          if (ch.show_data_labels) {
            char dbuf[32];
            std::snprintf(dbuf, sizeof(dbuf), "%.4g", vals[i]);
            page.DrawText(ctx, bx, plot_y + plot_h - bh - 3.0, dbuf, 7.0, {0.25, 0.30, 0.36});
          }
        }
      }
    }
  }
  // Line & Scatter series
  for (const auto& item : pitems) {
    if (item.kind != ChartKind::Line && item.kind != ChartKind::Area && item.kind != ChartKind::Scatter) continue;
    const auto& vals = *item.vals;
    const double mv = scale_of(item.secondary);
    if (item.kind == ChartKind::Line || item.kind == ChartKind::Area) {
      for (std::size_t i = 0; i + 1 < vals.size(); ++i) {
        const double x1 = plot_x + (static_cast<double>(i) + 0.5) * slot_w;
        const double y1 = plot_y + plot_h * (1.0 - std::clamp(vals[i] / mv, 0.0, 1.0));
        const double x2 = plot_x + (static_cast<double>(i + 1) + 0.5) * slot_w;
        const double y2 = plot_y + plot_h * (1.0 - std::clamp(vals[i + 1] / mv, 0.0, 1.0));
        page.DrawLine(x1, y1, x2, y2, item.color, 1.8);
      }
    }
    if (item.kind == ChartKind::Scatter || (item.kind == ChartKind::Line && ch.IsComboOrDualAxis())) {
      for (std::size_t i = 0; i < vals.size(); ++i) {
        const double px = plot_x + (static_cast<double>(i) + 0.5) * slot_w;
        const double py = plot_y + plot_h * (1.0 - std::clamp(vals[i] / mv, 0.0, 1.0));
        page.DrawEllipse(px - 2.5, py - 2.5, 5.0, 5.0, item.color, PdfRgb{1.0, 1.0, 1.0}, 0.6);
      }
    }
  }
  if (ch.show_trendline && ch.values.size() >= 2 && !ch.horizontal_bars && !ch.stacked) {
    double sx = 0.0, sy = 0.0, sxx = 0.0, sxy = 0.0;
    std::size_t cnt = 0;
    for (std::size_t i = 0; i < ch.values.size(); ++i) {
      if (!std::isfinite(ch.values[i])) continue;
      const double xi = static_cast<double>(i);
      sx += xi; sy += ch.values[i]; sxx += xi * xi; sxy += xi * ch.values[i];
      ++cnt;
    }
    const double denom = static_cast<double>(cnt) * sxx - sx * sx;
    if (cnt >= 2 && std::fabs(denom) > 1e-12) {
      const double slope = (static_cast<double>(cnt) * sxy - sx * sy) / denom;
      const double intercept = (sy - slope * sx) / static_cast<double>(cnt);
      const double y0 = plot_y + plot_h * (1.0 - std::clamp(intercept / max_val, 0.0, 1.0));
      const double y1 = plot_y + plot_h * (1.0 - std::clamp((intercept + slope * static_cast<double>(ch.values.size() - 1)) / max_val, 0.0, 1.0));
      page.DrawLine(plot_x + 0.5 * slot_w, y0,
                    plot_x + (static_cast<double>(ch.values.size() - 1) + 0.5) * slot_w, y1,
                    kSeriesPalette[0], 1.2, true);
    }
  }
  for (std::size_t i = 0; i < ch.categories.size(); ++i) {
    const double lx = plot_x + static_cast<double>(i) * slot_w + 2.0;
    page.DrawText(ctx, lx, plot_y + plot_h + 12.0, ch.categories[i], 8.0, {0.35, 0.40, 0.46});
  }
}

void DrawCustomPathsToPdf(PdfPage& page, const SlideElement& el, double x, double y, double w, double h) {
  const std::optional<PdfRgb> fill = !el.fill_rgb.empty()
      ? std::optional<PdfRgb>(ParseRgbHex(el.fill_rgb))
      : std::nullopt;
  const std::optional<PdfRgb> stroke = !el.stroke_rgb.empty()
      ? std::optional<PdfRgb>(ParseRgbHex(el.stroke_rgb))
      : (!el.borderless ? std::optional<PdfRgb>(PdfRgb{0.35, 0.42, 0.52}) : std::nullopt);
  for (const auto& gp : el.custom_paths) {
    const double sx = w / std::max(1.0, gp.width);
    const double sy = h / std::max(1.0, gp.height);
    const bool do_fill = gp.fill && fill.has_value();
    const bool do_stroke = gp.stroke && stroke.has_value();
    if (!do_fill && !do_stroke) continue;
    page.stream << "q\n";
    if (do_fill) page.SetFill(*fill);
    if (do_stroke) {
      page.SetStroke(*stroke);
      page.SetLineWidth(1.2);
      if (el.dashed_stroke) page.stream << "[4 3] 0 d\n";
    }
    double cur_x = x, cur_y = y;
    for (const auto& cmd : gp.commands) {
      switch (cmd.op) {
        case CustomPathOp::MoveTo:
          cur_x = x + cmd.x * sx;
          cur_y = y + cmd.y * sy;
          page.stream << FmtNum(cur_x) << ' ' << FmtNum(page.Y(cur_y)) << " m\n";
          break;
        case CustomPathOp::LineTo:
          cur_x = x + cmd.x * sx;
          cur_y = y + cmd.y * sy;
          page.stream << FmtNum(cur_x) << ' ' << FmtNum(page.Y(cur_y)) << " l\n";
          break;
        case CustomPathOp::CubicTo: {
          const double p1x = x + cmd.x1 * sx, p1y = y + cmd.y1 * sy;
          const double p2x = x + cmd.x2 * sx, p2y = y + cmd.y2 * sy;
          cur_x = x + cmd.x * sx;
          cur_y = y + cmd.y * sy;
          page.stream << FmtNum(p1x) << ' ' << FmtNum(page.Y(p1y)) << ' '
                      << FmtNum(p2x) << ' ' << FmtNum(page.Y(p2y)) << ' '
                      << FmtNum(cur_x) << ' ' << FmtNum(page.Y(cur_y)) << " c\n";
          break;
        }
        case CustomPathOp::QuadTo: {
          const double qx = x + cmd.x1 * sx, qy = y + cmd.y1 * sy;
          const double ex = x + cmd.x * sx, ey = y + cmd.y * sy;
          const double c1x = cur_x + (2.0 / 3.0) * (qx - cur_x), c1y = cur_y + (2.0 / 3.0) * (qy - cur_y);
          const double c2x = ex + (2.0 / 3.0) * (qx - ex), c2y = ey + (2.0 / 3.0) * (qy - ey);
          cur_x = ex; cur_y = ey;
          page.stream << FmtNum(c1x) << ' ' << FmtNum(page.Y(c1y)) << ' '
                      << FmtNum(c2x) << ' ' << FmtNum(page.Y(c2y)) << ' '
                      << FmtNum(cur_x) << ' ' << FmtNum(page.Y(cur_y)) << " c\n";
          break;
        }
        case CustomPathOp::ArcTo: {
          if (!std::isfinite(cmd.x) || !std::isfinite(cmd.y) || !std::isfinite(cmd.x1) || !std::isfinite(cmd.y1)) break;
          const double rx = std::max(0.5, cmd.x * sx);
          const double ry = std::max(0.5, cmd.y * sy);
          const double sweep_deg = std::clamp(cmd.y1, -720.0, 720.0);
          const double st = cmd.x1 * kPi / 180.0;
          const double sw = sweep_deg * kPi / 180.0;
          const double acx = cur_x - rx * std::cos(st);
          const double acy = cur_y - ry * std::sin(st);
          const int segs = std::clamp(static_cast<int>(std::ceil(std::fabs(sweep_deg) / 15.0)), 6, 96);
          for (int si = 1; si <= segs; ++si) {
            const double a = st + sw * (static_cast<double>(si) / static_cast<double>(segs));
            cur_x = acx + rx * std::cos(a);
            cur_y = acy + ry * std::sin(a);
            page.stream << FmtNum(cur_x) << ' ' << FmtNum(page.Y(cur_y)) << " l\n";
          }
          break;
        }
        case CustomPathOp::Close:
          page.stream << "h\n";
          break;
      }
    }
    if (do_fill && do_stroke) page.stream << "B\n";
    else if (do_fill) page.stream << "f\n";
    else page.stream << "S\n";
    page.stream << "Q\n";
  }
}

void DrawLinearGradientRectToPdf(PdfPage& page, double x, double y, double w, double h,
                                 const PdfRgb& c0, const PdfRgb& c1, double angle_deg) {
  if (w <= 0.1 || h <= 0.1) return;
  const double rad = angle_deg * (kPi / 180.0);
  const double dx = std::cos(rad);
  const double dy = std::sin(rad);
  const double cx = x + w * 0.5;
  const double cy = y + h * 0.5;
  const double diag = std::hypot(w, h);
  constexpr int kSteps = 24;
  page.stream << "q\n"
              << FmtNum(x) << ' ' << FmtNum(page.Y(y + h)) << ' ' << FmtNum(w) << ' ' << FmtNum(h) << " re W n\n";
  // Project along the gradient axis by sweeping perpendicular bands across the bounding diagonal
  const double px = -dy;
  const double py = dx;
  const double step_len = diag / static_cast<double>(kSteps);
  for (int i = 0; i < kSteps; ++i) {
    const double t = (static_cast<double>(i) + 0.5) / static_cast<double>(kSteps);
    const PdfRgb c{
        c0.r + (c1.r - c0.r) * t,
        c0.g + (c1.g - c0.g) * t,
        c0.b + (c1.b - c0.b) * t,
    };
    const double s0 = -diag * 0.5 + static_cast<double>(i) * step_len - 0.5;
    const double s1 = -diag * 0.5 + static_cast<double>(i + 1) * step_len + 0.5;
    const double half_p = diag * 0.6;
    const double x00 = cx + dx * s0 - px * half_p;
    const double y00 = cy + dy * s0 - py * half_p;
    const double x01 = cx + dx * s0 + px * half_p;
    const double y01 = cy + dy * s0 + py * half_p;
    const double x11 = cx + dx * s1 + px * half_p;
    const double y11 = cy + dy * s1 + py * half_p;
    const double x10 = cx + dx * s1 - px * half_p;
    const double y10 = cy + dy * s1 - py * half_p;
    page.stream << FmtNum(c.r) << ' ' << FmtNum(c.g) << ' ' << FmtNum(c.b) << " rg\n"
                << FmtNum(x00) << ' ' << FmtNum(page.Y(y00)) << " m "
                << FmtNum(x01) << ' ' << FmtNum(page.Y(y01)) << " l "
                << FmtNum(x11) << ' ' << FmtNum(page.Y(y11)) << " l "
                << FmtNum(x10) << ' ' << FmtNum(page.Y(y10)) << " l h f\n";
  }
  page.stream << "Q\n";
}

void DrawSlideShapeToPdf(PdfPage& page, const SlideElement& el, double x, double y, double w, double h) {
  if (!el.custom_paths.empty()) {
    DrawCustomPathsToPdf(page, el, x, y, w, h);
    return;
  }
  const std::optional<PdfRgb> fill = !el.fill_rgb.empty()
      ? std::optional<PdfRgb>(ParseRgbHex(el.fill_rgb))
      : std::nullopt;
  const std::optional<PdfRgb> grad_end = (!el.fill_rgb.empty() && !el.gradient_end_rgb.empty())
      ? std::optional<PdfRgb>(ParseRgbHex(el.gradient_end_rgb))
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
      page.DrawLine(x, cy, x + w, cy, stroke.value_or(PdfRgb{0.2, 0.25, 0.32}), 1.5, el.dashed_stroke);
      return;
    case SlideShapeKind::Connector: {
      const PdfRgb col = stroke.value_or(PdfRgb{0.2, 0.25, 0.32});
      const double sx0 = el.flip_horizontal ? (x + w) : x;
      const double sx1 = el.flip_horizontal ? x : (x + w);
      const double sy0 = el.flip_vertical ? (y + h) : y;
      const double sy1 = el.flip_vertical ? y : (y + h);
      const double mx = (sx0 + sx1) * 0.5;
      page.DrawLine(sx0, sy0, mx, sy0, col, 1.6, el.dashed_stroke);
      page.DrawLine(mx, sy0, mx, sy1, col, 1.6, el.dashed_stroke);
      page.DrawLine(mx, sy1, sx1, sy1, col, 1.6, el.dashed_stroke);
      const double dir = el.flip_horizontal ? -1.0 : 1.0;
      const double ah = 6.0;
      page.FillAndStrokePolygon({{sx1, sy1}, {sx1 - dir * ah, sy1 - ah * 0.55}, {sx1 - dir * ah, sy1 + ah * 0.55}},
                                col, std::nullopt, 0.5);
      return;
    }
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
      if (fill && grad_end) {
        DrawLinearGradientRectToPdf(page, x, y, w, h, *fill, *grad_end, el.gradient_angle_deg);
      } else if (fill) {
        page.FillRect(x, y, w, h, *fill);
      }
      if (stroke) page.StrokeRect(x, y, w, h, *stroke, 1.0, el.dashed_stroke);
      return;
  }
}

struct PdfRichSeg {
  std::string text;
  double font_pt = 11.0;
  bool bold = false;
  bool italic = false;
  bool underline = false;
  bool strike = false;
  bool sup = false;
  bool sub = false;
  PdfRgb color{0.12, 0.14, 0.16};
  std::optional<PdfRgb> highlight;
  std::string hyperlink;
  double width_pt = 0.0;
};

struct PdfRichLine {
  std::vector<PdfRichSeg> segs;
  double width_pt = 0.0;
  double max_font_pt = 11.0;
};

std::optional<PdfRgb> ParseHighlightColor(std::string_view hl) {
  if (hl.empty()) return std::nullopt;
  const std::string low = internal::ToLowerAscii(hl);
  if (low == "yellow") return PdfRgb{1.0, 0.96, 0.62};
  if (low == "green") return PdfRgb{0.78, 0.96, 0.80};
  if (low == "cyan") return PdfRgb{0.78, 0.95, 0.99};
  if (low == "magenta" || low == "pink") return PdfRgb{0.99, 0.82, 0.92};
  if (low == "blue") return PdfRgb{0.80, 0.89, 1.0};
  if (low == "red") return PdfRgb{1.0, 0.82, 0.82};
  if (low == "lightgray" || low == "gray") return PdfRgb{0.90, 0.91, 0.93};
  return ParseRgbHex(hl, PdfRgb{1.0, 0.96, 0.62});
}

std::vector<PdfRichLine> LayoutRichParagraphLines(PdfRenderContext& ctx, const OfficeParagraph& p,
                                                  const std::string& list_marker,
                                                  double base_font_pt, bool base_bold, PdfRgb base_col,
                                                  double max_w, double first_line_delta,
                                                  bool include_links) {
  std::vector<PdfRichSeg> tokens;
  auto push_run_tokens = [&](const OfficeRun& r, std::string_view txt) {
    double fpt = (r.font_size_pt.has_value() && *r.font_size_pt > 4.0 && p.heading_level == 0)
                     ? *r.font_size_pt
                     : base_font_pt;
    const bool is_sup = r.superscript;
    const bool is_sub = r.subscript && !is_sup;
    if (is_sup || is_sub) fpt = std::max(6.5, fpt * 0.72);
    const bool rb = base_bold || r.bold;
    const bool ri = r.italic;
    const bool has_link = include_links && !r.hyperlink.empty();
    PdfRgb rc = has_link ? PdfRgb{0.05, 0.35, 0.72}
                         : (!r.color_rgb.empty() ? ParseRgbHex(r.color_rgb, base_col) : base_col);
    std::optional<PdfRgb> hl = ParseHighlightColor(r.highlight);
    if (r.is_insertion && !hl) hl = PdfRgb{0.85, 0.95, 0.88};
    if (r.is_deletion) {
      rc = {0.72, 0.16, 0.18};
      if (!hl) hl = PdfRgb{0.99, 0.89, 0.89};
    }

    std::size_t i = 0;
    while (i < txt.size()) {
      if (txt[i] == '\n') {
        tokens.push_back(PdfRichSeg{.text = "\n", .font_pt = fpt});
        ++i;
        continue;
      }
      std::size_t start = i;
      const unsigned char ch = static_cast<unsigned char>(txt[i]);
      if (ch == ' ' || ch == '\t') {
        ++i;
      } else if (ch >= 0x80) {
        i += internal::Utf8CharLen(ch);
        if (i > txt.size()) i = txt.size();
      } else {
        while (i < txt.size() && txt[i] != ' ' && txt[i] != '\t' && txt[i] != '\n' &&
               static_cast<unsigned char>(txt[i]) < 0x80) {
          ++i;
        }
      }
      std::string piece(txt.substr(start, i - start));
      if (piece == "\t") piece = "    ";
      const double w = ctx.MeasureTextWidthPt(piece, fpt, rb);
      tokens.push_back(PdfRichSeg{
          .text = std::move(piece),
          .font_pt = fpt,
          .bold = rb,
          .italic = ri,
          .underline = r.underline || has_link || r.is_insertion,
          .strike = r.strikethrough || r.is_deletion,
          .sup = is_sup,
          .sub = is_sub,
          .color = rc,
          .highlight = hl,
          .hyperlink = has_link ? r.hyperlink : std::string{},
          .width_pt = w,
      });
    }
  };

  if (!list_marker.empty()) {
    OfficeRun mr;
    mr.bold = base_bold;
    push_run_tokens(mr, list_marker + " ");
  }
  for (const auto& r : p.runs) {
    if (r.hidden || r.text.empty()) continue;
    push_run_tokens(r, r.text);
  }

  std::vector<PdfRichLine> lines;
  if (tokens.empty()) return lines;
  lines.emplace_back();
  lines.back().max_font_pt = base_font_pt;
  double cur_limit = std::max(40.0, max_w - std::max(0.0, first_line_delta));

  auto append_seg_coalesced = [](PdfRichLine& line, PdfRichSeg&& seg) {
    if (!line.segs.empty()) {
      auto& prev = line.segs.back();
      const bool same = std::fabs(prev.font_pt - seg.font_pt) < 0.05 &&
                        prev.bold == seg.bold && prev.italic == seg.italic &&
                        prev.underline == seg.underline && prev.strike == seg.strike &&
                        prev.sup == seg.sup && prev.sub == seg.sub &&
                        prev.hyperlink == seg.hyperlink &&
                        std::fabs(prev.color.r - seg.color.r) < 0.005 &&
                        std::fabs(prev.color.g - seg.color.g) < 0.005 &&
                        std::fabs(prev.color.b - seg.color.b) < 0.005 &&
                        prev.highlight.has_value() == seg.highlight.has_value() &&
                        (!prev.highlight || (std::fabs(prev.highlight->r - seg.highlight->r) < 0.005 &&
                                             std::fabs(prev.highlight->g - seg.highlight->g) < 0.005 &&
                                             std::fabs(prev.highlight->b - seg.highlight->b) < 0.005));
      if (same) {
        prev.text += seg.text;
        prev.width_pt += seg.width_pt;
        line.width_pt += seg.width_pt;
        return;
      }
    }
    line.width_pt += seg.width_pt;
    line.max_font_pt = std::max(line.max_font_pt, seg.font_pt);
    line.segs.push_back(std::move(seg));
  };

  for (auto& tok : tokens) {
    if (tok.text == "\n") {
      lines.emplace_back();
      lines.back().max_font_pt = base_font_pt;
      cur_limit = std::max(40.0, max_w);
      continue;
    }
    auto& cur = lines.back();
    if (!cur.segs.empty() && cur.width_pt + tok.width_pt > cur_limit) {
      if (tok.text == " ") continue;
      lines.emplace_back();
      lines.back().max_font_pt = base_font_pt;
      cur_limit = std::max(40.0, max_w);
    }
    append_seg_coalesced(lines.back(), std::move(tok));
  }
  return lines;
}

std::string FormatPdfPageNumber(PageNumberFormat fmt, std::size_t page_num, std::size_t total_pages) {
  switch (fmt) {
    case PageNumberFormat::SimpleNumber: return std::to_string(page_num);
    case PageNumberFormat::PageOfTotal:
      return "Page " + std::to_string(page_num) + " of " + std::to_string(total_pages);
    case PageNumberFormat::ChinesePageOf:
      return "\xE7\xAC\xAC " + std::to_string(page_num) + " \xE9\xA1\xB5 \xE5\x85\xB1 " +
             std::to_string(total_pages) + " \xE9\xA1\xB5";
    case PageNumberFormat::RomanLower: return internal::FormatListNumber(page_num, "lowerRoman");
    case PageNumberFormat::SlashTotal:
    default: return std::to_string(page_num) + " / " + std::to_string(total_pages);
  }
}

void RenderWordToPdfPages(PdfRenderContext& ctx, const WordDocument& word, const PdfExportOptions& opt,
                          std::vector<PdfPage>& pages, std::vector<PdfBookmark>& bookmarks) {
  double pw = opt.page_width_pt;
  double ph = opt.page_height_pt;
  double ml = opt.margin_pt, mr = opt.margin_pt, mt = opt.margin_pt, mb = opt.margin_pt;
  double full_content_w = std::max(120.0, pw - ml - mr);
  std::uint32_t col_n = 1;
  bool col_sep = false;
  std::vector<double> col_xs{0.0};
  std::vector<double> col_ws{full_content_w};
  std::vector<double> col_sep_rel_xs;
  std::uint32_t cur_col = 0;
  double col_x = ml;
  double content_w = full_content_w;
  double band_top_y = mt;
  double band_max_y = mt;

  auto sync_col = [&]() {
    const std::size_t ci = std::min<std::size_t>(cur_col, col_xs.size() - 1);
    col_x = ml + col_xs[ci];
    content_w = col_ws[ci];
  };

  auto apply_section = [&](std::size_t sec_idx) {
    pw = opt.page_width_pt;
    ph = opt.page_height_pt;
    ml = mr = mt = mb = opt.margin_pt;
    PageSetup sec{};
    if (!word.sections.empty()) {
      sec = word.sections[std::min(sec_idx, word.sections.size() - 1)];
      if (sec.width_pt > 100.0 && sec.height_pt > 100.0) {
        pw = sec.width_pt;
        ph = sec.height_pt;
      }
      if (sec.margin_left_pt > 0.0) ml = sec.margin_left_pt;
      if (sec.margin_right_pt > 0.0) mr = sec.margin_right_pt;
      if (sec.margin_top_pt > 0.0) mt = sec.margin_top_pt;
      if (sec.margin_bottom_pt > 0.0) mb = sec.margin_bottom_pt;
    }
    if ((opt.landscape || sec.landscape) && ph > pw) std::swap(pw, ph);
    full_content_w = std::max(120.0, pw - ml - mr);
    const std::uint32_t sc = (sec_idx == 0 && word.sections.size() <= 1 && sec.columns <= 1)
                                 ? std::max(sec.columns, word.columns)
                                 : sec.columns;
    col_n = std::clamp<std::uint32_t>(sc, 1, 4);
    const double gutter = (col_n > 1) ? std::clamp(sec.column_spacing_pt, 4.0, full_content_w * 0.25) : 0.0;
    col_sep = (col_n > 1) && sec.column_separator;
    col_xs.clear();
    col_ws.clear();
    col_sep_rel_xs.clear();
    const double avail_w = std::max(80.0, full_content_w - gutter * static_cast<double>(col_n - 1));
    if (col_n > 1 && sec.column_widths_pt.size() == col_n) {
      double sum_w = 0.0;
      for (double wv : sec.column_widths_pt) sum_w += std::max(18.0, wv);
      double rx = 0.0;
      for (std::uint32_t ci = 0; ci < col_n; ++ci) {
        const double cw = std::max(40.0, avail_w * (std::max(18.0, sec.column_widths_pt[ci]) / sum_w));
        col_xs.push_back(rx);
        col_ws.push_back(cw);
        if (ci + 1 < col_n) col_sep_rel_xs.push_back(rx + cw + gutter * 0.5);
        rx += cw + gutter;
      }
    } else {
      const double each_w = std::max(40.0, avail_w / static_cast<double>(col_n));
      double rx = 0.0;
      for (std::uint32_t ci = 0; ci < col_n; ++ci) {
        col_xs.push_back(rx);
        col_ws.push_back(each_w);
        if (ci + 1 < col_n) col_sep_rel_xs.push_back(rx + each_w + gutter * 0.5);
        rx += each_w + gutter;
      }
    }
    cur_col = 0;
    sync_col();
  };

  auto flush_col_seps = [&](double cur_y_val) {
    if (pages.empty() || !col_sep || col_sep_rel_xs.empty()) return;
    const double bot = std::min(std::max(band_max_y, cur_y_val), ph - mb);
    if (bot <= band_top_y + 4.0) return;
    for (double rx : col_sep_rel_xs) {
      pages.back().DrawLine(ml + rx, band_top_y, ml + rx, bot, {0.77, 0.80, 0.85}, 0.6);
    }
  };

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
    band_top_y = mt;
    band_max_y = mt;
    return p;
  };

  apply_section(0);
  start_page();
  double cur_y = mt;

  // Map each block index to footnotes anchored on it (inline footnote_ref_id takes precedence over anchor_block)
  std::unordered_map<std::size_t, std::vector<std::size_t>> block_footnotes;
  std::unordered_map<std::string, std::size_t> fn_id_to_idx;
  for (std::size_t fi = 0; fi < word.footnotes.size(); ++fi) {
    const std::string fid = word.footnotes[fi].id.empty() ? std::to_string(fi + 1) : word.footnotes[fi].id;
    fn_id_to_idx.try_emplace(fid, fi);
  }
  std::vector<bool> fn_mapped(word.footnotes.size(), false);
  for (std::size_t bi = 0; bi < word.blocks.size(); ++bi) {
    if (word.blocks[bi].kind != BlockKind::Paragraph) continue;
    for (const auto& r : word.blocks[bi].paragraph.runs) {
      if (r.footnote_ref_id.empty()) continue;
      if (auto it = fn_id_to_idx.find(r.footnote_ref_id); it != fn_id_to_idx.end() && !fn_mapped[it->second]) {
        block_footnotes[bi].push_back(it->second);
        fn_mapped[it->second] = true;
      }
    }
  }
  for (std::size_t fi = 0; fi < word.footnotes.size(); ++fi) {
    if (fn_mapped[fi]) continue;
    const std::size_t ab = word.blocks.empty() ? 0 : std::min(word.footnotes[fi].anchor_block, word.blocks.size() - 1);
    block_footnotes[ab].push_back(fi);
    fn_mapped[fi] = true;
  }

  std::vector<bool> fn_placed(word.footnotes.size(), false);
  std::vector<std::vector<std::string>> cur_page_fn_lines;
  double cur_page_fn_reserve = 0.0;

  auto flush_page_footnotes = [&]() {
    if (pages.empty() || cur_page_fn_lines.empty()) {
      cur_page_fn_lines.clear();
      cur_page_fn_reserve = 0.0;
      return;
    }
    double total_h = 10.0;
    for (const auto& lines : cur_page_fn_lines) {
      total_h += static_cast<double>(std::max<std::size_t>(1, lines.size())) * 11.5 + 2.5;
    }
    const double rule_y = std::max(mt + 40.0, ph - mb - total_h);
    pages.back().DrawLine(ml, rule_y, ml + full_content_w * 0.35, rule_y, {0.65, 0.70, 0.78}, 0.75);
    double fy = rule_y + 11.0;
    for (const auto& lines : cur_page_fn_lines) {
      for (const auto& ln : lines) {
        pages.back().DrawText(ctx, ml, fy, ln, 8.5, {0.26, 0.30, 0.36});
        fy += 11.5;
      }
      fy += 2.5;
    }
    cur_page_fn_lines.clear();
    cur_page_fn_reserve = 0.0;
  };

  auto flush_page_and_start_new = [&]() {
    flush_col_seps(cur_y);
    flush_page_footnotes();
    start_page();
    cur_col = 0;
    sync_col();
    cur_y = mt;
  };

  auto advance_column = [&]() {
    band_max_y = std::max(band_max_y, cur_y);
    if (cur_col + 1 < col_n) {
      ++cur_col;
      sync_col();
      cur_y = band_top_y;
    } else {
      flush_page_and_start_new();
    }
  };

  auto ensure_space = [&](double needed) {
    const double limit_y = ph - mb - cur_page_fn_reserve;
    if (cur_y + needed > limit_y && cur_y > band_top_y + 4.0) {
      advance_column();
    }
  };

  auto attach_block_footnotes = [&](std::size_t bi) {
    auto it = block_footnotes.find(bi);
    if (it == block_footnotes.end()) return;
    std::vector<std::vector<std::string>> pending;
    double extra_h = 0.0;
    for (std::size_t fi : it->second) {
      if (fi >= word.footnotes.size() || fn_placed[fi]) continue;
      const auto& fn = word.footnotes[fi];
      const std::string tag = "[" + (fn.id.empty() ? std::to_string(fi + 1) : fn.id) + "] ";
      auto lines = WrapTextLines(ctx, tag + fn.PlainText(), full_content_w, 8.5);
      if (lines.empty()) lines.push_back(tag);
      extra_h += static_cast<double>(lines.size()) * 11.5 + 2.5;
      pending.push_back(std::move(lines));
      fn_placed[fi] = true;
    }
    if (pending.empty()) return;
    const double rule_gap = cur_page_fn_lines.empty() ? 14.0 : 0.0;
    if (cur_y > band_top_y + 4.0 && cur_y + rule_gap + extra_h > ph - mb - cur_page_fn_reserve) {
      flush_page_and_start_new();
    }
    const double add_rule = cur_page_fn_lines.empty() ? 14.0 : 0.0;
    cur_page_fn_reserve = std::min(cur_page_fn_reserve + add_rule + extra_h, std::max(0.0, ph - mt - mb - 80.0));
    for (auto& ls : pending) cur_page_fn_lines.push_back(std::move(ls));
  };

  internal::ListCounterTracker pdf_list_tracker;
  for (std::size_t bi = 0; bi < word.blocks.size(); ++bi) {
    const auto& blk = word.blocks[bi];
    attach_block_footnotes(bi);
    if (blk.kind == BlockKind::PageBreak) {
      flush_page_and_start_new();
      continue;
    }
    if (blk.kind == BlockKind::ColumnBreak) {
      advance_column();
      continue;
    }
    if (blk.kind == BlockKind::SectionBreak) {
      const double break_y = std::max(cur_y, band_max_y);
      flush_col_seps(break_y);
      if (!blk.section_continuous) flush_page_footnotes();
      apply_section(blk.section_index);
      if (!blk.section_continuous) {
        start_page();
        cur_y = mt;
      } else {
        cur_y = break_y + 10.0;
        band_top_y = cur_y;
        band_max_y = cur_y;
      }
      continue;
    }
    if (blk.kind == BlockKind::HorizontalRule) {
      ensure_space(16.0);
      pages.back().DrawLine(col_x, cur_y + 6.0, col_x + content_w, cur_y + 6.0, {0.78, 0.82, 0.86}, 0.8);
      cur_y += 14.0;
      band_max_y = std::max(band_max_y, cur_y);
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
      const double r_indent = std::clamp(p.indent_right_pt, 0.0, std::max(0.0, content_w - indent - 40.0));
      const double avail_line_w = std::max(40.0, content_w - indent - r_indent);
      std::string list_marker;
      if (p.list.has_value()) {
        list_marker = pdf_list_tracker.NextMarker(*p.list);
      } else {
        pdf_list_tracker.ResetAnonymous();
      }
      const std::string plain = p.PlainText();
      const std::string bm_title = list_marker.empty() ? plain : (list_marker + " " + plain);
      if (p.heading_level > 0 && opt.include_bookmarks && !bm_title.empty()) {
        ensure_space(font_pt * 1.5);
        bookmarks.push_back(PdfBookmark{.title = bm_title, .page_index = pages.size() - 1, .y_top_pt = cur_y});
      }
      const double spacing_mult = std::clamp(p.line_spacing, 0.85, 3.0);
      auto rich_lines = LayoutRichParagraphLines(ctx, p, list_marker, font_pt, bold, col, avail_line_w,
                                                 p.first_line_indent_pt, opt.include_hyperlinks);
      if (rich_lines.empty() && p.math_expressions.empty()) {
        cur_y += font_pt * 0.85;
        continue;
      }
      if (!p.shading_rgb.empty() && !rich_lines.empty()) {
        double box_h = 6.0;
        for (const auto& rl : rich_lines) box_h += rl.max_font_pt * 1.24 * spacing_mult;
        ensure_space(box_h);
        pages.back().FillRect(col_x + indent - 4.0, cur_y - 2.0, avail_line_w + 8.0, box_h,
                              ParseRgbHex(p.shading_rgb, {0.95, 0.96, 0.98}));
      }
      for (std::size_t li = 0; li < rich_lines.size(); ++li) {
        const auto& rl = rich_lines[li];
        const double line_h = rl.max_font_pt * 1.24 * spacing_mult;
        ensure_space(line_h);
        const double first_off = (li == 0) ? std::clamp(p.first_line_indent_pt, -indent, avail_line_w * 0.4) : 0.0;
        double tx = col_x + indent + first_off;
        if (p.align == ParagraphAlign::Center) tx = col_x + indent + std::max(0.0, (avail_line_w - rl.width_pt) * 0.5);
        else if (p.align == ParagraphAlign::Right) tx = col_x + indent + std::max(0.0, avail_line_w - rl.width_pt);
        const double baseline_y = cur_y + rl.max_font_pt;
        for (const auto& seg : rl.segs) {
          const double seg_y = baseline_y + (seg.sup ? (-rl.max_font_pt * 0.30) : (seg.sub ? (rl.max_font_pt * 0.18) : 0.0));
          if (seg.highlight) {
            pages.back().FillRect(tx, cur_y + 1.0, seg.width_pt, line_h - 1.5, *seg.highlight);
          }
          pages.back().DrawText(ctx, tx, seg_y, seg.text, seg.font_pt, seg.color, seg.bold, seg.italic);
          if (seg.underline) {
            pages.back().DrawLine(tx, seg_y + 1.4, tx + seg.width_pt, seg_y + 1.4, seg.color, 0.55);
          }
          if (seg.strike) {
            pages.back().DrawLine(tx, seg_y - seg.font_pt * 0.30, tx + seg.width_pt, seg_y - seg.font_pt * 0.30,
                                  seg.color, 0.55);
          }
          if (!seg.hyperlink.empty() && opt.include_hyperlinks) {
            if (seg.hyperlink.front() == '#') {
              pages.back().AddInternalLink(tx, cur_y, std::max(8.0, seg.width_pt), line_h, seg.hyperlink.substr(1));
            } else {
              pages.back().AddUriLink(tx, cur_y, std::max(8.0, seg.width_pt), line_h, seg.hyperlink);
            }
          }
          tx += seg.width_pt;
        }
        cur_y += line_h;
      }
      for (const auto& math_expr : p.math_expressions) {
        const float mfs = 13.5F;
        const double bx = col_x + indent;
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
      band_max_y = std::max(band_max_y, cur_y);
      continue;
    }
    if (blk.kind == BlockKind::Table) {
      const auto& tbl = blk.table;
      std::size_t max_cols = 0;
      for (const auto& r : tbl.rows) max_cols = std::max(max_cols, r.cells.size());
      if (max_cols == 0) continue;
      const double col_w = content_w / static_cast<double>(max_cols);
      std::size_t hdr_count = 0;
      while (hdr_count < tbl.rows.size() && tbl.rows[hdr_count].is_header_row) ++hdr_count;

      auto draw_cell_edge = [](PdfPage& pg, double x1, double y1, double x2, double y2,
                               CellBorderStyle st, PdfRgb col) {
        if (st == CellBorderStyle::None) return;
        const double lw = (st == CellBorderStyle::Thick) ? 2.0 : (st == CellBorderStyle::Medium ? 1.3 : 0.65);
        if (st == CellBorderStyle::Double) {
          const bool horiz = std::fabs(y2 - y1) < 0.01;
          const double dx = horiz ? 0.0 : 1.0;
          const double dy = horiz ? 1.0 : 0.0;
          pg.DrawLine(x1 - dx, y1 - dy, x2 - dx, y2 - dy, col, 0.55);
          pg.DrawLine(x1 + dx, y1 + dy, x2 + dx, y2 + dy, col, 0.55);
        } else {
          pg.DrawLine(x1, y1, x2, y2, col, lw, st == CellBorderStyle::Dashed);
        }
      };

      auto render_nested_table = [&](PdfPage& pg, const OfficeTable& nt, double nx, double ny, double nw) -> double {
        std::size_t n_cols = 0;
        for (const auto& nr : nt.rows) n_cols = std::max(n_cols, nr.cells.size());
        if (n_cols == 0 || nt.rows.empty()) return 0.0;
        const double ncw = std::max(16.0, nw / static_cast<double>(n_cols));
        double y0 = ny;
        for (std::size_t r = 0; r < nt.rows.size(); ++r) {
          double nrh = 16.0;
          std::vector<std::vector<std::string>> lines(nt.rows[r].cells.size());
          for (std::size_t c = 0; c < nt.rows[r].cells.size(); ++c) {
            lines[c] = WrapTextLines(ctx, nt.rows[r].cells[c].PlainText(), std::max(10.0, ncw - 6.0), 8.0,
                                     nt.rows[r].is_header_row);
            nrh = std::max(nrh, static_cast<double>(std::max<std::size_t>(1, lines[c].size())) * 10.5 + 5.0);
          }
          for (std::size_t c = 0; c < nt.rows[r].cells.size(); ++c) {
            const double cx = nx + static_cast<double>(c) * ncw;
            if (!nt.rows[r].cells[c].background_rgb.empty()) {
              pg.FillRect(cx, y0, ncw, nrh, ParseRgbHex(nt.rows[r].cells[c].background_rgb));
            } else if (nt.rows[r].is_header_row) {
              pg.FillRect(cx, y0, ncw, nrh, {0.94, 0.96, 0.99});
            }
            pg.StrokeRect(cx, y0, ncw, nrh, {0.72, 0.76, 0.82}, 0.5);
            double ly = y0 + 10.0;
            for (const auto& ln : lines[c]) {
              pg.DrawText(ctx, cx + 3.0, ly, ln, 8.0, {0.16, 0.19, 0.24}, nt.rows[r].is_header_row);
              ly += 10.5;
            }
          }
          y0 += nrh;
        }
        return y0 - ny;
      };

      auto measure_row = [&](std::size_t ri, std::vector<std::vector<std::string>>& cell_lines) -> double {
        const auto& row = tbl.rows[ri];
        const bool is_hdr = row.is_header_row || (ri == 0 && hdr_count == 0);
        double row_h = std::max(22.0, row.min_height_pt);
        cell_lines.assign(row.cells.size(), {});
        for (std::size_t ci = 0; ci < row.cells.size(); ++ci) {
          std::string ptxt;
          for (std::size_t pi = 0; pi < row.cells[ci].paragraphs.size(); ++pi) {
            if (pi > 0) ptxt.push_back('\n');
            ptxt += row.cells[ci].paragraphs[pi].PlainText();
          }
          cell_lines[ci] = WrapTextLines(ctx, ptxt, col_w - 10.0, 9.5, is_hdr);
          double h_needed = static_cast<double>(std::max<std::size_t>(1, cell_lines[ci].size())) * 13.0 + 8.0;
          for (const auto& nt : row.cells[ci].nested_tables) {
            h_needed += static_cast<double>(std::max<std::size_t>(1, nt.rows.size())) * 18.0 + 6.0;
          }
          row_h = std::max(row_h, h_needed);
        }
        return row_h;
      };

      auto paint_row = [&](std::size_t ri, double row_h, const std::vector<std::vector<std::string>>& cell_lines) {
        const auto& row = tbl.rows[ri];
        const bool is_hdr = row.is_header_row || (ri == 0 && hdr_count == 0);
        const PdfRgb tbl_bcol = tbl.border_color_rgb.empty()
                                    ? PdfRgb{0.75, 0.79, 0.84}
                                    : ParseRgbHex(tbl.border_color_rgb, PdfRgb{0.75, 0.79, 0.84});
        for (std::size_t ci = 0; ci < row.cells.size(); ++ci) {
          const double cx = col_x + static_cast<double>(ci) * col_w;
          const auto& cell = row.cells[ci];
          if (!cell.background_rgb.empty()) {
            pages.back().FillRect(cx, cur_y, col_w, row_h, ParseRgbHex(cell.background_rgb));
          } else if (is_hdr) {
            pages.back().FillRect(cx, cur_y, col_w, row_h, {0.93, 0.95, 0.98});
          }
          if (tbl.show_borders) {
            pages.back().StrokeRect(cx, cur_y, col_w, row_h, tbl_bcol, std::max(0.4, tbl.border_width_pt));
          }
          const PdfRgb cbcol = cell.border_rgb.empty() ? tbl_bcol : ParseRgbHex(cell.border_rgb, tbl_bcol);
          draw_cell_edge(pages.back(), cx, cur_y, cx + col_w, cur_y, cell.border_top_style, cbcol);
          draw_cell_edge(pages.back(), cx, cur_y + row_h, cx + col_w, cur_y + row_h, cell.border_bottom_style, cbcol);
          draw_cell_edge(pages.back(), cx, cur_y, cx, cur_y + row_h, cell.border_left_style, cbcol);
          draw_cell_edge(pages.back(), cx + col_w, cur_y, cx + col_w, cur_y + row_h, cell.border_right_style, cbcol);
          draw_cell_edge(pages.back(), cx, cur_y, cx + col_w, cur_y + row_h, cell.border_diag_down_style, cbcol);
          draw_cell_edge(pages.back(), cx, cur_y + row_h, cx + col_w, cur_y, cell.border_diag_up_style, cbcol);
          double ly = cur_y + 13.0;
          for (const auto& cl : cell_lines[ci]) {
            pages.back().DrawText(ctx, cx + 5.0, ly, cl, 9.5, {0.14, 0.16, 0.19}, is_hdr);
            ly += 13.0;
          }
          double ny = ly + 2.0;
          for (const auto& nt : cell.nested_tables) {
            ny += render_nested_table(pages.back(), nt, cx + 4.0, ny, std::max(24.0, col_w - 8.0)) + 4.0;
          }
        }
        cur_y += row_h;
      };

      cur_y += 4.0;
      for (std::size_t ri = 0; ri < tbl.rows.size(); ++ri) {
        std::vector<std::vector<std::string>> cell_lines;
        const double row_h = measure_row(ri, cell_lines);
        const std::size_t pages_before = pages.size();
        ensure_space(row_h);
        if (pages.size() > pages_before && ri >= hdr_count && hdr_count > 0) {
          for (std::size_t hi = 0; hi < hdr_count; ++hi) {
            std::vector<std::vector<std::string>> h_lines;
            const double hh = measure_row(hi, h_lines);
            paint_row(hi, hh, h_lines);
          }
        }
        paint_row(ri, row_h, cell_lines);
      }
      cur_y += 8.0;
      band_max_y = std::max(band_max_y, cur_y);
      continue;
    }
    if (blk.kind == BlockKind::Chart) {
      const double ch_h = std::clamp(blk.chart.height_pt, 140.0, 240.0);
      ensure_space(ch_h + 10.0);
      DrawVectorChart(ctx, pages.back(), blk.chart, col_x, cur_y, content_w, ch_h);
      cur_y += ch_h + 10.0;
      band_max_y = std::max(band_max_y, cur_y);
      continue;
    }
    if (blk.kind == BlockKind::Shape) {
      const auto& sh = blk.shape;
      const double sw = std::clamp(sh.width_pt, 24.0, content_w);
      const double sh_h = std::clamp(sh.height_pt, 16.0, 380.0);
      ensure_space(sh_h + 10.0);
      const double sx = col_x + (content_w - sw) * 0.5;
      SlideElement proxy;
      proxy.kind = SlideElementKind::Shape;
      proxy.fill_rgb = sh.fill_rgb;
      proxy.stroke_rgb = sh.stroke_rgb;
      if (sh.preset == "ellipse") proxy.shape_kind = SlideShapeKind::Ellipse;
      else if (sh.preset == "triangle") proxy.shape_kind = SlideShapeKind::Triangle;
      else if (sh.preset == "diamond") proxy.shape_kind = SlideShapeKind::Diamond;
      else if (sh.preset == "rightArrow") proxy.shape_kind = SlideShapeKind::ArrowRight;
      else if (sh.preset == "star5") proxy.shape_kind = SlideShapeKind::Star5;
      else if (sh.preset == "callout") proxy.shape_kind = SlideShapeKind::CalloutRect;
      else if (sh.preset == "line") proxy.shape_kind = SlideShapeKind::Line;
      else if (sh.preset == "rect") proxy.shape_kind = SlideShapeKind::Rectangle;
      else proxy.shape_kind = SlideShapeKind::RoundedRect;
      DrawSlideShapeToPdf(pages.back(), proxy, sx, cur_y, sw, sh_h);
      if (!sh.text.empty()) {
        const PdfRgb tc = ParseRgbHex(sh.text_rgb, PdfRgb{0.12, 0.23, 0.54});
        const double tw = ctx.MeasureTextWidthPt(sh.text, 10.5, true);
        pages.back().DrawText(ctx, sx + std::max(6.0, (sw - tw) * 0.5), cur_y + sh_h * 0.5 + 3.5, sh.text, 10.5, tc, true);
      }
      cur_y += sh_h + 10.0;
      band_max_y = std::max(band_max_y, cur_y);
      continue;
    }
    if (blk.kind == BlockKind::ContentControl) {
      const auto& cc = blk.content_control;
      const double ch = 22.0;
      ensure_space(ch + 6.0);
      pages.back().FillRect(col_x, cur_y, content_w, ch, {0.97, 0.98, 1.0});
      pages.back().StrokeRect(col_x, cur_y, content_w, ch, {0.72, 0.78, 0.88}, 0.75);
      std::string label;
      if (!cc.alias.empty()) label = cc.alias + ": ";
      if (cc.kind == ContentControlKind::CheckBox) {
        label += cc.checked ? "[X] " : "[ ] ";
        label += cc.value;
      } else if (cc.kind == ContentControlKind::DropDownList) {
        label += cc.value.empty() ? (cc.options.empty() ? "" : cc.options.front()) : cc.value;
      } else {
        label += cc.value;
      }
      pages.back().DrawText(ctx, col_x + 8.0, cur_y + 14.5, label, 9.5, {0.14, 0.18, 0.25});
      cur_y += ch + 6.0;
      band_max_y = std::max(band_max_y, cur_y);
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
      pages.back().FillRect(col_x, cur_y, content_w, bh, {0.96, 0.97, 0.99});
      pages.back().StrokeRect(col_x, cur_y, content_w, bh, {0.20, 0.42, 0.72}, 1.0);
      double ly = cur_y + 18.0;
      for (const auto& l : lines) {
        pages.back().DrawText(ctx, col_x + 10.0, ly, l, 10.0, {0.14, 0.16, 0.19});
        ly += 14.0;
      }
      cur_y += bh + 8.0;
      band_max_y = std::max(band_max_y, cur_y);
      continue;
    }
    if (blk.kind == BlockKind::Toc) {
      const auto& toc = blk.toc;
      const double title_h = 22.0;
      ensure_space(title_h + 18.0);
      const std::string toc_hdr = toc.title.empty() ? std::string("Table of Contents") : toc.title;
      pages.back().DrawText(ctx, col_x, cur_y + 14.0, toc_hdr, 14.0, {0.10, 0.24, 0.45}, true);
      cur_y += title_h;
      pages.back().DrawLine(col_x, cur_y - 4.0, col_x + content_w, cur_y - 4.0, {0.78, 0.82, 0.88}, 0.6);
      for (const auto& entry : toc.entries) {
        const double eh = 16.0;
        ensure_space(eh);
        const double ein = static_cast<double>(entry.level > 0 ? entry.level - 1 : 0) * 14.0;
        const PdfRgb link_col = opt.include_hyperlinks ? PdfRgb{0.08, 0.32, 0.66} : PdfRgb{0.16, 0.19, 0.23};
        pages.back().DrawText(ctx, col_x + ein, cur_y + 11.0, entry.title, 10.0, link_col, entry.level <= 1);
        if (toc.show_page_numbers && entry.page_number > 0) {
          const std::string pn = std::to_string(entry.page_number);
          const double pw_num = ctx.MeasureTextWidthPt(pn, 9.5);
          pages.back().DrawText(ctx, col_x + content_w - pw_num, cur_y + 11.0, pn, 9.5, {0.42, 0.46, 0.52});
        }
        if (opt.include_hyperlinks && !entry.title.empty()) {
          pages.back().AddInternalLink(col_x + ein, cur_y, std::max(24.0, content_w - ein), eh, entry.title);
        }
        cur_y += eh;
      }
      cur_y += 8.0;
      band_max_y = std::max(band_max_y, cur_y);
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
      const double ix = col_x + (content_w - iw) * 0.5;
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
        pages.back().DrawText(ctx, col_x + (content_w - cw) * 0.5, cur_y + ih + 12.0,
                              blk.image_caption, 9.0, {0.40, 0.45, 0.52}, false, true);
      }
      cur_y += ih + cap_h + 10.0;
      band_max_y = std::max(band_max_y, cur_y);
    }
  }
  flush_col_seps(cur_y);
  cur_y = std::max(cur_y, band_max_y);
  col_n = 1;
  cur_col = 0;
  col_xs = {0.0};
  col_ws = {full_content_w};
  col_sep = false;
  sync_col();

  if (!word.endnotes.empty()) {
    ensure_space(34.0);
    cur_y += 8.0;
    pages.back().DrawLine(ml, cur_y, ml + full_content_w * 0.4, cur_y, {0.65, 0.70, 0.78}, 0.8);
    cur_y += 14.0;
    pages.back().DrawText(ctx, ml, cur_y, "Endnotes", 10.5, {0.22, 0.28, 0.38}, true);
    cur_y += 14.0;
    for (std::size_t i = 0; i < word.endnotes.size(); ++i) {
      const std::string tag = "[" + (word.endnotes[i].id.empty() ? std::to_string(i + 1) : word.endnotes[i].id) + "] ";
      const auto lines = WrapTextLines(ctx, tag + word.endnotes[i].PlainText(), full_content_w, 9.0);
      for (const auto& ln : lines) {
        ensure_space(13.0);
        pages.back().DrawText(ctx, ml, cur_y, ln, 9.0, {0.28, 0.32, 0.38});
        cur_y += 12.5;
      }
    }
  }
  flush_page_footnotes();

  if (opt.include_headers_footers) {
    auto find_hf = [&](bool is_footer, HeaderFooterVariant v) -> const HeaderFooter* {
      const HeaderFooter* fallback = nullptr;
      for (const auto& hf : word.headers_footers) {
        if (hf.is_footer != is_footer) continue;
        if (hf.kind == v) return &hf;
        if (hf.kind == HeaderFooterVariant::Default) fallback = &hf;
      }
      return (v == HeaderFooterVariant::Default) ? fallback : nullptr;
    };
    auto draw_aligned = [&](PdfPage& p, double y_base, const std::string& txt, ParagraphAlign align) {
      if (txt.empty()) return;
      const double tw = ctx.MeasureTextWidthPt(txt, 8.5);
      double tx = ml;
      if (align == ParagraphAlign::Center) tx = ml + std::max(0.0, (full_content_w - tw) * 0.5);
      else if (align == ParagraphAlign::Right) tx = ml + std::max(0.0, full_content_w - tw);
      p.DrawText(ctx, tx, y_base, txt, 8.5, {0.45, 0.50, 0.56});
    };
    auto draw_hf_tables_and_images = [&](PdfPage& p, const HeaderFooter* hf, double top_y) {
      if (!hf) return;
      for (const auto& para : hf->paragraphs) {
        for (const auto& img_id : para.image_ids) {
          if (const auto* img = ctx.RegisterImage(img_id)) {
            const double ih = std::min(22.0, std::max(12.0, mt * 0.45));
            const double iw = (img->height > 0) ? ih * (static_cast<double>(img->width) / static_cast<double>(img->height)) : ih;
            p.DrawImage(*img, ml, std::max(6.0, top_y - ih + 4.0), std::min(iw, full_content_w * 0.35), ih);
            break;
          }
        }
      }
      for (const auto& tbl : hf->tables) {
        std::size_t tcols = 0;
        for (const auto& r : tbl.rows) tcols = std::max(tcols, r.cells.size());
        if (tcols == 0 || tbl.rows.empty()) continue;
        const double cw = full_content_w / static_cast<double>(tcols);
        const auto& r0 = tbl.rows.front();
        for (std::size_t ci = 0; ci < r0.cells.size(); ++ci) {
          const std::string ct = r0.cells[ci].PlainText();
          if (ct.empty()) continue;
          const double tw = ctx.MeasureTextWidthPt(ct, 8.0);
          double cx = ml + static_cast<double>(ci) * cw;
          if (ci + 1 == tcols && tcols > 1) cx = ml + static_cast<double>(ci + 1) * cw - tw;
          else if (ci > 0 && ci + 1 < tcols) cx += std::max(0.0, (cw - tw) * 0.5);
          p.DrawText(ctx, cx, top_y, ct, 8.0, {0.45, 0.50, 0.56});
        }
      }
    };

    for (std::size_t pi = 0; pi < pages.size(); ++pi) {
      auto& p = pages[pi];
      const bool is_first = (pi == 0 && word.different_first_page);
      const bool is_even = (!is_first && ((pi + 1) % 2 == 0) && word.different_odd_even);
      const HeaderFooterVariant hv = is_first ? HeaderFooterVariant::First
                                              : (is_even ? HeaderFooterVariant::Even : HeaderFooterVariant::Default);
      const HeaderFooter* rich_hdr = find_hf(false, hv);
      const HeaderFooter* rich_ftr = find_hf(true, hv);
      std::string hdr_txt = is_first ? word.first_page_header_text
                                     : (is_even ? word.even_page_header_text : word.header_text);
      if (hdr_txt.empty() && rich_hdr) hdr_txt = rich_hdr->PlainText();
      std::string ftr_txt = is_first ? word.first_page_footer_text
                                     : (is_even ? word.even_page_footer_text : word.footer_text);
      if (ftr_txt.empty() && rich_ftr) ftr_txt = rich_ftr->PlainText();

      const double hy = std::max(24.0, mt * 0.55);
      const double fy = p.height_pt - std::max(20.0, mb * 0.45);
      draw_hf_tables_and_images(p, rich_hdr, hy);
      draw_aligned(p, hy, hdr_txt, word.header_align);
      draw_hf_tables_and_images(p, rich_ftr, fy);
      draw_aligned(p, fy, ftr_txt, word.footer_align);
      if (word.show_page_numbers) {
        const std::string pg_num = FormatPdfPageNumber(word.page_number_format, pi + 1, pages.size());
        draw_aligned(p, fy, pg_num, word.page_number_align);
      }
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
    const std::uint32_t max_r = std::clamp<std::uint32_t>(std::max<std::uint32_t>(ws.max_row, 1), 1, 20000);
    const std::uint32_t max_c = std::clamp<std::uint32_t>(std::max<std::uint32_t>(ws.max_col, 1), 1, 20);
    const double usable_w = std::max(120.0, pw - m * 2.0 - hdr_col_w);
    const double usable_h = std::max(row_h, ph - m * 2.0 - 44.0);
    const std::uint32_t cols_per_page = std::max<std::uint32_t>(1, std::min<std::uint32_t>(max_c, 8));
    const std::uint32_t rows_per_page = std::max<std::uint32_t>(1, static_cast<std::uint32_t>(usable_h / row_h));

    // Parse optional _xlnm.Print_Titles repeating rows ("1:2") and columns ("A:B")
    std::uint32_t title_r0 = 0, title_r1 = 0, title_c0 = 0, title_c1 = 0;
    if (!ws.print_title_rows.empty()) {
      std::string cleaned;
      for (char ch : ws.print_title_rows) if (ch != '$' && ch != ' ') cleaned.push_back(ch);
      const std::size_t col = cleaned.find(':');
      try {
        title_r0 = static_cast<std::uint32_t>(std::stoul(col == std::string::npos ? cleaned : cleaned.substr(0, col)));
        title_r1 = static_cast<std::uint32_t>(std::stoul(col == std::string::npos ? cleaned : cleaned.substr(col + 1)));
        if (title_r0 > title_r1) std::swap(title_r0, title_r1);
        title_r1 = std::min(title_r1, title_r0 + 16);
      } catch (...) {
        title_r0 = title_r1 = 0;
      }
    }
    if (!ws.print_title_cols.empty()) {
      std::string cleaned;
      for (char ch : ws.print_title_cols) if (ch != '$' && ch != ' ') cleaned.push_back(ch);
      const std::size_t col = cleaned.find(':');
      auto a = CellAddress::Parse((col == std::string::npos ? cleaned : cleaned.substr(0, col)) + "1");
      auto b = CellAddress::Parse((col == std::string::npos ? cleaned : cleaned.substr(col + 1)) + "1");
      if (a && b) {
        title_c0 = std::min(a->col, b->col);
        title_c1 = std::max(a->col, b->col);
      }
    }

    bool bookmarked_sheet = false;
    for (std::uint32_t c0 = 1; c0 <= max_c; c0 += cols_per_page) {
      const std::uint32_t c1 = std::min(max_c, c0 + cols_per_page - 1);
      std::vector<std::uint32_t> page_cols;
      if (title_c0 > 0 && title_c1 >= title_c0 && c0 > title_c1) {
        for (std::uint32_t tc = title_c0; tc <= title_c1 && tc <= max_c; ++tc) page_cols.push_back(tc);
      }
      for (std::uint32_t c = c0; c <= c1; ++c) page_cols.push_back(c);
      const double col_w = usable_w / static_cast<double>(std::max<std::size_t>(1, page_cols.size()));

      for (std::uint32_t r0 = 1; r0 <= max_r; r0 += rows_per_page) {
        const std::uint32_t r1 = std::min(max_r, r0 + rows_per_page - 1);
        std::vector<std::uint32_t> page_rows;
        if (title_r0 > 0 && title_r1 >= title_r0 && r0 > title_r1) {
          for (std::uint32_t tr = title_r0; tr <= title_r1 && tr <= max_r; ++tr) page_rows.push_back(tr);
        }
        for (std::uint32_t r = r0; r <= r1; ++r) page_rows.push_back(r);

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
        for (std::size_t ci = 0; ci < page_cols.size(); ++ci) {
          const std::uint32_t c = page_cols[ci];
          const double cx = m + hdr_col_w + static_cast<double>(ci) * col_w;
          p.FillRect(cx, grid_top, col_w, row_h, {0.93, 0.95, 0.97});
          if (opt.include_gridlines) p.StrokeRect(cx, grid_top, col_w, row_h, {0.78, 0.82, 0.86}, 0.5);
          const std::string cl = CellAddress::ColumnToLetters(c);
          p.DrawText(ctx, cx + (col_w - ctx.MeasureTextWidthPt(cl, 8.5, true)) * 0.5, grid_top + 12.5,
                     cl, 8.5, {0.25, 0.30, 0.36}, true);
        }

        // Precompute conditional formatting bounds and sparkline lookup for PDF rendering
        std::vector<std::pair<double, double>> cf_minmax(ws.conditional_rules.size(), {0.0, 1.0});
        std::vector<double> cf_cutoff(ws.conditional_rules.size(), 0.0);
        std::vector<bool> cf_valid(ws.conditional_rules.size(), false);
        for (std::size_t cri = 0; cri < ws.conditional_rules.size(); ++cri) {
          const auto& rule = ws.conditional_rules[cri];
          std::vector<double> vals;
          for (const auto& sr : ws.rows) {
            if (sr.row_index < rule.start_row || sr.row_index > rule.end_row) continue;
            for (const auto& cc : sr.cells) {
              if (cc.col < rule.start_col || cc.col > rule.end_col || !cc.numeric_value.has_value()) continue;
              vals.push_back(*cc.numeric_value);
            }
          }
          if (!vals.empty()) {
            cf_valid[cri] = true;
            std::sort(vals.begin(), vals.end());
            cf_minmax[cri] = {vals.front(), std::max(vals.back(), vals.front() + 1e-6)};
            if (rule.kind == ConditionalRuleKind::AboveAverage) {
              double s = 0.0;
              for (double v : vals) s += v;
              cf_cutoff[cri] = s / static_cast<double>(vals.size());
            } else if (rule.kind == ConditionalRuleKind::TopN || rule.kind == ConditionalRuleKind::BottomN) {
              const std::size_t k = static_cast<std::size_t>(std::max(1, static_cast<int>(std::llround(rule.threshold > 0.0 ? rule.threshold : 10.0))));
              cf_cutoff[cri] = (rule.kind == ConditionalRuleKind::TopN)
                                   ? vals[vals.size() > k ? (vals.size() - k) : 0]
                                   : vals[std::min(k - 1, vals.size() - 1)];
            }
          }
        }
        auto draw_pdf_sparkline = [&](const SparklineGroup& sg, double x, double y, double w, double h) {
          std::string_view dr = sg.data_range;
          if (const std::size_t bang = dr.rfind('!'); bang != std::string_view::npos) dr = dr.substr(bang + 1);
          const std::size_t colon = dr.find(':');
          auto a = CellAddress::Parse(colon == std::string_view::npos ? dr : dr.substr(0, colon));
          auto b = (colon == std::string_view::npos) ? a : CellAddress::Parse(dr.substr(colon + 1));
          if (!a || !b) return;
          const std::uint32_t sr0 = std::min(a->row, b->row);
          const std::uint32_t sr1 = std::max(a->row, b->row);
          const std::uint32_t sc0 = std::min(a->col, b->col);
          const std::uint32_t sc1 = std::max(a->col, b->col);
          std::vector<double> pts;
          for (std::uint32_t rr = sr0; rr <= sr1; ++rr) {
            for (std::uint32_t cc = sc0; cc <= sc1; ++cc) {
              if (const OfficeCell* sc = ws.CellAt(rr, cc); sc && sc->numeric_value.has_value()) {
                pts.push_back(*sc->numeric_value);
              }
            }
          }
          if (pts.empty() || w < 8.0 || h < 6.0) return;
          double mn = pts.front(), mx = pts.front();
          for (double v : pts) { mn = std::min(mn, v); mx = std::max(mx, v); }
          const double span = std::max(1e-6, mx - mn);
          const PdfRgb col = sg.color_rgb.empty() ? PdfRgb{0.17, 0.34, 0.60} : ParseRgbHex(sg.color_rgb);
          const PdfRgb neg_col = sg.negative_color_rgb.empty() ? PdfRgb{0.82, 0.22, 0.22} : ParseRgbHex(sg.negative_color_rgb);
          const double pad = 2.5;
          const double iw = w - pad * 2.0;
          const double ih = h - pad * 2.0;
          if (sg.kind == SparklineKind::Column || sg.kind == SparklineKind::WinLoss) {
            const double bw = std::max(1.5, iw / static_cast<double>(pts.size()) - 1.0);
            const double step = iw / static_cast<double>(pts.size());
            const double mid_y = y + pad + ih * 0.5;
            for (std::size_t i = 0; i < pts.size(); ++i) {
              const double bx = x + pad + static_cast<double>(i) * step;
              if (sg.kind == SparklineKind::WinLoss) {
                const bool pos = pts[i] >= 0.0;
                p.FillRect(bx, pos ? (y + pad) : mid_y, bw, ih * 0.45, pos ? col : neg_col);
              } else {
                const double frac = std::clamp((pts[i] - std::min(0.0, mn)) / std::max(1e-6, mx - std::min(0.0, mn)), 0.08, 1.0);
                const double bh = ih * frac;
                p.FillRect(bx, y + pad + (ih - bh), bw, bh, pts[i] < 0.0 ? neg_col : col);
              }
            }
          } else {
            const double step = (pts.size() > 1) ? (iw / static_cast<double>(pts.size() - 1)) : 0.0;
            for (std::size_t i = 1; i < pts.size(); ++i) {
              const double x0 = x + pad + static_cast<double>(i - 1) * step;
              const double y0 = y + pad + ih * (1.0 - (pts[i - 1] - mn) / span);
              const double x1 = x + pad + static_cast<double>(i) * step;
              const double y1 = y + pad + ih * (1.0 - (pts[i] - mn) / span);
              p.DrawLine(x0, y0, x1, y1, col, 1.0);
            }
          }
        };

        for (std::size_t ri = 0; ri < page_rows.size(); ++ri) {
          const std::uint32_t r = page_rows[ri];
          const double ry = grid_top + static_cast<double>(ri + 1) * row_h;
          p.FillRect(m, ry, hdr_col_w, row_h, {0.96, 0.97, 0.98});
          if (opt.include_gridlines) p.StrokeRect(m, ry, hdr_col_w, row_h, {0.82, 0.85, 0.89}, 0.5);
          p.DrawText(ctx, m + 6.0, ry + 12.5, std::to_string(r), 8.0, {0.40, 0.45, 0.50});
          for (std::size_t ci = 0; ci < page_cols.size(); ++ci) {
            const std::uint32_t c = page_cols[ci];
            const double cx = m + hdr_col_w + static_cast<double>(ci) * col_w;
            const OfficeCell* cell = ws.CellAt(r, c);
            std::optional<PdfRgb> eff_bg = (cell && !cell->fill_rgb.empty())
                                               ? std::optional<PdfRgb>(ParseRgbHex(cell->fill_rgb))
                                               : std::nullopt;
            std::optional<PdfRgb> eff_fg;
            bool tbl_bold = false;
            for (const auto& tbl : ws.tables) {
              if (r < tbl.range.start.row || r > tbl.range.end.row || c < tbl.range.start.col || c > tbl.range.end.col) continue;
              const bool is_hdr = tbl.header && r == tbl.range.start.row;
              tbl_bold = is_hdr || (tbl.totals && r == tbl.range.end.row);
              if (!eff_bg) {
                const PdfRgb acc = tbl.accent_rgb.empty() ? PdfRgb{0.17, 0.34, 0.60} : ParseRgbHex(tbl.accent_rgb);
                if (is_hdr) { eff_bg = acc; eff_fg = PdfRgb{1.0, 1.0, 1.0}; }
                else if (tbl.banded_rows && ((r - tbl.range.start.row - (tbl.header ? 1 : 0)) % 2 == 0)) {
                  eff_bg = PdfRgb{1.0 - (1.0 - acc.r) * 0.14, 1.0 - (1.0 - acc.g) * 0.14, 1.0 - (1.0 - acc.b) * 0.14};
                }
              }
              break;
            }
            std::optional<std::pair<double, PdfRgb>> pdf_databar;
            if (cell) {
              for (std::size_t cri = 0; cri < ws.conditional_rules.size(); ++cri) {
                const auto& rule = ws.conditional_rules[cri];
                if (r < rule.start_row || r > rule.end_row || c < rule.start_col || c > rule.end_col) continue;
                if (cell->numeric_value.has_value()) {
                  const double v = *cell->numeric_value;
                  if (rule.kind == ConditionalRuleKind::DataBar && cf_valid[cri]) {
                    const double lo = std::min(0.0, cf_minmax[cri].first);
                    const double hi = cf_minmax[cri].second;
                    const double frac = std::clamp((v - lo) / std::max(1e-6, hi - lo), 0.0, 1.0);
                    pdf_databar = std::make_pair(frac, rule.fill_rgb.empty() ? PdfRgb{0.39, 0.76, 0.52} : ParseRgbHex(rule.fill_rgb));
                  } else if ((rule.kind == ConditionalRuleKind::GreaterThan && v > rule.threshold) ||
                             (rule.kind == ConditionalRuleKind::LessThan && v < rule.threshold) ||
                             (cf_valid[cri] && rule.kind == ConditionalRuleKind::TopN && v >= cf_cutoff[cri]) ||
                             (cf_valid[cri] && rule.kind == ConditionalRuleKind::BottomN && v <= cf_cutoff[cri]) ||
                             (cf_valid[cri] && rule.kind == ConditionalRuleKind::AboveAverage && v > cf_cutoff[cri])) {
                    eff_bg = rule.fill_rgb.empty() ? PdfRgb{0.86, 0.98, 0.90} : ParseRgbHex(rule.fill_rgb);
                    if (!rule.text_rgb.empty()) eff_fg = ParseRgbHex(rule.text_rgb);
                    tbl_bold |= rule.bold;
                  }
                } else if (rule.kind == ConditionalRuleKind::TextContains && !rule.text_match.empty() &&
                           internal::ToLowerAscii(cell->DisplayText()).find(internal::ToLowerAscii(rule.text_match)) != std::string::npos) {
                  eff_bg = rule.fill_rgb.empty() ? PdfRgb{0.99, 0.95, 0.78} : ParseRgbHex(rule.fill_rgb);
                }
              }
            }
            if (eff_bg) p.FillRect(cx, ry, col_w, row_h, *eff_bg);
            if (pdf_databar && pdf_databar->first > 0.01) {
              p.FillRect(cx + 1.5, ry + 2.0, (col_w - 3.0) * pdf_databar->first, row_h - 4.0, pdf_databar->second);
            }
            for (const auto& sg : ws.sparklines) {
              if (auto tc = CellAddress::Parse(sg.target_cell); tc && tc->row == r && tc->col == c) {
                draw_pdf_sparkline(sg, cx, ry, col_w, row_h);
                break;
              }
            }
            if (opt.include_gridlines) p.StrokeRect(cx, ry, col_w, row_h, {0.85, 0.88, 0.91}, 0.45);
            if (cell) {
              std::string txt(cell->DisplayText());
              if (!txt.empty()) {
                const bool has_link = (!cell->hyperlink.empty() && opt.include_hyperlinks);
                const PdfRgb fg = has_link ? PdfRgb{0.05, 0.35, 0.72}
                                           : (eff_fg ? *eff_fg
                                                     : (!cell->text_rgb.empty() ? ParseRgbHex(cell->text_rgb) : PdfRgb{0.12, 0.14, 0.16}));
                const bool is_bold = cell->bold || tbl_bold;
                const bool right_align = (cell->align == ParagraphAlign::Right) ||
                                         (cell->align == ParagraphAlign::Default && cell->numeric_value.has_value());
                const double tw = ctx.MeasureTextWidthPt(txt, 8.5, is_bold);
                const double tx = right_align ? std::max(cx + 3.0, cx + col_w - tw - 4.0) : (cx + 4.0);
                p.DrawText(ctx, tx, ry + 12.5, txt, 8.5, fg, is_bold, cell->italic);
                if (has_link) {
                  p.DrawLine(tx, ry + 14.0, std::min(cx + col_w - 2.0, tx + tw), ry + 14.0, fg, 0.5);
                  p.AddUriLink(cx, ry, col_w, row_h, cell->hyperlink);
                }
              }
            }
          }
        }
        if (r1 == max_r && c0 == 1 && !ws.charts.empty()) {
          const double ch_y = grid_top + static_cast<double>(page_rows.size() + 1) * row_h + 12.0;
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

  // Handout multi-slide grid layout (2, 4, or 6 slides per portrait page with note lines)
  if (opt.handout_slides_per_page == 2 || opt.handout_slides_per_page == 4 || opt.handout_slides_per_page == 6) {
    const double pw = opt.page_width_pt > 200.0 ? opt.page_width_pt : 595.3;
    const double ph = opt.page_height_pt > 200.0 ? opt.page_height_pt : 841.9;
    const double m = 36.0;
    const std::uint32_t per_page = opt.handout_slides_per_page;
    const std::uint32_t cols = (per_page == 2) ? 1U : 2U;
    const std::uint32_t rows = per_page / cols;
    const double gap = 16.0;
    const double slot_w = (pw - m * 2.0 - gap * static_cast<double>(cols - 1)) / static_cast<double>(cols);
    const double slot_h = (ph - m * 2.0 - 20.0 - gap * static_cast<double>(rows - 1)) / static_cast<double>(rows);

    std::vector<std::size_t> visible_slides;
    for (std::size_t i = 0; i < pres.slides.size(); ++i) {
      if (!pres.slides[i].hidden) visible_slides.push_back(i);
    }
    for (std::size_t base = 0; base < visible_slides.size(); base += per_page) {
      pages.emplace_back();
      auto& p = pages.back();
      p.width_pt = pw;
      p.height_pt = ph;
      p.DrawText(ctx, m, m + 10.0, "Presentation Handouts", 10.5, {0.35, 0.40, 0.48}, true);
      for (std::uint32_t k = 0; k < per_page && base + k < visible_slides.size(); ++k) {
        const std::size_t si = visible_slides[base + k];
        const auto& slide = pres.slides[si];
        const std::uint32_t r = k / cols;
        const std::uint32_t c = k % cols;
        const double sx = m + static_cast<double>(c) * (slot_w + gap);
        const double sy = m + 22.0 + static_cast<double>(r) * (slot_h + gap);
        const double thumb_h = std::min(slot_h * 0.72, slot_w * (sh / sw));
        const double thumb_w = thumb_h * (sw / sh);
        const double tx = sx + (slot_w - thumb_w) * 0.5;
        PdfRgb bg{1.0, 1.0, 1.0};
        if (!slide.background_rgb.empty()) bg = ParseRgbHex(slide.background_rgb, bg);
        else if (!pres.master.background_rgb.empty()) bg = ParseRgbHex(pres.master.background_rgb, bg);
        p.FillRect(tx, sy, thumb_w, thumb_h, bg);
        p.StrokeRect(tx, sy, thumb_w, thumb_h, {0.68, 0.72, 0.78}, 0.8);
        const PdfRgb accent = !pres.master.accent_rgb.empty()
            ? ParseRgbHex(pres.master.accent_rgb)
            : PdfRgb{0.17, 0.34, 0.60};
        p.FillRect(tx, sy, thumb_w, 3.0, accent);
        const std::string title = slide.title.empty() ? ("Slide " + std::to_string(si + 1)) : slide.title;
        p.DrawText(ctx, tx + 8.0, sy + 18.0, title, 9.5, {0.12, 0.16, 0.22}, true);
        double body_y = sy + 30.0;
        for (const auto& el : slide.elements) {
          if (body_y > sy + thumb_h - 8.0) break;
          const std::string txt = el.PlainText();
          if (txt.empty() || txt == title) continue;
          auto utf8_trunc = [](std::string_view s, std::size_t max_bytes) {
            if (s.size() <= max_bytes) return std::string(s);
            std::size_t cut = max_bytes;
            while (cut > 0 && (static_cast<unsigned char>(s[cut]) & 0xC0U) == 0x80U) --cut;
            return std::string(s.substr(0, cut));
          };
          p.DrawText(ctx, tx + 8.0, body_y, utf8_trunc(txt, 48), 7.5, {0.30, 0.35, 0.42});
          body_y += 10.0;
        }
        p.DrawText(ctx, tx, sy + thumb_h + 11.0, "Slide " + std::to_string(si + 1), 8.0, {0.42, 0.46, 0.54}, true);
        // Speaker notes lines underneath thumbnail
        for (int ln = 0; ln < 3; ++ln) {
          const double ly = sy + thumb_h + 22.0 + static_cast<double>(ln) * 11.0;
          if (ly > sy + slot_h - 2.0) break;
          p.DrawLine(tx, ly, tx + thumb_w, ly, {0.82, 0.85, 0.90}, 0.45);
        }
      }
    }
    return;
  }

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

    auto render_el = [&](auto&& self, const SlideElement& el, double ex, double ey, double ew, double eh) -> void {
      if ((el.kind == SlideElementKind::Group || el.kind == SlideElementKind::Diagram) && !el.children.empty()) {
        const double cw = el.child_width_pt > 0.0 ? el.child_width_pt : ew;
        const double ch = el.child_height_pt > 0.0 ? el.child_height_pt : eh;
        if (cw <= 0.0 || ch <= 0.0) return;
        const double sx = ew / cw;
        const double sy = eh / ch;
        for (const auto& child : el.children) {
          self(self, child, ex + (child.x_pt - el.child_x_pt) * sx, ey + (child.y_pt - el.child_y_pt) * sy,
               child.width_pt * sx, child.height_pt * sy);
        }
        return;
      }
      if (el.kind == SlideElementKind::Chart && el.chart) {
        DrawVectorChart(ctx, p, *el.chart, ex, ey, ew, eh);
        return;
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
        return;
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
        return;
      }
      if (!el.custom_paths.empty() || el.kind == SlideElementKind::Shape || el.shape_kind != SlideShapeKind::None) {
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
          std::string run_link;
          for (const auto& r : para.runs) {
            if (!r.hyperlink.empty()) { run_link = r.hyperlink; break; }
          }
          for (const auto& line : WrapTextLines(ctx, t, ew - 16.0, base_pt, b)) {
            if (ty > ey + eh) break;
            double lx = ex + 8.0;
            const ParagraphAlign al = (para.align != ParagraphAlign::Default) ? para.align : el.align;
            const double lw = ctx.MeasureTextWidthPt(line, base_pt, b);
            if (al == ParagraphAlign::Center) lx = ex + (ew - lw) * 0.5;
            else if (al == ParagraphAlign::Right) lx = ex + ew - lw - 8.0;
            const PdfRgb line_col = (!run_link.empty() && opt.include_hyperlinks) ? PdfRgb{0.05, 0.35, 0.72} : fg;
            p.DrawText(ctx, lx, ty, line, base_pt, line_col, b, it);
            if (!run_link.empty() && opt.include_hyperlinks) {
              p.DrawLine(lx, ty + 2.0, lx + lw, ty + 2.0, line_col, 0.7);
              p.AddUriLink(lx, ty - base_pt, std::max(12.0, lw), base_pt * 1.25, run_link);
            }
            ty += base_pt * 1.38;
          }
        }
      }
      if (!el.hyperlink.empty() && opt.include_hyperlinks) {
        p.AddUriLink(ex, ey, ew, eh, el.hyperlink);
      }
    };

    for (const auto& mel : pres.master.elements) {
      render_el(render_el, mel, mel.x_pt, mel.y_pt,
                mel.width_pt > 1.0 ? mel.width_pt : 320.0,
                mel.height_pt > 1.0 ? mel.height_pt : 80.0);
    }
    for (const auto& iel : slide.inherited_elements) {
      render_el(render_el, iel, iel.x_pt, iel.y_pt,
                iel.width_pt > 1.0 ? iel.width_pt : 320.0,
                iel.height_pt > 1.0 ? iel.height_pt : 80.0);
    }
    for (const auto& el : slide.elements) {
      render_el(render_el, el, el.x_pt, el.y_pt,
                el.width_pt > 1.0 ? el.width_pt : 320.0,
                el.height_pt > 1.0 ? el.height_pt : 80.0);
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

// ISO 32000-2 V=5 R=6 AES-256-CBC PDF Standard Security Handler powered by mbedTLS 3.6.8.
struct PdfEncryptorV5R6 {
  bool enabled = false;
  std::array<std::uint8_t, 32> file_key{};
  std::array<std::uint8_t, 16> file_id{};
  std::array<std::uint8_t, 48> U{};
  std::array<std::uint8_t, 32> UE{};
  std::array<std::uint8_t, 48> O{};
  std::array<std::uint8_t, 32> OE{};
  std::array<std::uint8_t, 16> Perms{};
  std::int32_t P = -3904;

  static std::vector<std::uint8_t> RandBytes(std::size_t n) {
    std::vector<std::uint8_t> out(n, 0);
    if (n == 0) return out;
    mbedtls_entropy_context entropy;
    mbedtls_ctr_drbg_context ctr_drbg;
    mbedtls_entropy_init(&entropy);
    mbedtls_ctr_drbg_init(&ctr_drbg);
    const char* pers = "huxerui_office_pdf_v5r6";
    bool ok = (mbedtls_ctr_drbg_seed(&ctr_drbg, mbedtls_entropy_func, &entropy,
                                     reinterpret_cast<const unsigned char*>(pers),
                                     std::strlen(pers)) == 0 &&
               mbedtls_ctr_drbg_random(&ctr_drbg, out.data(), out.size()) == 0);
    mbedtls_ctr_drbg_free(&ctr_drbg);
    mbedtls_entropy_free(&entropy);
    if (!ok) {
      std::random_device rd;
      for (std::size_t i = 0; i < n; ++i) out[i] = static_cast<std::uint8_t>(rd() & 0xFFU);
    }
    return out;
  }

  static std::vector<std::uint8_t> HashMd(mbedtls_md_type_t type, std::span<const std::uint8_t> data) {
    const mbedtls_md_info_t* info = mbedtls_md_info_from_type(type);
    if (!info) return std::vector<std::uint8_t>(32, 0);
    std::vector<std::uint8_t> out(mbedtls_md_get_size(info), 0);
    (void)mbedtls_md(info, data.data(), data.size(), out.data());
    return out;
  }

  // ISO 32000-2 Algorithm 2.B (R=6 iterative SHA-256/384/512 + AES-128-CBC hardening)
  static std::array<std::uint8_t, 32> ComputeHash2B(std::string_view password,
                                                    std::span<const std::uint8_t> salt,
                                                    std::span<const std::uint8_t> udata) {
    const std::size_t pw_len = std::min<std::size_t>(password.size(), 127);
    std::vector<std::uint8_t> init;
    init.reserve(pw_len + salt.size() + udata.size());
    init.insert(init.end(), password.begin(), password.begin() + static_cast<std::ptrdiff_t>(pw_len));
    init.insert(init.end(), salt.begin(), salt.end());
    init.insert(init.end(), udata.begin(), udata.end());
    std::vector<std::uint8_t> K = HashMd(MBEDTLS_MD_SHA256, init);

    for (std::size_t round = 0;; ++round) {
      std::vector<std::uint8_t> K1;
      const std::size_t unit_len = pw_len + K.size() + udata.size();
      K1.reserve(unit_len * 64);
      for (int rep = 0; rep < 64; ++rep) {
        K1.insert(K1.end(), password.begin(), password.begin() + static_cast<std::ptrdiff_t>(pw_len));
        K1.insert(K1.end(), K.begin(), K.end());
        K1.insert(K1.end(), udata.begin(), udata.end());
      }
      std::vector<std::uint8_t> E(K1.size(), 0);
      mbedtls_aes_context aes;
      mbedtls_aes_init(&aes);
      unsigned char iv[16];
      std::memcpy(iv, K.data() + 16, 16);
      (void)mbedtls_aes_setkey_enc(&aes, K.data(), 128);
      (void)mbedtls_aes_crypt_cbc(&aes, MBEDTLS_AES_ENCRYPT, K1.size(), iv, K1.data(), E.data());
      mbedtls_aes_free(&aes);

      unsigned int rem = 0;
      for (int i = 0; i < 16; ++i) rem = (rem * 256U + E[static_cast<std::size_t>(i)]) % 3U;
      const mbedtls_md_type_t md = (rem == 0) ? MBEDTLS_MD_SHA256
                                              : ((rem == 1) ? MBEDTLS_MD_SHA384 : MBEDTLS_MD_SHA512);
      K = HashMd(md, E);
      if (K.size() < 32) K.resize(32, 0);
      if (round >= 320 || (round >= 63 && !E.empty() && E.back() <= static_cast<std::uint8_t>(round - 31))) break;
    }
    std::array<std::uint8_t, 32> res{};
    if (K.size() >= 32) std::memcpy(res.data(), K.data(), 32);
    return res;
  }

  static void Aes256CbcNoPad(std::span<const std::uint8_t> key32,
                             std::span<const std::uint8_t> iv16,
                             std::span<const std::uint8_t> in,
                             std::uint8_t* out) {
    mbedtls_aes_context aes;
    mbedtls_aes_init(&aes);
    unsigned char iv[16];
    std::memcpy(iv, iv16.data(), 16);
    (void)mbedtls_aes_setkey_enc(&aes, key32.data(), 256);
    (void)mbedtls_aes_crypt_cbc(&aes, MBEDTLS_AES_ENCRYPT, in.size(), iv, in.data(), out);
    mbedtls_aes_free(&aes);
  }

  void Init(const PdfExportOptions& opt) {
    if (opt.user_password.empty() && opt.owner_password.empty()) return;
    enabled = true;
    const std::string& upw = opt.user_password;
    const std::string& opw = opt.owner_password.empty() ? opt.user_password : opt.owner_password;

    auto fk = RandBytes(32);
    std::memcpy(file_key.data(), fk.data(), 32);
    auto fid = RandBytes(16);
    std::memcpy(file_id.data(), fid.data(), 16);

    std::uint32_t perms = 0xFFFFF0C0U;
    if (opt.allow_print) perms |= (0x0004U | 0x0800U);
    if (opt.allow_modify) perms |= 0x0008U;
    if (opt.allow_copy) perms |= (0x0010U | 0x0200U);
    P = static_cast<std::int32_t>(perms);

    // Algorithm 8: U & UE
    const auto u_salts = RandBytes(16);
    const std::span<const std::uint8_t> u_val_salt(u_salts.data(), 8);
    const std::span<const std::uint8_t> u_key_salt(u_salts.data() + 8, 8);
    const auto u_hash = ComputeHash2B(upw, u_val_salt, {});
    std::memcpy(U.data(), u_hash.data(), 32);
    std::memcpy(U.data() + 32, u_val_salt.data(), 8);
    std::memcpy(U.data() + 40, u_key_salt.data(), 8);
    const auto u_enc_key = ComputeHash2B(upw, u_key_salt, {});
    const std::array<std::uint8_t, 16> zero_iv{};
    Aes256CbcNoPad(u_enc_key, zero_iv, file_key, UE.data());

    // Algorithm 9: O & OE
    const auto o_salts = RandBytes(16);
    const std::span<const std::uint8_t> o_val_salt(o_salts.data(), 8);
    const std::span<const std::uint8_t> o_key_salt(o_salts.data() + 8, 8);
    const auto o_hash = ComputeHash2B(opw, o_val_salt, U);
    std::memcpy(O.data(), o_hash.data(), 32);
    std::memcpy(O.data() + 32, o_val_salt.data(), 8);
    std::memcpy(O.data() + 40, o_key_salt.data(), 8);
    const auto o_enc_key = ComputeHash2B(opw, o_key_salt, U);
    Aes256CbcNoPad(o_enc_key, zero_iv, file_key, OE.data());

    // Algorithm 10: Perms (16 bytes encrypted with AES-256-ECB)
    std::array<std::uint8_t, 16> pblk{};
    pblk[0] = static_cast<std::uint8_t>(perms & 0xFFU);
    pblk[1] = static_cast<std::uint8_t>((perms >> 8) & 0xFFU);
    pblk[2] = static_cast<std::uint8_t>((perms >> 16) & 0xFFU);
    pblk[3] = static_cast<std::uint8_t>((perms >> 24) & 0xFFU);
    pblk[4] = pblk[5] = pblk[6] = pblk[7] = 0xFFU;
    pblk[8] = 'T';
    pblk[9] = 'a';
    pblk[10] = 'd';
    pblk[11] = 'b';
    const auto p_pad = RandBytes(4);
    std::memcpy(pblk.data() + 12, p_pad.data(), 4);
    mbedtls_aes_context aes;
    mbedtls_aes_init(&aes);
    (void)mbedtls_aes_setkey_enc(&aes, file_key.data(), 256);
    (void)mbedtls_aes_crypt_ecb(&aes, MBEDTLS_AES_ENCRYPT, pblk.data(), Perms.data());
    mbedtls_aes_free(&aes);
  }

  std::string EncryptBytes(std::string_view plain) const {
    if (!enabled) return std::string(plain);
    const auto iv = RandBytes(16);
    const std::size_t pad = 16 - (plain.size() % 16);
    std::vector<std::uint8_t> src(plain.size() + pad, static_cast<std::uint8_t>(pad));
    if (!plain.empty()) std::memcpy(src.data(), plain.data(), plain.size());
    std::string out(16 + src.size(), '\0');
    std::memcpy(out.data(), iv.data(), 16);
    Aes256CbcNoPad(file_key, iv, src, reinterpret_cast<std::uint8_t*>(out.data() + 16));
    return out;
  }

  static std::string ToHexStr(std::span<const std::uint8_t> data) {
    static constexpr char kHex[] = "0123456789ABCDEF";
    std::string out;
    out.reserve(data.size() * 2 + 2);
    out.push_back('<');
    for (std::uint8_t b : data) {
      out.push_back(kHex[(b >> 4) & 0xF]);
      out.push_back(kHex[b & 0xF]);
    }
    out.push_back('>');
    return out;
  }

  std::string EncryptUtf16BeHex(std::string_view utf8) const {
    if (!enabled) return PdfUtf16BeHex(utf8);
    std::string raw;
    raw.push_back(static_cast<char>(0xFE));
    raw.push_back(static_cast<char>(0xFF));
    std::size_t pos = 0;
    while (pos < utf8.size()) {
      const std::uint32_t cp = NextUtf8Codepoint(utf8, pos);
      if (cp <= 0xFFFF) {
        raw.push_back(static_cast<char>((cp >> 8) & 0xFF));
        raw.push_back(static_cast<char>(cp & 0xFF));
      } else if (cp <= 0x10FFFF) {
        const std::uint32_t adj = cp - 0x10000;
        const std::uint16_t hi = static_cast<std::uint16_t>(0xD800 + (adj >> 10));
        const std::uint16_t lo = static_cast<std::uint16_t>(0xDC00 + (adj & 0x3FF));
        raw.push_back(static_cast<char>((hi >> 8) & 0xFF));
        raw.push_back(static_cast<char>(hi & 0xFF));
        raw.push_back(static_cast<char>((lo >> 8) & 0xFF));
        raw.push_back(static_cast<char>(lo & 0xFF));
      }
    }
    const std::string enc = EncryptBytes(raw);
    return ToHexStr(std::span<const std::uint8_t>(reinterpret_cast<const std::uint8_t*>(enc.data()), enc.size()));
  }

  std::string EncryptAsciiStr(std::string_view ascii) const {
    if (!enabled) return PdfWinAnsiLiteral(ascii);
    const std::string enc = EncryptBytes(ascii);
    return ToHexStr(std::span<const std::uint8_t>(reinterpret_cast<const std::uint8_t*>(enc.data()), enc.size()));
  }
};

Bytes SerializePdfDocument(PdfRenderContext& ctx,
                           const std::vector<PdfPage>& pages,
                           const std::vector<PdfBookmark>& bookmarks,
                           const PdfExportOptions& options) {
  PdfEncryptorV5R6 crypto;
  crypto.Init(options);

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
    const std::string ttf_raw = comp_ttf ? *comp_ttf : subset->ttf_binary;
    const std::string ttf_payload = crypto.EncryptBytes(ttf_raw);
    std::ostringstream ff2;
    ff2 << "<< /Length " << ttf_payload.size()
        << " /Length1 " << subset->ttf_binary.size()
        << (comp_ttf ? " /Filter /FlateDecode" : "")
        << " >>\nstream\n" << ttf_payload << "\nendstream";
    const std::size_t ff2_id = add_obj(ff2.str());

    const auto comp_cmap = internal::FlateCompress(subset->tounicode_cmap);
    const std::string cmap_raw = comp_cmap ? *comp_cmap : subset->tounicode_cmap;
    const std::string cmap_payload = crypto.EncryptBytes(cmap_raw);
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
        << " /CIDSystemInfo << /Registry " << crypto.EncryptAsciiStr("Adobe")
        << " /Ordering " << crypto.EncryptAsciiStr("Identity") << " /Supplement 0 >>"
        << " /FontDescriptor " << fd_id << " 0 R"
        << " /CIDToGIDMap /Identity /DW 1000 /W " << subset->widths_array << " >>";
    const std::size_t cid_id = add_obj(cid.str());

    std::ostringstream t0;
    t0 << "<< /Type /Font /Subtype /Type0 /BaseFont /" << ps_name
       << " /Encoding /Identity-H /DescendantFonts [" << cid_id << " 0 R]"
       << " /ToUnicode " << tu_id << " 0 R >>";
    return add_obj(t0.str());
  };

  // Optional /F5 CJK + /F6../F9 Latin TrueType + /FM1..N MicroTeX Math CIDFontType2 subsets
  const std::size_t f5_id = emit_subset_cid_font(ctx.cjk_font, "HUXCJK+UnicodeSans");
  const std::size_t f6_id = emit_subset_cid_font(ctx.latin_regular, "HUXLAT+SansRegular");
  const std::size_t f7_id = emit_subset_cid_font(ctx.latin_bold, "HUXLAT+SansBold");
  const std::size_t f8_id = emit_subset_cid_font(ctx.latin_italic, "HUXLAT+SansItalic");
  const std::size_t f9_id = emit_subset_cid_font(ctx.latin_mono, "HUXLAT+MonoRegular");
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
      const std::string sm_data = crypto.EncryptBytes(*img.smask_stream);
      std::ostringstream sm;
      sm << "<< /Type /XObject /Subtype /Image /Width " << img.width << " /Height " << img.height
         << " /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode"
         << " /Length " << sm_data.size() << " >>\nstream\n"
         << sm_data << "\nendstream";
      smask_id = add_obj(sm.str());
    }
    const std::string im_data = crypto.EncryptBytes(img.stream_data);
    std::ostringstream im;
    im << "<< /Type /XObject /Subtype /Image /Width " << img.width << " /Height " << img.height
       << " /ColorSpace " << img.color_space << " /BitsPerComponent " << img.bits_per_component
       << " /Filter " << img.filter;
    if (!img.decode_parms.empty()) im << " /DecodeParms " << img.decode_parms;
    if (smask_id > 0) im << " /SMask " << smask_id << " 0 R";
    im << " /Length " << im_data.size() << " >>\nstream\n"
       << im_data << "\nendstream";
    xobj_entries.emplace_back(img.name, add_obj(im.str()));
  }

  std::ostringstream res_dict;
  res_dict << "<< /Font << /F1 " << f1_id << " 0 R /F2 " << f2_id
           << " 0 R /F3 " << f3_id << " 0 R /F4 " << f4_id << " 0 R";
  if (f5_id > 0) res_dict << " /F5 " << f5_id << " 0 R";
  if (f6_id > 0) res_dict << " /F6 " << f6_id << " 0 R";
  if (f7_id > 0) res_dict << " /F7 " << f7_id << " 0 R";
  if (f8_id > 0) res_dict << " /F8 " << f8_id << " 0 R";
  if (f9_id > 0) res_dict << " /F9 " << f9_id << " 0 R";
  for (const auto& [alias, oid] : math_font_ids) res_dict << " /" << alias << ' ' << oid << " 0 R";
  res_dict << " >>";
  if (!xobj_entries.empty()) {
    res_dict << " /XObject <<";
    for (const auto& [name, oid] : xobj_entries) res_dict << " /" << name << ' ' << oid << " 0 R";
    res_dict << " >>";
  }
  res_dict << " >>";
  const std::string shared_resources = res_dict.str();

  // Pre-allocate page object IDs so internal /GoTo link annotations can reference any destination page
  std::vector<std::size_t> page_ids;
  page_ids.reserve(pages.size());
  for (std::size_t pi = 0; pi < pages.size(); ++pi) page_ids.push_back(add_obj(""));

  for (std::size_t pi = 0; pi < pages.size(); ++pi) {
    const auto& pg = pages[pi];
    const std::string raw_content = pg.stream.str();
    const auto comp = (raw_content.size() > 128) ? internal::FlateCompress(raw_content) : std::nullopt;
    const bool use_comp = comp.has_value() && comp->size() < raw_content.size();
    const std::string unenc = use_comp ? *comp : raw_content;
    const std::string payload = crypto.EncryptBytes(unenc);
    std::ostringstream cs;
    cs << "<< /Length " << payload.size() << (use_comp ? " /Filter /FlateDecode" : "")
       << " >>\nstream\n" << payload << ((use_comp || crypto.enabled) ? "\nendstream" : "endstream");
    const std::size_t content_id = add_obj(cs.str());

    std::vector<std::size_t> annot_ids;
    for (const auto& lnk : pg.links) {
      std::ostringstream ao;
      ao << "<< /Type /Annot /Subtype /Link /Rect ["
         << FmtNum(lnk.x1) << ' ' << FmtNum(lnk.y1) << ' '
         << FmtNum(lnk.x2) << ' ' << FmtNum(lnk.y2) << "] /Border [0 0 0]";
      if (!lnk.uri.empty()) {
        ao << " /A << /S /URI /URI " << crypto.EncryptAsciiStr(lnk.uri) << " >>";
      } else if (!lnk.dest_title.empty()) {
        std::size_t dst_page = 0;
        double dst_y = pages.front().height_pt;
        for (const auto& bm : bookmarks) {
          if (bm.title == lnk.dest_title) {
            dst_page = std::min(bm.page_index, page_ids.size() - 1);
            dst_y = pages[dst_page].Y(bm.y_top_pt);
            break;
          }
        }
        ao << " /A << /S /GoTo /D [" << page_ids[dst_page] << " 0 R /XYZ 0 " << FmtNum(dst_y) << " null] >>";
      }
      ao << " >>";
      annot_ids.push_back(add_obj(ao.str()));
    }

    std::ostringstream po;
    po << "<< /Type /Page /Parent " << pages_id << " 0 R"
       << " /MediaBox [0 0 " << FmtNum(pg.width_pt) << ' ' << FmtNum(pg.height_pt) << "]"
       << " /Resources " << shared_resources
       << " /Contents " << content_id << " 0 R";
    if (!annot_ids.empty()) {
      po << " /Annots [";
      for (std::size_t aid : annot_ids) po << aid << " 0 R ";
      po << "]";
    }
    po << " >>";
    objects[page_ids[pi] - 1] = po.str();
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
      bo << "<< /Title " << crypto.EncryptUtf16BeHex(bm.title)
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
  info << "<< /Producer " << crypto.EncryptUtf16BeHex("HuxerUI::Office Vector PDF Engine")
       << " /Title " << crypto.EncryptUtf16BeHex(ctx.doc.Metadata().title.empty() ? "Untitled" : ctx.doc.Metadata().title);
  if (!ctx.doc.Metadata().creator.empty()) {
    info << " /Author " << crypto.EncryptUtf16BeHex(ctx.doc.Metadata().creator);
  }
  info << " >>";
  const std::size_t info_id = add_obj(info.str());

  std::size_t encrypt_id = 0;
  if (crypto.enabled) {
    std::ostringstream enc;
    enc << "<< /Filter /Standard /V 5 /R 6 /Length 256"
        << " /CF << /StdCF << /AuthEvent /DocOpen /CFM /AESV3 /Length 32 >> >>"
        << " /StmF /StdCF /StrF /StdCF"
        << " /P " << crypto.P
        << " /O " << PdfEncryptorV5R6::ToHexStr(crypto.O)
        << " /OE " << PdfEncryptorV5R6::ToHexStr(crypto.OE)
        << " /U " << PdfEncryptorV5R6::ToHexStr(crypto.U)
        << " /UE " << PdfEncryptorV5R6::ToHexStr(crypto.UE)
        << " /Perms " << PdfEncryptorV5R6::ToHexStr(crypto.Perms)
        << " /EncryptMetadata true >>";
    encrypt_id = add_obj(enc.str());
  }

  {
    std::ostringstream cat;
    cat << "<< /Type /Catalog /Pages " << pages_id << " 0 R";
    if (outlines_id > 0) cat << " /Outlines " << outlines_id << " 0 R /PageMode /UseOutlines";
    cat << " >>";
    objects[catalog_id - 1] = cat.str();
  }

  std::string out = crypto.enabled ? "%PDF-1.7\n%\xE2\xE3\xCF\xD3\n" : "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n";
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
         " /Info " + std::to_string(info_id) + " 0 R";
  if (encrypt_id > 0) {
    const std::string id_hex = PdfEncryptorV5R6::ToHexStr(crypto.file_id);
    out += " /Encrypt " + std::to_string(encrypt_id) + " 0 R /ID [" + id_hex + " " + id_hex + "]";
  }
  out += " >>\nstartxref\n" + std::to_string(xref_offset) + "\n%%EOF\n";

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
  if (options.embed_latin_font) {
    (void)ctx.latin_regular.LoadLatin(false, false, false, options.font_path);
    (void)ctx.latin_bold.LoadLatin(true, false, false);
    (void)ctx.latin_italic.LoadLatin(false, true, false);
    (void)ctx.latin_mono.LoadLatin(false, false, true);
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
  return OfficeResult<Bytes>::Success(SerializePdfDocument(ctx, pages, bookmarks, options));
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

OfficeResult<Bytes> OfficeExporter::SlideToPng(const OfficeDocument& doc,
                                               std::size_t slide_index,
                                               std::uint32_t width_px,
                                               std::uint32_t height_px) {
  const Presentation* pres = doc.AsPresentation();
  if (!pres || slide_index >= pres->slides.size()) {
    return OfficeResult<Bytes>::Failure(OfficeError{
        .code = OfficeErrorCode::InvalidArgument,
        .message = "Presentation slide index out of range",
    });
  }
  const std::uint32_t W = std::clamp<std::uint32_t>(width_px, 160, 3840);
  const std::uint32_t H = std::clamp<std::uint32_t>(height_px, 90, 2160);
  const auto& slide = pres->slides[slide_index];
  const double sw = pres->slide_width_pt > 100.0 ? pres->slide_width_pt : 960.0;
  const double sh = pres->slide_height_pt > 100.0 ? pres->slide_height_pt : 540.0;
  const double sx = static_cast<double>(W) / sw;
  const double sy = static_cast<double>(H) / sh;

  std::vector<std::uint8_t> rgba(static_cast<std::size_t>(W) * H * 4, 255);
  auto to_u8 = [](double v) -> std::uint8_t {
    if (!std::isfinite(v)) return 0;
    return static_cast<std::uint8_t>(std::clamp(static_cast<int>(std::lround(std::clamp(v, 0.0, 1.0) * 255.0)), 0, 255));
  };
  auto fill_rect = [&](int x0, int y0, int rw, int rh, PdfRgb c, double alpha = 1.0) {
    if (rw <= 0 || rh <= 0) return;
    const int rx0 = std::clamp(x0, 0, static_cast<int>(W));
    const int ry0 = std::clamp(y0, 0, static_cast<int>(H));
    const int rx1 = std::clamp(static_cast<int>(std::min<std::int64_t>(static_cast<std::int64_t>(x0) + rw, W)), 0, static_cast<int>(W));
    const int ry1 = std::clamp(static_cast<int>(std::min<std::int64_t>(static_cast<std::int64_t>(y0) + rh, H)), 0, static_cast<int>(H));
    const std::uint8_t cr = to_u8(c.r), cg = to_u8(c.g), cb = to_u8(c.b);
    for (int y = ry0; y < ry1; ++y) {
      std::uint8_t* row = rgba.data() + static_cast<std::size_t>(y) * W * 4;
      for (int x = rx0; x < rx1; ++x) {
        std::uint8_t* px = row + static_cast<std::size_t>(x) * 4;
        if (alpha >= 0.999) {
          px[0] = cr; px[1] = cg; px[2] = cb; px[3] = 255;
        } else {
          px[0] = static_cast<std::uint8_t>(px[0] * (1.0 - alpha) + cr * alpha);
          px[1] = static_cast<std::uint8_t>(px[1] * (1.0 - alpha) + cg * alpha);
          px[2] = static_cast<std::uint8_t>(px[2] * (1.0 - alpha) + cb * alpha);
          px[3] = 255;
        }
      }
    }
  };
  auto stroke_rect = [&](int x0, int y0, int rw, int rh, PdfRgb c, int t = 2) {
    fill_rect(x0, y0, rw, t, c);
    fill_rect(x0, y0 + rh - t, rw, t, c);
    fill_rect(x0, y0, t, rh, c);
    fill_rect(x0 + rw - t, y0, t, rh, c);
  };

  PdfRgb bg{1.0, 1.0, 1.0};
  if (!slide.background_rgb.empty()) bg = ParseRgbHex(slide.background_rgb, bg);
  else if (!pres->master.background_rgb.empty()) bg = ParseRgbHex(pres->master.background_rgb, bg);
  else if (pres->theme == SlideTheme::Midnight) bg = {0.07, 0.11, 0.19};
  fill_rect(0, 0, static_cast<int>(W), static_cast<int>(H), bg);

  const PdfRgb accent = !pres->master.accent_rgb.empty()
      ? ParseRgbHex(pres->master.accent_rgb)
      : (pres->theme == SlideTheme::OfficeBlue ? PdfRgb{0.17, 0.34, 0.60} : PdfRgb{0.82, 0.28, 0.15});
  fill_rect(0, 0, static_cast<int>(W), std::max(4, static_cast<int>(std::lround(6.0 * sy))), accent);

  auto draw_el = [&](const SlideElement& el) {
    const auto safe_px = [](double v) -> int {
      if (!std::isfinite(v)) return 0;
      return static_cast<int>(std::lround(std::clamp(v, -100000.0, 100000.0)));
    };
    const int ex = safe_px(el.x_pt * sx);
    const int ey = safe_px(el.y_pt * sy);
    const int ew = std::max(8, safe_px((el.width_pt > 1.0 ? el.width_pt : 240.0) * sx));
    const int eh = std::max(8, safe_px((el.height_pt > 1.0 ? el.height_pt : 64.0) * sy));
    if (!el.fill_rgb.empty()) {
      fill_rect(ex, ey, ew, eh, ParseRgbHex(el.fill_rgb), std::clamp(el.opacity, 0.1, 1.0));
    } else if (el.kind == SlideElementKind::Audio) {
      fill_rect(ex, ey, ew, eh, {0.93, 0.95, 1.0});
    } else if (el.kind == SlideElementKind::Shape) {
      fill_rect(ex, ey, ew, eh, accent, 0.16);
    }
    if (!el.stroke_rgb.empty()) {
      stroke_rect(ex, ey, ew, eh, ParseRgbHex(el.stroke_rgb), std::max(1, static_cast<int>(std::lround(1.5 * sx))));
    } else if (el.kind == SlideElementKind::Table) {
      stroke_rect(ex, ey, ew, eh, {0.72, 0.76, 0.82}, 1);
    }
  };
  for (const auto& mel : pres->master.elements) draw_el(mel);
  for (const auto& el : slide.elements) draw_el(el);

  Bytes png_out;
  auto write_cb = [](void* context, void* data, int size) {
    if (!context || !data || size <= 0) return;
    auto* out = static_cast<Bytes*>(context);
    const std::size_t old_sz = out->size();
    out->resize(old_sz + static_cast<std::size_t>(size));
    std::memcpy(out->data() + old_sz, data, static_cast<std::size_t>(size));
  };
  const int ok = stbi_write_png_to_func(write_cb, &png_out, static_cast<int>(W), static_cast<int>(H), 4,
                                        rgba.data(), static_cast<int>(W * 4));
  if (!ok || png_out.size() < 8) {
    return OfficeResult<Bytes>::Failure(OfficeError{
        .code = OfficeErrorCode::IoError,
        .message = "PNG encoding via stb_image_write failed",
    });
  }
  return OfficeResult<Bytes>::Success(std::move(png_out));
}

OfficeResult<void> OfficeExporter::ExportSlideToPng(const OfficeDocument& doc,
                                                    std::size_t slide_index,
                                                    const File& destination,
                                                    std::uint32_t width_px,
                                                    std::uint32_t height_px) {
  auto png = SlideToPng(doc, slide_index, width_px, height_px);
  if (!png.Succeeded()) return OfficeResult<void>::Failure(png.Error());
  const std::filesystem::path target = destination.Path();
  std::error_code ec;
  if (target.has_parent_path()) std::filesystem::create_directories(target.parent_path(), ec);
  std::ofstream ofs(target, std::ios::binary | std::ios::trunc);
  if (!ofs) {
    return OfficeResult<void>::Failure(OfficeError{
        .code = OfficeErrorCode::IoError,
        .message = "Failed to open destination PNG file",
    });
  }
  ofs.write(reinterpret_cast<const char*>(png.Value().data()),
            static_cast<std::streamsize>(png.Value().size()));
  ofs.flush();
  if (!ofs.good()) {
    return OfficeResult<void>::Failure(OfficeError{
        .code = OfficeErrorCode::IoError,
        .message = "Failed writing PNG bytes",
    });
  }
  return OfficeResult<void>::Success();
}

} // namespace huxerui::office
