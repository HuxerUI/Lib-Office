#include <huxerui/office/view.h>

#include "internal/chart_paint.h"
#include "internal/controller_access.h"
#include "internal/para_layout.h"
#include "internal/slide_stage.h"
#include "internal/spreadsheet_view.h"
#include "internal/view_chrome.h"
#include "internal/video.h"
#include "internal/word_editor.h"

#include <huxerui_office_resources.h>
#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/clipboard.h>
#include <huxerui/color.h>
#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/huxerui.h>
#include <huxerui/media_player.h>
#include <huxerui/paint.h>
#include <huxerui/presentation.h>
#include <huxerui/resource.h>
#include <huxerui/scroll.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/virtual_layout.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <functional>
#include <memory>
#include <optional>
#include <sstream>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

namespace huxerui::office::internal {

using namespace huxerui;
namespace strings = huxerui_office::strings;
#define Tr(k) UseString(k)

std::string FormatExtName(DocumentFormat fmt) {
  switch (fmt) {
    case DocumentFormat::Docx: return "docx";
    case DocumentFormat::Xlsx: return "xlsx";
    case DocumentFormat::Pptx: return "pptx";
    default: return "office";
  }
}

std::string SafeFirstUtf8CodePoint(std::string_view s, std::string_view fallback) {
  if (s.empty()) return std::string(fallback);
  const auto lead = static_cast<unsigned char>(s[0]);
  std::size_t len = 1;
  if ((lead & 0xE0U) == 0xC0U) len = 2;
  else if ((lead & 0xF0U) == 0xE0U) len = 3;
  else if ((lead & 0xF8U) == 0xF0U) len = 4;
  len = std::min(len, s.size());
  return std::string(s.substr(0, len));
}

void SafeTruncateUtf8(std::string& s, std::size_t max_bytes) {
  if (s.size() <= max_bytes) return;
  std::size_t cut = max_bytes;
  while (cut > 0 && (static_cast<unsigned char>(s[cut]) & 0xC0U) == 0x80U) {
    --cut;
  }
  s.resize(cut);
}


OfficePalette PaletteFor(DocumentFormat fmt, OfficeThemeMode mode) {
  OfficePalette p;
  if (fmt == DocumentFormat::Xlsx) {
    p.accent = Color::Rgb(33, 115, 70);
    p.accent_soft = Color::Rgb(232, 244, 238);
    p.accent_border = Color::Rgb(158, 206, 178);
    p.accent_ink = Color::Rgb(22, 86, 50);
    p.tab_strip = Color::Rgb(238, 244, 240);
    p.ribbon_tray = Color::Rgb(238, 244, 240);
  } else if (fmt == DocumentFormat::Pptx) {
    p.accent = Color::Rgb(210, 71, 38);
    p.accent_soft = Color::Rgb(253, 238, 234);
    p.accent_border = Color::Rgb(242, 181, 165);
    p.accent_ink = Color::Rgb(166, 51, 24);
    p.tab_strip = Color::Rgb(247, 240, 238);
    p.ribbon_tray = Color::Rgb(247, 240, 238);
  } else {
    p.accent = Color::Rgb(43, 87, 154);
    p.accent_soft = Color::Rgb(233, 241, 252);
    p.accent_border = Color::Rgb(168, 196, 236);
    p.accent_ink = Color::Rgb(28, 63, 118);
    p.tab_strip = Color::Rgb(239, 243, 249);
    p.ribbon_tray = Color::Rgb(239, 243, 249);
  }
  if (mode == OfficeThemeMode::Dark) {
    p.ribbon_tray = Color::Rgb(28, 34, 46);
    p.tab_strip = Color::Rgb(24, 29, 40);
    p.desk_bg = Color::Rgb(18, 22, 30);
    p.chrome_bg = Color::Rgb(26, 31, 42);
    p.surface = Color::Rgb(34, 41, 55);
    p.surface_alt = Color::Rgb(41, 49, 66);
    p.hairline = Color::Rgb(54, 64, 84);
    p.border_strong = Color::Rgb(74, 87, 112);
    p.ink = Color::Rgb(235, 241, 248);
    p.ink_secondary = Color::Rgb(178, 190, 208);
    p.ink_muted = Color::Rgb(126, 139, 160);
    p.accent_soft = Color::Rgb(44, 58, 82);
    p.accent_border = Color::Rgb(86, 124, 184);
    p.accent_ink = Color::Rgb(147, 197, 253);
    if (fmt == DocumentFormat::Xlsx) p.accent_ink = Color::Rgb(110, 231, 183);
    else if (fmt == DocumentFormat::Pptx) p.accent_ink = Color::Rgb(253, 186, 116);
  } else if (mode == OfficeThemeMode::EyeCare) {
    p.ribbon_tray = Color::Rgb(220, 235, 217);
    p.tab_strip = Color::Rgb(215, 231, 212);
    p.desk_bg = Color::Rgb(204, 224, 200);
    p.chrome_bg = Color::Rgb(226, 239, 223);
    p.surface = Color::Rgb(236, 246, 233);
    p.surface_alt = Color::Rgb(226, 239, 223);
    p.hairline = Color::Rgb(190, 212, 186);
    p.border_strong = Color::Rgb(162, 190, 158);
    p.ink = Color::Rgb(30, 44, 34);
    p.ink_secondary = Color::Rgb(68, 88, 74);
    p.ink_muted = Color::Rgb(108, 128, 114);
  }
  return p;
}

Color ParseHexColor(std::string_view hex, Color fallback) {
  if (hex.size() == 7 && hex[0] == '#') hex.remove_prefix(1);
  if (hex.size() != 6) return fallback;
  auto nyb = [](char c) -> int {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'A' && c <= 'F') return 10 + (c - 'A');
    if (c >= 'a' && c <= 'f') return 10 + (c - 'a');
    return -1;
  };
  const int r1 = nyb(hex[0]), r2 = nyb(hex[1]);
  const int g1 = nyb(hex[2]), g2 = nyb(hex[3]);
  const int b1 = nyb(hex[4]), b2 = nyb(hex[5]);
  if (r1 < 0 || r2 < 0 || g1 < 0 || g2 < 0 || b1 < 0 || b2 < 0) return fallback;
  return Color::Rgb(static_cast<std::uint8_t>((r1 << 4) | r2),
                    static_cast<std::uint8_t>((g1 << 4) | g2),
                    static_cast<std::uint8_t>((b1 << 4) | b2));
}


Font MakeRunFont(std::string_view family, float size_px, FontWeight weight, FontSlant slant) {
  if (family == "Consolas" || family == "Courier New" || family == "Cascadia Mono" || family == "Monospace") {
    return Font::Monospace(size_px).WithWeight(weight).WithSlant(slant);
  }
  if (!family.empty() && family != "System") {
    return Font::Named(std::string(family), size_px).WithWeight(weight).WithSlant(slant);
  }
  return Font::System(size_px).WithWeight(weight).WithSlant(slant);
}

ThemeDefinition CompactInputTheme(Color accent, bool borderless, float font_size, FontWeight weight,
                                  Color text_color, float min_height,
                                  std::string_view family, Color bg) {
  TextFieldStyle tf = TextFieldStyle::Default();
  tf.variant = TextFieldVariant::Outlined;
  tf.show_label = false;
  tf.text_style = TextStyle{MakeRunFont(family, font_size, weight, FontSlant::Normal), text_color};
  tf.placeholder_style = TextStyle{MakeRunFont(family, font_size, FontWeight::Regular, FontSlant::Normal),
                                   Color::Rgb(150, 158, 168)};
  tf.caret = accent;
  tf.selection = Color{accent.red, accent.green, accent.blue, 0.22F};
  tf.border_width = borderless ? 0.0F : 1.0F;
  tf.focused_border_width = borderless ? 0.0F : 1.5F;
  tf.padding = borderless ? EdgeInsets::Symmetric(2.0F, 1.0F) : EdgeInsets::Symmetric(7.0F, 3.0F);
  tf.outlined.background = (bg == Color::Transparent()) ? (borderless ? Color::Transparent() : Color::White()) : bg;
  tf.outlined.border = borderless ? Color::Transparent() : Color::Rgb(212, 218, 226);
  tf.outlined.hovered_border = borderless ? Color::Transparent() : Color::Rgb(165, 173, 184);
  tf.outlined.focused_border = borderless ? Color::Transparent() : accent;
  tf.outlined.corner_radii = CornerRadii{borderless ? 2.0F : 4.0F};
  tf.outlined.minimum_height = min_height;
  ThemeDefinition def;
  def.Set(std::move(tf));
  return def;
}

std::string FormatMetricNum(double v) {
  char buf[64];
  if (std::fabs(v - std::round(v)) < 1e-6 && std::fabs(v) < 1e12) {
    std::snprintf(buf, sizeof(buf), "%.0f", v);
  } else {
    std::snprintf(buf, sizeof(buf), "%.2f", v);
  }
  return buf;
}

struct FontCatalogEntry {
  const char* family_id;
  const char* display_en;
  const char* display_zh;
  int group; // 0=system, 1=cjk, 2=latin/mono
};

constexpr std::array<FontCatalogEntry, 20> kFontCatalog = {{
    {"System", "System Default", "系统默认", 0},
    {"Microsoft YaHei", "Microsoft YaHei", "微软雅黑", 1},
    {"SimSun", "SimSun", "宋体", 1},
    {"SimHei", "SimHei", "黑体", 1},
    {"KaiTi", "KaiTi", "楷体", 1},
    {"FangSong", "FangSong", "仿宋", 1},
    {"DengXian", "DengXian", "等线", 1},
    {"STXihei", "STXihei", "华文细黑", 1},
    {"Noto Sans SC", "Noto Sans SC", "思源黑体", 1},
    {"Calibri", "Calibri", "Calibri", 2},
    {"Segoe UI", "Segoe UI", "Segoe UI", 2},
    {"Arial", "Arial", "Arial", 2},
    {"Times New Roman", "Times New Roman", "Times New Roman", 2},
    {"Georgia", "Georgia", "Georgia", 2},
    {"Cambria", "Cambria", "Cambria", 2},
    {"Verdana", "Verdana", "Verdana", 2},
    {"Tahoma", "Tahoma", "Tahoma", 2},
    {"Consolas", "Consolas", "Consolas", 2},
    {"Courier New", "Courier New", "Courier New", 2},
    {"Cascadia Mono", "Cascadia Mono", "Cascadia Mono", 2},
}};

std::string FontDisplayName(std::string_view family, bool is_zh) {
  if (family.empty() || family == "System") return is_zh ? "微软雅黑" : "System";
  for (const auto& f : kFontCatalog) {
    if (family == f.family_id) return is_zh ? f.display_zh : f.display_en;
  }
  return std::string(family);
}

struct ChineseFontSize {
  const char* label;
  double pt;
};

constexpr std::array<ChineseFontSize, 16> kChineseSizes = {{
    {"初号", 42.0}, {"小初", 36.0}, {"一号", 26.0}, {"小一", 24.0},
    {"二号", 22.0}, {"小二", 18.0}, {"三号", 16.0}, {"小三", 15.0},
    {"四号", 14.0}, {"小四", 12.0}, {"五号", 10.5}, {"小五", 9.0},
    {"六号", 7.5},  {"小六", 6.5},  {"七号", 5.5},  {"八号", 5.0},
}};

constexpr std::array<double, 16> kNumericSizes = {
    8.0, 9.0, 10.0, 10.5, 11.0, 12.0, 14.0, 16.0, 18.0, 20.0, 22.0, 24.0, 28.0, 36.0, 48.0, 72.0,
};

std::string FormatFontSizeLabel(double pt, bool is_zh) {
  if (is_zh) {
    for (const auto& cs : kChineseSizes) {
      if (std::fabs(pt - cs.pt) < 0.08) return cs.label;
    }
  }
  char buf[16];
  if (std::fabs(pt - std::round(pt)) < 0.05) std::snprintf(buf, sizeof(buf), "%.0f", pt);
  else std::snprintf(buf, sizeof(buf), "%.1f", pt);
  return buf;
}

Bitmap BuildSampleInfographicBitmap() {
  constexpr std::uint32_t kW = 640;
  constexpr std::uint32_t kH = 360;
  Bytes px(static_cast<std::size_t>(kW) * kH * 4);
  auto put = [&](std::uint32_t x, std::uint32_t y, std::uint8_t r, std::uint8_t g, std::uint8_t b, std::uint8_t a = 255) {
    if (x >= kW || y >= kH) return;
    const std::size_t idx = (static_cast<std::size_t>(y) * kW + x) * 4;
    px[idx] = std::byte{r};
    px[idx + 1] = std::byte{g};
    px[idx + 2] = std::byte{b};
    px[idx + 3] = std::byte{a};
  };
  for (std::uint32_t y = 0; y < kH; ++y) {
    const float t = static_cast<float>(y) / static_cast<float>(kH);
    const auto r = static_cast<std::uint8_t>(20 + t * 22);
    const auto g = static_cast<std::uint8_t>(42 + t * 46);
    const auto b = static_cast<std::uint8_t>(88 + t * 62);
    for (std::uint32_t x = 0; x < kW; ++x) put(x, y, r, g, b);
  }
  for (std::uint32_t gy = 80; gy <= 300; gy += 55) {
    for (std::uint32_t x = 60; x < 580; ++x) put(x, gy, 72, 108, 168);
  }
  struct Bar { std::uint32_t x0, x1, y0; std::uint8_t r, g, b; };
  constexpr Bar bars[5] = {
      {95, 165, 220, 74, 158, 255},
      {190, 260, 175, 58, 190, 232},
      {285, 355, 145, 52, 211, 153},
      {380, 450, 110, 250, 190, 62},
      {475, 545, 76, 249, 115, 82},
  };
  for (const auto& bar : bars) {
    for (std::uint32_t y = bar.y0; y <= 300; ++y) {
      for (std::uint32_t x = bar.x0; x <= bar.x1; ++x) put(x, y, bar.r, bar.g, bar.b);
    }
  }
  for (std::uint32_t x = 60; x < 580; ++x) {
    put(x, 301, 220, 232, 248);
    put(x, 302, 220, 232, 248);
  }
  return Bitmap::FromRgba8(kW, kH, std::move(px), 1.0F);
}


View OfficeIcon(IconKind kind, Color color, float size) {
  return Canvas([kind, color](PaintContext& p, Size s) {
    const float w = s.width;
    const float h = s.height;
    const StrokeStyle st{.width = 1.45F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
    const StrokeStyle thin{.width = 1.15F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
    switch (kind) {
      case IconKind::Undo:
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.66F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.38F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.38F, h * 0.60F}, color, st);
        p.DrawLine({w * 0.66F, h * 0.42F}, {w * 0.78F, h * 0.56F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.56F}, {w * 0.66F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.74F}, {w * 0.66F, h * 0.74F}, color, st);
        break;
      case IconKind::Redo:
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.34F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.62F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.62F, h * 0.60F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.42F}, {w * 0.22F, h * 0.56F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.56F}, {w * 0.34F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.74F}, {w * 0.58F, h * 0.74F}, color, st);
        break;
      case IconKind::Cut:
        p.DrawBorder({w * 0.16F, h * 0.60F, w * 0.24F, h * 0.24F}, color, st, CornerRadii{w * 0.12F});
        p.DrawBorder({w * 0.60F, h * 0.60F, w * 0.24F, h * 0.24F}, color, st, CornerRadii{w * 0.12F});
        p.DrawLine({w * 0.34F, h * 0.62F}, {w * 0.72F, h * 0.20F}, color, st);
        p.DrawLine({w * 0.66F, h * 0.62F}, {w * 0.28F, h * 0.20F}, color, st);
        break;
      case IconKind::Copy:
        p.DrawBorder({w * 0.34F, h * 0.30F, w * 0.48F, h * 0.54F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.62F, h * 0.16F}, color, thin);
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.20F, h * 0.66F}, color, thin);
        break;
      case IconKind::Printer:
        p.DrawBorder({w * 0.28F, h * 0.14F, w * 0.44F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.14F, h * 0.36F, w * 0.72F, h * 0.32F}, color, st, CornerRadii{2.0F});
        p.DrawRect({w * 0.28F, h * 0.56F, w * 0.44F, h * 0.30F}, Color::White(), CornerRadii{1.0F});
        p.DrawBorder({w * 0.28F, h * 0.56F, w * 0.44F, h * 0.30F}, color, st, CornerRadii{1.0F});
        break;
      case IconKind::Paste:
        p.DrawBorder({w * 0.22F, h * 0.24F, w * 0.56F, h * 0.62F}, color, st, CornerRadii{1.5F});
        p.DrawBorder({w * 0.36F, h * 0.14F, w * 0.28F, h * 0.16F}, color, thin, CornerRadii{1.0F});
        break;
      case IconKind::Brush:
        p.DrawBorder({w * 0.24F, h * 0.16F, w * 0.52F, h * 0.32F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.50F, h * 0.48F}, {w * 0.50F, h * 0.86F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.48F}, {w * 0.64F, h * 0.48F}, color, st);
        break;
      case IconKind::Highlighter:
        p.DrawLine({w * 0.26F, h * 0.74F}, {w * 0.64F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.78F}, {w * 0.80F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.64F, h * 0.22F}, {w * 0.80F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.82F}, {w * 0.42F, h * 0.78F}, color, st);
        break;
      case IconKind::FillBucket:
        p.DrawLine({w * 0.20F, h * 0.50F}, {w * 0.50F, h * 0.20F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.20F}, {w * 0.78F, h * 0.48F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.48F}, {w * 0.48F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.48F, h * 0.78F}, {w * 0.20F, h * 0.50F}, color, st);
        p.DrawCircle({w * 0.82F, h * 0.72F}, 1.8F, color);
        break;
      case IconKind::LineSpacing:
        p.DrawLine({w * 0.22F, h * 0.22F}, {w * 0.22F, h * 0.78F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.32F}, {w * 0.22F, h * 0.22F}, color, thin);
        p.DrawLine({w * 0.30F, h * 0.32F}, {w * 0.22F, h * 0.22F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.68F}, {w * 0.22F, h * 0.78F}, color, thin);
        p.DrawLine({w * 0.30F, h * 0.68F}, {w * 0.22F, h * 0.78F}, color, thin);
        p.DrawLine({w * 0.44F, h * 0.28F}, {w * 0.86F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.50F}, {w * 0.86F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.72F}, {w * 0.86F, h * 0.72F}, color, st);
        break;
      case IconKind::TextCase:
        p.DrawLine({w * 0.14F, h * 0.76F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.32F, h * 0.24F}, {w * 0.50F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.58F}, {w * 0.44F, h * 0.58F}, color, thin);
        p.DrawBorder({w * 0.58F, h * 0.46F, w * 0.26F, h * 0.30F}, color, st, CornerRadii{4.0F});
        p.DrawLine({w * 0.84F, h * 0.46F}, {w * 0.84F, h * 0.76F}, color, st);
        break;
      case IconKind::WrapText:
        p.DrawLine({w * 0.14F, h * 0.26F}, {w * 0.86F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.14F, h * 0.50F}, {w * 0.76F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.76F, h * 0.50F}, {w * 0.76F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.76F, h * 0.72F}, {w * 0.52F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.60F, h * 0.62F}, {w * 0.52F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.60F, h * 0.82F}, {w * 0.52F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.14F, h * 0.72F}, {w * 0.38F, h * 0.72F}, color, st);
        break;
      case IconKind::Borders:
        p.DrawBorder({w * 0.16F, h * 0.16F, w * 0.68F, h * 0.68F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.50F, h * 0.16F}, {w * 0.50F, h * 0.84F}, color, thin);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, thin);
        break;
      case IconKind::CellStyles:
        p.DrawRect({w * 0.14F, h * 0.16F, w * 0.72F, h * 0.19F}, Color::Rgb(198, 239, 206), CornerRadii{2.0F});
        p.DrawBorder({w * 0.14F, h * 0.16F, w * 0.72F, h * 0.19F}, Color::Rgb(33, 115, 70), thin, CornerRadii{2.0F});
        p.DrawRect({w * 0.14F, h * 0.41F, w * 0.72F, h * 0.19F}, Color::Rgb(255, 235, 156), CornerRadii{2.0F});
        p.DrawBorder({w * 0.14F, h * 0.41F, w * 0.72F, h * 0.19F}, Color::Rgb(180, 128, 12), thin, CornerRadii{2.0F});
        p.DrawRect({w * 0.14F, h * 0.66F, w * 0.72F, h * 0.19F}, Color::Rgb(217, 225, 242), CornerRadii{2.0F});
        p.DrawBorder({w * 0.14F, h * 0.66F, w * 0.72F, h * 0.19F}, Color::Rgb(43, 87, 154), thin, CornerRadii{2.0F});
        break;
      case IconKind::AlignLeft:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.46F}, {w * 0.62F, h * 0.46F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.68F}, {w * 0.78F, h * 0.68F}, color, st);
        break;
      case IconKind::AlignCenter:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.46F}, {w * 0.74F, h * 0.46F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.68F}, {w * 0.80F, h * 0.68F}, color, st);
        break;
      case IconKind::AlignRight:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.46F}, {w * 0.84F, h * 0.46F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.68F}, {w * 0.84F, h * 0.68F}, color, st);
        break;
      case IconKind::AlignJustify:
        p.DrawLine({w * 0.16F, h * 0.22F}, {w * 0.84F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.42F}, {w * 0.84F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.62F}, {w * 0.84F, h * 0.62F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.80F}, {w * 0.84F, h * 0.80F}, color, st);
        break;
      case IconKind::BulletList:
        p.DrawCircle({w * 0.20F, h * 0.26F}, 1.4F, color);
        p.DrawCircle({w * 0.20F, h * 0.50F}, 1.4F, color);
        p.DrawCircle({w * 0.20F, h * 0.74F}, 1.4F, color);
        p.DrawLine({w * 0.36F, h * 0.26F}, {w * 0.84F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.74F}, {w * 0.84F, h * 0.74F}, color, st);
        break;
      case IconKind::NumberList:
        p.DrawLine({w * 0.18F, h * 0.22F}, {w * 0.22F, h * 0.30F}, color, thin);
        p.DrawLine({w * 0.18F, h * 0.50F}, {w * 0.24F, h * 0.50F}, color, thin);
        p.DrawLine({w * 0.18F, h * 0.74F}, {w * 0.24F, h * 0.74F}, color, thin);
        p.DrawLine({w * 0.38F, h * 0.26F}, {w * 0.84F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.74F}, {w * 0.84F, h * 0.74F}, color, st);
        break;
      case IconKind::CheckList:
        p.DrawBorder({w * 0.14F, h * 0.20F, w * 0.22F, h * 0.22F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.14F, h * 0.56F, w * 0.22F, h * 0.22F}, color, thin, CornerRadii{1.0F});
        p.DrawLine({w * 0.44F, h * 0.31F}, {w * 0.86F, h * 0.31F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.67F}, {w * 0.86F, h * 0.67F}, color, st);
        break;
      case IconKind::IndentInc:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, thin);
        p.DrawLine({w * 0.42F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.76F}, {w * 0.84F, h * 0.76F}, color, thin);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.32F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.42F}, {w * 0.32F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.58F}, {w * 0.32F, h * 0.50F}, color, st);
        break;
      case IconKind::IndentDec:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, thin);
        p.DrawLine({w * 0.42F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.76F}, {w * 0.84F, h * 0.76F}, color, thin);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.32F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.42F}, {w * 0.16F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.58F}, {w * 0.16F, h * 0.50F}, color, st);
        break;
      case IconKind::ParaPlus:
        p.DrawLine({w * 0.16F, h * 0.26F}, {w * 0.64F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.52F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.74F, h * 0.46F}, {w * 0.74F, h * 0.82F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.64F}, {w * 0.92F, h * 0.64F}, color, st);
        break;
      case IconKind::Table:
      case IconKind::Grid:
        p.DrawBorder({w * 0.15F, h * 0.18F, w * 0.70F, h * 0.64F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.15F, h * 0.40F}, {w * 0.85F, h * 0.40F}, color, thin);
        p.DrawLine({w * 0.15F, h * 0.61F}, {w * 0.85F, h * 0.61F}, color, thin);
        p.DrawLine({w * 0.40F, h * 0.18F}, {w * 0.40F, h * 0.82F}, color, thin);
        p.DrawLine({w * 0.64F, h * 0.18F}, {w * 0.64F, h * 0.82F}, color, thin);
        break;
      case IconKind::Picture:
        p.DrawBorder({w * 0.14F, h * 0.18F, w * 0.72F, h * 0.64F}, color, st, CornerRadii{2.0F});
        p.DrawCircle({w * 0.34F, h * 0.38F}, w * 0.08F, color);
        p.DrawLine({w * 0.20F, h * 0.74F}, {w * 0.46F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.46F, h * 0.50F}, {w * 0.60F, h * 0.62F}, color, st);
        p.DrawLine({w * 0.60F, h * 0.62F}, {w * 0.76F, h * 0.44F}, color, st);
        p.DrawLine({w * 0.76F, h * 0.44F}, {w * 0.84F, h * 0.74F}, color, st);
        break;
      case IconKind::Video:
        p.DrawBorder({w * 0.12F, h * 0.22F, w * 0.76F, h * 0.56F}, color, st, CornerRadii{2.5F});
        p.DrawLine({w * 0.42F, h * 0.37F}, {w * 0.64F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.64F, h * 0.50F}, {w * 0.42F, h * 0.63F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.37F}, {w * 0.42F, h * 0.63F}, color, st);
        break;
      case IconKind::Chart:
        p.DrawLine({w * 0.16F, h * 0.82F}, {w * 0.86F, h * 0.82F}, color, st);
        p.DrawRect({w * 0.22F, h * 0.52F, w * 0.14F, h * 0.28F}, color, CornerRadii{1.0F});
        p.DrawRect({w * 0.44F, h * 0.34F, w * 0.14F, h * 0.46F}, color, CornerRadii{1.0F});
        p.DrawRect({w * 0.66F, h * 0.20F, w * 0.14F, h * 0.60F}, color, CornerRadii{1.0F});
        break;
      case IconKind::Link:
        p.DrawBorder({w * 0.14F, h * 0.38F, w * 0.36F, h * 0.24F}, color, st, CornerRadii{4.0F});
        p.DrawBorder({w * 0.50F, h * 0.38F, w * 0.36F, h * 0.24F}, color, st, CornerRadii{4.0F});
        p.DrawLine({w * 0.38F, h * 0.50F}, {w * 0.62F, h * 0.50F}, color, st);
        break;
      case IconKind::Divider:
        p.DrawLine({w * 0.14F, h * 0.50F}, {w * 0.86F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.28F}, {w * 0.74F, h * 0.28F}, color, thin);
        p.DrawLine({w * 0.26F, h * 0.72F}, {w * 0.74F, h * 0.72F}, color, thin);
        break;
      case IconKind::HeaderFooter:
        p.DrawBorder({w * 0.20F, h * 0.14F, w * 0.60F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawRect({w * 0.28F, h * 0.22F, w * 0.44F, h * 0.10F}, color, CornerRadii{1.0F});
        p.DrawRect({w * 0.28F, h * 0.68F, w * 0.44F, h * 0.10F}, color, CornerRadii{1.0F});
        break;
      case IconKind::PageBreak:
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.80F, h * 0.16F}, color, thin);
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.20F, h * 0.38F}, color, thin);
        p.DrawLine({w * 0.80F, h * 0.16F}, {w * 0.80F, h * 0.38F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.50F}, {w * 0.34F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.50F}, {w * 0.58F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.68F, h * 0.50F}, {w * 0.86F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.62F}, {w * 0.20F, h * 0.84F}, color, thin);
        p.DrawLine({w * 0.80F, h * 0.62F}, {w * 0.80F, h * 0.84F}, color, thin);
        p.DrawLine({w * 0.20F, h * 0.84F}, {w * 0.80F, h * 0.84F}, color, thin);
        break;
      case IconKind::TextBox:
        p.DrawBorder({w * 0.16F, h * 0.20F, w * 0.68F, h * 0.60F}, color, st, CornerRadii{2.0F});
        p.DrawLine({w * 0.32F, h * 0.38F}, {w * 0.68F, h * 0.38F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.38F}, {w * 0.50F, h * 0.66F}, color, st);
        break;
      case IconKind::Trash:
        p.DrawLine({w * 0.22F, h * 0.28F}, {w * 0.78F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.18F}, {w * 0.62F, h * 0.18F}, color, st);
        p.DrawBorder({w * 0.28F, h * 0.28F, w * 0.44F, h * 0.54F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.44F, h * 0.42F}, {w * 0.44F, h * 0.68F}, color, thin);
        p.DrawLine({w * 0.56F, h * 0.42F}, {w * 0.56F, h * 0.68F}, color, thin);
        break;
      case IconKind::Check:
        p.DrawLine({w * 0.20F, h * 0.52F}, {w * 0.42F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.74F}, {w * 0.82F, h * 0.28F}, color, st);
        break;
      case IconKind::Close:
        p.DrawLine({w * 0.26F, h * 0.26F}, {w * 0.74F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.74F, h * 0.26F}, {w * 0.26F, h * 0.74F}, color, st);
        break;
      case IconKind::Comment:
        p.DrawBorder({w * 0.16F, h * 0.20F, w * 0.68F, h * 0.48F}, color, st, CornerRadii{2.5F});
        p.DrawLine({w * 0.32F, h * 0.68F}, {w * 0.24F, h * 0.84F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.84F}, {w * 0.48F, h * 0.68F}, color, st);
        break;
      case IconKind::TrackEdit:
        p.DrawLine({w * 0.22F, h * 0.76F}, {w * 0.74F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.62F, h * 0.20F}, {w * 0.78F, h * 0.36F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.84F}, {w * 0.82F, h * 0.84F}, color, thin);
        break;
      case IconKind::PageLayout:
        p.DrawBorder({w * 0.22F, h * 0.14F, w * 0.56F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.34F, h * 0.34F}, {w * 0.66F, h * 0.34F}, color, thin);
        p.DrawLine({w * 0.34F, h * 0.50F}, {w * 0.66F, h * 0.50F}, color, thin);
        p.DrawLine({w * 0.34F, h * 0.66F}, {w * 0.54F, h * 0.66F}, color, thin);
        break;
      case IconKind::WebLayout:
        p.DrawBorder({w * 0.14F, h * 0.20F, w * 0.72F, h * 0.60F}, color, st, CornerRadii{2.0F});
        p.DrawLine({w * 0.14F, h * 0.38F}, {w * 0.86F, h * 0.38F}, color, thin);
        p.DrawLine({w * 0.26F, h * 0.54F}, {w * 0.74F, h * 0.54F}, color, thin);
        p.DrawLine({w * 0.26F, h * 0.68F}, {w * 0.62F, h * 0.68F}, color, thin);
        break;
      case IconKind::Ruler:
        p.DrawBorder({w * 0.12F, h * 0.34F, w * 0.76F, h * 0.32F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.30F, h * 0.34F}, {w * 0.30F, h * 0.52F}, color, thin);
        p.DrawLine({w * 0.50F, h * 0.34F}, {w * 0.50F, h * 0.56F}, color, thin);
        p.DrawLine({w * 0.70F, h * 0.34F}, {w * 0.70F, h * 0.52F}, color, thin);
        break;
      case IconKind::Margins:
        p.DrawBorder({w * 0.18F, h * 0.14F, w * 0.64F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawBorder({w * 0.32F, h * 0.28F, w * 0.36F, h * 0.44F}, color, thin, CornerRadii{0.5F});
        break;
      case IconKind::Orient:
        p.DrawBorder({w * 0.14F, h * 0.26F, w * 0.72F, h * 0.48F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.30F, h * 0.46F}, {w * 0.70F, h * 0.46F}, color, thin);
        p.DrawLine({w * 0.30F, h * 0.60F}, {w * 0.58F, h * 0.60F}, color, thin);
        break;
      case IconKind::Watermark:
        p.DrawBorder({w * 0.20F, h * 0.14F, w * 0.60F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.30F, h * 0.68F}, {w * 0.70F, h * 0.32F}, color, st);
        break;
      case IconKind::Palette:
        p.DrawBorder({w * 0.16F, h * 0.16F, w * 0.68F, h * 0.68F}, color, st, CornerRadii{w * 0.34F});
        p.DrawCircle({w * 0.38F, h * 0.40F}, 1.5F, color);
        p.DrawCircle({w * 0.58F, h * 0.36F}, 1.5F, color);
        p.DrawCircle({w * 0.64F, h * 0.54F}, 1.5F, color);
        break;
      case IconKind::AutoSum:
        p.DrawLine({w * 0.76F, h * 0.22F}, {w * 0.26F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.22F}, {w * 0.56F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.50F}, {w * 0.26F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.78F}, {w * 0.76F, h * 0.78F}, color, st);
        break;
      case IconKind::FormulaFx:
        p.DrawLine({w * 0.22F, h * 0.76F}, {w * 0.34F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.24F}, {w * 0.48F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.48F}, {w * 0.42F, h * 0.48F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.44F}, {w * 0.80F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.80F, h * 0.44F}, {w * 0.56F, h * 0.76F}, color, st);
        break;
      case IconKind::RowPlus:
        p.DrawBorder({w * 0.14F, h * 0.22F, w * 0.72F, h * 0.26F}, color, st, CornerRadii{1.0F});
        p.DrawLine({w * 0.50F, h * 0.58F}, {w * 0.50F, h * 0.86F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.72F}, {w * 0.64F, h * 0.72F}, color, st);
        break;
      case IconKind::ColPlus:
        p.DrawBorder({w * 0.18F, h * 0.16F, w * 0.28F, h * 0.68F}, color, st, CornerRadii{1.0F});
        p.DrawLine({w * 0.70F, h * 0.36F}, {w * 0.70F, h * 0.64F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        break;
      case IconKind::Freeze:
        p.DrawBorder({w * 0.14F, h * 0.18F, w * 0.72F, h * 0.64F}, color, st, CornerRadii{1.5F});
        p.DrawRect({w * 0.16F, h * 0.20F, w * 0.68F, h * 0.20F}, Color{color.red, color.green, color.blue, 0.28F});
        p.DrawLine({w * 0.14F, h * 0.40F}, {w * 0.86F, h * 0.40F}, color, st);
        break;
      case IconKind::SortAsc:
        p.DrawLine({w * 0.32F, h * 0.76F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.38F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.46F, h * 0.38F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.58F, h * 0.34F}, {w * 0.84F, h * 0.34F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.54F}, {w * 0.78F, h * 0.54F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.74F}, {w * 0.70F, h * 0.74F}, color, thin);
        break;
      case IconKind::SortDesc:
        p.DrawLine({w * 0.32F, h * 0.24F}, {w * 0.32F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.62F}, {w * 0.32F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.46F, h * 0.62F}, {w * 0.32F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.58F, h * 0.34F}, {w * 0.70F, h * 0.34F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.54F}, {w * 0.78F, h * 0.54F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.74F}, {w * 0.84F, h * 0.74F}, color, thin);
        break;
      case IconKind::Dedup:
        p.DrawLine({w * 0.16F, h * 0.28F}, {w * 0.84F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.50F}, {w * 0.74F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.72F}, {w * 0.62F, h * 0.72F}, color, st);
        break;
      case IconKind::SheetPlus:
      case IconKind::SlidePlus:
        p.DrawBorder({w * 0.14F, h * 0.22F, w * 0.72F, h * 0.56F}, color, st, CornerRadii{2.0F});
        p.DrawLine({w * 0.50F, h * 0.36F}, {w * 0.50F, h * 0.64F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.50F}, {w * 0.64F, h * 0.50F}, color, st);
        break;
      case IconKind::Duplicate:
        p.DrawBorder({w * 0.32F, h * 0.30F, w * 0.52F, h * 0.48F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.18F, h * 0.20F}, {w * 0.68F, h * 0.20F}, color, thin);
        p.DrawLine({w * 0.18F, h * 0.20F}, {w * 0.18F, h * 0.62F}, color, thin);
        break;
      case IconKind::ArrowUp:
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.44F}, {w * 0.50F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.72F, h * 0.44F}, {w * 0.50F, h * 0.22F}, color, st);
        break;
      case IconKind::ArrowDown:
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.56F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.72F, h * 0.56F}, {w * 0.50F, h * 0.78F}, color, st);
        break;
      case IconKind::Notes:
        p.DrawBorder({w * 0.16F, h * 0.18F, w * 0.68F, h * 0.64F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.16F, h * 0.56F}, {w * 0.84F, h * 0.56F}, color, thin);
        p.DrawLine({w * 0.28F, h * 0.70F}, {w * 0.72F, h * 0.70F}, color, thin);
        break;
      case IconKind::Play:
        p.DrawLine({w * 0.28F, h * 0.22F}, {w * 0.78F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.50F}, {w * 0.28F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.22F}, {w * 0.28F, h * 0.78F}, color, st);
        break;
      case IconKind::Sorter:
        p.DrawBorder({w * 0.14F, h * 0.18F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.56F, h * 0.18F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.14F, h * 0.56F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.56F, h * 0.56F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        break;
      case IconKind::Sparkle:
        p.DrawLine({w * 0.50F, h * 0.16F}, {w * 0.50F, h * 0.84F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.28F}, {w * 0.72F, h * 0.72F}, color, thin);
        p.DrawLine({w * 0.72F, h * 0.28F}, {w * 0.28F, h * 0.72F}, color, thin);
        break;
      case IconKind::Search:
        p.DrawBorder({w * 0.20F, h * 0.20F, w * 0.48F, h * 0.48F}, color, st, CornerRadii{w * 0.24F});
        p.DrawLine({w * 0.62F, h * 0.62F}, {w * 0.84F, h * 0.84F}, color, st);
        break;
      case IconKind::ChevronLeft:
        p.DrawLine({w * 0.62F, h * 0.22F}, {w * 0.34F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.50F}, {w * 0.62F, h * 0.78F}, color, st);
        break;
      case IconKind::ChevronRight:
        p.DrawLine({w * 0.38F, h * 0.22F}, {w * 0.66F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.66F, h * 0.50F}, {w * 0.38F, h * 0.78F}, color, st);
        break;
      case IconKind::ChevronDown:
        p.DrawLine({w * 0.24F, h * 0.38F}, {w * 0.50F, h * 0.64F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.64F}, {w * 0.76F, h * 0.38F}, color, st);
        break;
      case IconKind::ZoomMinus:
        p.DrawLine({w * 0.22F, h * 0.50F}, {w * 0.78F, h * 0.50F}, color, st);
        break;
      case IconKind::ZoomPlus:
        p.DrawLine({w * 0.22F, h * 0.50F}, {w * 0.78F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        break;
      case IconKind::FileMenu:
        p.DrawLine({w * 0.18F, h * 0.28F}, {w * 0.82F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.50F}, {w * 0.82F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.72F}, {w * 0.82F, h * 0.72F}, color, st);
        break;
    }
  }).With(Frame{.width = size, .height = size});
}

// Bespoke WPS/Office Fluent Popover Chrome (replaces generic Material menus)
View OfficePopoverShell(View content, float width, const OfficePalette& pal) {
  return Column { std::move(content) }.With(
      Frame{.width = width},
      Padding(5.0F),
      Background(Color::White()),
      Border(pal.border_strong, 1.0F),
      CornerRadius(7.0F),
      Shadow{Color::Rgb(15, 23, 42, 0.14F), {0.0F, 5.0F}, 14.0F, 0.0F},
      CrossAlign(CrossAxisAlignment::Stretch));
}


View BuildOfficeMenuRows(const PopupContext& ctx, const OfficePalette& pal,
                         const std::vector<OfficeMenuOption>& options) {
  Views rows;
  for (std::size_t i = 0; i < options.size(); ++i) {
    const auto& opt = options[i];
    if (opt.is_divider) {
      rows.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline))
                   .With(Padding(EdgeInsets::Symmetric(6.0F, 3.0F))));
      continue;
    }
    Views line;
    if (opt.icon.has_value()) {
      line.Add(OfficeIcon(*opt.icon, opt.checked ? pal.accent : pal.ink_secondary, 14.0F));
    }
    if (opt.subtitle.empty()) {
      line.Add(Text(opt.label)
                   .LineLimit(1)
                   .Overflow(TextOverflow::Ellipsis)
                   .Style(TextStyle{
                       Font::System(12.0F).WithWeight(opt.checked ? FontWeight::SemiBold : FontWeight::Regular),
                       opt.checked ? pal.accent_ink : pal.ink})
                   .With(Grow()));
    } else {
      line.Add(Column {
        Text(opt.label)
            .LineLimit(1)
            .Style(TextStyle{
                Font::System(12.0F).WithWeight(opt.checked ? FontWeight::SemiBold : FontWeight::Medium),
                opt.checked ? pal.accent_ink : pal.ink}),
        Text(opt.subtitle)
            .LineLimit(1)
            .Style(TextStyle{Font::System(10.0F), pal.ink_muted}),
      }.With(Grow(), Spacing(1.0F), CrossAlign(CrossAxisAlignment::Stretch)));
    }
    if (!opt.shortcut.empty()) {
      line.Add(Text(opt.shortcut)
                   .Style(TextStyle{Font::System(10.5F), pal.ink_muted}));
    }
    if (opt.checked) {
      line.Add(OfficeIcon(IconKind::Check, pal.accent, 13.0F));
    }
    const float row_h = opt.subtitle.empty() ? 28.0F : 40.0F;
    rows.Add(
        Row { std::move(line) }.With(
            Frame{.height = row_h},
            Spacing(8.0F),
            Padding(EdgeInsets::Symmetric(9.0F, 0.0F)),
            CrossAlign(CrossAxisAlignment::Center),
            Background(opt.checked ? pal.accent_soft : Color::Transparent()),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([ctx, cb = opt.on_select] {
              if (cb) cb();
              ctx.Dismiss();
            }));
  }
  return Column { std::move(rows) }.With(Spacing(1.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

void ShowOfficeMenuPopup(const PopupHandle& popup, const ViewHandle& anchor, const OfficePalette& pal,
                         std::vector<OfficeMenuOption> options, float width,
                         AnchorSide side) {
  auto shared_opts = std::make_shared<std::vector<OfficeMenuOption>>(std::move(options));
  popup.Show(anchor, [pal, shared_opts, width](PopupContext ctx) -> View {
    return OfficePopoverShell(BuildOfficeMenuRows(ctx, pal, *shared_opts), width, pal);
  }, PopupOptions{.placement = {side, AnchorAlignment::Start}, .gap = 4.0F});
}

void ShowOfficeContextMenuAt(const PopupHandle& popup, Point window_pos, const OfficePalette& pal,
                             std::function<View(const PopupContext&)> mini_bar,
                             std::vector<OfficeMenuOption> options, float width) {
  auto shared_opts = std::make_shared<std::vector<OfficeMenuOption>>(std::move(options));
  auto shared_mini = std::make_shared<std::function<View(const PopupContext&)>>(std::move(mini_bar));
  popup.ShowAt(window_pos, [pal, shared_opts, shared_mini, width](PopupContext ctx) -> View {
    Views body;
    if (shared_mini && *shared_mini) {
      body.Add((*shared_mini)(ctx));
      body.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline))
                   .With(Padding(EdgeInsets::Symmetric(4.0F, 3.0F))));
    }
    body.Add(BuildOfficeMenuRows(ctx, pal, *shared_opts));
    return OfficePopoverShell(
        Column { std::move(body) }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch)),
        width, pal);
  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 2.0F});
}

void ShowFontFamilyPopup(const PopupHandle& popup, const ViewHandle& anchor, const OfficePalette& pal,
                         std::string current_family, bool is_zh,
                         std::string grp_sys, std::string grp_cjk, std::string grp_latin,
                         std::function<void(std::string)> on_pick) {
  popup.Show(anchor, [pal, current_family = std::move(current_family), is_zh,
                      grp_sys = std::move(grp_sys), grp_cjk = std::move(grp_cjk), grp_latin = std::move(grp_latin),
                      on_pick = std::move(on_pick)](PopupContext ctx) -> View {
    Views list;
    auto add_hdr = [&](const std::string& title) {
      list.Add(Text(title)
                   .Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::SemiBold), pal.ink_muted})
                   .With(Padding(EdgeInsets{.top = 6.0F, .right = 8.0F, .bottom = 3.0F, .left = 8.0F})));
    };
    int last_group = -1;
    for (const auto& f : kFontCatalog) {
      if (f.group != last_group) {
        if (f.group == 0) add_hdr(grp_sys);
        else if (f.group == 1) add_hdr(grp_cjk);
        else add_hdr(grp_latin);
        last_group = f.group;
      }
      const bool active = (current_family == f.family_id) ||
                          (current_family.empty() && std::string_view(f.family_id) == "System");
      const std::string label = is_zh ? f.display_zh : f.display_en;
      const std::string fid(f.family_id);
      list.Add(
          Row {
            Text(label)
                .LineLimit(1)
                .Style(TextStyle{MakeRunFont(fid, 12.5F, active ? FontWeight::SemiBold : FontWeight::Regular, FontSlant::Normal),
                                 active ? pal.accent_ink : pal.ink})
                .With(Grow()),
            active ? OfficeIcon(IconKind::Check, pal.accent, 13.0F)
                   : View(Column {}.With(Frame{.width = 13.0F})),
          }.With(
              Frame{.height = 27.0F},
              Padding(EdgeInsets::Symmetric(9.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center),
              Background(active ? pal.accent_soft : Color::Transparent()),
              CornerRadius(4.0F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([ctx, on_pick, fid] {
                on_pick(fid == "System" ? "" : fid);
                ctx.Dismiss();
              }));
    }
    return OfficePopoverShell(
        ScrollView(Column { std::move(list) }.With(Spacing(1.0F), CrossAlign(CrossAxisAlignment::Stretch)))
            .With(Frame{.height = 316.0F}, ScrollBar()),
        214.0F, pal);
  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
}

void ShowFontSizePopup(const PopupHandle& popup, const ViewHandle& anchor, const OfficePalette& pal,
                       double current_pt, std::string hdr_cn, std::string hdr_pt,
                       std::function<void(double)> on_pick) {
  popup.Show(anchor, [pal, current_pt, hdr_cn = std::move(hdr_cn), hdr_pt = std::move(hdr_pt),
                      on_pick = std::move(on_pick)](PopupContext ctx) -> View {
    Views col_cn;
    col_cn.Add(Text(hdr_cn)
                   .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted})
                   .With(Padding(EdgeInsets{.top = 3.0F, .bottom = 4.0F, .left = 6.0F})));
    for (const auto& cs : kChineseSizes) {
      const bool active = std::fabs(current_pt - cs.pt) < 0.08;
      char pt_s[16];
      if (std::fabs(cs.pt - std::round(cs.pt)) < 0.05) std::snprintf(pt_s, sizeof(pt_s), "%.0f", cs.pt);
      else std::snprintf(pt_s, sizeof(pt_s), "%.1f", cs.pt);
      col_cn.Add(
          Row {
            Text(cs.label)
                .Style(TextStyle{Font::System(12.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                                 active ? pal.accent_ink : pal.ink})
                .With(Grow()),
            Text(pt_s).Style(TextStyle{Font::System(10.0F), pal.ink_muted}),
          }.With(
              Frame{.height = 24.0F},
              Padding(EdgeInsets::Symmetric(7.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center),
              Background(active ? pal.accent_soft : Color::Transparent()),
              CornerRadius(4.0F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([ctx, on_pick, pt = cs.pt] {
                on_pick(pt);
                ctx.Dismiss();
              }));
    }

    Views col_num;
    col_num.Add(Text(hdr_pt)
                    .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted})
                    .With(Padding(EdgeInsets{.top = 3.0F, .bottom = 4.0F, .left = 6.0F})));
    for (double sz : kNumericSizes) {
      const bool active = std::fabs(current_pt - sz) < 0.08;
      char pt_s[16];
      if (std::fabs(sz - std::round(sz)) < 0.05) std::snprintf(pt_s, sizeof(pt_s), "%.0f", sz);
      else std::snprintf(pt_s, sizeof(pt_s), "%.1f", sz);
      col_num.Add(
          Row {
            Text(pt_s)
                .Style(TextStyle{Font::System(12.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                                 active ? pal.accent_ink : pal.ink})
                .With(Grow()),
            active ? OfficeIcon(IconKind::Check, pal.accent, 11.0F)
                   : View(Column {}.With(Frame{.width = 11.0F})),
          }.With(
              Frame{.height = 24.0F},
              Padding(EdgeInsets::Symmetric(7.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center),
              Background(active ? pal.accent_soft : Color::Transparent()),
              CornerRadius(4.0F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([ctx, on_pick, sz] {
                on_pick(sz);
                ctx.Dismiss();
              }));
    }

    return OfficePopoverShell(
        ScrollView(
            Row {
              Column { std::move(col_cn) }.With(Frame{.width = 98.0F}, Spacing(1.0F), CrossAlign(CrossAxisAlignment::Stretch)),
              Column {}.With(Frame{.width = 1.0F}, Background(pal.hairline)),
              Column { std::move(col_num) }.With(Frame{.width = 92.0F}, Spacing(1.0F), CrossAlign(CrossAxisAlignment::Stretch)),
            }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Stretch)))
            .With(Frame{.height = 296.0F}, ScrollBar()),
        214.0F, pal);
  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
}

void ShowOfficeColorPopup(const PopupHandle& popup, const ViewHandle& anchor, const OfficePalette& pal,
                          std::string current_hex, std::string clear_label,
                          std::string theme_hdr, std::string std_hdr,
                          std::function<void(std::string)> on_pick) {
  static constexpr std::array<std::array<const char*, 10>, 5> kThemeGrid = {{
      {"FFFFFF", "000000", "E7E6E6", "44546A", "2B579A", "217346", "D24726", "D97706", "0284C7", "6D28D9"},
      {"F2F2F2", "7F7F7F", "D0CECE", "D6DCE4", "D9E1F2", "E2EFDA", "FCE4D6", "FFF2CC", "DDEBF7", "EDE9FE"},
      {"D9D9D9", "595959", "AEAAAA", "ACB9CA", "B4C6E7", "C6E0B4", "F8CBAD", "FFE699", "BDD7EE", "DDD6FE"},
      {"BFBFBF", "3F3F3F", "757070", "8497B0", "8EA9DB", "A9D08E", "F4B084", "FFD966", "9BC2E6", "C4B5FD"},
      {"808080", "262626", "3A3838", "333F4F", "1F4E78", "375623", "833C0C", "806000", "1E4E79", "4C1D95"},
  }};
  static constexpr std::array<const char*, 10> kStandardRow = {
      "C00000", "FF0000", "FFC000", "FFFF00", "92D050", "00B050", "00B0F0", "0070C0", "002060", "7030A0",
  };

  popup.Show(anchor, [pal, current_hex = std::move(current_hex), clear_label = std::move(clear_label),
                      theme_hdr = std::move(theme_hdr), std_hdr = std::move(std_hdr),
                      on_pick = std::move(on_pick)](PopupContext ctx) -> View {
    Views body;
    body.Add(
        Row {
          Column {}.With(Frame{.width = 14.0F, .height = 14.0F}, Background(Color::White()),
                         Border(pal.border_strong, 1.0F), CornerRadius(2.0F)),
          Text(clear_label).Style(TextStyle{Font::System(11.5F), pal.ink}).With(Grow()),
          current_hex.empty() ? OfficeIcon(IconKind::Check, pal.accent, 12.0F)
                              : View(Column {}.With(Frame{.width = 12.0F})),
        }.With(
            Frame{.height = 26.0F},
            Spacing(7.0F),
            Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
            CrossAlign(CrossAxisAlignment::Center),
            Background(current_hex.empty() ? pal.accent_soft : pal.surface_alt),
            Border(pal.hairline, 1.0F),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([ctx, on_pick] {
              on_pick("");
              ctx.Dismiss();
            }));

    body.Add(Text(theme_hdr).Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted})
                 .With(Padding(EdgeInsets{.top = 4.0F, .bottom = 2.0F})));
    for (std::size_t r = 0; r < kThemeGrid.size(); ++r) {
      Views row_cells;
      for (const char* hex : kThemeGrid[r]) {
        const std::string hs(hex);
        const bool sel = (current_hex == hs);
        row_cells.Add(
            Column {}.With(
                Frame{.width = 18.0F, .height = 18.0F},
                Background(ParseHexColor(hs, Color::White())),
                Border(sel ? pal.accent : Color::Rgb(198, 205, 214), sel ? 2.0F : 0.75F),
                CornerRadius(2.5F),
                PointerCursor(PointerCursorKind::Hand))
                .OnClick([ctx, on_pick, hs] {
                  on_pick(hs);
                  ctx.Dismiss();
                }));
      }
      body.Add(Row { std::move(row_cells) }.With(Spacing(3.0F)));
    }

    body.Add(Text(std_hdr).Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted})
                 .With(Padding(EdgeInsets{.top = 5.0F, .bottom = 2.0F})));
    Views std_cells;
    for (const char* hex : kStandardRow) {
      const std::string hs(hex);
      const bool sel = (current_hex == hs);
      std_cells.Add(
          Column {}.With(
              Frame{.width = 18.0F, .height = 18.0F},
              Background(ParseHexColor(hs, Color::White())),
              Border(sel ? pal.accent : Color::Rgb(198, 205, 214), sel ? 2.0F : 0.75F),
              CornerRadius(2.5F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([ctx, on_pick, hs] {
                on_pick(hs);
                ctx.Dismiss();
              }));
    }
    body.Add(Row { std::move(std_cells) }.With(Spacing(3.0F)));

    return OfficePopoverShell(
        Column { std::move(body) }.With(Spacing(3.0F), Padding(4.0F), CrossAlign(CrossAxisAlignment::Stretch)),
        228.0F, pal);
  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
}

void ShowSlideLayoutPopup(const PopupHandle& popup, const ViewHandle& anchor, const OfficePalette& pal,
                          std::string current_layout,
                          std::array<std::string, 6> labels,
                          std::function<void(SlideLayout)> on_pick) {
  static constexpr std::array<SlideLayout, 6> kIds = {
      SlideLayout::TitleSlide, SlideLayout::TitleAndContent, SlideLayout::TwoColumn, SlideLayout::SectionHeader, SlideLayout::PictureAndCaption, SlideLayout::Blank,
  };
  popup.Show(anchor, [pal, current_layout = std::move(current_layout), labels = std::move(labels),
                      on_pick = std::move(on_pick)](PopupContext ctx) -> View {
    Views grid_rows;
    for (std::size_t r = 0; r < 2; ++r) {
      Views row;
      for (std::size_t c = 0; c < 3; ++c) {
        const std::size_t idx = r * 3 + c;
        const SlideLayout id = kIds[idx];
        const bool active = (current_layout == SlideLayoutName(id));
        row.Add(
            Column {
              Canvas([idx, pal](PaintContext& p, Size s) {
                p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::White(), CornerRadii{2.0F});
                const Color box = Color::Rgb(220, 227, 238);
                const Color hdr = Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.30F};
                if (idx == 0) {
                  p.DrawRect({10.0F, 14.0F, s.width - 20.0F, 10.0F}, hdr, CornerRadii{1.5F});
                  p.DrawRect({18.0F, 28.0F, s.width - 36.0F, 6.0F}, box, CornerRadii{1.0F});
                } else if (idx == 1) {
                  p.DrawRect({6.0F, 6.0F, s.width - 12.0F, 8.0F}, hdr, CornerRadii{1.0F});
                  p.DrawRect({6.0F, 18.0F, s.width - 12.0F, 22.0F}, box, CornerRadii{1.5F});
                } else if (idx == 2) {
                  p.DrawRect({6.0F, 6.0F, s.width - 12.0F, 8.0F}, hdr, CornerRadii{1.0F});
                  p.DrawRect({6.0F, 18.0F, (s.width - 16.0F) * 0.5F, 22.0F}, box, CornerRadii{1.5F});
                  p.DrawRect({s.width * 0.5F + 2.0F, 18.0F, (s.width - 16.0F) * 0.5F, 22.0F}, box, CornerRadii{1.5F});
                } else if (idx == 3) {
                  p.DrawRect({6.0F, 20.0F, s.width * 0.65F, 9.0F}, hdr, CornerRadii{1.5F});
                  p.DrawRect({6.0F, 32.0F, s.width * 0.45F, 5.0F}, box, CornerRadii{1.0F});
                } else if (idx == 4) {
                  p.DrawRect({6.0F, 6.0F, s.width * 0.44F, 34.0F}, hdr, CornerRadii{1.5F});
                  p.DrawRect({s.width * 0.54F, 10.0F, s.width * 0.38F, 8.0F}, box, CornerRadii{1.0F});
                  p.DrawRect({s.width * 0.54F, 22.0F, s.width * 0.38F, 16.0F}, box, CornerRadii{1.0F});
                }
              }).With(Frame{.width = 76.0F, .height = 46.0F},
                      Border(active ? pal.accent : pal.border_strong, active ? 1.8F : 1.0F),
                      CornerRadius(3.0F)),
              Text(labels[idx])
                  .LineLimit(1)
                  .Style(TextStyle{Font::System(10.0F), active ? pal.accent_ink : pal.ink_secondary}),
            }.With(
                Spacing(3.0F),
                Padding(4.0F),
                Background(active ? pal.accent_soft : Color::Transparent()),
                CornerRadius(4.0F),
                CrossAlign(CrossAxisAlignment::Center),
                PointerCursor(PointerCursorKind::Hand))
                .OnClick([ctx, on_pick, id] {
                  on_pick(id);
                  ctx.Dismiss();
                }));
      }
      grid_rows.Add(Row { std::move(row) }.With(Spacing(6.0F)));
    }
    return OfficePopoverShell(Column { std::move(grid_rows) }.With(Spacing(6.0F), Padding(4.0F)), 278.0F, pal);
  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
}

void ShowCellStylePopup(const PopupHandle& popup, const ViewHandle& anchor, const OfficePalette& pal,
                        std::array<std::string, 7> labels, std::function<void(CellStylePreset)> on_pick) {
  struct Preset { CellStylePreset id; Color bg; Color fg; bool bold; };
  static constexpr std::array<Preset, 7> kPresets = {{
      {CellStylePreset::Normal, Color::White(), Color::Rgb(31, 35, 40), false},
      {CellStylePreset::Good, Color::Rgb(198, 239, 206), Color::Rgb(0, 97, 0), false},
      {CellStylePreset::Bad, Color::Rgb(255, 199, 206), Color::Rgb(156, 0, 6), false},
      {CellStylePreset::Neutral, Color::Rgb(255, 235, 156), Color::Rgb(156, 101, 0), false},
      {CellStylePreset::Accent, Color::Rgb(217, 225, 242), Color::Rgb(31, 78, 120), true},
      {CellStylePreset::Total, Color::Rgb(232, 242, 236), Color::Rgb(27, 94, 32), true},
      {CellStylePreset::Heading, Color::Rgb(33, 115, 70), Color::White(), true},
  }};
  popup.Show(anchor, [pal, labels = std::move(labels), on_pick = std::move(on_pick)](PopupContext ctx) -> View {
    Views rows;
    for (std::size_t i = 0; i < kPresets.size(); ++i) {
      const auto& pr = kPresets[i];
      rows.Add(
          Row {
            Text(labels[i]).Style(TextStyle{
                Font::System(12.0F).WithWeight(pr.bold ? FontWeight::Bold : FontWeight::Regular), pr.fg}),
          }.With(
              Frame{.height = 28.0F},
              Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center),
              Background(pr.bg),
              Border(pal.hairline, 1.0F),
              CornerRadius(4.0F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([ctx, on_pick, id = pr.id] {
                on_pick(id);
                ctx.Dismiss();
              }));
    }
    return OfficePopoverShell(Column { std::move(rows) }.With(Spacing(4.0F), Padding(4.0F), CrossAlign(CrossAxisAlignment::Stretch)),
                              168.0F, pal);
  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
}

View RibbonGroup(View content, std::string title, const OfficePalette& pal, bool divider) {
  Views out;
  out.Add(
      Column {
        Row { std::move(content) }.With(Grow(), CrossAlign(CrossAxisAlignment::Center)),
        Text(std::move(title))
            .Align(TextAlign::Center)
            .Style(TextStyle{Font::System(10.0F), pal.ink_muted}),
      }.With(
          Padding(EdgeInsets{.top = 2.0F, .right = 8.0F, .bottom = 2.0F, .left = 8.0F}),
          CrossAlign(CrossAxisAlignment::Center)));
  if (divider) {
    out.Add(Column {}.With(
        Frame{.width = 1.0F, .height = 58.0F},
        Background(pal.hairline)));
  }
  return Row { std::move(out) }.With(CrossAlign(CrossAxisAlignment::Center));
}

View FlatToolBtn(View icon, std::string label, const OfficePalette& pal, bool active, bool enabled,
                 std::function<void()> on_click, bool show_caret) {
  const Color fg = !enabled ? Color::Rgb(178, 185, 194) : (active ? pal.accent_ink : pal.ink);
  Views lbl_row;
  lbl_row.Add(Text(std::move(label))
                  .LineLimit(1)
                  .Style(TextStyle{Font::System(10.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular), fg}));
  if (show_caret) {
    lbl_row.Add(OfficeIcon(IconKind::ChevronDown, fg, 9.0F));
  }
  return Column {
    std::move(icon),
    Row { std::move(lbl_row) }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(
      Frame{.height = 50.0F, .min_width = 42.0F},
      Spacing(3.0F),
      Padding(EdgeInsets::Symmetric(6.0F, 5.0F)),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : Color::Transparent()),
      Border(active ? pal.accent_border : Color::Transparent(), 1.0F),
      CornerRadius(5.0F),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default))
      .OnClick([enabled, cb = std::move(on_click)] {
        if (enabled && cb) cb();
      });
}

View MiniToggle(std::string label, const OfficePalette& pal, bool active, bool enabled,
                FontWeight weight, FontSlant slant, TextDecoration deco,
                std::function<void()> on_click, float width) {
  const Color fg = !enabled ? Color::Rgb(178, 185, 194) : (active ? pal.accent_ink : pal.ink);
  return Row {
    Text(std::move(label)).Style(TextStyle{Font::System(11.5F).WithWeight(weight).WithSlant(slant), fg, deco}),
  }.With(
      Frame{.width = width, .height = 24.0F},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : Color::Transparent()),
      Border(active ? pal.accent_border : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default))
      .OnClick([enabled, cb = std::move(on_click)] {
        if (enabled && cb) cb();
      });
}

View MiniIconToggle(IconKind icon, const OfficePalette& pal, bool active, bool enabled,
                    std::function<void()> on_click, float width) {
  const Color fg = !enabled ? Color::Rgb(178, 185, 194) : (active ? pal.accent_ink : pal.ink_secondary);
  return Row {
    OfficeIcon(icon, fg, 14.0F),
  }.With(
      Frame{.width = width, .height = 24.0F},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : Color::Transparent()),
      Border(active ? pal.accent_border : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default))
      .OnClick([enabled, cb = std::move(on_click)] {
        if (enabled && cb) cb();
      });
}

View ComboBoxTrigger(std::string value, float width, const OfficePalette& pal, ViewHandle anchor,
                     std::function<void()> on_click) {
  return Row {
    Text(std::move(value))
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(11.5F), pal.ink})
        .With(Grow()),
    OfficeIcon(IconKind::ChevronDown, pal.ink_secondary, 9.5F),
  }.With(
      anchor,
      Frame{.width = width, .height = 24.0F},
      Spacing(3.0F),
      Padding(EdgeInsets::Symmetric(7.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(pal.surface),
      Border(pal.border_strong, 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

View FontColorSplitBtn(Color bar_color, const OfficePalette& pal, ViewHandle anchor,
                       std::function<void()> on_click) {
  return Row {
    Column {
      Text("A").Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Bold), pal.ink}),
      Column {}.With(Frame{.width = 14.0F, .height = 3.0F}, Background(bar_color), CornerRadius(1.0F)),
    }.With(CrossAlign(CrossAxisAlignment::Center)),
    OfficeIcon(IconKind::ChevronDown, pal.ink_secondary, 9.0F),
  }.With(
      anchor,
      Frame{.width = 34.0F, .height = 24.0F},
      Spacing(2.0F),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

View IconColorSplitBtn(IconKind icon, Color bar_color, const OfficePalette& pal, ViewHandle anchor,
                       std::function<void()> on_click) {
  return Row {
    Column {
      OfficeIcon(icon, pal.ink, 13.0F),
      Column {}.With(Frame{.width = 14.0F, .height = 3.0F}, Background(bar_color), CornerRadius(1.0F)),
    }.With(Spacing(1.0F), CrossAlign(CrossAxisAlignment::Center)),
    OfficeIcon(IconKind::ChevronDown, pal.ink_secondary, 9.0F),
  }.With(
      anchor,
      Frame{.width = 34.0F, .height = 24.0F},
      Spacing(2.0F),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

View StyleCard(std::string sample, std::string caption, float sample_sz, FontWeight sample_w,
               FontSlant slant, Color sample_col, bool active, const OfficePalette& pal,
               std::function<void()> on_click) {
  return Column {
    Text(std::move(sample))
        .LineLimit(1)
        .Style(TextStyle{Font::System(sample_sz).WithWeight(sample_w).WithSlant(slant), sample_col}),
    Text(std::move(caption))
        .LineLimit(1)
        .Style(TextStyle{Font::System(9.5F), active ? pal.accent_ink : pal.ink_secondary}),
  }.With(
      Frame{.width = 56.0F, .height = 44.0F},
      Spacing(2.0F),
      Padding(EdgeInsets::Symmetric(4.0F, 3.0F)),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : pal.surface),
      Border(active ? pal.accent : pal.hairline, active ? 1.5F : 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

[[huxerui::composable]]
View TableGridPickerBody(PopupContext ctx, OfficePalette pal,
                         std::function<void(std::size_t, std::size_t)> on_select) {
  auto hover_r = UseState<std::size_t>(3);
  auto hover_c = UseState<std::size_t>(3);
  const std::size_t hr = hover_r;
  const std::size_t hc = hover_c;

  Views rows;
  rows.Add(
      Text(std::to_string(hr) + " x " + std::to_string(hc) + " " + Tr(strings::btn_table))
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink}));

  for (std::size_t r = 1; r <= 6; ++r) {
    Views cols;
    for (std::size_t c = 1; c <= 6; ++c) {
      const bool lit = (r <= hr && c <= hc);
      cols.Add(
          Column {}.With(
              Frame{.width = 21.0F, .height = 21.0F},
              Background(lit ? pal.accent_soft : pal.surface),
              Border(lit ? pal.accent : pal.border_strong, lit ? 1.5F : 0.85F),
              CornerRadius(2.0F),
              PointerCursor(PointerCursorKind::Hand))
              .On<ViewEvents::Hover>([hover_r, hover_c, r, c](const HoverEvent& ev) {
                if (ev.type == HoverEventType::Enter || ev.type == HoverEventType::Move) {
                  hover_r = r;
                  hover_c = c;
                }
              })
              .OnClick([ctx, on_select, r, c] {
                on_select(r, c);
                ctx.Dismiss();
              }));
    }
    rows.Add(Row { std::move(cols) }.With(Spacing(3.0F)));
  }

  return OfficePopoverShell(
      Column { std::move(rows) }.With(Spacing(4.0F), Padding(5.0F), CrossAlign(CrossAxisAlignment::Start)),
      166.0F, pal);
}

[[huxerui::composable]]
View OfficeChartCard(const OfficeChart& chart, const OfficePalette& pal, float width, float zoom,
                     std::function<void(ChartKind)> on_switch_kind, std::function<void()> on_remove) {
  const float ch_h = std::max(140.0F, static_cast<float>(chart.height_pt) * zoom);
  const Color primary = chart.accent_rgb.empty() ? pal.accent : ParseHexColor(chart.accent_rgb, pal.accent);

  std::string display_title = chart.title;
  if (display_title.size() > 6 && display_title.ends_with(" Chart")) {
    display_title.resize(display_title.size() - 6);
    display_title += " " + Tr(strings::chart_suffix);
  }

  Views header;
  header.Add(Text(display_title.empty() ? Tr(strings::chart_suffix) : display_title)
                 .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}));
  header.Add(Spacer());
  if (on_switch_kind) {
    header.Add(MiniToggle(Tr(strings::btn_bar_chart), pal, chart.kind == ChartKind::Bar, true,
                          FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                          [on_switch_kind] { on_switch_kind(ChartKind::Bar); }, 44.0F));
    header.Add(MiniToggle(Tr(strings::btn_line_chart), pal, chart.kind == ChartKind::Line, true,
                          FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                          [on_switch_kind] { on_switch_kind(ChartKind::Line); }, 44.0F));
    header.Add(MiniToggle(Tr(strings::btn_pie_chart), pal, chart.kind == ChartKind::Pie, true,
                          FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                          [on_switch_kind] { on_switch_kind(ChartKind::Pie); }, 40.0F));
  }
  if (on_remove) {
    header.Add(MiniIconToggle(IconKind::Trash, pal, false, true, std::move(on_remove), 24.0F));
  }

  auto chart_copy = std::make_shared<OfficeChart>(chart);
  View canvas = Canvas([chart_copy, primary, pal](PaintContext& p, Size s) {
    PaintOfficeChartPlot(p, *chart_copy, {4.0F, 6.0F, std::max(16.0F, s.width - 8.0F), std::max(16.0F, s.height - 10.0F)},
                         1.0F, primary, pal.ink, pal.ink_muted, pal.hairline);
  }).With(Frame{.height = ch_h});

  return Column {
    Row { std::move(header) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    std::move(canvas),
  }.With(
      Frame{.max_width = width},
      Spacing(6.0F),
      Padding(12.0F),
      Background(pal.surface),
      Border(pal.border_strong, 1.0F),
      CornerRadius(6.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}


[[huxerui::composable]]
View HyperlinkPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                          std::string init_url, std::string init_label) {
  auto url_val = UseState(TextEditingValue::FromText(init_url));
  auto label_val = UseState(TextEditingValue::FromText(init_label));
  auto theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 26.0F);
  return Column {
    Text(Tr(strings::link_title))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(theme,
          TextField(url_val)
              .Placeholder(Tr(strings::link_url_placeholder))
              .OnChanged([url_val](const TextEditingValue& v) { url_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Theme(theme,
          TextField(label_val)
              .Placeholder(Tr(strings::link_label_placeholder))
              .OnChanged([label_val](const TextEditingValue& v) { label_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      MiniToggle(Tr(strings::link_remove), pal, false, !init_url.empty(), FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None,
                 [controller, ctx] {
                   controller.Word().SetSelectionHyperlink("");
                   ctx.Dismiss();
                 }, 82.0F),
      Spacer(),
      MiniToggle(Tr(strings::link_apply), pal, true, true, FontWeight::SemiBold,
                 FontSlant::Normal, TextDecoration::None,
                 [controller, url_val, label_val, ctx] {
                   if (!url_val->text.empty()) {
                     controller.Word().SetSelectionHyperlink(url_val->text, label_val->text);
                   }
                   ctx.Dismiss();
                 }, 74.0F),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(8.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View WordHorizontalRuler(OfficeController controller, float base_page_w, float margin_l_pt, float margin_r_pt,
                         float zoom, const OfficePalette& pal, bool editable) {
  const float paper_w = base_page_w * zoom;
  const float ml = margin_l_pt * zoom;
  const float mr = margin_r_pt * zoom;
  double left_pt = 0.0;
  double first_pt = 0.0;
  double right_pt = 0.0;
  std::vector<TabStop> tabs;
  if (const OfficeDocument* doc = controller.Document(); doc && doc->AsWord()) {
    const std::size_t sb = controller.Word().SelectedBlockIndex();
    if (sb < doc->AsWord()->blocks.size() && doc->AsWord()->blocks[sb].kind == BlockKind::Paragraph) {
      left_pt = doc->AsWord()->blocks[sb].paragraph.indent_left_pt;
      first_pt = doc->AsWord()->blocks[sb].paragraph.first_line_indent_pt;
      right_pt = doc->AsWord()->blocks[sb].paragraph.indent_right_pt;
      tabs = doc->AsWord()->blocks[sb].paragraph.tab_stops;
    }
  }
  auto dragging_mode = UseState<int>(0); // 0=none, 1=first-line, 2=left-indent, 3=left-margin, 4=right-margin

  return Row {
    Spacer(),
    Canvas([ml, mr, zoom, left_pt, first_pt, right_pt, tabs, pal](PaintContext& p, Size s) {
      p.DrawRect({0.0F, 0.0F, s.width, s.height}, pal.surface);
      p.DrawRect({0.0F, 0.0F, ml, s.height}, Color::Rgb(228, 233, 240));
      p.DrawRect({s.width - mr, 0.0F, mr, s.height}, Color::Rgb(228, 233, 240));
      const float printable_w = std::max(40.0F, s.width - ml - mr);
      const float step = printable_w / 16.0F;
      const StrokeStyle tick{.width = 1.0F};
      for (int i = 0; i <= 16; ++i) {
        const float x = ml + static_cast<float>(i) * step;
        p.DrawLine({x, s.height - 6.0F}, {x, s.height}, pal.ink_muted, tick);
        if (i > 0 && i <= 16) {
          p.DrawText({x - 10.0F, 1.0F, 20.0F, 13.0F}, std::to_string(i),
                     TextStyle{Font::System(9.0F), pal.ink_muted},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        }
        if (i < 16) {
          p.DrawLine({x + step * 0.5F, s.height - 4.0F}, {x + step * 0.5F, s.height}, pal.border_strong, tick);
        }
      }
      const float max_indent_x = std::max(ml, s.width - mr - 40.0F);
      const float left_x = std::clamp(ml + static_cast<float>(left_pt) * zoom, ml, max_indent_x);
      const float first_x = std::clamp(ml + static_cast<float>(left_pt + first_pt) * zoom, ml, max_indent_x);
      const float right_x = std::clamp(s.width - mr - static_cast<float>(right_pt) * zoom, ml + 40.0F, s.width - mr);
      for (const auto& ts : tabs) {
        const float tx = ml + static_cast<float>(ts.position_pt) * zoom;
        if (tx < ml || tx > s.width - mr) continue;
        const Color tc = Color::Rgb(31, 41, 55);
        const StrokeStyle ts_st{.width = 1.6F};
        const float by = s.height - 3.0F;
        switch (ts.align) {
          case TabAlign::Center:
            p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
            p.DrawLine({tx - 4.0F, by}, {tx + 4.0F, by}, tc, ts_st);
            break;
          case TabAlign::Right:
            p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
            p.DrawLine({tx - 5.0F, by}, {tx, by}, tc, ts_st);
            break;
          case TabAlign::Decimal:
            p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
            p.DrawLine({tx - 4.0F, by}, {tx + 4.0F, by}, tc, ts_st);
            p.DrawRect({tx + 2.0F, by - 4.0F, 1.6F, 1.6F}, tc);
            break;
          default:
            p.DrawLine({tx, by - 6.0F}, {tx, by}, tc, ts_st);
            p.DrawLine({tx, by}, {tx + 5.0F, by}, tc, ts_st);
            break;
        }
      }
      // Left margin edge, first-line indent, left indent, and right margin handle
      p.DrawLine({ml, 0.0F}, {ml, s.height}, Color::Rgb(148, 163, 184), tick);
      p.DrawLine({s.width - mr, 0.0F}, {s.width - mr, s.height}, Color::Rgb(148, 163, 184), tick);
      p.DrawRect({first_x - 3.5F, 2.0F, 7.0F, 6.0F}, pal.accent, CornerRadii{1.5F});
      p.DrawRect({left_x - 3.5F, s.height - 7.0F, 7.0F, 6.0F}, pal.accent, CornerRadii{1.5F});
      p.DrawRect({s.width - mr - 3.5F, s.height - 7.0F, 7.0F, 6.0F}, pal.accent, CornerRadii{1.5F});
      p.DrawRect({right_x - 3.0F, s.height - 12.0F, 6.0F, 4.0F}, pal.accent_border, CornerRadii{1.0F});
      p.DrawLine({0.0F, s.height - 0.5F}, {s.width, s.height - 0.5F}, pal.hairline, tick);
    })
        .With(Frame{.width = paper_w, .height = 22.0F},
              PointerCursor(editable ? PointerCursorKind::ResizeHorizontal : PointerCursorKind::Default))
        .On<ViewEvents::Pointer>([editable, controller, paper_w, ml, mr, margin_l_pt, margin_r_pt, zoom, left_pt, first_pt, dragging_mode](const PointerEvent& ev) {
          if (!editable) return;
          if (ev.type == PointerEventType::Down && ev.changed_button == PointerButton::Secondary) {
            const double pos_pt = static_cast<double>(ev.position.x - ml) / std::max(0.25, static_cast<double>(zoom));
            if (pos_pt < 0.0 || ev.position.x > paper_w - mr) return;
            if (!controller.Word().RemoveTabStop(pos_pt, 6.0)) {
              const TabAlign next_align = ev.modifiers.shift ? TabAlign::Right
                                          : (ev.modifiers.control ? TabAlign::Center : TabAlign::Left);
              controller.Word().AddTabStop(std::round(pos_pt / 6.0) * 6.0, next_align);
            }
            return;
          }
          if (ev.type == PointerEventType::Up || ev.type == PointerEventType::Cancel) {
            dragging_mode = 0;
            return;
          }
          if (ev.type == PointerEventType::Move && !ev.IsButtonPressed(PointerButton::Primary)) {
            dragging_mode = 0;
            return;
          }
          if (ev.type == PointerEventType::Down &&
              (ev.changed_button == PointerButton::Primary || ev.changed_button == PointerButton::None)) {
            if (std::fabs(ev.position.x - (paper_w - mr)) <= 8.0F) {
              dragging_mode = 4; // right page margin
            } else if (std::fabs(ev.position.x - ml) <= 6.0F && left_pt > 8.0) {
              dragging_mode = 3; // left page margin
            } else if (ev.position.x < ml - 2.0F) {
              dragging_mode = 3; // left margin area
            } else if (ev.position.x > paper_w - mr + 2.0F) {
              dragging_mode = 4; // right margin area
            } else {
              dragging_mode = (ev.position.y < 11.0F) ? 1 : 2;
            }
          }
          const int mode = dragging_mode;
          if (mode == 0) return;
          const double inv_z = 1.0 / std::max(0.25, static_cast<double>(zoom));
          if (mode == 3) {
            const double next_ml = std::round(std::clamp(static_cast<double>(ev.position.x) * inv_z, 24.0, 180.0) / 4.0) * 4.0;
            controller.Word().SetHorizontalMargins(next_ml, static_cast<double>(margin_r_pt));
            return;
          }
          if (mode == 4) {
            const double next_mr = std::round(std::clamp(static_cast<double>(paper_w - ev.position.x) * inv_z, 24.0, 180.0) / 4.0) * 4.0;
            controller.Word().SetHorizontalMargins(static_cast<double>(margin_l_pt), next_mr);
            return;
          }
          const double raw_pt = std::max(0.0, static_cast<double>(ev.position.x - ml) * inv_z);
          const double snapped = std::round(raw_pt / 6.0) * 6.0;
          if (mode == 1) {
            controller.Word().SetIndent(left_pt, std::clamp(snapped - left_pt, -48.0, 96.0));
          } else {
            controller.Word().SetIndent(std::clamp(snapped, 0.0, 216.0), first_pt);
          }
        }),
    Spacer(),
  }.With(
      Frame{.height = 22.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F));
}


SlideVisualTheme ResolveSlideTheme(SlideTheme id) {
  if (id == SlideTheme::OfficeBlue) {
    return {SlideTheme::OfficeBlue, "Office Blue", "商务蓝", Color::White(), Color::Rgb(43, 87, 154),
            Color::Rgb(43, 87, 154, 0.25F), Color::Rgb(23, 52, 99), Color::Rgb(58, 69, 84), Color::Rgb(132, 141, 152)};
  }
  if (id == SlideTheme::Emerald) {
    return {SlideTheme::Emerald, "Emerald", "翡翠绿", Color::Rgb(248, 252, 249), Color::Rgb(33, 115, 70),
            Color::Rgb(33, 115, 70, 0.25F), Color::Rgb(20, 74, 45), Color::Rgb(54, 72, 62), Color::Rgb(116, 138, 126)};
  }
  if (id == SlideTheme::Midnight) {
    return {SlideTheme::Midnight, "Midnight", "午夜深蓝", Color::Rgb(20, 29, 46), Color::Rgb(79, 142, 247),
            Color::Rgb(255, 255, 255, 0.18F), Color::White(), Color::Rgb(203, 214, 232), Color::Rgb(142, 158, 184)};
  }
  if (id == SlideTheme::Royal) {
    return {SlideTheme::Royal, "Royal Purple", "皇家紫", Color::Rgb(250, 248, 255), Color::Rgb(109, 40, 217),
            Color::Rgb(109, 40, 217, 0.22F), Color::Rgb(59, 20, 128), Color::Rgb(74, 64, 96), Color::Rgb(136, 124, 160)};
  }
  if (id == SlideTheme::Minimal) {
    return {SlideTheme::Minimal, "Minimal", "极简灰", Color::White(), Color::Rgb(55, 65, 81),
            Color::Rgb(220, 224, 230), Color::Rgb(17, 24, 39), Color::Rgb(75, 85, 99), Color::Rgb(156, 163, 175)};
  }
  return {SlideTheme::WpsCoral, "WPS Coral", "WPS 珊瑚红", Color::White(), Color::Rgb(210, 71, 38),
          Color::Rgb(210, 71, 38, 0.25F), Color::Rgb(31, 35, 40), Color::Rgb(72, 82, 94), Color::Rgb(132, 141, 152)};
}

namespace {

double ParseDoubleSafe(std::string_view s, double fallback) {
  std::string t(s);
  try {
    std::size_t idx = 0;
    const double v = std::stod(t, &idx);
    if (idx > 0 && std::isfinite(v)) return v;
  } catch (...) {
  }
  return fallback;
}

std::string FormatPtInput(double v) {
  char buf[32];
  if (std::fabs(v - std::round(v)) < 0.05) {
    std::snprintf(buf, sizeof(buf), "%.0f", v);
  } else {
    std::snprintf(buf, sizeof(buf), "%.2f", v);
  }
  return buf;
}

} // namespace

[[huxerui::composable]]
View ParagraphSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  ParagraphAlign init_align = ParagraphAlign::Left;
  int init_outline = 0;
  double init_left = 0.0;
  double init_right = 0.0;
  int init_special = 0; // 0 = None, 1 = First Line, 2 = Hanging
  double init_special_val = 24.0;
  double init_before = 0.0;
  double init_after = 0.0;
  double init_ls = 1.15;
  std::string init_shading;
  bool init_pbb = false;
  bool init_kn = false;
  bool init_kl = false;
  bool init_wc = true;
  std::string init_tabs;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWord()) {
    const std::size_t sb = controller.Word().SelectedBlockIndex();
    if (sb < d->AsWord()->blocks.size() && d->AsWord()->blocks[sb].kind == BlockKind::Paragraph) {
      const auto& p = d->AsWord()->blocks[sb].paragraph;
      init_align = (p.align == ParagraphAlign::Default) ? ParagraphAlign::Left : p.align;
      init_outline = static_cast<int>(std::min<std::uint32_t>(p.heading_level, 3U));
      init_left = p.indent_left_pt;
      init_right = p.indent_right_pt;
      if (p.first_line_indent_pt > 0.1) {
        init_special = 1;
        init_special_val = p.first_line_indent_pt;
      } else if (p.first_line_indent_pt < -0.1) {
        init_special = 2;
        init_special_val = -p.first_line_indent_pt;
      }
      init_before = p.space_before_pt;
      init_after = p.space_after_pt;
      init_ls = p.line_spacing;
      init_shading = p.shading_rgb;
      init_pbb = p.page_break_before;
      init_kn = p.keep_with_next;
      init_kl = p.keep_lines_together;
      init_wc = p.widow_control;
      init_tabs = FormatTabStopList(p.tab_stops);
    }
  }

  auto dlg_tab = UseState<int>(0);
  auto align_st = UseState<int>(static_cast<int>(init_align));
  auto outline_st = UseState<int>(int{init_outline});
  auto left_val = UseState(TextEditingValue::FromText(FormatPtInput(init_left)));
  auto right_val = UseState(TextEditingValue::FromText(FormatPtInput(init_right)));
  auto special_st = UseState<int>(int{init_special});
  auto special_val = UseState(TextEditingValue::FromText(FormatPtInput(init_special_val)));
  auto before_val = UseState(TextEditingValue::FromText(FormatPtInput(init_before)));
  auto after_val = UseState(TextEditingValue::FromText(FormatPtInput(init_after)));
  auto ls_val = UseState(TextEditingValue::FromText(FormatPtInput(init_ls)));
  auto shading_st = UseState(std::string{init_shading});
  auto pbb_st = UseState<bool>(bool{init_pbb});
  auto kn_st = UseState<bool>(bool{init_kn});
  auto kl_st = UseState<bool>(bool{init_kl});
  auto wc_st = UseState<bool>(bool{init_wc});
  auto tabs_val = UseState(TextEditingValue::FromText(init_tabs));

  const int cur_tab = dlg_tab;
  const ParagraphAlign cur_align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
  const int cur_outline = outline_st;
  const int cur_special = special_st;
  const std::string cur_shading = shading_st;
  const bool cur_pbb = pbb_st;
  const bool cur_kn = kn_st;
  const bool cur_kl = kl_st;
  const bool cur_wc = wc_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  auto step_num_row = [&](std::string label, State<TextEditingValue> st, double step, double lo, double hi) {
    return Row {
      Text(std::move(label))
          .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
          .With(Grow()),
      MiniToggle("-", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [st, step, lo, hi] {
                   const double v = std::clamp(ParseDoubleSafe(st->text, 0.0) - step, lo, hi);
                   st = TextEditingValue::FromText(FormatPtInput(v));
                 }, 22.0F),
      Theme(input_theme,
            TextField(st)
                .OnChanged([st](const TextEditingValue& v) { st = v; })
                .With(Frame{.width = 64.0F})),
      MiniToggle("+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [st, step, lo, hi] {
                   const double v = std::clamp(ParseDoubleSafe(st->text, 0.0) + step, lo, hi);
                   st = TextEditingValue::FromText(FormatPtInput(v));
                 }, 22.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  auto check_row = [&](std::string label, bool active, std::function<void()> on_toggle) {
    return Row {
      Row {
        active ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
               : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
      }.With(
          Frame{.width = 16.0F, .height = 16.0F},
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(active ? pal.accent : pal.surface),
          Border(active ? pal.accent : pal.border_strong, 1.0F),
          CornerRadius(3.0F)),
      Text(std::move(label)).Style(TextStyle{Font::System(11.5F), pal.ink}),
    }.With(
        Spacing(7.0F),
        Padding(EdgeInsets::Symmetric(2.0F, 4.0F)),
        CrossAlign(CrossAxisAlignment::Center),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick(std::move(on_toggle));
  };

  const double pv_left = std::clamp(ParseDoubleSafe(left_val->text, 0.0), 0.0, 240.0);
  const double pv_right = std::clamp(ParseDoubleSafe(right_val->text, 0.0), 0.0, 240.0);
  const double pv_spv = std::clamp(ParseDoubleSafe(special_val->text, 24.0), 0.0, 120.0);
  const double pv_first = (cur_special == 1) ? pv_spv : ((cur_special == 2) ? -pv_spv : 0.0);
  const double pv_before = std::clamp(ParseDoubleSafe(before_val->text, 0.0), 0.0, 144.0);
  const double pv_after = std::clamp(ParseDoubleSafe(after_val->text, 0.0), 0.0, 144.0);
  const double pv_ls = std::clamp(ParseDoubleSafe(ls_val->text, 1.15), 0.8, 4.0);

  Views body;
  body.Add(Text(Tr(strings::dlg_para_title))
               .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}));
  body.Add(
      Row {
        MiniToggle(Tr(strings::dlg_para_tab_indent), pal, cur_tab == 0, true, FontWeight::SemiBold,
                   FontSlant::Normal, TextDecoration::None, [dlg_tab] { dlg_tab = 0; }, 126.0F),
        MiniToggle(Tr(strings::dlg_para_tab_breaks), pal, cur_tab == 1, true, FontWeight::SemiBold,
                   FontSlant::Normal, TextDecoration::None, [dlg_tab] { dlg_tab = 1; }, 126.0F),
      }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));
  body.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));

  if (cur_tab == 0) {
    body.Add(
        Row {
          Text(Tr(strings::dlg_para_align))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          MiniIconToggle(IconKind::AlignLeft, pal, cur_align == ParagraphAlign::Left, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Left); }, 28.0F),
          MiniIconToggle(IconKind::AlignCenter, pal, cur_align == ParagraphAlign::Center, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Center); }, 28.0F),
          MiniIconToggle(IconKind::AlignRight, pal, cur_align == ParagraphAlign::Right, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Right); }, 28.0F),
          MiniIconToggle(IconKind::AlignJustify, pal, cur_align == ParagraphAlign::Justify, true,
                         [align_st] { align_st = static_cast<int>(ParagraphAlign::Justify); }, 28.0F),
        }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));

    body.Add(
        Row {
          Text(Tr(strings::dlg_para_outline))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          MiniToggle(Tr(strings::dlg_para_outline_body), pal, cur_outline == 0, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [outline_st] { outline_st = 0; }, 44.0F),
          MiniToggle("H1", pal, cur_outline == 1, true, FontWeight::SemiBold, FontSlant::Normal,
                     TextDecoration::None, [outline_st] { outline_st = 1; }, 30.0F),
          MiniToggle("H2", pal, cur_outline == 2, true, FontWeight::SemiBold, FontSlant::Normal,
                     TextDecoration::None, [outline_st] { outline_st = 2; }, 30.0F),
          MiniToggle("H3", pal, cur_outline == 3, true, FontWeight::SemiBold, FontSlant::Normal,
                     TextDecoration::None, [outline_st] { outline_st = 3; }, 30.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

    body.Add(step_num_row(Tr(strings::dlg_para_indent_left), left_val, 6.0, 0.0, 240.0));
    body.Add(step_num_row(Tr(strings::dlg_para_indent_right), right_val, 6.0, 0.0, 240.0));

    body.Add(
        Row {
          Text(Tr(strings::dlg_para_special))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          MiniToggle(Tr(strings::dlg_para_special_none), pal, cur_special == 0, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [special_st] { special_st = 0; }, 44.0F),
          MiniToggle(Tr(strings::dlg_para_special_first), pal, cur_special == 1, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [special_st] { special_st = 1; }, 64.0F),
          MiniToggle(Tr(strings::dlg_para_special_hanging), pal, cur_special == 2, true, FontWeight::Regular,
                     FontSlant::Normal, TextDecoration::None, [special_st] { special_st = 2; }, 64.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
    if (cur_special != 0) {
      body.Add(step_num_row(Tr(strings::dlg_para_special_by), special_val, 6.0, 0.0, 120.0));
    }

    body.Add(step_num_row(Tr(strings::dlg_para_space_before), before_val, 3.0, 0.0, 144.0));
    body.Add(step_num_row(Tr(strings::dlg_para_space_after), after_val, 3.0, 0.0, 144.0));
    body.Add(step_num_row(Tr(strings::dlg_para_line_spacing), ls_val, 0.15, 0.8, 4.0));
    body.Add(
        Row {
          Spacer(),
          MiniToggle("1.0", pal, std::fabs(pv_ls - 1.0) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("1"); }, 36.0F),
          MiniToggle("1.15", pal, std::fabs(pv_ls - 1.15) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("1.15"); }, 40.0F),
          MiniToggle("1.5", pal, std::fabs(pv_ls - 1.5) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("1.5"); }, 36.0F),
          MiniToggle("2.0", pal, std::fabs(pv_ls - 2.0) < 0.03, true, FontWeight::Regular, FontSlant::Normal,
                     TextDecoration::None, [ls_val] { ls_val = TextEditingValue::FromText("2"); }, 36.0F),
        }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

    Views swatches;
    for (const char* hex : {"", "E8F0FE", "E6F4EA", "FEF7E0", "FCE8E6", "F3E8FD", "F1F3F4"}) {
      const bool clear = (hex[0] == '\0');
      const bool sel = (cur_shading == hex);
      swatches.Add(
          Column {}.With(
              Frame{.width = 16.0F, .height = 16.0F},
              Background(clear ? Color::White() : ParseHexColor(hex, pal.accent_soft)),
              Border(sel ? pal.accent : (clear ? pal.danger : pal.border_strong), sel ? 2.0F : 1.0F),
              CornerRadius(3.0F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([shading_st, h = std::string(hex)] { shading_st = h; }));
    }
    body.Add(
        Row {
          Text(Tr(strings::dlg_para_shading))
              .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
              .With(Grow()),
          Row { std::move(swatches) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));

    // Live visual paragraph preview box
    body.Add(Text(Tr(strings::dlg_para_preview)).Style(TextStyle{Font::System(10.5F), pal.ink_muted}));
    body.Add(
        Canvas([pal, cur_align, pv_left, pv_right, pv_first, pv_before, pv_after, pv_ls, cur_shading](PaintContext& p, Size s) {
          p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::White(), CornerRadii{4.0F});
          p.DrawBorder({0.0F, 0.0F, s.width, s.height}, pal.hairline, StrokeStyle{.width = 1.0F}, CornerRadii{4.0F});
          const float pad = 10.0F;
          const float usable = std::max(40.0F, s.width - pad * 2.0F);
          const Color ctx_line = Color::Rgb(210, 216, 224);
          // Context line above
          p.DrawRect({pad, 6.0F, usable * 0.85F, 3.0F}, ctx_line, CornerRadii{1.5F});
          const float li = std::min(usable * 0.45F, static_cast<float>(pv_left) * 0.35F);
          const float ri = std::min(usable * 0.45F, static_cast<float>(pv_right) * 0.35F);
          const float fl = std::clamp(static_cast<float>(pv_first) * 0.35F, -li, usable * 0.35F);
          const float top_y = 14.0F + std::min(12.0F, static_cast<float>(pv_before) * 0.25F);
          const float line_step = std::clamp(static_cast<float>(pv_ls) * 6.5F, 5.5F, 14.0F);
          const float blk_h = line_step * 2.0F + 6.0F;
          if (!cur_shading.empty()) {
            p.DrawRect({pad + li - 2.0F, top_y - 2.0F, std::max(16.0F, usable - li - ri + 4.0F), blk_h + 2.0F},
                       ParseHexColor(cur_shading, pal.accent_soft), CornerRadii{2.0F});
          }
          const float fracs[3] = {0.96F, 0.92F, 0.62F};
          for (int i = 0; i < 3; ++i) {
            const float x0 = pad + li + ((i == 0) ? fl : 0.0F);
            const float avail_w = std::max(16.0F, (pad + usable - ri) - x0);
            const float lw = (cur_align == ParagraphAlign::Justify && i < 2) ? avail_w : (avail_w * fracs[i]);
            float lx = x0;
            if (cur_align == ParagraphAlign::Center) lx = x0 + (avail_w - lw) * 0.5F;
            else if (cur_align == ParagraphAlign::Right) lx = x0 + (avail_w - lw);
            const float ly = top_y + static_cast<float>(i) * line_step;
            if (ly + 3.5F < s.height - 8.0F) {
              p.DrawRect({lx, ly, lw, 3.2F}, pal.accent, CornerRadii{1.5F});
            }
          }
          // Context line below
          const float bot_y = std::min(s.height - 7.0F, top_y + line_step * 2.0F + 7.0F + std::min(10.0F, static_cast<float>(pv_after) * 0.25F));
          p.DrawRect({pad, bot_y, usable * 0.78F, 3.0F}, ctx_line, CornerRadii{1.5F});
        }).With(Frame{.height = 64.0F}, CrossAlign(CrossAxisAlignment::Stretch)));
  } else {
    body.Add(check_row(Tr(strings::dlg_para_widow), cur_wc, [wc_st, cur_wc] { wc_st = !cur_wc; }));
    body.Add(check_row(Tr(strings::dlg_para_keep_next), cur_kn, [kn_st, cur_kn] { kn_st = !cur_kn; }));
    body.Add(check_row(Tr(strings::dlg_para_keep_lines), cur_kl, [kl_st, cur_kl] { kl_st = !cur_kl; }));
    body.Add(check_row(Tr(strings::dlg_para_page_break_before), cur_pbb, [pbb_st, cur_pbb] { pbb_st = !cur_pbb; }));
    body.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
    body.Add(Text(Tr(strings::dlg_para_tabs)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}));
    body.Add(Theme(input_theme,
                   TextField(tabs_val)
                       .Placeholder("72L, 216C, 432R")
                       .OnChanged([tabs_val](const TextEditingValue& v) { tabs_val = v; })
                       .With(CrossAlign(CrossAxisAlignment::Stretch))));
  }

  body.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
  body.Add(
      Row {
        MiniToggle(Tr(strings::dlg_para_reset), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                   TextDecoration::None,
                   [align_st, outline_st, left_val, right_val, special_st, special_val,
                    before_val, after_val, ls_val, shading_st, pbb_st, kn_st, kl_st, wc_st, tabs_val] {
                     align_st = static_cast<int>(ParagraphAlign::Left);
                     tabs_val = TextEditingValue::FromText("");
                     outline_st = 0;
                     left_val = TextEditingValue::FromText("0");
                     right_val = TextEditingValue::FromText("0");
                     special_st = 0;
                     special_val = TextEditingValue::FromText("24");
                     before_val = TextEditingValue::FromText("0");
                     after_val = TextEditingValue::FromText("0");
                     ls_val = TextEditingValue::FromText("1.15");
                     shading_st = std::string{};
                     pbb_st = false;
                     kn_st = false;
                     kl_st = false;
                     wc_st = true;
                   }, 54.0F),
        Spacer(),
        MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                   TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
        Row {
          Text(Tr(strings::link_apply))
              .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(
            Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
            Background(pal.accent),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, align_st, outline_st, left_val, right_val, special_st, special_val,
                      before_val, after_val, ls_val, shading_st, pbb_st, kn_st, kl_st, wc_st, tabs_val, ctx] {
              ParagraphSettings s;
              s.tab_stops = ParseTabStopList(tabs_val->text);
              s.align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
              s.outline_level = static_cast<std::uint32_t>(std::max(0, static_cast<int>(outline_st)));
              s.indent_left_pt = ParseDoubleSafe(left_val->text, 0.0);
              s.indent_right_pt = ParseDoubleSafe(right_val->text, 0.0);
              const int sp_mode = special_st;
              const double sp_v = std::max(0.0, ParseDoubleSafe(special_val->text, 24.0));
              s.first_line_indent_pt = (sp_mode == 1) ? sp_v : ((sp_mode == 2) ? -sp_v : 0.0);
              s.space_before_pt = ParseDoubleSafe(before_val->text, 0.0);
              s.space_after_pt = ParseDoubleSafe(after_val->text, 0.0);
              s.line_spacing = ParseDoubleSafe(ls_val->text, 1.15);
              s.shading_rgb = static_cast<std::string>(shading_st);
              s.page_break_before = static_cast<bool>(pbb_st);
              s.keep_with_next = static_cast<bool>(kn_st);
              s.keep_lines_together = static_cast<bool>(kl_st);
              s.widow_control = static_cast<bool>(wc_st);
              controller.Word().ApplyParagraphSettings(s);
              ctx.Dismiss();
            }),
      }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 2.0F}), CrossAlign(CrossAxisAlignment::Center)));

  return Column { std::move(body) }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View ChartDataPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                          std::size_t block_index) {
  std::string init_title = "Quarterly Performance";
  ChartKind init_kind = ChartKind::Bar;
  std::string init_cats = "Q1, Q2, Q3, Q4";
  std::string init_vals = "42, 68, 59, 94";
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Chart) {
    const auto& ch = d->AsWord()->blocks[block_index].chart;
    init_title = ch.title;
    init_kind = ch.kind;
    init_cats.clear();
    for (std::size_t i = 0; i < ch.categories.size(); ++i) {
      if (i > 0) init_cats += ", ";
      init_cats += ch.categories[i];
    }
    init_vals.clear();
    for (std::size_t i = 0; i < ch.values.size(); ++i) {
      if (i > 0) init_vals += ", ";
      init_vals += FormatPtInput(ch.values[i]);
    }
  }

  auto title_val = UseState(TextEditingValue::FromText(init_title));
  auto kind_st = UseState(init_kind);
  auto cats_val = UseState(TextEditingValue::FromText(init_cats));
  auto vals_val = UseState(TextEditingValue::FromText(init_vals));
  const ChartKind cur_kind = kind_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 26.0F);

  return Column {
    Text(Tr(strings::dlg_chart_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      MiniToggle(Tr(strings::btn_bar_chart), pal, cur_kind == ChartKind::Bar, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Bar; }, 82.0F),
      MiniToggle(Tr(strings::btn_line_chart), pal, cur_kind == ChartKind::Line, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Line; }, 82.0F),
      MiniToggle(Tr(strings::btn_pie_chart), pal, cur_kind == ChartKind::Pie, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Pie; }, 82.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_chart_name)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(title_val)
              .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_chart_cats)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(cats_val)
              .OnChanged([cats_val](const TextEditingValue& v) { cats_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_chart_vals)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(vals_val)
              .OnChanged([vals_val](const TextEditingValue& v) { vals_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, title_val, kind_st, cats_val, vals_val, ctx] {
            std::vector<std::string> cats;
            {
              std::stringstream ss(cats_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                const std::size_t b = tok.find_last_not_of(" \t");
                if (a != std::string::npos) cats.push_back(tok.substr(a, b - a + 1));
              }
            }
            std::vector<double> vals;
            {
              std::stringstream ss(vals_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                if (a != std::string::npos) vals.push_back(ParseDoubleSafe(tok.substr(a), 0.0));
              }
            }
            if (!cats.empty() && !vals.empty()) {
              const ChartKind k = kind_st;
              controller.Word().EditChartBlockData(block_index, title_val->text, k, std::move(cats), std::move(vals));
            }
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View SheetChartPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                           std::size_t chart_index) {
  std::string init_title = "Chart";
  ChartKind init_kind = ChartKind::Bar;
  std::string init_range = "A2:B6";
  std::string init_cats = "APAC, EMEA, Americas";
  std::string init_vals = "156000, 112000, 248500";
  double init_w = 340.0;
  double init_h = 210.0;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
    const std::size_t si = controller.Spreadsheet().ActiveSheetIndex();
    if (si < d->AsWorkbook()->sheets.size()) {
      const auto& charts = d->AsWorkbook()->sheets[si].charts;
      if (chart_index < charts.size()) {
        const auto& ch = charts[chart_index];
        init_title = ch.title;
        init_kind = ch.kind;
        init_range = ch.source_range;
        init_w = ch.width_pt;
        init_h = ch.height_pt;
        init_cats.clear();
        for (std::size_t i = 0; i < ch.categories.size(); ++i) {
          if (i > 0) init_cats += ", ";
          init_cats += ch.categories[i];
        }
        init_vals.clear();
        for (std::size_t i = 0; i < ch.values.size(); ++i) {
          if (i > 0) init_vals += ", ";
          init_vals += FormatPtInput(ch.values[i]);
        }
      }
    }
  }

  auto title_val = UseState(TextEditingValue::FromText(init_title));
  auto kind_st = UseState<int>(static_cast<int>(init_kind));
  auto range_val = UseState(TextEditingValue::FromText(init_range));
  auto cats_val = UseState(TextEditingValue::FromText(init_cats));
  auto vals_val = UseState(TextEditingValue::FromText(init_vals));
  auto w_val = UseState(TextEditingValue::FromText(FormatPtInput(init_w)));
  auto h_val = UseState(TextEditingValue::FromText(FormatPtInput(init_h)));
  const ChartKind cur_kind = static_cast<ChartKind>(static_cast<int>(kind_st));
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  return Column {
    Text(Tr(strings::dlg_sheet_chart_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      MiniToggle(Tr(strings::btn_bar_chart), pal, cur_kind == ChartKind::Bar, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Bar); }, 88.0F),
      MiniToggle(Tr(strings::btn_line_chart), pal, cur_kind == ChartKind::Line, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Line); }, 88.0F),
      MiniToggle(Tr(strings::btn_pie_chart), pal, cur_kind == ChartKind::Pie, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Pie); }, 88.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_chart_name)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(title_val)
              .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_sheet_chart_range)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      Theme(input_theme,
            TextField(range_val)
                .OnChanged([range_val](const TextEditingValue& v) { range_val = v; })
                .With(Grow())),
      MiniToggle(Tr(strings::btn_load_range), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                 TextDecoration::None, [controller, chart_index, range_val, cats_val, vals_val] {
                   if (controller.Spreadsheet().RefreshSheetChartFromRange(chart_index, range_val->text)) {
                     if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
                       const std::size_t si = controller.Spreadsheet().ActiveSheetIndex();
                       if (si < d->AsWorkbook()->sheets.size() &&
                           chart_index < d->AsWorkbook()->sheets[si].charts.size()) {
                         const auto& ch = d->AsWorkbook()->sheets[si].charts[chart_index];
                         std::string c_s;
                         for (std::size_t i = 0; i < ch.categories.size(); ++i) {
                           if (i > 0) c_s += ", ";
                           c_s += ch.categories[i];
                         }
                         std::string v_s;
                         for (std::size_t i = 0; i < ch.values.size(); ++i) {
                           if (i > 0) v_s += ", ";
                           v_s += FormatPtInput(ch.values[i]);
                         }
                         cats_val = TextEditingValue::FromText(c_s);
                         vals_val = TextEditingValue::FromText(v_s);
                       }
                     }
                   }
                 }, 72.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(Tr(strings::dlg_chart_cats)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(cats_val)
              .OnChanged([cats_val](const TextEditingValue& v) { cats_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Text(Tr(strings::dlg_chart_vals)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(vals_val)
              .OnChanged([vals_val](const TextEditingValue& v) { vals_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      Text(Tr(strings::dlg_sheet_chart_size))
          .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
          .With(Grow()),
      Theme(input_theme,
            TextField(w_val)
                .OnChanged([w_val](const TextEditingValue& v) { w_val = v; })
                .With(Frame{.width = 62.0F})),
      Text("x").Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
      Theme(input_theme,
            TextField(h_val)
                .OnChanged([h_val](const TextEditingValue& v) { h_val = v; })
                .With(Frame{.width = 62.0F})),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, chart_index, title_val, kind_st, range_val, cats_val, vals_val, w_val, h_val, ctx] {
            std::vector<std::string> cats;
            {
              std::stringstream ss(cats_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                const std::size_t b = tok.find_last_not_of(" \t");
                if (a != std::string::npos) cats.push_back(tok.substr(a, b - a + 1));
              }
            }
            std::vector<double> vals;
            {
              std::stringstream ss(vals_val->text);
              std::string tok;
              while (std::getline(ss, tok, ',')) {
                const std::size_t a = tok.find_first_not_of(" \t");
                if (a != std::string::npos) vals.push_back(ParseDoubleSafe(tok.substr(a), 0.0));
              }
            }
            const ChartKind k = static_cast<ChartKind>(static_cast<int>(kind_st));
            controller.Spreadsheet().EditSheetChart(chart_index, title_val->text, k, range_val->text, std::move(cats), std::move(vals));
            controller.Spreadsheet().ResizeSheetChart(chart_index, ParseDoubleSafe(w_val->text, 340.0), ParseDoubleSafe(h_val->text, 210.0));
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View ImagePropsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                           std::size_t block_index) {
  std::string init_cap;
  double init_w = 80.0;
  ImageWrapMode init_wrap = ImageWrapMode::Inline;
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Image) {
    const auto& blk = d->AsWord()->blocks[block_index];
    init_cap = blk.image_caption;
    init_w = blk.image_width_percent;
    init_wrap = blk.image_wrap;
  }

  auto cap_val = UseState(TextEditingValue::FromText(init_cap));
  auto width_val = UseState(TextEditingValue::FromText(FormatPtInput(init_w)));
  auto wrap_st = UseState(init_wrap);
  const ImageWrapMode cur_wrap = wrap_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 26.0F);

  auto wrap_btn = [&](std::string label, ImageWrapMode mode) {
    return Row {
      Text(std::move(label))
          .Style(TextStyle{Font::System(11.5F).WithWeight(cur_wrap == mode ? FontWeight::SemiBold : FontWeight::Regular),
                           cur_wrap == mode ? pal.accent_ink : pal.ink})
          .With(Grow()),
      cur_wrap == mode ? OfficeIcon(IconKind::Check, pal.accent, 13.0F)
                       : View(Column {}.With(Frame{.width = 13.0F})),
    }.With(
        Padding(EdgeInsets::Symmetric(8.0F, 5.0F)),
        Background(cur_wrap == mode ? pal.accent_soft : Color::Transparent()),
        CornerRadius(4.0F),
        CrossAlign(CrossAxisAlignment::Center),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([wrap_st, mode] { wrap_st = mode; });
  };

  return Column {
    Text(Tr(strings::dlg_image_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Text(Tr(strings::dlg_image_caption)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(cap_val)
              .OnChanged([cap_val](const TextEditingValue& v) { cap_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      Text(Tr(strings::dlg_image_width))
          .Style(TextStyle{Font::System(11.5F), pal.ink_secondary})
          .With(Grow()),
      Theme(input_theme,
            TextField(width_val)
                .OnChanged([width_val](const TextEditingValue& v) { width_val = v; })
                .With(Frame{.width = 70.0F})),
    }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Spacer(),
      MiniToggle("40%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("40"); }, 40.0F),
      MiniToggle("65%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("65"); }, 40.0F),
      MiniToggle("85%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("85"); }, 40.0F),
      MiniToggle("100%", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [width_val] { width_val = TextEditingValue::FromText("100"); }, 44.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    wrap_btn(Tr(strings::ctx_wrap_inline), ImageWrapMode::Inline),
    wrap_btn(Tr(strings::ctx_wrap_left), ImageWrapMode::SquareLeft),
    wrap_btn(Tr(strings::ctx_wrap_right), ImageWrapMode::SquareRight),
    wrap_btn(Tr(strings::ctx_wrap_behind), ImageWrapMode::BehindText),
    wrap_btn(Tr(strings::ctx_wrap_front), ImageWrapMode::InFrontOfText),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, cap_val, width_val, wrap_st, ctx] {
            const ImageWrapMode m = wrap_st;
            controller.Word().SetImageBlockCaption(block_index, cap_val->text);
            controller.Word().ResizeImageBlock(block_index, ParseDoubleSafe(width_val->text, 80.0));
            controller.Word().SetImageBlockWrapMode(block_index, m);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CellFormatPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  NumberFormatPreset init_num = NumberFormatPreset::General;
  ParagraphAlign init_ha = ParagraphAlign::Left;
  TableVerticalAlign init_va = TableVerticalAlign::Center;
  bool init_wrap = false;
  CellBorderPreset init_border = CellBorderPreset::All;
  std::string init_fill;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook()) {
    const auto& sheets = d->AsWorkbook()->sheets;
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), sheets.empty() ? 0 : sheets.size() - 1);
    if (!sheets.empty()) {
      const auto sel = controller.Spreadsheet().ActiveCellSelection();
      if (const OfficeCell* c = sheets[si].CellAt(sel.anchor_row, sel.anchor_col)) {
        if (c->number_format.find('%') != std::string::npos) init_num = NumberFormatPreset::Percent;
        else if (c->number_format.find('$') != std::string::npos) init_num = NumberFormatPreset::Currency;
        else if (c->number_format.find("\xC2\xA5") != std::string::npos) init_num = NumberFormatPreset::Cny;
        else if (c->number_format.find("#,##0") != std::string::npos) init_num = NumberFormatPreset::Comma;
        else if (c->number_format == "0.00") init_num = NumberFormatPreset::Fixed2;
        init_ha = (c->align == ParagraphAlign::Default) ? ParagraphAlign::Left : c->align;
        init_va = c->vertical_align;
        init_wrap = c->wrap_text;
        init_fill = c->fill_rgb;
      }
    }
  }

  auto num_st = UseState(init_num);
  auto ha_st = UseState(init_ha);
  auto va_st = UseState(init_va);
  auto wrap_st = UseState(init_wrap);
  auto border_st = UseState(init_border);
  auto fill_st = UseState(init_fill);

  const NumberFormatPreset cur_num = num_st;
  const ParagraphAlign cur_ha = ha_st;
  const TableVerticalAlign cur_va = va_st;
  const bool cur_wrap = wrap_st;
  const CellBorderPreset cur_border = border_st;
  const std::string cur_fill = fill_st;

  Views fill_dots;
  for (const char* hex : {"", "E8F0FE", "E6F4EA", "FEF7E0", "FCE8E6", "F3E8FD", "F1F5F9"}) {
    const bool clear = (hex[0] == '\0');
    const bool active = (cur_fill == hex);
    fill_dots.Add(Column {}.With(
                      Frame{.width = 20.0F, .height = 20.0F},
                      Background(clear ? Color::White() : ParseHexColor(hex, pal.accent_soft)),
                      Border(active ? pal.accent : (clear ? pal.danger : pal.border_strong), active ? 2.0F : 1.0F),
                      CornerRadius(4.0F),
                      PointerCursor(PointerCursorKind::Hand))
                      .OnClick([fill_st, h = std::string(hex)] { fill_st = h; }));
  }

  return Column {
    Text(Tr(strings::dlg_cell_fmt_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Text(Tr(strings::dlg_cell_num_fmt)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::menu_num_general), pal, cur_num == NumberFormatPreset::General, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::General; }, 82.0F),
      MiniToggle(Tr(strings::menu_num_usd), pal, cur_num == NumberFormatPreset::Currency, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Currency; }, 86.0F),
      MiniToggle(Tr(strings::menu_num_cny), pal, cur_num == NumberFormatPreset::Cny, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Cny; }, 86.0F),
    }.With(Spacing(4.0F)),
    Row {
      MiniToggle(Tr(strings::menu_num_percent), pal, cur_num == NumberFormatPreset::Percent, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Percent; }, 82.0F),
      MiniToggle(Tr(strings::menu_num_comma), pal, cur_num == NumberFormatPreset::Comma, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Comma; }, 86.0F),
      MiniToggle(Tr(strings::menu_num_fixed2), pal, cur_num == NumberFormatPreset::Fixed2, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [num_st] { num_st = NumberFormatPreset::Fixed2; }, 86.0F),
    }.With(Spacing(4.0F)),
    Row {
      Text(Tr(strings::dlg_cell_halign)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniIconToggle(IconKind::AlignLeft, pal, cur_ha == ParagraphAlign::Left, true,
                     [ha_st] { ha_st = ParagraphAlign::Left; }, 28.0F),
      MiniIconToggle(IconKind::AlignCenter, pal, cur_ha == ParagraphAlign::Center, true,
                     [ha_st] { ha_st = ParagraphAlign::Center; }, 28.0F),
      MiniIconToggle(IconKind::AlignRight, pal, cur_ha == ParagraphAlign::Right, true,
                     [ha_st] { ha_st = ParagraphAlign::Right; }, 28.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_valign)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle(Tr(strings::tbl_valign_top), pal, cur_va == TableVerticalAlign::Top, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [va_st] { va_st = TableVerticalAlign::Top; }, 54.0F),
      MiniToggle(Tr(strings::tbl_valign_mid), pal, cur_va == TableVerticalAlign::Center, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [va_st] { va_st = TableVerticalAlign::Center; }, 54.0F),
      MiniToggle(Tr(strings::tbl_valign_bot), pal, cur_va == TableVerticalAlign::Bottom, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [va_st] { va_st = TableVerticalAlign::Bottom; }, 54.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_borders)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle(Tr(strings::tbl_border_all), pal, cur_border == CellBorderPreset::All, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [border_st] { border_st = CellBorderPreset::All; }, 54.0F),
      MiniToggle(Tr(strings::tbl_border_outer), pal, cur_border == CellBorderPreset::Outer, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [border_st] { border_st = CellBorderPreset::Outer; }, 54.0F),
      MiniToggle(Tr(strings::tbl_border_none), pal, cur_border == CellBorderPreset::None, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [border_st] { border_st = CellBorderPreset::None; }, 54.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_fill)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Row { std::move(fill_dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Row {
        cur_wrap ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
                 : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
      }.With(
          Frame{.width = 16.0F, .height = 16.0F},
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(cur_wrap ? pal.accent : pal.surface),
          Border(cur_wrap ? pal.accent : pal.border_strong, 1.0F),
          CornerRadius(3.0F)),
      Text(Tr(strings::dlg_cell_wrap)).Style(TextStyle{Font::System(11.5F), pal.ink}),
    }.With(Spacing(7.0F), Padding(EdgeInsets::Symmetric(2.0F, 2.0F)),
           CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
        .OnClick([wrap_st, cur_wrap] { wrap_st = !cur_wrap; }),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, num_st, ha_st, va_st, wrap_st, border_st, fill_st, init_wrap, ctx] {
            const NumberFormatPreset n = num_st;
            const ParagraphAlign ha = ha_st;
            const TableVerticalAlign va = va_st;
            const bool wr = wrap_st;
            const CellBorderPreset bd = border_st;
            const std::string fl = fill_st;
            controller.Spreadsheet().FormatNumber(n);
            controller.Spreadsheet().SetActiveCellAlign(ha);
            controller.Spreadsheet().SetActiveCellVerticalAlign(va);
            controller.Spreadsheet().SetBorders(bd);
            controller.Spreadsheet().SetActiveCellFillColor(fl);
            if (wr != init_wrap) controller.Spreadsheet().ToggleActiveCellWrapText();
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View MultiSortPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  std::uint32_t max_col = 4;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook() && !d->AsWorkbook()->sheets.empty()) {
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), d->AsWorkbook()->sheets.size() - 1);
    max_col = std::clamp<std::uint32_t>(d->AsWorkbook()->sheets[si].max_col, 2, 16);
  }
  const std::uint32_t init_c1 = std::clamp<std::uint32_t>(controller.Spreadsheet().ActiveCellSelection().anchor_col, 1, max_col);
  const std::uint32_t init_c2 = (init_c1 < max_col) ? (init_c1 + 1) : 1;

  auto c1_st = UseState(init_c1);
  auto a1_st = UseState(true);
  auto c2_st = UseState(init_c2);
  auto a2_st = UseState(true);
  const std::uint32_t c1 = c1_st;
  const bool a1 = a1_st;
  const std::uint32_t c2 = c2_st;
  const bool a2 = a2_st;

  auto col_picker = [&](std::string label, State<std::uint32_t> col_state, std::uint32_t cur_c,
                        State<bool> asc_state, bool cur_asc) {
    return Row {
      Text(std::move(label)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle("-", pal, false, cur_c > 1, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [col_state, cur_c] { if (cur_c > 1) col_state = cur_c - 1; }, 22.0F),
      Text(CellAddress::ColumnToLetters(cur_c))
          .Align(TextAlign::Center)
          .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Frame{.width = 28.0F}),
      MiniToggle("+", pal, false, cur_c < max_col, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [col_state, cur_c, max_col] { if (cur_c < max_col) col_state = cur_c + 1; }, 22.0F),
      MiniToggle(cur_asc ? Tr(strings::dlg_sort_asc) : Tr(strings::dlg_sort_desc), pal, true, true,
                 FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [asc_state, cur_asc] { asc_state = !cur_asc; }, 74.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_sort_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    col_picker(Tr(strings::dlg_sort_primary), c1_st, c1, a1_st, a1),
    col_picker(Tr(strings::dlg_sort_secondary), c2_st, c2, a2_st, a2),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, c1, a1, c2, a2, ctx] {
            controller.Spreadsheet().SortActiveSheetMultiColumn(c1, a1, c2, a2);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View RowColSizePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                           bool is_row, std::uint32_t index) {
  double init_sz = is_row ? 26.0 : 112.0;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook() && !d->AsWorkbook()->sheets.empty()) {
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), d->AsWorkbook()->sheets.size() - 1);
    const auto& ws = d->AsWorkbook()->sheets[si];
    if (is_row) {
      for (const auto& sr : ws.rows) {
        if (sr.row_index == index && sr.height_pt.has_value()) {
          init_sz = *sr.height_pt;
          break;
        }
      }
    } else {
      if (auto it = ws.col_widths_pt.find(index); it != ws.col_widths_pt.end()) init_sz = it->second;
    }
  }
  auto val = UseState(TextEditingValue::FromText(FormatPtInput(init_sz)));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 26.0F);
  return Column {
    Text(is_row ? Tr(strings::dlg_row_height_title) : Tr(strings::dlg_col_width_title))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted([controller, is_row, index, val, ctx] {
                const double px = ParseDoubleSafe(val->text, is_row ? 26.0 : 112.0);
                if (is_row) controller.Spreadsheet().ResizeSheetRow(index, px);
                else controller.Spreadsheet().ResizeSheetColumn(index, px);
                ctx.Dismiss();
              })),
    Row {
      !is_row ? MiniToggle(Tr(strings::ctx_autofit_col), pal, false, true, FontWeight::Regular,
                           FontSlant::Normal, TextDecoration::None,
                           [controller, index, ctx] {
                             controller.Spreadsheet().AutoFitSheetColumn(index);
                             ctx.Dismiss();
                           }, 106.0F)
              : View(Column {}.With(Frame{.width = 1.0F})),
      Spacer(),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, is_row, index, val, ctx] {
            const double px = ParseDoubleSafe(val->text, is_row ? 26.0 : 112.0);
            if (is_row) controller.Spreadsheet().ResizeSheetRow(index, px);
            else controller.Spreadsheet().ResizeSheetColumn(index, px);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CellCommentPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  std::string init_cmt;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook() && !d->AsWorkbook()->sheets.empty()) {
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), d->AsWorkbook()->sheets.size() - 1);
    const auto sel = controller.Spreadsheet().ActiveCellSelection();
    if (const OfficeCell* c = d->AsWorkbook()->sheets[si].CellAt(sel.anchor_row, sel.anchor_col); c && !c->comment.empty()) {
      init_cmt = c->comment;
    }
  }
  auto val = UseState(TextEditingValue::FromText(init_cmt));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(strings::dlg_cell_comment_title))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_cell_comment_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted([controller, val, ctx] {
                controller.Spreadsheet().SetActiveCellComment("You", val->text);
                ctx.Dismiss();
              })),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, val, ctx] {
            controller.Spreadsheet().SetActiveCellComment("You", val->text);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View TocSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                            std::size_t block_index) {
  std::string init_title = "Table of Contents";
  std::uint32_t init_lvl = 3;
  bool init_pn = true;
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Toc) {
    const auto& toc = d->AsWord()->blocks[block_index].toc;
    init_title = toc.title;
    init_lvl = toc.max_level;
    init_pn = toc.show_page_numbers;
  }
  auto title_val = UseState(TextEditingValue::FromText(init_title));
  auto lvl_st = UseState(init_lvl);
  auto pn_st = UseState(init_pn);
  const std::uint32_t cur_lvl = lvl_st;
  const bool cur_pn = pn_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 26.0F);

  return Column {
    Text(Tr(strings::dlg_toc_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Text(Tr(strings::dlg_toc_heading)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Theme(input_theme,
          TextField(title_val)
              .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
              .With(CrossAlign(CrossAxisAlignment::Stretch))),
    Row {
      Text(Tr(strings::dlg_toc_levels)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle("H1", pal, cur_lvl == 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 1U; }, 32.0F),
      MiniToggle("H1-2", pal, cur_lvl == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 2U; }, 40.0F),
      MiniToggle("H1-3", pal, cur_lvl == 3, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 3U; }, 40.0F),
      MiniToggle("H1-4", pal, cur_lvl >= 4, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [lvl_st] { lvl_st = 4U; }, 40.0F),
    }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Row {
        cur_pn ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
               : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
      }.With(
          Frame{.width = 16.0F, .height = 16.0F},
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(cur_pn ? pal.accent : pal.surface),
          Border(cur_pn ? pal.accent : pal.border_strong, 1.0F),
          CornerRadius(3.0F)),
      Text(Tr(strings::dlg_toc_pagenum)).Style(TextStyle{Font::System(11.5F), pal.ink}),
    }.With(Spacing(7.0F), Padding(EdgeInsets::Symmetric(2.0F, 3.0F)),
           CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
        .OnClick([pn_st, cur_pn] { pn_st = !cur_pn; }),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, title_val, lvl_st, pn_st, ctx] {
            const std::uint32_t lv = lvl_st;
            const bool pn = pn_st;
            controller.Word().ConfigureTableOfContents(block_index, title_val->text, lv, pn);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View FootnotePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  auto val = UseState(TextEditingValue::FromText(""));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(strings::dlg_fn_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_fn_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted([controller, val, ctx] {
                if (!val->text.empty()) controller.Word().InsertFootnote(val->text);
                ctx.Dismiss();
              })),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, val, ctx] {
            if (!val->text.empty()) controller.Word().InsertFootnote(val->text);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CustomMarginsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  double init_t = 72.0, init_b = 72.0, init_l = 90.0, init_r = 90.0;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWord() && !d->AsWord()->sections.empty()) {
    const auto& s = d->AsWord()->sections.front();
    init_t = s.margin_top_pt;
    init_b = s.margin_bottom_pt;
    init_l = s.margin_left_pt;
    init_r = s.margin_right_pt;
  }
  auto top_v = UseState(TextEditingValue::FromText(FormatPtInput(init_t)));
  auto bot_v = UseState(TextEditingValue::FromText(FormatPtInput(init_b)));
  auto left_v = UseState(TextEditingValue::FromText(FormatPtInput(init_l)));
  auto right_v = UseState(TextEditingValue::FromText(FormatPtInput(init_r)));
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  auto row_in = [&](std::string lbl, State<TextEditingValue> st) {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Theme(input_theme,
            TextField(st)
                .OnChanged([st](const TextEditingValue& v) { st = v; })
                .With(Frame{.width = 76.0F})),
    }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_margins_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    row_in(Tr(strings::dlg_margin_top), top_v),
    row_in(Tr(strings::dlg_margin_bottom), bot_v),
    row_in(Tr(strings::dlg_margin_left), left_v),
    row_in(Tr(strings::dlg_margin_right), right_v),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, top_v, bot_v, left_v, right_v, ctx] {
            const double t = ParseDoubleSafe(top_v->text, 72.0);
            const double b = ParseDoubleSafe(bot_v->text, 72.0);
            const double l = ParseDoubleSafe(left_v->text, 90.0);
            const double r = ParseDoubleSafe(right_v->text, 90.0);
            controller.Word().SetPageMargins(l, 0.5 * (t + b));
            controller.Word().SetHorizontalMargins(l, r);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CustomWatermarkPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  std::string init_wm;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWord()) {
    init_wm = d->AsWord()->watermark_text;
  }
  auto wm_v = UseState(TextEditingValue::FromText(init_wm));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(strings::dlg_watermark_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(wm_v)
              .Placeholder(Tr(strings::dlg_watermark_placeholder))
              .OnChanged([wm_v](const TextEditingValue& v) { wm_v = v; })
              .OnSubmitted([controller, wm_v, ctx] {
                controller.Word().SetWatermark(wm_v->text);
                ctx.Dismiss();
              })),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, wm_v, ctx] {
            controller.Word().SetWatermark(wm_v->text);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View WordVerticalRuler(OfficeController controller, float margin_top_pt, float zoom,
                       const OfficePalette& pal, bool editable) {
  const float mt = (22.0F + margin_top_pt * zoom);
  auto dragging = UseState(false);
  return Canvas([mt, zoom, pal](PaintContext& p, Size s) {
    p.DrawRect({0.0F, 0.0F, s.width, s.height}, pal.surface);
    p.DrawRect({0.0F, 0.0F, s.width, std::min(s.height, mt)}, Color::Rgb(228, 233, 240));
    const float step = std::max(18.0F, 36.0F * zoom);
    const StrokeStyle tick{.width = 1.0F};
    for (int i = 0; i < 40; ++i) {
      const float y = mt + static_cast<float>(i) * step;
      if (y > s.height) break;
      p.DrawLine({s.width - 6.0F, y}, {s.width, y}, pal.ink_muted, tick);
      if (i > 0) {
        p.DrawText({1.0F, y - 6.0F, s.width - 6.0F, 12.0F}, std::to_string(i),
                   TextStyle{Font::System(8.5F), pal.ink_muted},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
    }
    p.DrawLine({0.0F, mt}, {s.width, mt}, pal.accent, StrokeStyle{.width = 1.2F});
    p.DrawLine({s.width - 0.5F, 0.0F}, {s.width - 0.5F, s.height}, pal.hairline, tick);
  })
      .With(Frame{.width = 22.0F},
            CrossAlign(CrossAxisAlignment::Stretch),
            PointerCursor(editable ? PointerCursorKind::ResizeVertical : PointerCursorKind::Default))
      .On<ViewEvents::Pointer>([editable, controller, zoom, dragging](const PointerEvent& ev) {
        if (!editable) return;
        if (ev.type == PointerEventType::Up || ev.type == PointerEventType::Cancel) {
          dragging = false;
          return;
        }
        if (ev.type == PointerEventType::Move && !ev.IsButtonPressed(PointerButton::Primary)) {
          dragging = false;
          return;
        }
        if (ev.type == PointerEventType::Down &&
            (ev.changed_button == PointerButton::Primary || ev.changed_button == PointerButton::None)) {
          dragging = true;
        }
        if (!dragging) return;
        const double inv_z = 1.0 / std::max(0.25, static_cast<double>(zoom));
        const double next_tb = std::round(std::clamp((static_cast<double>(ev.position.y) - 22.0) * inv_z, 24.0, 144.0) / 4.0) * 4.0;
        double cur_ml = 90.0;
        if (const OfficeDocument* d = controller.Document(); d && d->AsWord() && !d->AsWord()->sections.empty()) {
          cur_ml = d->AsWord()->sections.front().margin_left_pt;
        }
        controller.Word().SetPageMargins(cur_ml, next_tb);
      });
}

[[huxerui::composable]]
View TablePropertiesPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                std::size_t block_index) {
  TableProperties init;
  if (const OfficeDocument* d = controller.Document();
      d && d->AsWord() && block_index < d->AsWord()->blocks.size() &&
      d->AsWord()->blocks[block_index].kind == BlockKind::Table) {
    const auto& t = d->AsWord()->blocks[block_index].table;
    init.align = (t.table_align == ParagraphAlign::Default) ? ParagraphAlign::Left : t.table_align;
    init.width_percent = t.width_percent;
    init.cell_padding_pt = t.cell_padding_pt;
    init.border_preset = t.border_preset;
    init.custom_borders = t.EffectiveBorders();
    init.border_width_pt = t.border_width_pt;
    init.border_color_rgb = t.border_color_rgb;
    init.banded_rows = t.banded_rows;
    init.header_row = !t.rows.empty() && t.rows.front().is_header_row;
    init.rows_cant_split = !t.rows.empty() && t.rows.front().cant_split;
  }

  auto align_st = UseState<int>(static_cast<int>(init.align));
  auto width_val = UseState(TextEditingValue::FromText(FormatPtInput(init.width_percent)));
  auto pad_val = UseState(TextEditingValue::FromText(FormatPtInput(init.cell_padding_pt)));
  auto bw_val = UseState(TextEditingValue::FromText(FormatPtInput(init.border_width_pt)));
  auto e_top = UseState<bool>(bool{init.custom_borders.top});
  auto e_bot = UseState<bool>(bool{init.custom_borders.bottom});
  auto e_left = UseState<bool>(bool{init.custom_borders.left});
  auto e_right = UseState<bool>(bool{init.custom_borders.right});
  auto e_ih = UseState<bool>(bool{init.custom_borders.inside_h});
  auto e_iv = UseState<bool>(bool{init.custom_borders.inside_v});
  auto hdr_st = UseState<bool>(bool{init.header_row});
  auto band_st = UseState<bool>(bool{init.banded_rows});
  auto split_st = UseState<bool>(bool{init.rows_cant_split});
  auto col_st = UseState(std::string{init.border_color_rgb});

  const ParagraphAlign cur_align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
  const bool ct = e_top, cb = e_bot, cl = e_left, cr = e_right, cih = e_ih, civ = e_iv;
  const bool chdr = hdr_st, cband = band_st, csplit = split_st;
  const std::string ccol = col_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);

  auto num_row = [&](std::string lbl, State<TextEditingValue> st) {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Theme(input_theme, TextField(st).OnChanged([st](const TextEditingValue& v) { st = v; }).With(Frame{.width = 76.0F})),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center));
  };
  auto toggle_chip = [&](std::string lbl, bool on, State<bool> st, float w) {
    return MiniToggle(std::move(lbl), pal, on, true, FontWeight::Regular, FontSlant::Normal,
                      TextDecoration::None, [st, on] { st = !on; }, w);
  };

  Views swatches;
  for (const char* hex : {"CBD5E1", "2B579A", "217346", "374151", "D97706", "DC2626"}) {
    const bool sel = (ccol == hex);
    swatches.Add(Column {}.With(
                     Frame{.width = 16.0F, .height = 16.0F},
                     Background(ParseHexColor(hex, pal.border_strong)),
                     Border(sel ? pal.accent : pal.border_strong, sel ? 2.0F : 1.0F),
                     CornerRadius(3.0F),
                     PointerCursor(PointerCursorKind::Hand))
                     .OnClick([col_st, h = std::string(hex)] { col_st = h; }));
  }

  return Column {
    Text(Tr(strings::dlg_tbl_title)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      Text(Tr(strings::dlg_tbl_align)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniIconToggle(IconKind::AlignLeft, pal, cur_align == ParagraphAlign::Left, true,
                     [align_st] { align_st = static_cast<int>(ParagraphAlign::Left); }, 28.0F),
      MiniIconToggle(IconKind::AlignCenter, pal, cur_align == ParagraphAlign::Center, true,
                     [align_st] { align_st = static_cast<int>(ParagraphAlign::Center); }, 28.0F),
      MiniIconToggle(IconKind::AlignRight, pal, cur_align == ParagraphAlign::Right, true,
                     [align_st] { align_st = static_cast<int>(ParagraphAlign::Right); }, 28.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    num_row(Tr(strings::dlg_tbl_width), width_val),
    num_row(Tr(strings::dlg_tbl_padding), pad_val),
    num_row(Tr(strings::dlg_tbl_border_w), bw_val),
    Text(Tr(strings::dlg_tbl_borders)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Row {
      toggle_chip(Tr(strings::dlg_tbl_edge_top), ct, e_top, 64.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_bot), cb, e_bot, 64.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_left), cl, e_left, 64.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_right), cr, e_right, 64.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      toggle_chip(Tr(strings::dlg_tbl_edge_ih), cih, e_ih, 84.0F),
      toggle_chip(Tr(strings::dlg_tbl_edge_iv), civ, e_iv, 84.0F),
      Spacer(),
      Row { std::move(swatches) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      toggle_chip(Tr(strings::ctx_tbl_header_row), chdr, hdr_st, 92.0F),
      toggle_chip(Tr(strings::ctx_tbl_banded_rows), cband, band_st, 108.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    toggle_chip(Tr(strings::dlg_tbl_cant_split), csplit, split_st, 204.0F),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, block_index, align_st, width_val, pad_val, bw_val,
                    e_top, e_bot, e_left, e_right, e_ih, e_iv, hdr_st, band_st, split_st, col_st, ctx] {
            TableProperties p;
            p.align = static_cast<ParagraphAlign>(static_cast<int>(align_st));
            p.width_percent = ParseDoubleSafe(width_val->text, 100.0);
            p.cell_padding_pt = ParseDoubleSafe(pad_val->text, 5.4);
            p.border_width_pt = ParseDoubleSafe(bw_val->text, 0.5);
            p.border_preset = TableBorderPreset::Custom;
            p.custom_borders = {e_top, e_bot, e_left, e_right, e_ih, e_iv};
            p.border_color_rgb = static_cast<std::string>(col_st);
            p.header_row = static_cast<bool>(hdr_st);
            p.banded_rows = static_cast<bool>(band_st);
            p.rows_cant_split = static_cast<bool>(split_st);
            controller.Word().ApplyTableProperties(block_index, p);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View FontSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  const OfficeRun r = controller.Word().ActiveRunStyle();
  auto fam_val = UseState(TextEditingValue::FromText(r.font_family));
  auto sz_val = UseState(TextEditingValue::FromText(FormatPtInput(r.font_size_pt.value_or(11.0))));
  auto sp_val = UseState(TextEditingValue::FromText(FormatPtInput(r.char_spacing_pt)));
  auto sc_val = UseState(TextEditingValue::FromText(std::to_string(r.char_scale_percent)));
  auto b_st = UseState<bool>(bool{r.bold});
  auto i_st = UseState<bool>(bool{r.italic});
  auto u_st = UseState<bool>(bool{r.underline});
  auto s_st = UseState<bool>(bool{r.strikethrough});
  auto sup_st = UseState<bool>(bool{r.superscript});
  auto sub_st = UseState<bool>(bool{r.subscript});
  auto col_st = UseState(std::string{r.color_rgb});
  auto hl_st = UseState(std::string{r.highlight});

  const bool cb = b_st, ci = i_st, cu = u_st, cs = s_st, csup = sup_st, csub = sub_st;
  const std::string ccol = col_st, chl = hl_st;
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);
  auto num_row = [&](std::string lbl, State<TextEditingValue> st, float w) {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Theme(input_theme, TextField(st).OnChanged([st](const TextEditingValue& v) { st = v; }).With(Frame{.width = w})),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center));
  };
  auto swatches = [&](State<std::string> st, const std::string& cur, const std::array<const char*, 6>& cols) {
    Views sw;
    for (const char* hex : cols) {
      const bool clr = (hex[0] == '\0');
      const bool sel = (cur == hex);
      sw.Add(Column {}.With(
                 Frame{.width = 16.0F, .height = 16.0F},
                 Background(clr ? Color::White() : ParseHexColor(hex, pal.accent)),
                 Border(sel ? pal.accent : (clr ? pal.danger : pal.border_strong), sel ? 2.0F : 1.0F),
                 CornerRadius(3.0F),
                 PointerCursor(PointerCursorKind::Hand))
                 .OnClick([st, h = std::string(hex)] { st = h; }));
    }
    return Row { std::move(sw) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_font_title)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    num_row(Tr(strings::dlg_font_family), fam_val, 152.0F),
    num_row(Tr(strings::dlg_font_size), sz_val, 80.0F),
    Row {
      Text(Tr(strings::dlg_font_effects)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      MiniToggle("B", pal, cb, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None, [b_st, cb] { b_st = !cb; }, 26.0F),
      MiniToggle("I", pal, ci, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None, [i_st, ci] { i_st = !ci; }, 26.0F),
      MiniToggle("U", pal, cu, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline, [u_st, cu] { u_st = !cu; }, 26.0F),
      MiniToggle("S", pal, cs, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough, [s_st, cs] { s_st = !cs; }, 26.0F),
      MiniToggle("x\xC2\xB2", pal, csup, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [sup_st, sub_st, csup] { sup_st = !csup; if (!csup) sub_st = false; }, 28.0F),
      MiniToggle("x\xE2\x82\x82", pal, csub, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [sub_st, sup_st, csub] { sub_st = !csub; if (!csub) sup_st = false; }, 28.0F),
    }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
    num_row(Tr(strings::dlg_font_spacing), sp_val, 80.0F),
    num_row(Tr(strings::dlg_font_scale), sc_val, 80.0F),
    Row {
      Text(Tr(strings::dlg_font_color)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      swatches(col_st, ccol, {"", "1F2328", "2B579A", "C42B1C", "217346", "7C3AED"}),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_font_highlight)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      swatches(hl_st, chl, {"", "FFF59D", "C8E6C9", "BBDEFB", "FFCDD2", "E1BEE7"}),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(
          Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
          Background(pal.accent),
          CornerRadius(4.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, fam_val, sz_val, sp_val, sc_val, b_st, i_st, u_st, s_st, sup_st, sub_st, col_st, hl_st, ctx] {
            FontSettings fs;
            fs.font_family = fam_val->text;
            fs.font_size_pt = ParseDoubleSafe(sz_val->text, 11.0);
            fs.char_spacing_pt = ParseDoubleSafe(sp_val->text, 0.0);
            fs.char_scale_percent = static_cast<int>(std::llround(ParseDoubleSafe(sc_val->text, 100.0)));
            fs.bold = static_cast<bool>(b_st);
            fs.italic = static_cast<bool>(i_st);
            fs.underline = static_cast<bool>(u_st);
            fs.strikethrough = static_cast<bool>(s_st);
            fs.superscript = static_cast<bool>(sup_st);
            fs.subscript = static_cast<bool>(sub_st);
            fs.color_rgb = static_cast<std::string>(col_st);
            fs.highlight = static_cast<std::string>(hl_st);
            controller.Word().ApplyFontSettings(fs);
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View SlideMasterPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx) {
  auto doc = ControllerAccess::SharedDoc(controller);
  SlideMaster cur;
  if (doc && doc->AsPresentation()) cur = doc->AsPresentation()->master;

  auto logo_val = UseState(TextEditingValue::FromText(cur.logo_text));
  auto hdr_val = UseState(TextEditingValue::FromText(cur.header_text));
  auto ftr_val = UseState(TextEditingValue::FromText(cur.footer_text));
  auto acc_val = UseState(TextEditingValue::FromText(cur.accent_rgb));
  auto bg_val = UseState(TextEditingValue::FromText(cur.background_rgb));
  auto num_st = UseState(bool{cur.show_slide_number});
  const bool show_num = num_st;

  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F);
  auto field_row = [&](std::string lbl, State<TextEditingValue> val) -> View {
    return Row {
      Text(std::move(lbl)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Frame{.width = 96.0F}),
      Theme(input_theme, TextField(val).OnChanged([val](const TextEditingValue& v) { val = v; }).With(Grow())),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  return Column {
    Text(Tr(strings::dlg_master_title))
        .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    field_row(Tr(strings::dlg_master_logo), logo_val),
    field_row(Tr(strings::dlg_master_header), hdr_val),
    field_row(Tr(strings::dlg_master_footer), ftr_val),
    field_row(Tr(strings::dlg_master_accent), acc_val),
    field_row(Tr(strings::dlg_master_bg), bg_val),
    Row {
      MiniToggle(Tr(strings::dlg_master_slide_num), pal, show_num, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [num_st, show_num] { num_st = !show_num; }, 148.0F),
    }.With(Spacing(6.0F)),
    Row {
      Spacer(),
      MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                 TextDecoration::None, [ctx] { ctx.Dismiss(); }, 58.0F),
      Row {
        Text(Tr(strings::link_apply))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.With(Padding(EdgeInsets::Symmetric(14.0F, 5.0F)), Background(pal.accent), CornerRadius(4.0F),
             PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, logo_val, hdr_val, ftr_val, acc_val, bg_val, num_st, ctx] {
            SlideMaster m;
            m.logo_text = logo_val->text;
            m.header_text = hdr_val->text;
            m.footer_text = ftr_val->text;
            m.accent_rgb = acc_val->text;
            m.background_rgb = bg_val->text;
            m.show_slide_number = static_cast<bool>(num_st);
            controller.Presentation().UpdateSlideMaster(std::move(m));
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), Padding(EdgeInsets{.top = 4.0F}), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(6.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View OfficeBackstageView(OfficeController controller, OfficePalette pal) {
  auto nav_tab = UseState<int>(0);
  const int cur_nav = nav_tab;
  const OfficeThemeMode cur_theme = controller.ThemeMode();
  const DocumentStats st = controller.Stats();
  const OfficeDocument* doc = controller.Document();
  const auto recents = controller.RecentDocuments();

  auto nav_item = [&](int idx, std::string lbl) -> View {
    const bool active = (cur_nav == idx);
    return Row {
      Text(std::move(lbl)).Style(TextStyle{
          Font::System(12.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
          Color::White()}),
    }.With(
        Padding(EdgeInsets::Symmetric(14.0F, 9.0F)),
        Background(active ? Color::Rgb(255, 255, 255, 0.22F) : Color::Transparent()),
        CornerRadius(6.0F),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([nav_tab, idx] { nav_tab = idx; });
  };

  View sidebar = Column {
    Row {
      OfficeIcon(IconKind::ChevronLeft, Color::White(), 14.0F),
      Text(Tr(strings::bs_close)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
    }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(12.0F, 9.0F)),
           Background(Color::Rgb(255, 255, 255, 0.14F)), CornerRadius(6.0F),
           CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller] { controller.SetBackstageOpen(false); }),
    Column {}.With(Frame{.height = 10.0F}),
    nav_item(0, Tr(strings::bs_new)),
    nav_item(1, Tr(strings::bs_recent)),
    nav_item(2, Tr(strings::bs_info)),
    Spacer(),
    Text(Tr(strings::bs_theme)).Style(TextStyle{Font::System(10.5F), Color::Rgb(255, 255, 255, 0.72F)}),
    Row {
      MiniToggle(Tr(strings::theme_light), pal, cur_theme == OfficeThemeMode::Light, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [controller] { controller.SetThemeMode(OfficeThemeMode::Light); }, 52.0F),
      MiniToggle(Tr(strings::theme_dark), pal, cur_theme == OfficeThemeMode::Dark, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [controller] { controller.SetThemeMode(OfficeThemeMode::Dark); }, 52.0F),
      MiniToggle(Tr(strings::theme_eyecare), pal, cur_theme == OfficeThemeMode::EyeCare, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [controller] { controller.SetThemeMode(OfficeThemeMode::EyeCare); }, 64.0F),
    }.With(Spacing(4.0F)),
  }.With(Frame{.width = 210.0F}, Spacing(6.0F), Padding(16.0F), Background(pal.accent),
         CrossAlign(CrossAxisAlignment::Stretch));

  Views content;
  if (cur_nav == 0) {
    content.Add(Text(Tr(strings::bs_new))
                    .Style(TextStyle{Font::System(18.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
    auto tpl_card = [&](DocumentTemplate tid, std::string key, std::string title, std::string sub, Color badge_col, std::string glyph) -> View {
      return Column {
        Row {
          Text(std::move(glyph)).Style(TextStyle{Font::System(14.0F).WithWeight(FontWeight::Bold), Color::White()}),
        }.With(Frame{.width = 36.0F, .height = 36.0F}, MainAlign(MainAxisAlignment::Center),
               CrossAlign(CrossAxisAlignment::Center), Background(badge_col), CornerRadius(8.0F)),
        Text(std::move(title)).Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
        Text(std::move(sub)).Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
      }.With(Frame{.width = 178.0F, .height = 112.0F}, Spacing(6.0F), Padding(14.0F),
             Background(pal.surface), Border(pal.border_strong, 1.0F), CornerRadius(8.0F),
             PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, tid, key = std::move(key)] {
            OfficeDocument next = OfficeController::CreateDocumentFromTemplate(tid);
            const std::string title = next.Metadata().title;
            const DocumentFormat f = next.Format();
            controller.Load(std::move(next), title);
            controller.RecordRecentDocument(title, "template:" + key, f);
            controller.SetBackstageOpen(false);
          });
    };
    content.Add(Row {
      tpl_card(DocumentTemplate::BlankWord, "blank_word", Tr(strings::tpl_blank_word), ".docx", Color::Rgb(43, 87, 154), "W"),
      tpl_card(DocumentTemplate::BusinessReport, "business_report", Tr(strings::tpl_report), ".docx", Color::Rgb(37, 99, 235), "W"),
      tpl_card(DocumentTemplate::BudgetSheet, "budget_sheet", Tr(strings::tpl_budget), ".xlsx", Color::Rgb(33, 115, 70), "X"),
      tpl_card(DocumentTemplate::PitchDeck, "pitch_deck", Tr(strings::tpl_pitch), ".pptx", Color::Rgb(210, 71, 38), "P"),
    }.With(Spacing(12.0F)));
  } else if (cur_nav == 1) {
    content.Add(Row {
      Text(Tr(strings::bs_recent))
          .Style(TextStyle{Font::System(18.0F).WithWeight(FontWeight::SemiBold), pal.ink}).With(Grow()),
      MiniToggle(Tr(strings::bs_clear_recent), pal, false, !recents.empty(), FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [controller] { controller.ClearRecentDocuments(); }, 82.0F),
    }.With(CrossAlign(CrossAxisAlignment::Center)));
    if (recents.empty()) {
      content.Add(Text(Tr(strings::bs_no_recent)).Style(TextStyle{Font::System(12.5F), pal.ink_muted}));
    } else {
      for (const auto& entry : recents) {
        const Color bc = (entry.format == DocumentFormat::Xlsx)
                             ? Color::Rgb(33, 115, 70)
                             : (entry.format == DocumentFormat::Pptx ? Color::Rgb(210, 71, 38) : Color::Rgb(43, 87, 154));
        const char* g = (entry.format == DocumentFormat::Xlsx) ? "X" : (entry.format == DocumentFormat::Pptx ? "P" : "W");
        content.Add(Row {
          Row { Text(g).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Bold), Color::White()}) }
              .With(Frame{.width = 24.0F, .height = 24.0F}, MainAlign(MainAxisAlignment::Center),
                    CrossAlign(CrossAxisAlignment::Center), Background(bc), CornerRadius(5.0F)),
          Column {
            Text(entry.title).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Medium), pal.ink}),
            Text(entry.path.empty() ? FormatExtName(entry.format) : entry.path)
                .Style(TextStyle{Font::System(10.5F), pal.ink_muted}),
          }.With(Grow(), Spacing(2.0F)),
        }.With(Spacing(10.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
               CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Center)));
      }
    }
  } else {
    content.Add(Text(Tr(strings::bs_info))
                    .Style(TextStyle{Font::System(18.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
    auto info_row = [&](std::string k, std::string v) -> View {
      return Row {
        Text(std::move(k)).Style(TextStyle{Font::System(12.0F), pal.ink_muted}).With(Frame{.width = 120.0F}),
        Text(std::move(v)).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Medium), pal.ink}),
      }.With(Padding(EdgeInsets::Symmetric(10.0F, 6.0F)), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(5.0F));
    };
    content.Add(info_row(Tr(strings::insp_title), controller.DisplayName()));
    content.Add(info_row(Tr(strings::insp_format), FormatExtName(controller.Format())));
    if (doc) {
      content.Add(info_row(Tr(strings::insp_author), doc->Metadata().creator.empty() ? "-" : doc->Metadata().creator));
    }
    content.Add(info_row(Tr(strings::word_count_words), std::to_string(st.word_count)));
    content.Add(info_row(Tr(strings::word_count_paragraphs), std::to_string(st.paragraph_count)));
  }

  return Row {
    std::move(sidebar),
    ScrollView(Column { std::move(content) }.With(Spacing(12.0F), Padding(24.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), Background(pal.chrome_bg), ScrollBar()),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

namespace {

std::string FormatMediaMMSS(double sec) {
  const int total = std::max(0, static_cast<int>(std::floor(sec)));
  char buf[24];
  std::snprintf(buf, sizeof(buf), "%02d:%02d", total / 60, total % 60);
  return buf;
}

bool LoadOfficeVideoIntoPlayer(const media::MediaPlayer& player, const std::string& src_path,
                               const State<std::string>& notice, const std::string& no_src_msg,
                               const std::string& unavail_msg) {
  if (src_path.empty()) {
    notice = no_src_msg;
    return false;
  }
  try {
    const bool is_http = (src_path.rfind("http://", 0) == 0 || src_path.rfind("https://", 0) == 0);
    media::MediaSource src = is_http ? media::MediaSource(media::MediaHttpSource{.url = src_path})
                                     : media::MediaSource(File(src_path));
    if (!player.Load(std::move(src))) {
      notice = unavail_msg;
      return false;
    }
    notice = std::string{};
    (void)player.Play();
    return true;
  } catch (const std::exception& ex) {
    notice = std::string(ex.what());
    return false;
  }
}

} // namespace

[[huxerui::composable]]
View OfficeVideoPlayerPopoverBody(std::shared_ptr<const OfficeDocument> doc, OfficeVideo video,
                                 OfficePalette pal, PopupContext ctx) {
  auto app = UseApplication();
  auto tasks = UseTaskScope();
  auto retry = UseState(0u);
  auto player = media::UseMediaPlayer();
  auto progress = UseState(media::MediaProgress{});
  auto notice = UseState(std::string{});
  const std::string no_src_msg = Tr(strings::video_no_source);
  const std::string unavail_msg = Tr(strings::video_unavailable);

  player.OnProgress([progress](const media::MediaProgress& p) { progress = p; });
  player.OnError([notice](const media::MediaError& err) {
    notice = err.message.empty() ? "Playback error" : err.message;
  });

  Lifecycle([=]() -> std::function<void()> {
    if (video.media_id.empty()) {
      (void)LoadOfficeVideoIntoPlayer(player, video.source_path, notice, no_src_msg, unavail_msg);
      return [player] { (void)player.Clear(); };
    }
    if (!doc) {
      notice = unavail_msg;
      return {};
    }
    struct Playback {
      std::shared_ptr<File> file;
    };
    auto playback = std::make_shared<Playback>();
    auto request = tasks.Launch([=]() -> Task<void> {
      try {
        const auto directory = app.Directories().temporary_directory;
        auto prepared = co_await RunWorker([doc, video, directory] {
          return VideoAccess::PlaybackFile(*doc, video, directory);
        });
        if (!prepared.Succeeded()) {
          notice = prepared.Error().message;
          co_return;
        }
        playback->file = std::move(prepared.Value());
        (void)LoadOfficeVideoIntoPlayer(player, playback->file->Path(), notice, no_src_msg, unavail_msg);
      } catch (const std::exception& ex) {
        notice = std::string(ex.what());
      }
    });
    return [player, request, playback] {
      request.Cancel();
      (void)player.Clear();
      playback->file.reset();
    };
  }, player, doc, video, retry);

  const media::MediaPlayerState st = player.Snapshot();
  const media::MediaProgress cur_prog = progress;
  const bool is_playing = (st.status == media::MediaPlayerStatus::Playing || st.play_when_ready);
  const bool is_muted = st.muted;
  const double pos_s = cur_prog.position.count();
  const double dur_s = cur_prog.duration ? cur_prog.duration->count() : 0.0;
  const float frac = (dur_s > 0.05) ? static_cast<float>(std::clamp(pos_s / dur_s, 0.0, 1.0)) : 0.0F;
  const std::string time_lbl = FormatMediaMMSS(pos_s) + " / " +
                               (dur_s > 0.05 ? FormatMediaMMSS(dur_s) : (video.duration_text.empty() ? "00:00" : video.duration_text));
  const std::string err_txt = notice;

  return Column {
    Row {
      OfficeIcon(IconKind::Video, pal.accent, 15.0F),
      Text(video.title.empty() ? "Video" : video.title)
          .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Grow()),
      MiniIconToggle(IconKind::Close, pal, false, true, [ctx] { ctx.Dismiss(); }, 22.0F),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Column {
      media::VideoSurface(player, media::VideoSurfaceProperties{.fit = ImageFit::Contain})
          .With(Frame{.width = 420.0F, .height = 236.0F}),
    }.With(Frame{.width = 420.0F, .height = 236.0F}, Background(Color::Rgb(14, 18, 26)),
           Border(pal.hairline, 1.0F), CornerRadius(6.0F)),
    Canvas([frac, pal](PaintContext& p, Size sz) {
      const float cy = sz.height * 0.5F;
      p.DrawRect({0.0F, cy - 2.0F, sz.width, 4.0F}, pal.hairline, CornerRadii{2.0F});
      if (frac > 0.001F) {
        p.DrawRect({0.0F, cy - 2.0F, sz.width * frac, 4.0F}, pal.accent, CornerRadii{2.0F});
      }
      p.DrawCircle({std::clamp(sz.width * frac, 4.0F, std::max(4.0F, sz.width - 4.0F)), cy}, 5.0F, pal.accent);
    }).With(Frame{.height = 14.0F}, PointerCursor(PointerCursorKind::Hand))
        .On<ViewEvents::Pointer>([player, dur_s](const PointerEvent& ev) {
          if (ev.type == PointerEventType::Down && dur_s > 0.05) {
            const float f = std::clamp(ev.position.x / 420.0F, 0.0F, 1.0F);
            (void)player.SeekTo(media::MediaTime{dur_s * static_cast<double>(f)});
          }
        }),
    Row {
      MiniToggle(is_playing ? Tr(strings::video_pause) : Tr(strings::video_play), pal, is_playing, true,
                 FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [player, is_playing, retry, st_status = st.status] {
                   if (is_playing) {
                     (void)player.Pause();
                   } else if (st_status == media::MediaPlayerStatus::Empty || st_status == media::MediaPlayerStatus::Failed) {
                     retry = static_cast<unsigned>(retry) + 1;
                   } else {
                     (void)player.Play();
                   }
                 }, 62.0F),
      MiniToggle(is_muted ? Tr(strings::video_unmute) : Tr(strings::video_mute), pal, is_muted, true,
                 FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [player, is_muted] { (void)player.SetMuted(!is_muted); }, 68.0F),
      Spacer(),
      Text(time_lbl).Style(TextStyle{Font::Monospace(11.0F), pal.ink_secondary}),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    !err_txt.empty()
        ? View(Text(err_txt).Style(TextStyle{Font::System(11.0F), pal.danger}))
        : View(Text(!video.media_id.empty() ? video.title : video.source_path.empty() ? no_src_msg : video.source_path)
                   .Style(TextStyle{Font::System(10.5F), pal.ink_muted})),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

#undef Tr
} // namespace huxerui::office::internal
