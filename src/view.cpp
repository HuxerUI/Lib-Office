#include <huxerui/office/view.h>

#include "internal/controller_access.h"
#include "internal/word_editor.h"

#include <huxerui_office_resources.h>
#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/clipboard.h>
#include <huxerui/color.h>
#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/huxerui.h>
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

namespace huxerui::office {

namespace {

using namespace huxerui;
namespace strings = huxerui_office::strings;

#define Tr(k) huxerui::UseString(k)

std::string FormatExtName(DocumentFormat fmt) {
  switch (fmt) {
    case DocumentFormat::Docx: return "docx";
    case DocumentFormat::Xlsx: return "xlsx";
    case DocumentFormat::Pptx: return "pptx";
    default: return "office";
  }
}

std::string SafeFirstUtf8CodePoint(std::string_view s, std::string_view fallback = "R") {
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

struct OfficePalette {
  Color accent;
  Color accent_soft;
  Color accent_border;
  Color accent_ink;
  Color ribbon_tray = Color::Rgb(240, 243, 248);
  Color tab_strip = Color::Rgb(240, 243, 248);
  Color desk_bg = Color::Rgb(234, 237, 242);
  Color chrome_bg = Color::Rgb(246, 248, 251);
  Color surface = Color::White();
  Color surface_alt = Color::Rgb(248, 250, 252);
  Color hairline = Color::Rgb(224, 229, 236);
  Color border_strong = Color::Rgb(203, 210, 220);
  Color ink = Color::Rgb(31, 35, 40);
  Color ink_secondary = Color::Rgb(82, 91, 102);
  Color ink_muted = Color::Rgb(130, 140, 152);
  Color danger = Color::Rgb(196, 43, 28);
};

OfficePalette PaletteFor(DocumentFormat fmt) {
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

TextAlign ToTextAlign(ParagraphAlign a) {
  switch (a) {
    case ParagraphAlign::Center: return TextAlign::Center;
    case ParagraphAlign::Right: return TextAlign::Trailing;
    default: return TextAlign::Leading;
  }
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
                                  Color text_color, float min_height = 24.0F,
                                  std::string_view family = {}, Color bg = Color::Transparent()) {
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

enum class IconKind {
  Undo, Redo, Cut, Copy, Paste, Brush, Printer,
  Highlighter, FillBucket, LineSpacing, TextCase, WrapText, Borders, CellStyles,
  AlignLeft, AlignCenter, AlignRight,
  BulletList, NumberList, CheckList, IndentInc, IndentDec,
  ParaPlus, Table, Picture, Video, Chart, Link, PageBreak, TextBox, Divider, HeaderFooter,
  Trash, Check, Close, Comment, TrackEdit,
  PageLayout, WebLayout, Ruler, Margins, Orient, Watermark, Palette,
  AutoSum, RowPlus, ColPlus, Grid, Freeze, FormulaFx,
  SortAsc, SortDesc, SheetPlus, Dedup,
  SlidePlus, Duplicate, ArrowUp, ArrowDown, Notes, Play, Sorter, Sparkle,
  Search, ChevronLeft, ChevronRight, ChevronDown, ZoomMinus, ZoomPlus, FileMenu,
};

View OfficeIcon(IconKind kind, Color color, float size = 16.0F) {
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

struct OfficeMenuOption {
  std::string label;
  std::string subtitle;
  std::string shortcut;
  std::optional<IconKind> icon;
  bool checked = false;
  bool is_divider = false;
  std::function<void()> on_select;
};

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
                         std::vector<OfficeMenuOption> options, float width = 200.0F,
                         AnchorSide side = AnchorSide::Below) {
  auto shared_opts = std::make_shared<std::vector<OfficeMenuOption>>(std::move(options));
  popup.Show(anchor, [pal, shared_opts, width](PopupContext ctx) -> View {
    return OfficePopoverShell(BuildOfficeMenuRows(ctx, pal, *shared_opts), width, pal);
  }, PopupOptions{.placement = {side, AnchorAlignment::Start}, .gap = 4.0F});
}

void ShowOfficeContextMenuAt(const PopupHandle& popup, Point window_pos, const OfficePalette& pal,
                             std::function<View(const PopupContext&)> mini_bar,
                             std::vector<OfficeMenuOption> options, float width = 224.0F) {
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
                          std::function<void(std::string)> on_pick) {
  static constexpr std::array<const char*, 6> kIds = {
      "Title Slide", "Title & Content", "Two Column", "Section Header", "Picture & Caption", "Blank",
  };
  popup.Show(anchor, [pal, current_layout = std::move(current_layout), labels = std::move(labels),
                      on_pick = std::move(on_pick)](PopupContext ctx) -> View {
    Views grid_rows;
    for (std::size_t r = 0; r < 2; ++r) {
      Views row;
      for (std::size_t c = 0; c < 3; ++c) {
        const std::size_t idx = r * 3 + c;
        const std::string id(kIds[idx]);
        const bool active = (current_layout == id);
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
                        std::array<std::string, 7> labels, std::function<void(std::string)> on_pick) {
  struct Preset { const char* id; Color bg; Color fg; bool bold; };
  static constexpr std::array<Preset, 7> kPresets = {{
      {"normal", Color::White(), Color::Rgb(31, 35, 40), false},
      {"good", Color::Rgb(198, 239, 206), Color::Rgb(0, 97, 0), false},
      {"bad", Color::Rgb(255, 199, 206), Color::Rgb(156, 0, 6), false},
      {"neutral", Color::Rgb(255, 235, 156), Color::Rgb(156, 101, 0), false},
      {"accent", Color::Rgb(217, 225, 242), Color::Rgb(31, 78, 120), true},
      {"total", Color::Rgb(232, 242, 236), Color::Rgb(27, 94, 32), true},
      {"heading", Color::Rgb(33, 115, 70), Color::White(), true},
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
              .OnClick([ctx, on_pick, id = std::string(pr.id)] {
                on_pick(id);
                ctx.Dismiss();
              }));
    }
    return OfficePopoverShell(Column { std::move(rows) }.With(Spacing(4.0F), Padding(4.0F), CrossAlign(CrossAxisAlignment::Stretch)),
                              168.0F, pal);
  }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
}

View RibbonGroup(View content, std::string title, const OfficePalette& pal, bool divider = true) {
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
                 std::function<void()> on_click, bool show_caret = false) {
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
                std::function<void()> on_click, float width = 26.0F) {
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
                    std::function<void()> on_click, float width = 26.0F) {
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
  static constexpr std::array<Color, 6> kSeriesColors = {{
      Color::Rgb(43, 87, 154),
      Color::Rgb(33, 115, 70),
      Color::Rgb(210, 71, 38),
      Color::Rgb(124, 58, 237),
      Color::Rgb(217, 119, 6),
      Color::Rgb(14, 165, 233),
  }};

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
    const auto& vals = chart_copy->values;
    const auto& cats = chart_copy->categories;
    const std::size_t n = vals.size();
    if (n == 0) return;

    const float pad_l = 44.0F;
    const float pad_r = 18.0F;
    const float pad_t = 16.0F;
    const float pad_b = 26.0F;
    const float plot_w = std::max(40.0F, s.width - pad_l - pad_r);
    const float plot_h = std::max(40.0F, s.height - pad_t - pad_b);

    double max_v = 1.0;
    double sum_v = 0.0;
    for (double v : vals) {
      max_v = std::max(max_v, std::fabs(v));
      sum_v += std::max(0.0, v);
    }

    if (chart_copy->kind == ChartKind::Pie && sum_v > 0.0) {
      const float cx = s.width * 0.36F;
      const float cy = s.height * 0.50F;
      const float radius = std::min(s.width * 0.27F, s.height * 0.40F);
      float angle = -1.5707963F;
      for (std::size_t i = 0; i < n; ++i) {
        const float frac = static_cast<float>(std::max(0.0, vals[i]) / sum_v);
        const float sweep = frac * 6.2831853F;
        const Color col = kSeriesColors[i % kSeriesColors.size()];
        const int steps = std::max(6, static_cast<int>(sweep * 20.0F));
        const StrokeStyle spoke{.width = 2.6F, .cap = StrokeCap::Round};
        for (int k = 0; k <= steps; ++k) {
          const float a = angle + sweep * (static_cast<float>(k) / static_cast<float>(steps));
          p.DrawLine({cx, cy}, {cx + std::cos(a) * radius, cy + std::sin(a) * radius}, col, spoke);
        }
        angle += sweep;
        const float ly = 22.0F + static_cast<float>(i) * 22.0F;
        const float lx = s.width * 0.65F;
        p.DrawRect({lx, ly + 3.0F, 10.0F, 10.0F}, col, CornerRadii{2.0F});
        const std::string lbl = (i < cats.size() ? cats[i] : ("S" + std::to_string(i + 1))) + " (" +
                                std::to_string(static_cast<int>(std::round(frac * 100.0F))) + "%)";
        p.DrawText({lx + 16.0F, ly, s.width - lx - 20.0F, 16.0F}, lbl,
                   TextStyle{Font::System(11.0F), pal.ink},
                   TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
      }
      p.DrawCircle({cx, cy}, radius * 0.36F, Color::White());
      return;
    }

    const StrokeStyle grid_st{.width = 1.0F};
    for (int g = 0; g <= 4; ++g) {
      const float gy = pad_t + plot_h * (static_cast<float>(g) / 4.0F);
      p.DrawLine({pad_l, gy}, {pad_l + plot_w, gy}, pal.hairline, grid_st);
      const double tick_v = max_v * (1.0 - static_cast<double>(g) / 4.0);
      p.DrawText({2.0F, gy - 7.0F, pad_l - 6.0F, 14.0F}, FormatMetricNum(tick_v),
                 TextStyle{Font::System(9.5F), pal.ink_muted},
                 TextLayoutOptions{.align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center});
    }

    const float slot = plot_w / static_cast<float>(n);
    if (chart_copy->kind == ChartKind::Bar) {
      const float bar_w = std::clamp(slot * 0.52F, 12.0F, 56.0F);
      for (std::size_t i = 0; i < n; ++i) {
        const float ratio = static_cast<float>(std::max(0.0, vals[i]) / max_v);
        const float bh = std::max(2.0F, ratio * plot_h);
        const float bx = pad_l + slot * (static_cast<float>(i) + 0.5F) - bar_w * 0.5F;
        const float by = pad_t + plot_h - bh;
        const Color bc = (n <= 6) ? kSeriesColors[i % kSeriesColors.size()] : primary;
        p.DrawRect({bx, by, bar_w, bh}, bc, CornerRadii::Top(4.0F));
        p.DrawText({bx - 12.0F, std::max(0.0F, by - 14.0F), bar_w + 24.0F, 13.0F}, FormatMetricNum(vals[i]),
                   TextStyle{Font::System(9.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        const std::string lbl = i < cats.size() ? cats[i] : std::to_string(i + 1);
        p.DrawText({pad_l + slot * static_cast<float>(i), pad_t + plot_h + 5.0F, slot, 16.0F}, lbl,
                   TextStyle{Font::System(10.5F), pal.ink},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
    } else {
      const StrokeStyle line_st{.width = 2.4F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
      std::vector<Point> pts;
      pts.reserve(n);
      for (std::size_t i = 0; i < n; ++i) {
        const float ratio = static_cast<float>(std::max(0.0, vals[i]) / max_v);
        pts.push_back({pad_l + slot * (static_cast<float>(i) + 0.5F), pad_t + plot_h * (1.0F - ratio)});
      }
      for (std::size_t i = 1; i < pts.size(); ++i) {
        p.DrawLine(pts[i - 1], pts[i], primary, line_st);
      }
      for (std::size_t i = 0; i < pts.size(); ++i) {
        p.DrawCircle(pts[i], 4.5F, Color::White());
        p.DrawBorder({pts[i].x - 4.5F, pts[i].y - 4.5F, 9.0F, 9.0F}, primary, StrokeStyle{.width = 2.0F}, CornerRadii{4.5F});
        p.DrawText({pts[i].x - 24.0F, std::max(0.0F, pts[i].y - 16.0F), 48.0F, 14.0F}, FormatMetricNum(vals[i]),
                   TextStyle{Font::System(9.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        const std::string lbl = i < cats.size() ? cats[i] : std::to_string(i + 1);
        p.DrawText({pad_l + slot * static_cast<float>(i), pad_t + plot_h + 5.0F, slot, 16.0F}, lbl,
                   TextStyle{Font::System(10.5F), pal.ink},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
    }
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
View EmbeddedVideoCard(OfficeVideo video, OfficePalette pal, float width, float zoom,
                       std::function<void()> on_remove) {
  auto playing = UseState(false);
  auto progress = UseState(0.28F);
  const bool is_playing = playing;
  const float prog = progress;
  const float player_w = std::min(width, std::max(280.0F, static_cast<float>(video.width_pt) * zoom));
  const float player_h = player_w * 0.52F;

  return Column {
    Stack {
      Canvas([is_playing, pal](PaintContext& p, Size s) {
        p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::Rgb(20, 25, 35), CornerRadii::Top(6.0F));
        p.DrawRect({0.0F, s.height * 0.68F, s.width, s.height * 0.32F}, Color::Rgb(10, 14, 22, 0.72F));
        const float cx = s.width * 0.5F;
        const float cy = s.height * 0.46F;
        p.DrawCircle({cx, cy}, 26.0F, is_playing ? pal.accent : Color::Rgb(255, 255, 255, 0.92F));
        if (is_playing) {
          p.DrawRect({cx - 7.0F, cy - 9.0F, 5.0F, 18.0F}, Color::White(), CornerRadii{1.5F});
          p.DrawRect({cx + 2.0F, cy - 9.0F, 5.0F, 18.0F}, Color::White(), CornerRadii{1.5F});
        } else {
          const StrokeStyle tri{.width = 2.4F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
          p.DrawLine({cx - 5.0F, cy - 9.0F}, {cx + 9.0F, cy}, Color::Rgb(24, 30, 42), tri);
          p.DrawLine({cx + 9.0F, cy}, {cx - 5.0F, cy + 9.0F}, Color::Rgb(24, 30, 42), tri);
          p.DrawLine({cx - 5.0F, cy - 9.0F}, {cx - 5.0F, cy + 9.0F}, Color::Rgb(24, 30, 42), tri);
        }
      }).With(Frame{.height = player_h}, PointerCursor(PointerCursorKind::Hand))
          .OnClick([playing, progress] {
            const bool next = !playing;
            playing = next;
            if (next) {
              const float cur = progress;
              progress = (cur > 0.85F) ? 0.15F : (cur + 0.12F);
            }
          }),
    },
    Row {
      MiniIconToggle(IconKind::Play, pal, is_playing, true, [playing] { playing = !playing; }, 24.0F),
      Canvas([prog, pal](PaintContext& p, Size s) {
        const float y = s.height * 0.5F;
        p.DrawRect({0.0F, y - 2.0F, s.width, 4.0F}, Color::Rgb(62, 72, 88), CornerRadii{2.0F});
        p.DrawRect({0.0F, y - 2.0F, s.width * prog, 4.0F}, pal.accent, CornerRadii{2.0F});
        p.DrawCircle({s.width * prog, y}, 5.0F, Color::White());
      }).With(Grow(), Frame{.height = 18.0F}, PointerCursor(PointerCursorKind::Hand))
          .On<ViewEvents::Pointer>([progress](const PointerEvent& ev) {
            if (ev.type == PointerEventType::Down) {
              progress = std::clamp(ev.position.x / 240.0F, 0.05F, 0.95F);
            }
          }),
      Text(video.duration_text)
          .Style(TextStyle{Font::Monospace(10.5F), Color::Rgb(200, 210, 224)}),
    }.With(
        Spacing(8.0F),
        Padding(EdgeInsets::Symmetric(10.0F, 5.0F)),
        Background(Color::Rgb(28, 34, 46)),
        CrossAlign(CrossAxisAlignment::Center)),
    Row {
      OfficeIcon(IconKind::Video, pal.accent, 14.0F),
      Text(video.title)
          .LineLimit(1)
          .Overflow(TextOverflow::Ellipsis)
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
      Text(video.source_path.empty() ? "MP4" : video.source_path)
          .LineLimit(1)
          .Overflow(TextOverflow::Ellipsis)
          .Style(TextStyle{Font::System(10.5F), pal.ink_muted})
          .With(Grow()),
      on_remove ? MiniIconToggle(IconKind::Trash, pal, false, true, std::move(on_remove), 24.0F)
                : View(Column {}.With(Frame{.width = 1.0F})),
    }.With(
        Spacing(6.0F),
        Padding(EdgeInsets::Symmetric(10.0F, 6.0F)),
        Background(pal.surface_alt),
        CrossAlign(CrossAxisAlignment::Center)),
  }.With(
      Frame{.width = player_w},
      Background(Color::Rgb(20, 25, 35)),
      Border(pal.border_strong, 1.0F),
      CornerRadius(6.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

View EmbeddedImageCard(const OfficeDocument& doc, const std::string& image_id, const std::string& caption,
                       double width_pct, float content_w, const OfficePalette& pal, bool editable,
                       std::function<void(double)> on_resize, std::function<void()> on_remove) {
  const MediaAsset* asset = nullptr;
  for (const auto& m : doc.Media()) {
    if (m.id == image_id) {
      asset = &m;
      break;
    }
  }
  const float img_w = std::clamp(content_w * static_cast<float>(width_pct / 100.0), 160.0F, content_w);

  View visual;
  bool decoded = false;
  if (asset && !asset->bytes.empty()) {
    try {
      ImageAsset encoded = ImageAsset::CopyEncoded(asset->bytes);
      const Size intr = encoded.IntrinsicSize();
      const float aspect = (intr.width > 0.0F && intr.height > 0.0F) ? (intr.height / intr.width) : 0.5625F;
      const float img_h = std::clamp(img_w * aspect, 90.0F, 420.0F);
      visual = Image(std::move(encoded))
                   .Fit(ImageFit::Contain)
                   .With(Frame{.width = img_w - 16.0F, .height = img_h}, CornerRadius(4.0F));
      decoded = true;
    } catch (...) {
      decoded = false;
    }
  }
  if (!decoded) {
    visual = Row {
      OfficeIcon(IconKind::Picture, pal.accent, 28.0F),
      Text(asset ? asset->filename : image_id).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
    }.With(
        Frame{.width = img_w - 16.0F, .height = 120.0F},
        Spacing(8.0F),
        MainAlign(MainAxisAlignment::Center),
        CrossAlign(CrossAxisAlignment::Center),
        Background(pal.surface_alt),
        CornerRadius(4.0F));
  }

  Views card;
  card.Add(std::move(visual));
  Views footer;
  footer.Add(Text(caption.empty() ? (asset ? asset->filename : "Picture") : caption)
                 .LineLimit(1)
                 .Overflow(TextOverflow::Ellipsis)
                 .Style(TextStyle{Font::System(11.0F).WithSlant(FontSlant::Italic), pal.ink_secondary})
                 .With(Grow()));
  if (editable && on_resize) {
    for (int pct : {40, 65, 85, 100}) {
      const bool active = std::fabs(width_pct - static_cast<double>(pct)) < 6.0;
      footer.Add(MiniToggle(std::to_string(pct) + "%", pal, active, true, FontWeight::Regular,
                            FontSlant::Normal, TextDecoration::None,
                            [on_resize, pct] { on_resize(static_cast<double>(pct)); }, 34.0F));
    }
  }
  if (editable && on_remove) {
    footer.Add(MiniIconToggle(IconKind::Trash, pal, false, true, std::move(on_remove), 24.0F));
  }
  card.Add(Row { std::move(footer) }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

  return Column { std::move(card) }.With(
      Frame{.width = img_w},
      Spacing(6.0F),
      Padding(8.0F),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CornerRadius(6.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

float ParagraphBaseFontSize(const OfficeParagraph& p) {
  if (p.heading_level == 1) return 24.0F;
  if (p.heading_level == 2) return 17.5F;
  if (p.heading_level == 3) return 14.5F;
  if (p.heading_level >= 4) return 13.0F;
  for (const auto& r : p.runs) {
    if (r.font_size_pt.has_value()) {
      return std::clamp(static_cast<float>(*r.font_size_pt) * 1.12F, 9.0F, 56.0F);
    }
  }
  return 13.0F;
}

FontWeight ParagraphBaseWeight(const OfficeParagraph& p) {
  return (p.heading_level >= 1 && p.heading_level <= 3) ? FontWeight::Bold : FontWeight::Regular;
}

AttributedText BuildParagraphAttributedText(const OfficeParagraph& p, float zoom, bool show_tracked,
                                            const OfficePalette& pal) {
  std::vector<TextSpan> spans;
  const float base_sz = ParagraphBaseFontSize(p) * zoom;
  const FontWeight base_w = ParagraphBaseWeight(p);

  if (p.list.has_value()) {
    std::string prefix;
    for (std::uint32_t i = 0; i < p.list->level; ++i) prefix += "    ";
    if (p.list->marker == "[ ]") {
      prefix += "\xE2\x98\x90 ";
    } else if (p.list->marker == "[x]") {
      prefix += "\xE2\x98\x91 ";
    } else {
      prefix += p.list->is_ordered ? "1. " : "\xE2\x80\xA2 ";
    }
    spans.push_back(TextSpan(prefix).Style(TextSpanStyle{
        .font = Font::System(base_sz).WithWeight(FontWeight::Medium),
        .foreground = pal.accent,
    }));
  }

  for (const auto& r : p.runs) {
    if (r.text.empty()) continue;
    if (r.is_deletion && !show_tracked) continue;
    float sz = r.font_size_pt.has_value()
                   ? std::clamp(static_cast<float>(*r.font_size_pt) * 1.12F * zoom, 9.0F, 56.0F * zoom)
                   : base_sz;
    if (r.superscript || r.subscript) sz = std::max(8.5F, sz * 0.78F);
    const FontWeight w = (r.bold || base_w == FontWeight::Bold) ? FontWeight::Bold : FontWeight::Regular;
    const FontSlant sl = r.italic ? FontSlant::Italic : FontSlant::Normal;
    Color c = pal.ink;
    TextDecoration deco = TextDecoration::None;
    std::optional<Color> bg;
    if (!r.color_rgb.empty()) c = ParseHexColor(r.color_rgb, pal.ink);
    if (!r.highlight.empty()) bg = ParseHexColor(r.highlight, Color::Rgb(255, 245, 157));
    if (r.underline) deco = deco | TextDecoration::Underline;
    if (r.strikethrough) deco = deco | TextDecoration::StrikeThrough;
    if (!r.hyperlink.empty()) {
      c = Color::Rgb(9, 105, 218);
      deco = deco | TextDecoration::Underline;
    }
    if (r.is_deletion) {
      c = Color::Rgb(196, 43, 28);
      deco = deco | TextDecoration::StrikeThrough;
      bg = Color::Rgb(254, 232, 230);
    } else if (r.is_insertion && show_tracked) {
      c = Color::Rgb(18, 102, 200);
      deco = deco | TextDecoration::Underline;
      bg = Color::Rgb(230, 242, 255);
    }
    TextSpanStyle st;
    st.font = MakeRunFont(r.font_family, sz, w, sl);
    st.foreground = c;
    if (bg.has_value()) st.background = *bg;
    if (deco != TextDecoration::None) st.decoration = deco;
    spans.push_back(TextSpan(r.text).Style(st));
  }

  if (spans.empty()) spans.push_back(TextSpan(" "));
  return AttributedText(std::span<const TextSpan>(spans));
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
                   controller.SetSelectionHyperlink("");
                   ctx.Dismiss();
                 }, 82.0F),
      Spacer(),
      MiniToggle(Tr(strings::link_apply), pal, true, true, FontWeight::SemiBold,
                 FontSlant::Normal, TextDecoration::None,
                 [controller, url_val, label_val, ctx] {
                   if (!url_val->text.empty()) {
                     controller.SetSelectionHyperlink(url_val->text, label_val->text);
                   }
                   ctx.Dismiss();
                 }, 74.0F),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(8.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View WordHorizontalRuler(OfficeController controller, float base_page_w, float margin_x, float zoom,
                         const OfficePalette& pal, bool editable) {
  const float paper_w = base_page_w * zoom;
  const float ml = margin_x * zoom;
  double left_pt = 0.0;
  double first_pt = 0.0;
  if (const OfficeDocument* doc = controller.Document(); doc && doc->Word()) {
    const std::size_t sb = controller.SelectedBlockIndex();
    if (sb < doc->Word()->blocks.size() && doc->Word()->blocks[sb].kind == BlockKind::Paragraph) {
      left_pt = doc->Word()->blocks[sb].paragraph.indent_left_pt;
      first_pt = doc->Word()->blocks[sb].paragraph.first_line_indent_pt;
    }
  }
  auto dragging_mode = UseState<int>(0); // 0=none, 1=first-line, 2=left-indent

  return Row {
    Spacer(),
    Canvas([ml, zoom, left_pt, first_pt, pal](PaintContext& p, Size s) {
      p.DrawRect({0.0F, 0.0F, s.width, s.height}, pal.surface);
      p.DrawRect({0.0F, 0.0F, ml, s.height}, Color::Rgb(228, 233, 240));
      p.DrawRect({s.width - ml, 0.0F, ml, s.height}, Color::Rgb(228, 233, 240));
      const float printable_w = std::max(40.0F, s.width - 2.0F * ml);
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
      const float left_x = std::clamp(ml + static_cast<float>(left_pt) * zoom, ml, s.width - ml - 40.0F);
      const float first_x = std::clamp(ml + static_cast<float>(left_pt + first_pt) * zoom, ml, s.width - ml - 40.0F);
      // Top marker = first-line indent, bottom marker = left indent, right marker = right margin
      p.DrawRect({first_x - 3.5F, 2.0F, 7.0F, 6.0F}, pal.accent, CornerRadii{1.5F});
      p.DrawRect({left_x - 3.5F, s.height - 7.0F, 7.0F, 6.0F}, pal.accent, CornerRadii{1.5F});
      p.DrawRect({s.width - ml - 3.0F, s.height - 6.0F, 6.0F, 5.0F}, pal.accent, CornerRadii{1.0F});
      p.DrawLine({0.0F, s.height - 0.5F}, {s.width, s.height - 0.5F}, pal.hairline, tick);
    })
        .With(Frame{.width = paper_w, .height = 22.0F},
              PointerCursor(editable ? PointerCursorKind::ResizeHorizontal : PointerCursorKind::Default))
        .On<ViewEvents::Pointer>([editable, controller, ml, zoom, left_pt, first_pt, dragging_mode](const PointerEvent& ev) {
          if (!editable) return;
          if (ev.type == PointerEventType::Up || ev.type == PointerEventType::Cancel) {
            dragging_mode = 0;
            return;
          }
          if (ev.type == PointerEventType::Down &&
              (ev.changed_button == PointerButton::Primary || ev.changed_button == PointerButton::None)) {
            dragging_mode = (ev.position.y < 11.0F) ? 1 : 2;
          }
          const int mode = dragging_mode;
          if (mode == 0) return;
          const double raw_pt = std::max(0.0, static_cast<double>(ev.position.x - ml) / std::max(0.25, static_cast<double>(zoom)));
          const double snapped = std::round(raw_pt / 6.0) * 6.0;
          if (mode == 1) {
            controller.SetSelectedParagraphIndent(left_pt, std::clamp(snapped - left_pt, -48.0, 96.0));
          } else {
            controller.SetSelectedParagraphIndent(std::clamp(snapped, 0.0, 216.0), first_pt);
          }
        }),
    Spacer(),
  }.With(
      Frame{.height = 22.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F));
}

[[huxerui::composable]]
View InlineTableCellEditor(std::string initial_text, float zoom, bool is_header, ParagraphAlign align,
                           OfficePalette pal, std::function<void(std::string)> on_commit,
                           std::function<void()> on_done) {
  auto val = UseState(TextEditingValue::FromText(initial_text));
  auto last_committed = UseState(std::string(initial_text));
  const std::string& prev_c = last_committed;
  if (prev_c != initial_text) {
    val = TextEditingValue::FromText(initial_text);
    last_committed = initial_text;
  }
  auto theme = CompactInputTheme(pal.accent, true, 12.0F * zoom,
                                 is_header ? FontWeight::SemiBold : FontWeight::Regular,
                                 pal.ink, 18.0F * zoom);
  return Theme(
      theme,
      TextField(val)
          .Align(ToTextAlign(align))
          .OnChanged([val, last_committed, on_commit](const TextEditingValue& v) {
            val = v;
            last_committed = v.text;
            if (on_commit) on_commit(v.text);
          })
          .OnSubmitted([on_done] {
            if (on_done) on_done();
          })
          .With(Grow()));
}

View RenderWordTable(const OfficeTable& tbl, const OfficePalette& pal, float content_w, float zoom,
                     bool editable, bool selected_table, std::size_t block_id,
                     std::pair<std::size_t, std::size_t> active_cell,
                     std::function<void(std::size_t, std::size_t)> on_select_cell,
                     std::function<void(std::size_t, std::size_t, std::string)> on_commit_cell,
                     std::function<void()> on_done_cell,
                     std::function<void()> on_quick_add_row = {},
                     std::function<void()> on_quick_add_col = {},
                     std::function<void(std::size_t, std::size_t, Point)> on_cell_context_menu = {}) {
  const std::size_t max_cols = std::max<std::size_t>(1, tbl.ColCount());
  const float usable_w = (editable && selected_table && on_quick_add_col) ? (content_w - 22.0F) : content_w;
  const float cell_w = std::max(72.0F, usable_w / static_cast<float>(max_cols));
  Views rows_v;
  for (std::size_t r = 0; r < tbl.rows.size(); ++r) {
    const auto& row = tbl.rows[r];
    Views cells_v;
    for (std::size_t c = 0; c < row.cells.size(); ++c) {
      const auto& cell = row.cells[c];
      const bool hdr = row.is_header_row || cell.is_header;
      const bool editing = editable && active_cell.first == r && active_cell.second == c;
      const Color default_bg = hdr ? Color::Rgb(241, 245, 251)
                                   : ((tbl.banded_rows && (r % 2 == 0)) ? Color::Rgb(250, 251, 253) : pal.surface);
      const Color bg = editing ? Color::Rgb(240, 246, 255)
                               : (!cell.background_rgb.empty() ? ParseHexColor(cell.background_rgb, default_bg)
                                                               : default_bg);
      View content = editing
                         ? InlineTableCellEditor(
                               cell.PlainText(), zoom, hdr, cell.align, pal,
                               [on_commit_cell, r, c](std::string s) {
                                 if (on_commit_cell) on_commit_cell(r, c, std::move(s));
                               },
                               on_done_cell)
                         : View(Text(cell.PlainText().empty() ? " " : cell.PlainText())
                                    .Align(ToTextAlign(cell.align))
                                    .Style(TextStyle{
                                        Font::System(12.0F * zoom).WithWeight(hdr ? FontWeight::SemiBold : FontWeight::Regular),
                                        hdr ? pal.accent_ink : pal.ink}));

      cells_v.Add(
          Column { std::move(content) }
              .Key(block_id * 10000 + r * 100 + c)
              .With(
                  Frame{.width = cell_w * static_cast<float>(std::max<std::uint32_t>(1, cell.col_span))},
                  Padding(EdgeInsets::Symmetric(9.0F * zoom, 6.0F * zoom)),
                  Background(bg),
                  Border(editing ? pal.accent : (tbl.show_borders ? Color::Rgb(208, 214, 224) : Color::Transparent()),
                         editing ? 1.5F : 0.75F),
                  PointerCursor(editable ? PointerCursorKind::Text : PointerCursorKind::Default))
              .OnClick([on_select_cell, r, c] {
                if (on_select_cell) on_select_cell(r, c);
              })
              .On<ViewEvents::ContextMenuRequested>([on_select_cell, on_cell_context_menu, r, c](Point pos) {
                if (on_select_cell) on_select_cell(r, c);
                if (on_cell_context_menu) on_cell_context_menu(r, c, pos);
              }));
    }
    rows_v.Add(Row { std::move(cells_v) }.With(CrossAlign(CrossAxisAlignment::Stretch)));
  }

  View core_grid = Column { std::move(rows_v) }.With(
      Border(selected_table ? Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.35F} : Color::Transparent(),
             selected_table ? 1.0F : 0.0F),
      CrossAlign(CrossAxisAlignment::Start));

  if (editable && selected_table && on_quick_add_row && on_quick_add_col) {
    // Clean Word 365 / WPS Writer subtle edge '+' affordances outside the table border
    return Column {
      Row {
        std::move(core_grid),
        Column {
          Row {
            OfficeIcon(IconKind::ZoomPlus, pal.accent, 11.0F),
          }.With(
              Frame{.width = 18.0F, .height = 18.0F},
              MainAlign(MainAxisAlignment::Center),
              CrossAlign(CrossAxisAlignment::Center),
              Background(pal.accent_soft),
              Border(pal.accent_border, 1.0F),
              CornerRadius(9.0F),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick(std::move(on_quick_add_col)),
        }.With(Padding(EdgeInsets{.left = 4.0F}), MainAlign(MainAxisAlignment::Center)),
      }.With(CrossAlign(CrossAxisAlignment::Center)),
      Row {
        Row {
          OfficeIcon(IconKind::ZoomPlus, pal.accent, 11.0F),
        }.With(
            Frame{.width = 18.0F, .height = 18.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(pal.accent_soft),
            Border(pal.accent_border, 1.0F),
            CornerRadius(9.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick(std::move(on_quick_add_row)),
      }.With(Frame{.width = usable_w}, Padding(EdgeInsets{.top = 4.0F}), MainAlign(MainAxisAlignment::Center)),
    }.With(Padding(EdgeInsets::Symmetric(0.0F, 6.0F * zoom)), CrossAlign(CrossAxisAlignment::Start));
  }

  return Column { std::move(core_grid) }.With(
      Padding(EdgeInsets::Symmetric(0.0F, 6.0F * zoom)),
      CrossAlign(CrossAxisAlignment::Start));
}

[[huxerui::composable]]
View InlineWordParagraphEditor(OfficeController controller, std::size_t idx, std::string initial_text,
                               float base_sz, FontWeight base_w, ParagraphAlign align,
                               std::string font_family, std::string shading_rgb, std::string style_id,
                               float left_indent, float top_gap, float bot_gap, OfficePalette pal,
                               State<std::size_t> editing_block,
                               std::function<void(Point)> on_context_menu) {
  auto edit_buf = UseState(TextEditingValue::FromText(initial_text));
  auto synced_idx = UseState(std::size_t{idx});
  auto last_committed = UseState(std::string(initial_text));
  auto field_handle = UseViewHandle();
  const std::string& prev_committed = last_committed;
  if (synced_idx != idx || prev_committed != initial_text) {
    edit_buf = TextEditingValue::FromText(initial_text);
    synced_idx = idx;
    last_committed = initial_text;
  }

  const Color bg = shading_rgb.empty() ? Color::Transparent() : ParseHexColor(shading_rgb, Color::Transparent());
  const Color left_bar = (style_id == "Quote") ? pal.accent : Color::Transparent();
  auto inline_theme = CompactInputTheme(pal.accent, true, base_sz, base_w, pal.ink, base_sz + 8.0F, font_family, bg);
  return Row {
    Column {}.With(
        Frame{.width = (style_id == "Quote") ? 3.5F : 2.0F, .min_height = base_sz + 8.0F},
        Background(left_bar)),
    Theme(inline_theme,
          TextField(edit_buf)
              .Placeholder(Tr(strings::word_para_placeholder))
              .LineLimits(TextFieldLineLimits::MultiLine(1, 14))
              .Align(ToTextAlign(align))
              .OnChanged([controller, idx, edit_buf, last_committed](const TextEditingValue& v) {
                edit_buf = v;
                const TextRange r = v.selection.Range();
                controller.SetWordSelection(idx, r.start, r.end);
                if (v.text != static_cast<const std::string&>(last_committed)) {
                  last_committed = v.text;
                  controller.EditParagraphText(idx, v.text);
                }
              })
              .With(field_handle, Grow(), Padding(EdgeInsets{.top = 3.0F, .right = 6.0F, .bottom = 3.0F, .left = 7.0F}))
              .On<ViewEvents::KeyIntercept>([controller, idx, edit_buf, editing_block](const KeyEvent& ev) {
                if (ev.type != KeyEventType::Down) return false;
                if (ev.modifiers.control && !ev.modifiers.alt) {
                  if (ev.key == Key::B) { controller.ToggleSelectedParagraphBold(); return true; }
                  if (ev.key == Key::I) { controller.ToggleSelectedParagraphItalic(); return true; }
                  if (ev.key == Key::U) { controller.ToggleSelectedParagraphUnderline(); return true; }
                  if (ev.key == Key::Z) { controller.Undo(); return true; }
                  if (ev.key == Key::Y) { controller.Redo(); return true; }
                }
                if (ev.key == Key::Enter && !ev.modifiers.shift) {
                  const TextRange r = edit_buf->selection.Range();
                  const std::size_t next_idx = controller.SplitParagraphAt(idx, r.start);
                  editing_block = next_idx;
                  return true;
                }
                if (ev.key == Key::Backspace && edit_buf->selection.IsCollapsed() &&
                    edit_buf->selection.active == 0 && idx > 0) {
                  if (auto merged_caret = controller.MergeParagraphWithPrevious(idx); merged_caret.has_value()) {
                    editing_block = idx - 1;
                    return true;
                  }
                }
                if (ev.key == Key::Escape) {
                  editing_block = static_cast<std::size_t>(-1);
                  return true;
                }
                return false;
              })
              .On<ViewEvents::ContextMenuRequested>([on_context_menu](Point pos) {
                if (on_context_menu) on_context_menu(pos);
              })),
  }.With(
      Padding(EdgeInsets{.top = top_gap, .bottom = bot_gap, .left = left_indent}),
      Background(bg),
      CornerRadius(3.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

struct SlideVisualTheme {
  std::string id;
  std::string name_en;
  std::string name_zh;
  Color slide_bg;
  Color stripe;
  Color divider;
  Color title_ink;
  Color body_ink;
  Color footer_ink;
};

SlideVisualTheme ResolveSlideTheme(std::string_view id) {
  if (id == "office_blue") {
    return {"office_blue", "Office Blue", "商务蓝", Color::White(), Color::Rgb(43, 87, 154),
            Color::Rgb(43, 87, 154, 0.25F), Color::Rgb(23, 52, 99), Color::Rgb(58, 69, 84), Color::Rgb(132, 141, 152)};
  }
  if (id == "emerald") {
    return {"emerald", "Emerald", "翡翠绿", Color::Rgb(248, 252, 249), Color::Rgb(33, 115, 70),
            Color::Rgb(33, 115, 70, 0.25F), Color::Rgb(20, 74, 45), Color::Rgb(54, 72, 62), Color::Rgb(116, 138, 126)};
  }
  if (id == "midnight") {
    return {"midnight", "Midnight", "午夜深蓝", Color::Rgb(20, 29, 46), Color::Rgb(79, 142, 247),
            Color::Rgb(255, 255, 255, 0.18F), Color::White(), Color::Rgb(203, 214, 232), Color::Rgb(142, 158, 184)};
  }
  if (id == "royal") {
    return {"royal", "Royal Purple", "皇家紫", Color::Rgb(250, 248, 255), Color::Rgb(109, 40, 217),
            Color::Rgb(109, 40, 217, 0.22F), Color::Rgb(59, 20, 128), Color::Rgb(74, 64, 96), Color::Rgb(136, 124, 160)};
  }
  if (id == "minimal") {
    return {"minimal", "Minimal", "极简灰", Color::White(), Color::Rgb(55, 65, 81),
            Color::Rgb(220, 224, 230), Color::Rgb(17, 24, 39), Color::Rgb(75, 85, 99), Color::Rgb(156, 163, 175)};
  }
  return {"wps_coral", "WPS Coral", "WPS 珊瑚红", Color::White(), Color::Rgb(210, 71, 38),
          Color::Rgb(210, 71, 38, 0.25F), Color::Rgb(31, 35, 40), Color::Rgb(72, 82, 94), Color::Rgb(132, 141, 152)};
}

} // namespace

[[huxerui::composable]]
huxerui::View OfficeRibbonView(OfficeController controller, OfficeRibbonCallbacks callbacks) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt);
  const bool is_zh = (Tr(strings::use_cn_sizes) == "1");
  auto active_tab = UseState<std::size_t>(0);
  auto clipboard_buf = UseState<std::string>("");
  auto popup = UsePopup();
  auto file_picker = UseService<FilePicker>();
  auto tasks = UseTaskScope();
  auto app_handle = UseApplication();
  auto owner_win = UseWindow();
  std::shared_ptr<huxerui::print::PrintService> print_service;
  try {
    print_service = UseService<huxerui::print::PrintService>();
  } catch (...) {
  }

  auto file_anchor = UseViewHandle();
  auto font_anchor = UseViewHandle();
  auto size_anchor = UseViewHandle();
  auto text_color_anchor = UseViewHandle();
  auto highlight_anchor = UseViewHandle();
  auto shading_anchor = UseViewHandle();
  auto spacing_anchor = UseViewHandle();
  auto case_anchor = UseViewHandle();
  auto table_anchor = UseViewHandle();
  auto picture_anchor = UseViewHandle();
  auto video_anchor = UseViewHandle();
  auto chart_anchor = UseViewHandle();
  auto link_anchor = UseViewHandle();
  auto hf_anchor = UseViewHandle();
  auto margin_anchor = UseViewHandle();
  auto page_size_anchor = UseViewHandle();
  auto orient_anchor = UseViewHandle();
  auto watermark_anchor = UseViewHandle();
  auto page_color_anchor = UseViewHandle();
  auto num_fmt_anchor = UseViewHandle();
  auto cell_style_anchor = UseViewHandle();
  auto autosum_anchor = UseViewHandle();
  auto cell_fill_anchor = UseViewHandle();
  auto cell_text_anchor = UseViewHandle();
  auto slide_layout_anchor = UseViewHandle();
  auto slide_bg_anchor = UseViewHandle();
  auto tbl_fill_anchor = UseViewHandle();

  const OfficeDocument* doc = controller.Document();
  const std::size_t sel_block = controller.SelectedBlockIndex();
  const WordSelection word_sel = controller.ActiveWordSelection();
  const bool cross_block_sel = (word_sel.anchor_block != word_sel.focus_block);
  const bool word_table_selected = (fmt == DocumentFormat::Docx && doc && doc->Word() &&
                                    !cross_block_sel &&
                                    sel_block < doc->Word()->blocks.size() &&
                                    doc->Word()->blocks[sel_block].kind == BlockKind::Table);

  // Expose contextual Table Tools tab without stealing the active Home tab (matches Word/WPS UX)
  auto was_table_sel = UseState(false);
  if (word_table_selected && !was_table_sel) {
    was_table_sel = true;
  } else if (!word_table_selected && was_table_sel) {
    was_table_sel = false;
    if (active_tab == 5) active_tab = 0;
  }

  std::vector<std::string> tabs;
  if (fmt == DocumentFormat::Xlsx) {
    tabs = {Tr(strings::tab_home), Tr(strings::tab_insert), Tr(strings::tab_formulas),
            Tr(strings::tab_data), Tr(strings::tab_view)};
  } else if (fmt == DocumentFormat::Pptx) {
    tabs = {Tr(strings::tab_home), Tr(strings::tab_insert), Tr(strings::tab_design),
            Tr(strings::tab_transitions), Tr(strings::tab_slideshow), Tr(strings::tab_view)};
  } else {
    tabs = {Tr(strings::tab_home), Tr(strings::tab_insert), Tr(strings::tab_layout),
            Tr(strings::tab_review), Tr(strings::tab_view)};
    if (word_table_selected) {
      tabs.push_back(Tr(strings::tab_table_tools));
    }
  }
  const std::size_t cur_tab = std::min<std::size_t>(active_tab, tabs.size() - 1);

  const bool can_undo = controller.CanUndo();
  const bool can_redo = controller.CanRedo();
  const bool has_fmt_copied = controller.HasCopiedFormat();

  auto do_copy = [controller, clipboard_buf, app_handle] {
    const std::string t = controller.CopySelectionText();
    if (!t.empty()) {
      clipboard_buf = t;
      if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
        (void)cb->WriteText(t);
      }
    }
  };
  auto do_paste = [controller, clipboard_buf, app_handle] {
    std::string text;
    if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
      if (auto sys = cb->ReadText(); sys && !sys->empty()) text = *sys;
    }
    if (text.empty()) text = clipboard_buf;
    if (!text.empty()) controller.PasteTextAtSelection(text);
  };

  auto open_picture_popup = [popup, picture_anchor, pal, file_picker, tasks, controller, fmt,
                             lbl_pick = Tr(strings::menu_pick_image),
                             lbl_sample = Tr(strings::menu_sample_image)] {
    ShowOfficeMenuPopup(popup, picture_anchor, pal, {
        {.label = lbl_pick, .icon = IconKind::Picture, .on_select = [file_picker, tasks, controller, fmt] {
          if (!file_picker || !file_picker->CanOpenFiles()) return;
          tasks.Launch([file_picker, controller, fmt]() -> Task<void> {
            FilePickerFilter f{.name = "Images", .extensions = {"png", "jpg", "jpeg"}};
            auto picked = co_await file_picker->OpenFileAsync(f);
            if (!picked) co_return;
            auto bytes = co_await picked->ReadBytesAsync();
            if (!bytes.Succeeded() || bytes.Value().empty()) co_return;
            const std::string name = picked->Name();
            if (fmt == DocumentFormat::Pptx) controller.AddImageToActiveSlide(std::move(bytes.Value()), name, name);
            else controller.InsertImage(std::move(bytes.Value()), name, name);
          });
        }},
        {.label = lbl_sample, .icon = IconKind::Chart, .on_select = [tasks, controller, fmt] {
          tasks.Launch([controller, fmt]() -> Task<void> {
            Bitmap bmp = BuildSampleInfographicBitmap();
            Bytes encoded = co_await bmp.EncodeAsync({.format = ImageFormat::Png});
            if (fmt == DocumentFormat::Pptx) controller.AddImageToActiveSlide(std::move(encoded), "analytics.png", "Q4 Analytics");
            else controller.InsertImage(std::move(encoded), "analytics.png", "Q4 Analytics");
          });
        }},
    }, 228.0F);
  };

  auto open_video_popup = [popup, video_anchor, pal, file_picker, tasks, controller, fmt,
                           lbl_pick = Tr(strings::menu_pick_video),
                           lbl_sample = Tr(strings::menu_sample_video)] {
    ShowOfficeMenuPopup(popup, video_anchor, pal, {
        {.label = lbl_pick, .icon = IconKind::Video, .on_select = [file_picker, tasks, controller, fmt] {
          if (!file_picker || !file_picker->CanOpenFiles()) return;
          tasks.Launch([file_picker, controller, fmt]() -> Task<void> {
            FilePickerFilter f{.name = "Video Files", .extensions = {"mp4", "mov", "webm", "mkv"}};
            auto picked = co_await file_picker->OpenFileAsync(f);
            if (!picked) co_return;
            const std::string name = picked->Name();
            const std::string src = picked->AsFile() ? picked->AsFile()->Path() : name;
            if (fmt == DocumentFormat::Pptx) controller.AddVideoToActiveSlide(name, src, "02:30");
            else controller.InsertVideo(name, src, "02:30");
          });
        }},
        {.label = lbl_sample, .icon = IconKind::Play, .on_select = [controller, fmt] {
          if (fmt == DocumentFormat::Pptx) controller.AddVideoToActiveSlide("HuxerUI Demo.mp4", "media/demo.mp4", "01:45");
          else controller.InsertVideo("HuxerUI Demo.mp4", "media/demo.mp4", "01:45");
        }},
    }, 238.0F);
  };

  // Unified Fluent Ribbon Tab Strip: File button & Tabs share exact 28px height and vertical centerline
  auto trigger_print = [callbacks, print_service, tasks, owner_win, controller] {
    if (callbacks.on_print) {
      callbacks.on_print();
      return;
    }
    if (!print_service) return;
    tasks.Launch([print_service, owner_win, controller]() -> Task<void> {
      try {
        (void)co_await print_service->ShowDialogAsync(
            owner_win, controller.BuildPrintableDocument(), controller.DefaultPrintOptions());
      } catch (...) {
      }
    });
  };

  Views tab_row;
  tab_row.Add(
      Row {
        OfficeIcon(IconKind::FileMenu, Color::White(), 12.0F),
        Text(Tr(strings::tab_file)).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        OfficeIcon(IconKind::ChevronDown, Color::White(), 9.0F),
      }.With(
          file_anchor,
          Frame{.height = 28.0F},
          Spacing(5.0F),
          Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
          CrossAlign(CrossAxisAlignment::Center),
          Background(pal.accent),
          CornerRadius(5.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([popup, file_anchor, pal, controller, fmt, callbacks, trigger_print,
                    l_new_w = Tr(strings::menu_file_new_word), l_new_x = Tr(strings::menu_file_new_sheet),
                    l_new_p = Tr(strings::menu_file_new_slide), l_open = Tr(strings::menu_file_open),
                    l_save = Tr(strings::menu_file_save_as), l_print = Tr(strings::menu_file_print),
                    l_para = Tr(strings::menu_file_new_para), l_clr = Tr(strings::menu_file_clear_fmt),
                    l_recalc = Tr(strings::menu_file_recalc), l_pres = Tr(strings::menu_file_present),
                    l_zoom = Tr(strings::menu_file_reset_zoom)] {
            std::vector<OfficeMenuOption> items;
            if (callbacks.on_new_document) {
              items.push_back({.label = l_new_w, .icon = IconKind::PageLayout, .on_select = [cb = callbacks.on_new_document] {
                cb(DocumentFormat::Docx);
              }});
              items.push_back({.label = l_new_x, .icon = IconKind::Grid, .on_select = [cb = callbacks.on_new_document] {
                cb(DocumentFormat::Xlsx);
              }});
              items.push_back({.label = l_new_p, .icon = IconKind::SlidePlus, .on_select = [cb = callbacks.on_new_document] {
                cb(DocumentFormat::Pptx);
              }});
              items.push_back({.is_divider = true});
            }
            if (callbacks.on_open) {
              items.push_back({.label = l_open, .shortcut = "Ctrl+O", .icon = IconKind::FileMenu, .on_select = callbacks.on_open});
            }
            if (callbacks.on_save_as) {
              items.push_back({.label = l_save, .shortcut = "Ctrl+S", .icon = IconKind::Paste, .on_select = callbacks.on_save_as});
            }
            items.push_back({.label = l_print, .shortcut = "Ctrl+P", .icon = IconKind::Printer, .on_select = trigger_print});
            items.push_back({.is_divider = true});
            if (fmt == DocumentFormat::Docx) {
              items.push_back({.label = l_para, .icon = IconKind::ParaPlus, .on_select = [controller] {
                controller.InsertParagraphAfter(controller.SelectedBlockIndex());
              }});
              items.push_back({.label = l_clr, .icon = IconKind::Brush, .on_select = [controller] {
                controller.ClearSelectedParagraphFormatting();
              }});
            } else if (fmt == DocumentFormat::Xlsx) {
              items.push_back({.label = l_recalc, .icon = IconKind::FormulaFx, .on_select = [controller] {
                controller.CommitFormulaBar(controller.ActiveFormulaBarText());
              }});
            } else if (fmt == DocumentFormat::Pptx) {
              items.push_back({.label = l_pres, .icon = IconKind::Play, .on_select = [controller] {
                controller.SetPresenting(true);
              }});
            }
            items.push_back({.label = l_zoom, .icon = IconKind::PageLayout, .on_select = [controller] {
              controller.ResetZoom();
            }});
            ShowOfficeMenuPopup(popup, file_anchor, pal, std::move(items), 232.0F);
          }));

  for (std::size_t i = 0; i < tabs.size(); ++i) {
    const bool active = (i == cur_tab);
    const bool is_contextual = (fmt == DocumentFormat::Docx && i == 5);
    tab_row.Add(
        Column {
          Column {}.With(
              Frame{.height = 2.0F},
              Background(is_contextual ? pal.accent : Color::Transparent()),
              CornerRadius(1.0F)),
          Row {
            Text(tabs[i]).Style(TextStyle{
                Font::System(12.0F).WithWeight(active || is_contextual ? FontWeight::SemiBold : FontWeight::Regular),
                active ? pal.accent_ink : (is_contextual ? pal.accent : pal.ink_secondary)}),
          }.With(
              Frame{.height = 24.0F},
              Padding(EdgeInsets::Symmetric(13.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center)),
          Column {}.With(
              Frame{.height = 2.0F},
              Background(active ? pal.accent : Color::Transparent()),
              CornerRadius(1.0F)),
        }.With(
            Frame{.height = 28.0F},
            Background(active ? pal.surface : (is_contextual ? pal.accent_soft : Color::Transparent())),
            CornerRadius(5.0F),
            CrossAlign(CrossAxisAlignment::Stretch),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([active_tab, i] { active_tab = i; }));
  }
  tab_row.Add(Spacer());

  // Elevated Floating Ribbon Card Content
  Views groups;
  if (fmt == DocumentFormat::Docx && cur_tab == 5 && word_table_selected) {
    // Contextual Word Table Tools Ribbon Tab (replaces in-page ugly blue pill bar!)
    const auto& tbl = doc->Word()->blocks[sel_block].table;
    const auto [cr, cc] = controller.SelectedTableCell();
    const bool has_hdr = !tbl.rows.empty() && tbl.rows[0].is_header_row;
    const std::string cur_cell_fill = (cr < tbl.rows.size() && cc < tbl.rows[cr].cells.size())
                                          ? tbl.rows[cr].cells[cc].background_rgb : std::string{};
    const ParagraphAlign cur_cell_align = (cr < tbl.rows.size() && cc < tbl.rows[cr].cells.size())
                                              ? tbl.rows[cr].cells[cc].align : ParagraphAlign::Left;
    const TableVerticalAlign cur_cell_valign = (cr < tbl.rows.size() && cc < tbl.rows[cr].cells.size())
                                                   ? tbl.rows[cr].cells[cc].vertical_align : TableVerticalAlign::Top;
    const bool can_merge_cells = (word_sel.in_table_cell && word_sel.anchor_block == sel_block &&
                                  word_sel.focus_block == sel_block &&
                                  (word_sel.anchor_row != word_sel.focus_row || word_sel.anchor_col != word_sel.focus_col));

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 16.0F), Tr(strings::tbl_row_above), pal, false, true,
                      [controller, sel_block, cr] { controller.InsertTableRow(sel_block, cr, false); }),
          FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 16.0F), Tr(strings::tbl_row_below), pal, false, true,
                      [controller, sel_block, cr] { controller.InsertTableRow(sel_block, cr, true); }),
          FlatToolBtn(OfficeIcon(IconKind::ColPlus, pal.accent, 16.0F), Tr(strings::tbl_col_left), pal, false, true,
                      [controller, sel_block, cc] { controller.InsertTableColumn(sel_block, cc, false); }),
          FlatToolBtn(OfficeIcon(IconKind::ColPlus, pal.accent, 16.0F), Tr(strings::tbl_col_right), pal, false, true,
                      [controller, sel_block, cc] { controller.InsertTableColumn(sel_block, cc, true); }),
          FlatToolBtn(OfficeIcon(IconKind::Table, can_merge_cells ? pal.accent : Color::Rgb(178, 185, 194), 15.0F),
                      Tr(strings::tbl_merge), pal, false, can_merge_cells,
                      [controller, sel_block] { controller.MergeSelectedTableCells(sel_block); }),
          FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 15.0F), Tr(strings::tbl_split), pal, false, true,
                      [controller, sel_block, cr, cc] { controller.SplitTableCell(sel_block, cr, cc); }),
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::tbl_del_row), pal, false, tbl.rows.size() > 1,
                      [controller, sel_block, cr] { controller.DeleteTableRow(sel_block, cr); }),
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::tbl_del_col), pal, false, tbl.ColCount() > 1,
                      [controller, sel_block, cc] { controller.DeleteTableColumn(sel_block, cc); }),
        }.With(Spacing(2.0F)),
        Tr(strings::grp_tbl_rows_cols), pal));

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::tbl_header), pal, has_hdr, true,
                      [controller, sel_block] { controller.ToggleTableHeaderRow(sel_block); }),
          FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 16.0F), Tr(strings::tbl_banded), pal, tbl.banded_rows, true,
                      [controller, sel_block] { controller.ToggleTableBandedRows(sel_block); }),
          FlatToolBtn(OfficeIcon(IconKind::Borders, pal.accent, 16.0F), Tr(strings::tbl_borders), pal,
                      tbl.border_preset == TableBorderPreset::All, true,
                      [controller, sel_block] { controller.SetTableBorderPreset(sel_block, TableBorderPreset::All); }),
          FlatToolBtn(OfficeIcon(IconKind::Borders, pal.ink_secondary, 15.0F), Tr(strings::tbl_border_threeline), pal,
                      tbl.border_preset == TableBorderPreset::ThreeLine, true,
                      [controller, sel_block] { controller.SetTableBorderPreset(sel_block, TableBorderPreset::ThreeLine); }),
          FlatToolBtn(OfficeIcon(IconKind::Borders, pal.ink_muted, 15.0F), Tr(strings::tbl_border_outer), pal,
                      tbl.border_preset == TableBorderPreset::OuterBox, true,
                      [controller, sel_block] { controller.SetTableBorderPreset(sel_block, TableBorderPreset::OuterBox); }),
          FlatToolBtn(OfficeIcon(IconKind::Close, pal.ink_muted, 14.0F), Tr(strings::tbl_border_none), pal,
                      tbl.border_preset == TableBorderPreset::None, true,
                      [controller, sel_block] { controller.SetTableBorderPreset(sel_block, TableBorderPreset::None); }),
        }.With(Spacing(2.0F)),
        Tr(strings::grp_tbl_options), pal));

    groups.Add(RibbonGroup(
        Column {
          Row {
            IconColorSplitBtn(
                IconKind::FillBucket,
                cur_cell_fill.empty() ? Color::Rgb(224, 240, 255) : ParseHexColor(cur_cell_fill, Color::Rgb(224, 240, 255)),
                pal, tbl_fill_anchor,
                [popup, tbl_fill_anchor, pal, cur_cell_fill, controller, sel_block, cr, cc,
                 clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                  ShowOfficeColorPopup(popup, tbl_fill_anchor, pal, cur_cell_fill, clr, th, st,
                                       [controller, sel_block, cr, cc](std::string hex) {
                                         controller.SetTableCellFill(sel_block, cr, cc, std::move(hex));
                                       });
                }),
            MiniIconToggle(IconKind::AlignLeft, pal, cur_cell_align == ParagraphAlign::Left || cur_cell_align == ParagraphAlign::Default,
                           true, [controller, sel_block, cr, cc] { controller.SetTableCellAlign(sel_block, cr, cc, ParagraphAlign::Left); }),
            MiniIconToggle(IconKind::AlignCenter, pal, cur_cell_align == ParagraphAlign::Center,
                           true, [controller, sel_block, cr, cc] { controller.SetTableCellAlign(sel_block, cr, cc, ParagraphAlign::Center); }),
            MiniIconToggle(IconKind::AlignRight, pal, cur_cell_align == ParagraphAlign::Right,
                           true, [controller, sel_block, cr, cc] { controller.SetTableCellAlign(sel_block, cr, cc, ParagraphAlign::Right); }),
          }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
          Row {
            MiniToggle(Tr(strings::tbl_valign_top), pal, cur_cell_valign == TableVerticalAlign::Top, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller, sel_block, cr, cc] {
                         controller.SetTableCellVerticalAlign(sel_block, cr, cc, TableVerticalAlign::Top);
                       }, 44.0F),
            MiniToggle(Tr(strings::tbl_valign_mid), pal, cur_cell_valign == TableVerticalAlign::Center, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller, sel_block, cr, cc] {
                         controller.SetTableCellVerticalAlign(sel_block, cr, cc, TableVerticalAlign::Center);
                       }, 54.0F),
            MiniToggle(Tr(strings::tbl_valign_bot), pal, cur_cell_valign == TableVerticalAlign::Bottom, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller, sel_block, cr, cc] {
                         controller.SetTableCellVerticalAlign(sel_block, cr, cc, TableVerticalAlign::Bottom);
                       }, 44.0F),
          }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(4.0F)),
        Tr(strings::grp_tbl_cell), pal));

    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 16.0F), Tr(strings::tbl_del_table), pal, false, true,
                      [controller, sel_block] {
                        controller.SelectBlock(sel_block);
                        controller.DeleteSelectedBlock();
                      }),
        },
        Tr(strings::grp_editing), pal, false));
  } else if (cur_tab == 0) {
    // Home Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Undo, can_undo ? pal.ink : Color::Rgb(178, 185, 194), 16.0F),
                      Tr(strings::btn_undo), pal, false, can_undo, [controller] { controller.Undo(); }),
          FlatToolBtn(OfficeIcon(IconKind::Redo, can_redo ? pal.ink : Color::Rgb(178, 185, 194), 16.0F),
                      Tr(strings::btn_redo), pal, false, can_redo, [controller] { controller.Redo(); }),
          FlatToolBtn(OfficeIcon(IconKind::Copy, pal.ink, 15.0F), Tr(strings::btn_copy), pal, false, true, do_copy),
          FlatToolBtn(OfficeIcon(IconKind::Paste, pal.ink, 15.0F), Tr(strings::btn_paste), pal, false, true, do_paste),
          FlatToolBtn(OfficeIcon(IconKind::Brush, has_fmt_copied ? pal.accent : pal.ink, 15.0F),
                      has_fmt_copied ? Tr(strings::btn_apply_format) : Tr(strings::btn_format_painter),
                      pal, has_fmt_copied, true,
                      [controller, has_fmt_copied] {
                        if (has_fmt_copied) controller.ApplyCopiedFormatToSelection();
                        else controller.CopyFormatFromSelection();
                      }),
        }.With(Spacing(1.0F)),
        Tr(strings::grp_clipboard), pal));

    if (fmt == DocumentFormat::Docx) {
      bool is_bold = false, is_italic = false, is_under = false, is_strike = false;
      bool is_sup = false, is_sub = false, is_ul = false, is_ol = false, is_chk = false;
      std::uint32_t heading = 0;
      ParagraphAlign p_align = ParagraphAlign::Left;
      std::string cur_color, cur_hl, cur_shade, cur_font, cur_style;
      double cur_size = 12.0;
      double cur_ls = 1.15;
      if (doc && doc->Word() && sel_block < doc->Word()->blocks.size() &&
          doc->Word()->blocks[sel_block].kind == BlockKind::Paragraph) {
        const auto& p = doc->Word()->blocks[sel_block].paragraph;
        heading = p.heading_level;
        p_align = p.align;
        cur_ls = p.line_spacing;
        cur_shade = p.shading_rgb;
        cur_style = p.style_id;
        if (p.list) {
          is_chk = (p.list->marker == "[ ]" || p.list->marker == "[x]");
          is_ol = p.list->is_ordered;
          is_ul = !p.list->is_ordered && !is_chk;
        }
        const OfficeRun r0 = controller.ActiveWordRunStyle();
        is_bold = r0.bold;
        is_italic = r0.italic;
        is_under = r0.underline;
        is_strike = r0.strikethrough;
        is_sup = r0.superscript;
        is_sub = r0.subscript;
        cur_color = r0.color_rgb;
        cur_hl = r0.highlight;
        cur_font = r0.font_family;
        if (r0.font_size_pt.has_value()) cur_size = *r0.font_size_pt;
      }
      char ls_buf[16];
      std::snprintf(ls_buf, sizeof(ls_buf), "%.2f", cur_ls);

      groups.Add(RibbonGroup(
          Column {
            Row {
              ComboBoxTrigger(FontDisplayName(cur_font, is_zh), 114.0F, pal, font_anchor,
                              [popup, font_anchor, pal, cur_font, is_zh, controller,
                               gs = Tr(strings::font_group_system), gc = Tr(strings::font_group_cjk),
                               gl = Tr(strings::font_group_latin)] {
                                ShowFontFamilyPopup(popup, font_anchor, pal, cur_font, is_zh, gs, gc, gl,
                                                    [controller](std::string fam) {
                                                      controller.SetSelectedParagraphFontFamily(std::move(fam));
                                                    });
                              }),
              ComboBoxTrigger(FormatFontSizeLabel(cur_size, is_zh), 56.0F, pal, size_anchor,
                              [popup, size_anchor, pal, cur_size, controller,
                               hc = Tr(strings::size_group_cn), hp = Tr(strings::size_group_pt)] {
                                ShowFontSizePopup(popup, size_anchor, pal, cur_size, hc, hp,
                                                  [controller](double pt) { controller.SetSelectedParagraphFontSize(pt); });
                              }),
              MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.AdjustSelectedParagraphFontSize(2.0); }, 25.0F),
              MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.AdjustSelectedParagraphFontSize(-2.0); }, 25.0F),
              MiniIconToggle(IconKind::TextCase, pal, false, true,
                             [popup, case_anchor, pal, controller,
                              lu = Tr(strings::menu_case_upper), ll = Tr(strings::menu_case_lower),
                              lt = Tr(strings::menu_case_title)] {
                               ShowOfficeMenuPopup(popup, case_anchor, pal, {
                                   {.label = lu, .on_select = [controller] { controller.TransformSelectedParagraphCase("upper"); }},
                                   {.label = ll, .on_select = [controller] { controller.TransformSelectedParagraphCase("lower"); }},
                                   {.label = lt, .on_select = [controller] { controller.TransformSelectedParagraphCase("title"); }},
                               }, 168.0F);
                             }, 24.0F).With(case_anchor),
              MiniToggle("Tx", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.ClearSelectedParagraphFormatting(); }, 23.0F),
            }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
            Row {
              MiniToggle("B", pal, is_bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.ToggleSelectedParagraphBold(); }),
              MiniToggle("I", pal, is_italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                         [controller] { controller.ToggleSelectedParagraphItalic(); }),
              MiniToggle("U", pal, is_under, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                         [controller] { controller.ToggleSelectedParagraphUnderline(); }),
              MiniToggle("S", pal, is_strike, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                         [controller] { controller.ToggleSelectedParagraphStrike(); }),
              MiniToggle("x\xC2\xB2", pal, is_sup, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.ToggleSelectedParagraphSuperscript(); }, 24.0F),
              MiniToggle("x\xE2\x82\x82", pal, is_sub, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.ToggleSelectedParagraphSubscript(); }, 24.0F),
              FontColorSplitBtn(
                  cur_color.empty() ? Color::Rgb(196, 43, 28) : ParseHexColor(cur_color, pal.ink),
                  pal, text_color_anchor,
                  [popup, text_color_anchor, pal, cur_color, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, text_color_anchor, pal, cur_color, clr, th, st,
                                         [controller](std::string hex) { controller.SetSelectedParagraphColor(std::move(hex)); });
                  }),
              IconColorSplitBtn(
                  IconKind::Highlighter,
                  cur_hl.empty() ? Color::Rgb(255, 235, 59) : ParseHexColor(cur_hl, Color::Rgb(255, 235, 59)),
                  pal, highlight_anchor,
                  [popup, highlight_anchor, pal, cur_hl, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, highlight_anchor, pal, cur_hl, clr, th, st,
                                         [controller](std::string hex) { controller.SetSelectedParagraphHighlight(std::move(hex)); });
                  }),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_font), pal));

      groups.Add(RibbonGroup(
          Column {
            Row {
              MiniIconToggle(IconKind::BulletList, pal, is_ul, true, [controller] { controller.ToggleSelectedParagraphList(false); }),
              MiniIconToggle(IconKind::NumberList, pal, is_ol, true, [controller] { controller.ToggleSelectedParagraphList(true); }),
              MiniIconToggle(IconKind::CheckList, pal, is_chk, true, [controller] { controller.ToggleSelectedParagraphChecklist(); }),
              MiniIconToggle(IconKind::IndentDec, pal, false, true, [controller] { controller.AdjustSelectedParagraphIndent(-24.0); }),
              MiniIconToggle(IconKind::IndentInc, pal, false, true, [controller] { controller.AdjustSelectedParagraphIndent(24.0); }),
              MiniToggle(Tr(strings::btn_first_indent), pal,
                         (doc && doc->Word() && sel_block < doc->Word()->blocks.size() &&
                          doc->Word()->blocks[sel_block].kind == BlockKind::Paragraph &&
                          doc->Word()->blocks[sel_block].paragraph.first_line_indent_pt > 1.0),
                         true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller, doc, sel_block] {
                           if (doc && doc->Word() && sel_block < doc->Word()->blocks.size() &&
                               doc->Word()->blocks[sel_block].kind == BlockKind::Paragraph) {
                             const auto& p = doc->Word()->blocks[sel_block].paragraph;
                             controller.SetSelectedParagraphIndent(
                                 p.indent_left_pt, p.first_line_indent_pt > 1.0 ? 0.0 : 24.0);
                           }
                         }, 54.0F),
            }.With(Spacing(2.0F)),
            Row {
              MiniIconToggle(IconKind::AlignLeft, pal, p_align == ParagraphAlign::Left || p_align == ParagraphAlign::Default,
                             true, [controller] { controller.SetSelectedParagraphAlign(ParagraphAlign::Left); }),
              MiniIconToggle(IconKind::AlignCenter, pal, p_align == ParagraphAlign::Center, true,
                             [controller] { controller.SetSelectedParagraphAlign(ParagraphAlign::Center); }),
              MiniIconToggle(IconKind::AlignRight, pal, p_align == ParagraphAlign::Right, true,
                             [controller] { controller.SetSelectedParagraphAlign(ParagraphAlign::Right); }),
              ComboBoxTrigger(ls_buf, 54.0F, pal, spacing_anchor, [popup, spacing_anchor, pal, cur_ls, controller] {
                std::vector<OfficeMenuOption> items;
                for (double sp : {1.0, 1.15, 1.5, 2.0, 2.5}) {
                  char lb[16];
                  std::snprintf(lb, sizeof(lb), "%.2f", sp);
                  items.push_back({.label = lb, .icon = IconKind::LineSpacing, .checked = std::fabs(cur_ls - sp) < 0.03,
                                   .on_select = [controller, sp] { controller.SetSelectedParagraphLineSpacing(sp); }});
                }
                ShowOfficeMenuPopup(popup, spacing_anchor, pal, std::move(items), 116.0F);
              }),
              IconColorSplitBtn(
                  IconKind::FillBucket,
                  cur_shade.empty() ? Color::Rgb(224, 240, 255) : ParseHexColor(cur_shade, Color::Rgb(224, 240, 255)),
                  pal, shading_anchor,
                  [popup, shading_anchor, pal, cur_shade, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, shading_anchor, pal, cur_shade, clr, th, st,
                                         [controller](std::string hex) { controller.SetSelectedParagraphShading(std::move(hex)); });
                  }),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_paragraph), pal));

      // Sunken Office Style Gallery Well
      groups.Add(RibbonGroup(
          Row {
            StyleCard("AaBb", Tr(strings::style_normal), 12.5F, FontWeight::Regular, FontSlant::Normal, pal.ink,
                      heading == 0 && cur_style != "Quote" && cur_style != "Code", pal,
                      [controller] { controller.SetSelectedParagraphHeading(0); }),
            StyleCard("AaBb", Tr(strings::style_h1), 14.0F, FontWeight::Bold, FontSlant::Normal, pal.accent_ink,
                      heading == 1, pal, [controller] { controller.SetSelectedParagraphHeading(1); }),
            StyleCard("AaBb", Tr(strings::style_h2), 13.0F, FontWeight::SemiBold, FontSlant::Normal, pal.accent_ink,
                      heading == 2, pal, [controller] { controller.SetSelectedParagraphHeading(2); }),
            StyleCard("AaBb", Tr(strings::style_h3), 12.0F, FontWeight::SemiBold, FontSlant::Normal, pal.ink,
                      heading == 3, pal, [controller] { controller.SetSelectedParagraphHeading(3); }),
            StyleCard("\"Aa\"", Tr(strings::style_quote), 12.0F, FontWeight::Regular, FontSlant::Italic, pal.ink_secondary,
                      cur_style == "Quote", pal, [controller] { controller.SetSelectedParagraphQuoteStyle(); }),
            StyleCard("</>", Tr(strings::style_code), 11.5F, FontWeight::Medium, FontSlant::Normal, pal.accent,
                      cur_style == "Code", pal, [controller] { controller.SetSelectedParagraphCodeStyle(); }),
          }.With(Spacing(3.0F), Padding(3.0F), Background(pal.surface_alt), Border(pal.hairline, 1.0F), CornerRadius(6.0F)),
          Tr(strings::grp_styles), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::ParaPlus, pal.accent, 16.0F), Tr(strings::btn_para), pal, false, true,
                        [controller] { controller.InsertParagraphAfter(controller.SelectedBlockIndex()); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_delete), pal, false, true,
                        [controller] { controller.DeleteSelectedBlock(); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_editing), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      bool cell_bold = false, cell_italic = false, cell_under = false, cell_wrap = false;
      std::string cell_fill, cell_text_col, cell_font;
      double cell_size = 12.0;
      ParagraphAlign cell_align = ParagraphAlign::Default;
      if (doc && doc->WorkbookData() && controller.ActiveSheetIndex() < doc->WorkbookData()->sheets.size()) {
        const auto sel = controller.ActiveCellSelection();
        if (const OfficeCell* c = doc->WorkbookData()->sheets[controller.ActiveSheetIndex()].CellAt(sel.anchor_row, sel.anchor_col)) {
          cell_bold = c->bold;
          cell_italic = c->italic;
          cell_under = c->underline;
          cell_wrap = c->wrap_text;
          cell_fill = c->fill_rgb;
          cell_text_col = c->text_rgb;
          cell_align = c->align;
          cell_font = c->font_family;
          if (c->font_size_pt.has_value()) cell_size = *c->font_size_pt;
        }
      }

      groups.Add(RibbonGroup(
          Column {
            Row {
              ComboBoxTrigger(FontDisplayName(cell_font, is_zh), 110.0F, pal, font_anchor,
                              [popup, font_anchor, pal, cell_font, is_zh, controller,
                               gs = Tr(strings::font_group_system), gc = Tr(strings::font_group_cjk),
                               gl = Tr(strings::font_group_latin)] {
                                ShowFontFamilyPopup(popup, font_anchor, pal, cell_font, is_zh, gs, gc, gl,
                                                    [controller](std::string fam) {
                                                      controller.SetActiveCellFontFamily(std::move(fam));
                                                    });
                              }),
              ComboBoxTrigger(FormatFontSizeLabel(cell_size, is_zh), 54.0F, pal, size_anchor,
                              [popup, size_anchor, pal, cell_size, controller,
                               hc = Tr(strings::size_group_cn), hp = Tr(strings::size_group_pt)] {
                                ShowFontSizePopup(popup, size_anchor, pal, cell_size, hc, hp,
                                                  [controller](double pt) { controller.SetActiveCellFontSize(pt); });
                              }),
              MiniIconToggle(IconKind::WrapText, pal, cell_wrap, true,
                             [controller] { controller.ToggleActiveCellWrapText(); }, 25.0F),
            }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
            Row {
              MiniToggle("B", pal, cell_bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.ToggleActiveCellBold(); }),
              MiniToggle("I", pal, cell_italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                         [controller] { controller.ToggleActiveCellItalic(); }),
              MiniToggle("U", pal, cell_under, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                         [controller] { controller.ToggleActiveCellUnderline(); }),
              IconColorSplitBtn(
                  IconKind::FillBucket,
                  cell_fill.empty() ? Color::Rgb(220, 244, 229) : ParseHexColor(cell_fill, Color::White()),
                  pal, cell_fill_anchor,
                  [popup, cell_fill_anchor, pal, cell_fill, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, cell_fill_anchor, pal, cell_fill, clr, th, st,
                                         [controller](std::string hex) { controller.SetActiveCellFillColor(std::move(hex)); });
                  }),
              FontColorSplitBtn(
                  cell_text_col.empty() ? pal.accent : ParseHexColor(cell_text_col, pal.ink),
                  pal, cell_text_anchor,
                  [popup, cell_text_anchor, pal, cell_text_col, controller,
                   clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                    ShowOfficeColorPopup(popup, cell_text_anchor, pal, cell_text_col, clr, th, st,
                                         [controller](std::string hex) { controller.SetActiveCellTextColor(std::move(hex)); });
                  }),
              MiniIconToggle(IconKind::AlignLeft, pal, cell_align == ParagraphAlign::Left, true,
                             [controller] { controller.SetActiveCellAlign(ParagraphAlign::Left); }, 22.0F),
              MiniIconToggle(IconKind::AlignCenter, pal, cell_align == ParagraphAlign::Center, true,
                             [controller] { controller.SetActiveCellAlign(ParagraphAlign::Center); }, 22.0F),
              MiniIconToggle(IconKind::AlignRight, pal, cell_align == ParagraphAlign::Right, true,
                             [controller] { controller.SetActiveCellAlign(ParagraphAlign::Right); }, 22.0F),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_font_fill), pal));

      groups.Add(RibbonGroup(
          Column {
            ComboBoxTrigger(Tr(strings::menu_num_general), 108.0F, pal, num_fmt_anchor,
                            [popup, num_fmt_anchor, pal, controller,
                             l_gen = Tr(strings::menu_num_general), l_usd = Tr(strings::menu_num_usd),
                             l_cny = Tr(strings::menu_num_cny), l_pct = Tr(strings::menu_num_percent),
                             l_com = Tr(strings::menu_num_comma), l_f2 = Tr(strings::menu_num_fixed2)] {
                              ShowOfficeMenuPopup(popup, num_fmt_anchor, pal, {
                                  {.label = l_gen, .on_select = [controller] { controller.FormatActiveCellNumber("general"); }},
                                  {.label = l_usd, .on_select = [controller] { controller.FormatActiveCellNumber("currency"); }},
                                  {.label = l_cny, .on_select = [controller] { controller.FormatActiveCellNumber("cny"); }},
                                  {.label = l_pct, .on_select = [controller] { controller.FormatActiveCellNumber("percent"); }},
                                  {.label = l_com, .on_select = [controller] { controller.FormatActiveCellNumber("comma"); }},
                                  {.label = l_f2, .on_select = [controller] { controller.FormatActiveCellNumber("fixed2"); }},
                              }, 148.0F);
                            }),
            Row {
              MiniToggle("$", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.FormatActiveCellNumber("currency"); }, 24.0F),
              MiniToggle("\xC2\xA5", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.FormatActiveCellNumber("cny"); }, 24.0F),
              MiniToggle("%", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.FormatActiveCellNumber("percent"); }, 24.0F),
              MiniToggle(",", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.FormatActiveCellNumber("comma"); }, 24.0F),
            }.With(Spacing(3.0F)),
          }.With(Spacing(4.0F)),
          Tr(strings::grp_number), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::CellStyles, pal.accent, 16.0F), Tr(strings::btn_cell_styles), pal, false, true,
                        [popup, cell_style_anchor, pal, controller,
                         l0 = Tr(strings::cell_style_normal), l1 = Tr(strings::cell_style_good),
                         l2 = Tr(strings::cell_style_bad), l3 = Tr(strings::cell_style_neutral),
                         l4 = Tr(strings::cell_style_accent), l5 = Tr(strings::cell_style_total),
                         l6 = Tr(strings::cell_style_heading)] {
                          ShowCellStylePopup(popup, cell_style_anchor, pal, {l0, l1, l2, l3, l4, l5, l6},
                                             [controller](std::string pr) { controller.ApplyActiveCellStylePreset(pr); });
                        }, true).With(cell_style_anchor),
          },
          Tr(strings::grp_cell_styles), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 16.0F), Tr(strings::btn_ins_row), pal, false, true,
                        [controller] { controller.InsertRowAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::ColPlus, pal.accent, 16.0F), Tr(strings::btn_ins_col), pal, false, true,
                        [controller] { controller.InsertColumnAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_del_row), pal, false, true,
                        [controller] { controller.DeleteRowAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_del_col), pal, false, true,
                        [controller] { controller.DeleteColumnAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::Close, pal.ink_secondary, 15.0F), Tr(strings::btn_clear), pal, false, true,
                        [controller] { controller.ClearActiveCell(); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_cells), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.accent, 16.0F), Tr(strings::btn_autosum), pal, false, true,
                        [popup, autosum_anchor, pal, controller] {
                          ShowOfficeMenuPopup(popup, autosum_anchor, pal, {
                              {.label = "SUM", .icon = IconKind::AutoSum, .on_select = [controller] { controller.InsertFunctionAtActiveCell("SUM"); }},
                              {.label = "AVERAGE", .icon = IconKind::AutoSum, .on_select = [controller] { controller.InsertFunctionAtActiveCell("AVERAGE"); }},
                              {.label = "COUNT", .icon = IconKind::AutoSum, .on_select = [controller] { controller.InsertFunctionAtActiveCell("COUNT"); }},
                              {.label = "MIN", .icon = IconKind::AutoSum, .on_select = [controller] { controller.InsertFunctionAtActiveCell("MIN"); }},
                              {.label = "MAX", .icon = IconKind::AutoSum, .on_select = [controller] { controller.InsertFunctionAtActiveCell("MAX"); }},
                          }, 136.0F);
                        }, true).With(autosum_anchor),
            FlatToolBtn(OfficeIcon(IconKind::SortAsc, pal.ink, 16.0F), Tr(strings::btn_sort_az), pal, false, true,
                        [controller] { controller.SortActiveSheetByColumn(true); }),
            FlatToolBtn(OfficeIcon(IconKind::SortDesc, pal.ink, 16.0F), Tr(strings::btn_sort_za), pal, false, true,
                        [controller] { controller.SortActiveSheetByColumn(false); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_editing), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      std::string cur_layout;
      if (doc && doc->PresentationData() && controller.ActiveSlideIndex() < doc->PresentationData()->slides.size()) {
        cur_layout = doc->PresentationData()->slides[controller.ActiveSlideIndex()].layout_name;
      }
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SlidePlus, pal.accent, 16.0F), Tr(strings::btn_new_slide), pal, false, true,
                        [controller] { controller.AddSlide("New Slide", "Click to add slide content"); }),
            FlatToolBtn(OfficeIcon(IconKind::Duplicate, pal.ink_secondary, 15.0F), Tr(strings::btn_duplicate), pal, false, true,
                        [controller] { controller.DuplicateActiveSlide(); }),
            FlatToolBtn(OfficeIcon(IconKind::ArrowUp, pal.ink, 15.0F), Tr(strings::btn_move_up), pal, false, true,
                        [controller] { controller.MoveActiveSlide(-1); }),
            FlatToolBtn(OfficeIcon(IconKind::ArrowDown, pal.ink, 15.0F), Tr(strings::btn_move_down), pal, false, true,
                        [controller] { controller.MoveActiveSlide(1); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_delete), pal, false, true,
                        [controller] { controller.DeleteActiveSlide(); }),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_slides), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), Tr(strings::grp_slide_layout), pal, false, true,
                        [popup, slide_layout_anchor, pal, cur_layout, controller,
                         l0 = Tr(strings::layout_title), l1 = Tr(strings::layout_content),
                         l2 = Tr(strings::layout_two_col), l3 = Tr(strings::layout_section),
                         l4 = Tr(strings::layout_media), l5 = Tr(strings::layout_blank)] {
                          ShowSlideLayoutPopup(popup, slide_layout_anchor, pal, cur_layout, {l0, l1, l2, l3, l4, l5},
                                               [controller](std::string l) { controller.SetActiveSlideLayout(std::move(l)); });
                        }, true).With(slide_layout_anchor),
          },
          Tr(strings::grp_slide_layout), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.accent, 16.0F), Tr(strings::btn_textbox), pal, false, true,
                        [controller] { controller.AddTextBoxToActiveSlide("Key insight callout"); }),
            FlatToolBtn(OfficeIcon(IconKind::Picture, pal.accent, 16.0F), Tr(strings::btn_picture), pal, false, true,
                        open_picture_popup, true).With(picture_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Video, pal.accent, 16.0F), Tr(strings::btn_video), pal, false, true,
                        open_video_popup, true).With(video_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_table), pal, false, true,
                        [popup, table_anchor, pal, controller] {
                          popup.Show(table_anchor, [pal, controller](PopupContext ctx) {
                            return TableGridPickerBody(ctx, pal, [controller](std::size_t r, std::size_t c) {
                              controller.AddTableToActiveSlide(r, c);
                            });
                          }, {.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(table_anchor),
          }.With(Spacing(1.0F)),
          Tr(strings::grp_slide_insert), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Notes, pal.accent, 16.0F), Tr(strings::btn_notes), pal,
                        controller.ShowSpeakerNotes(), true,
                        [controller] { controller.SetShowSpeakerNotes(!controller.ShowSpeakerNotes()); }),
            FlatToolBtn(OfficeIcon(IconKind::Play, pal.accent, 16.0F), Tr(strings::btn_present), pal,
                        controller.IsPresenting(), true,
                        [controller] { controller.SetPresenting(!controller.IsPresenting()); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_slide_show), pal, false));
    }
  } else if (cur_tab == 1) {
    // Insert Tab
    if (fmt == DocumentFormat::Docx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::ParaPlus, pal.accent, 16.0F), Tr(strings::btn_para), pal, false, true,
                        [controller] { controller.InsertParagraphAfter(controller.SelectedBlockIndex()); }),
            FlatToolBtn(OfficeIcon(IconKind::PageBreak, pal.ink, 16.0F), Tr(strings::btn_page_break), pal, false, true,
                        [controller] { controller.InsertPageBreak(); }),
            FlatToolBtn(OfficeIcon(IconKind::Divider, pal.ink, 16.0F), Tr(strings::btn_hr), pal, false, true,
                        [controller] { controller.InsertHorizontalRule(); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_pages), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_table), pal, false, true,
                        [popup, table_anchor, pal, controller] {
                          popup.Show(table_anchor, [pal, controller](PopupContext ctx) {
                            return TableGridPickerBody(ctx, pal, [controller](std::size_t r, std::size_t c) {
                              controller.InsertTable(r, c);
                            });
                          }, {.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(table_anchor),
          },
          Tr(strings::grp_tables), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Picture, pal.accent, 16.0F), Tr(strings::btn_picture), pal, false, true,
                        open_picture_popup, true).With(picture_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Video, pal.accent, 16.0F), Tr(strings::btn_video), pal, false, true,
                        open_video_popup, true).With(video_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Chart, pal.accent, 16.0F), Tr(strings::btn_chart), pal, false, true,
                        [popup, chart_anchor, pal, controller,
                         l_bar = Tr(strings::btn_bar_chart), l_line = Tr(strings::btn_line_chart),
                         l_pie = Tr(strings::btn_pie_chart)] {
                          ShowOfficeMenuPopup(popup, chart_anchor, pal, {
                              {.label = l_bar, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.InsertChart(ChartKind::Bar, "Q1-Q4", {"Q1", "Q2", "Q3", "Q4"}, {128, 156, 184, 248});
                              }},
                              {.label = l_line, .icon = IconKind::Chart, .on_select = [controller] {
                                controller.InsertChart(ChartKind::Line, "Trend", {"Jan", "Feb", "Mar", "Apr", "May"}, {42, 55, 63, 78, 95});
                              }},
                              {.label = l_pie, .icon = IconKind::Palette, .on_select = [controller] {
                                controller.InsertChart(ChartKind::Pie, "Mix", {"APAC", "EMEA", "Americas"}, {156, 112, 248});
                              }},
                          }, 148.0F);
                        }, true).With(chart_anchor),
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.accent, 16.0F), Tr(strings::btn_textbox), pal, false, true,
                        [controller] { controller.InsertTextBox("Highlight callout note"); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_media), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Link, pal.accent, 16.0F), Tr(strings::btn_hyperlink), pal, false, true,
                        [popup, link_anchor, pal, controller] {
                          const OfficeRun run_st = controller.ActiveWordRunStyle();
                          const std::string cur_txt = controller.ActiveWordSelection().HasRange()
                                                          ? controller.CopySelectionText() : std::string{};
                          popup.Show(link_anchor, [controller, pal, u = run_st.hyperlink, l = cur_txt](PopupContext ctx) -> View {
                            return OfficePopoverShell(HyperlinkPopoverBody(controller, pal, ctx, u, l), 276.0F, pal);
                          }, PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(link_anchor),
            FlatToolBtn(OfficeIcon(IconKind::HeaderFooter, pal.ink, 16.0F), Tr(strings::btn_header_footer), pal, false, true,
                        [popup, hf_anchor, pal, controller, doc,
                         l_hdr = Tr(strings::menu_toggle_header), l_ftr = Tr(strings::menu_toggle_footer),
                         l_pg = Tr(strings::menu_toggle_pagenum)] {
                          const std::string cur_h = (doc && doc->Word()) ? doc->Word()->header_text : "";
                          const std::string cur_f = (doc && doc->Word()) ? doc->Word()->footer_text : "";
                          const bool cur_p = (doc && doc->Word()) ? doc->Word()->show_page_numbers : true;
                          ShowOfficeMenuPopup(popup, hf_anchor, pal, {
                              {.label = l_hdr, .icon = IconKind::HeaderFooter, .checked = !cur_h.empty(), .on_select = [controller, cur_h, cur_f, cur_p] {
                                controller.SetWordHeaderFooter(cur_h.empty() ? "HuxerUI WPS Document" : "", cur_f, cur_p);
                              }},
                              {.label = l_ftr, .icon = IconKind::HeaderFooter, .checked = !cur_f.empty(), .on_select = [controller, cur_h, cur_f, cur_p] {
                                controller.SetWordHeaderFooter(cur_h, cur_f.empty() ? "Internal Review" : "", cur_p);
                              }},
                              {.label = l_pg, .checked = cur_p, .on_select = [controller, cur_h, cur_f, cur_p] {
                                controller.SetWordHeaderFooter(cur_h, cur_f, !cur_p);
                              }},
                          }, 200.0F);
                        }, true).With(hf_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_comment), pal, false, true,
                        [controller] { controller.AddWordComment("Reviewer", "Please review this section."); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_links_header), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SheetPlus, pal.accent, 16.0F), Tr(strings::btn_new_sheet), pal, false, true,
                        [controller, doc] {
                          const std::size_t n = (doc && doc->WorkbookData()) ? doc->WorkbookData()->sheets.size() + 1 : 2;
                          controller.AddSheet("Sheet " + std::to_string(n));
                        }),
            FlatToolBtn(OfficeIcon(IconKind::Duplicate, pal.ink, 15.0F), Tr(strings::btn_dup_sheet), pal, false, true,
                        [controller] { controller.DuplicateActiveSheet(); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 15.0F), Tr(strings::btn_del_sheet), pal, false, true,
                        [controller] { controller.DeleteActiveSheet(); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_sheets), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Chart, pal.accent, 16.0F), Tr(strings::btn_bar_chart), pal, false, true,
                        [controller] { controller.InsertChartFromSelection(ChartKind::Bar); }),
            FlatToolBtn(OfficeIcon(IconKind::Chart, Color::Rgb(43, 87, 154), 16.0F), Tr(strings::btn_line_chart), pal, false, true,
                        [controller] { controller.InsertChartFromSelection(ChartKind::Line); }),
            FlatToolBtn(OfficeIcon(IconKind::Palette, Color::Rgb(210, 71, 38), 16.0F), Tr(strings::btn_pie_chart), pal, false, true,
                        [controller] { controller.InsertChartFromSelection(ChartKind::Pie); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_charts), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SlidePlus, pal.accent, 16.0F), Tr(strings::btn_new_slide), pal, false, true,
                        [controller] { controller.AddSlide("New Slide", "Click to edit slide content"); }),
            FlatToolBtn(OfficeIcon(IconKind::Picture, pal.accent, 16.0F), Tr(strings::btn_picture), pal, false, true,
                        open_picture_popup, true).With(picture_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Video, pal.accent, 16.0F), Tr(strings::btn_video), pal, false, true,
                        open_video_popup, true).With(video_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Chart, pal.accent, 16.0F), Tr(strings::btn_chart), pal, false, true,
                        [popup, chart_anchor, pal, controller,
                         l_bar = Tr(strings::btn_bar_chart), l_line = Tr(strings::btn_line_chart),
                         l_pie = Tr(strings::btn_pie_chart)] {
                          ShowOfficeMenuPopup(popup, chart_anchor, pal, {
                              {.label = l_bar, .icon = IconKind::Chart, .on_select = [controller] { controller.AddChartToActiveSlide(ChartKind::Bar, "Growth"); }},
                              {.label = l_line, .icon = IconKind::Chart, .on_select = [controller] { controller.AddChartToActiveSlide(ChartKind::Line, "Trend"); }},
                              {.label = l_pie, .icon = IconKind::Palette, .on_select = [controller] { controller.AddChartToActiveSlide(ChartKind::Pie, "Share"); }},
                          }, 144.0F);
                        }, true).With(chart_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 16.0F), Tr(strings::btn_table), pal, false, true,
                        [popup, table_anchor, pal, controller] {
                          popup.Show(table_anchor, [pal, controller](PopupContext ctx) {
                            return TableGridPickerBody(ctx, pal, [controller](std::size_t r, std::size_t c) {
                              controller.AddTableToActiveSlide(r, c);
                            });
                          }, {.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
                        }, true).With(table_anchor),
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.ink, 16.0F), Tr(strings::btn_textbox), pal, false, true,
                        [controller] { controller.AddTextBoxToActiveSlide("Callout annotation"); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_slide_insert), pal, false));
    }
  } else if (cur_tab == 2) {
    // Tab 2: Word=Layout, Excel=Formulas, PPT=Design
    if (fmt == DocumentFormat::Docx) {
      const double cur_ml = (doc && doc->Word() && !doc->Word()->sections.empty()) ? doc->Word()->sections.front().margin_left_pt : 90.0;
      const double cur_pw = (doc && doc->Word() && !doc->Word()->sections.empty()) ? doc->Word()->sections.front().width_pt : 595.3;
      const bool cur_land = (doc && doc->Word() && !doc->Word()->sections.empty()) ? doc->Word()->sections.front().landscape : false;
      const std::string cur_wm = (doc && doc->Word()) ? doc->Word()->watermark_text : "";
      const std::string cur_pc = (doc && doc->Word()) ? doc->Word()->page_color_rgb : "";

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Margins, pal.accent, 16.0F), Tr(strings::btn_margins), pal, false, true,
                        [popup, margin_anchor, pal, cur_ml, controller,
                         l_n = Tr(strings::menu_margin_normal), s_n = Tr(strings::menu_margin_normal_sub),
                         l_nar = Tr(strings::menu_margin_narrow), s_nar = Tr(strings::menu_margin_narrow_sub),
                         l_w = Tr(strings::menu_margin_wide), s_w = Tr(strings::menu_margin_wide_sub)] {
                          ShowOfficeMenuPopup(popup, margin_anchor, pal, {
                              {.label = l_n, .subtitle = s_n, .icon = IconKind::Margins, .checked = std::fabs(cur_ml - 90.0) < 5.0,
                               .on_select = [controller] { controller.SetWordPageMargins(90.0, 72.0); }},
                              {.label = l_nar, .subtitle = s_nar, .icon = IconKind::Margins, .checked = cur_ml < 50.0,
                               .on_select = [controller] { controller.SetWordPageMargins(36.0, 36.0); }},
                              {.label = l_w, .subtitle = s_w, .icon = IconKind::Margins, .checked = cur_ml > 105.0,
                               .on_select = [controller] { controller.SetWordPageMargins(120.0, 84.0); }},
                          }, 236.0F);
                        }, true).With(margin_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Orient, pal.accent, 16.0F), Tr(strings::btn_orientation), pal, false, true,
                        [popup, orient_anchor, pal, cur_land, controller,
                         l_p = Tr(strings::menu_portrait), l_l = Tr(strings::menu_landscape)] {
                          ShowOfficeMenuPopup(popup, orient_anchor, pal, {
                              {.label = l_p, .icon = IconKind::PageLayout, .checked = !cur_land,
                               .on_select = [controller, cur_land] { if (cur_land) controller.ToggleWordPageOrientation(); }},
                              {.label = l_l, .icon = IconKind::Orient, .checked = cur_land,
                               .on_select = [controller, cur_land] { if (!cur_land) controller.ToggleWordPageOrientation(); }},
                          }, 148.0F);
                        }, true).With(orient_anchor),
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.ink, 16.0F), Tr(strings::btn_size), pal, false, true,
                        [popup, page_size_anchor, pal, cur_pw, controller,
                         l_a4 = Tr(strings::menu_size_a4), s_a4 = Tr(strings::menu_size_a4_sub),
                         l_lt = Tr(strings::menu_size_letter), s_lt = Tr(strings::menu_size_letter_sub),
                         l_a3 = Tr(strings::menu_size_a3), s_a3 = Tr(strings::menu_size_a3_sub)] {
                          ShowOfficeMenuPopup(popup, page_size_anchor, pal, {
                              {.label = l_a4, .subtitle = s_a4, .icon = IconKind::PageLayout, .checked = std::fabs(cur_pw - 595.3) < 6.0,
                               .on_select = [controller] { controller.SetWordPageSize(595.3, 841.9); }},
                              {.label = l_lt, .subtitle = s_lt, .icon = IconKind::PageLayout, .checked = std::fabs(cur_pw - 612.0) < 6.0,
                               .on_select = [controller] { controller.SetWordPageSize(612.0, 792.0); }},
                              {.label = l_a3, .subtitle = s_a3, .icon = IconKind::PageLayout, .checked = cur_pw > 800.0,
                               .on_select = [controller] { controller.SetWordPageSize(841.9, 1190.6); }},
                          }, 200.0F);
                        }, true).With(page_size_anchor),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_page_setup), pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Watermark, pal.accent, 16.0F), Tr(strings::btn_watermark), pal,
                        !cur_wm.empty(), true,
                        [popup, watermark_anchor, pal, cur_wm, controller,
                         l_none = Tr(strings::menu_no_watermark), l_conf = Tr(strings::menu_wm_confidential),
                         l_draft = Tr(strings::menu_wm_draft), l_samp = Tr(strings::menu_wm_sample)] {
                          ShowOfficeMenuPopup(popup, watermark_anchor, pal, {
                              {.label = l_none, .checked = cur_wm.empty(), .on_select = [controller] { controller.SetWordWatermark(""); }},
                              {.is_divider = true},
                              {.label = l_conf, .icon = IconKind::Watermark, .checked = cur_wm == l_conf,
                               .on_select = [controller, l_conf] { controller.SetWordWatermark(l_conf); }},
                              {.label = l_draft, .icon = IconKind::Watermark, .checked = cur_wm == l_draft,
                               .on_select = [controller, l_draft] { controller.SetWordWatermark(l_draft); }},
                              {.label = l_samp, .icon = IconKind::Watermark, .checked = cur_wm == l_samp,
                               .on_select = [controller, l_samp] { controller.SetWordWatermark(l_samp); }},
                          }, 172.0F);
                        }, true).With(watermark_anchor),
            FlatToolBtn(OfficeIcon(IconKind::Palette, pal.accent, 16.0F), Tr(strings::btn_page_color), pal,
                        !cur_pc.empty(), true,
                        [popup, page_color_anchor, pal, cur_pc, controller,
                         clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                          ShowOfficeColorPopup(popup, page_color_anchor, pal, cur_pc, clr, th, st,
                                               [controller](std::string hex) { controller.SetWordPageColor(std::move(hex)); });
                        }, true).With(page_color_anchor),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_page_bg), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.accent, 16.0F), "SUM", pal, false, true,
                        [controller] { controller.InsertFunctionAtActiveCell("SUM"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "AVERAGE", pal, false, true,
                        [controller] { controller.InsertFunctionAtActiveCell("AVERAGE"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "COUNT", pal, false, true,
                        [controller] { controller.InsertFunctionAtActiveCell("COUNT"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "MIN", pal, false, true,
                        [controller] { controller.InsertFunctionAtActiveCell("MIN"); }),
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.ink, 16.0F), "MAX", pal, false, true,
                        [controller] { controller.InsertFunctionAtActiveCell("MAX"); }),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_function_lib), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::FormulaFx, pal.accent, 16.0F), Tr(strings::btn_show_formulas), pal,
                        controller.ShowFormulas(), true,
                        [controller] { controller.SetShowFormulas(!controller.ShowFormulas()); }),
          },
          Tr(strings::grp_formula_audit), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      const std::string cur_theme = controller.PresentationTheme();
      const std::string cur_sbg = (doc && doc->PresentationData() && controller.ActiveSlideIndex() < doc->PresentationData()->slides.size())
                                      ? doc->PresentationData()->slides[controller.ActiveSlideIndex()].background_rgb : "";
      Views theme_cards;
      for (const char* tid : {"wps_coral", "office_blue", "emerald", "midnight", "royal", "minimal"}) {
        const SlideVisualTheme t = ResolveSlideTheme(tid);
        const bool sel = (cur_theme == t.id);
        theme_cards.Add(
            Column {
              Column {
                Column {}.With(Frame{.height = 5.0F}, Background(t.stripe)),
                Text("Aa").Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Bold), t.title_ink})
                    .With(Padding(EdgeInsets::Symmetric(6.0F, 3.0F))),
              }.With(
                  Frame{.width = 66.0F, .height = 36.0F},
                  Background(t.slide_bg),
                  Border(sel ? pal.accent : pal.border_strong, sel ? 2.0F : 1.0F),
                  CornerRadius(4.0F),
                  CrossAlign(CrossAxisAlignment::Stretch)),
              Text(is_zh ? t.name_zh : t.name_en)
                  .Style(TextStyle{Font::System(9.5F), sel ? pal.accent_ink : pal.ink_secondary}),
            }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
                .OnClick([controller, id = t.id] { controller.SetPresentationTheme(id); }));
      }
      groups.Add(RibbonGroup(Row { std::move(theme_cards) }.With(Spacing(6.0F)), Tr(strings::grp_themes), pal));

      const bool is_wide = (!doc || !doc->PresentationData() || doc->PresentationData()->slide_width_pt > 800.0);
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Orient, pal.accent, 16.0F), Tr(strings::btn_widescreen), pal, is_wide, true,
                        [controller] { controller.SetPresentationAspectRatio(true); }),
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.ink, 16.0F), Tr(strings::btn_standard), pal, !is_wide, true,
                        [controller] { controller.SetPresentationAspectRatio(false); }),
            FlatToolBtn(OfficeIcon(IconKind::Palette, pal.accent, 16.0F), Tr(strings::btn_slide_bg), pal, !cur_sbg.empty(), true,
                        [popup, slide_bg_anchor, pal, cur_sbg, controller,
                         clr = Tr(strings::menu_auto_color), th = Tr(strings::color_theme), st = Tr(strings::color_standard)] {
                          ShowOfficeColorPopup(popup, slide_bg_anchor, pal, cur_sbg, clr, th, st,
                                               [controller](std::string hex) { controller.SetActiveSlideBackground(std::move(hex)); });
                        }, true).With(slide_bg_anchor),
          }.With(Spacing(2.0F)),
          Tr(strings::grp_slide_setup), pal, false));
    }
  } else if (cur_tab == 3) {
    // Tab 3: Word=Review, Excel=Data, PPT=Transitions
    if (fmt == DocumentFormat::Docx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::TrackEdit, pal.accent, 16.0F), Tr(strings::btn_track_changes), pal,
                        controller.TrackChangesRecording(), true,
                        [controller] { controller.SetTrackChangesRecording(!controller.TrackChangesRecording()); }),
            FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_show_markup), pal,
                        controller.ShowTrackedChanges(), true,
                        [controller] { controller.SetShowTrackedChanges(!controller.ShowTrackedChanges()); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_tracking), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Check, Color::Rgb(33, 115, 70), 16.0F), Tr(strings::btn_accept_all), pal,
                        false, true, [controller] { controller.AcceptAllTrackedChanges(); }),
            FlatToolBtn(OfficeIcon(IconKind::Close, pal.danger, 16.0F), Tr(strings::btn_reject_all), pal,
                        false, true, [controller] { controller.RejectAllTrackedChanges(); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_changes), pal));
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Comment, pal.accent, 16.0F), Tr(strings::btn_comment), pal,
                        false, true, [controller] { controller.AddWordComment("Reviewer", "Looks good!"); }),
          },
          Tr(strings::grp_comments), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SortAsc, pal.accent, 16.0F), Tr(strings::btn_sort_az), pal, false, true,
                        [controller] { controller.SortActiveSheetByColumn(true); }),
            FlatToolBtn(OfficeIcon(IconKind::SortDesc, pal.accent, 16.0F), Tr(strings::btn_sort_za), pal, false, true,
                        [controller] { controller.SortActiveSheetByColumn(false); }),
            FlatToolBtn(OfficeIcon(IconKind::Dedup, pal.ink, 16.0F), Tr(strings::btn_dedup), pal, false, true,
                        [controller] { controller.RemoveDuplicateRows(); }),
            FlatToolBtn(OfficeIcon(IconKind::Freeze, pal.accent, 16.0F), Tr(strings::btn_freeze), pal,
                        controller.IsTopRowFrozen(), true, [controller] { controller.ToggleFreezeTopRow(); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_sort_data), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      std::string cur_tr = "none";
      if (doc && doc->PresentationData() && controller.ActiveSlideIndex() < doc->PresentationData()->slides.size()) {
        cur_tr = doc->PresentationData()->slides[controller.ActiveSlideIndex()].transition;
      }
      struct TrOpt { const char* id; StringResource label; };
      const std::array<TrOpt, 5> opts = {{
          {"none", strings::menu_trans_none},
          {"fade", strings::menu_trans_fade},
          {"push", strings::menu_trans_push},
          {"wipe", strings::menu_trans_wipe},
          {"zoom", strings::menu_trans_zoom},
      }};
      Views tr_btns;
      for (const auto& o : opts) {
        tr_btns.Add(FlatToolBtn(OfficeIcon(IconKind::Sparkle, cur_tr == o.id ? pal.accent : pal.ink_secondary, 16.0F),
                                Tr(o.label), pal, cur_tr == o.id, true,
                                [controller, id = std::string(o.id)] { controller.SetActiveSlideTransition(id); }));
      }
      groups.Add(RibbonGroup(Row { std::move(tr_btns) }.With(Spacing(4.0F)), Tr(strings::grp_transition), pal, false));
    }
  } else if (fmt == DocumentFormat::Pptx && cur_tab == 4) {
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Play, pal.accent, 17.0F), Tr(strings::btn_from_start), pal,
                      controller.IsPresenting(), true,
                      [controller] {
                        controller.SetActiveSlide(0);
                        controller.SetPresenting(true);
                      }),
          FlatToolBtn(OfficeIcon(IconKind::Play, pal.ink, 17.0F), Tr(strings::btn_from_current), pal,
                      controller.IsPresenting(), true,
                      [controller] { controller.SetPresenting(true); }),
        }.With(Spacing(6.0F)),
        Tr(strings::grp_slide_show), pal, false));
  } else {
    // View Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::ZoomMinus, pal.ink, 16.0F), Tr(strings::btn_zoom_out), pal, false, true,
                      [controller] { controller.ZoomOut(); }),
          FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), "100%", pal,
                      std::fabs(controller.Zoom() - 1.0F) < 0.02F, true,
                      [controller] { controller.ResetZoom(); }),
          FlatToolBtn(OfficeIcon(IconKind::ZoomPlus, pal.ink, 16.0F), Tr(strings::btn_zoom_in), pal, false, true,
                      [controller] { controller.ZoomIn(); }),
        }.With(Spacing(3.0F)),
        Tr(strings::grp_zoom), pal));
    if (fmt == DocumentFormat::Docx) {
      const bool is_page = (controller.WordMode() == WordLayoutMode::PageLayout);
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), Tr(strings::btn_page_view), pal, is_page, true,
                        [controller] { controller.SetWordMode(WordLayoutMode::PageLayout); }),
            FlatToolBtn(OfficeIcon(IconKind::WebLayout, pal.accent, 16.0F), Tr(strings::btn_web_view), pal, !is_page, true,
                        [controller] { controller.SetWordMode(WordLayoutMode::WebFlow); }),
            FlatToolBtn(OfficeIcon(IconKind::Ruler, pal.accent, 16.0F), Tr(strings::btn_ruler), pal, controller.ShowRuler(), true,
                        [controller] { controller.SetShowRuler(!controller.ShowRuler()); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_doc_views), pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 16.0F), Tr(strings::btn_gridlines), pal, controller.ShowGridLines(), true,
                        [controller] { controller.SetShowGridLines(!controller.ShowGridLines()); }),
            FlatToolBtn(OfficeIcon(IconKind::TextBox, pal.accent, 16.0F), Tr(strings::btn_formula_bar), pal, controller.ShowFormulaBar(), true,
                        [controller] { controller.SetShowFormulaBar(!controller.ShowFormulaBar()); }),
            FlatToolBtn(OfficeIcon(IconKind::Freeze, pal.accent, 16.0F), Tr(strings::btn_freeze), pal, controller.IsTopRowFrozen(), true,
                        [controller] { controller.ToggleFreezeTopRow(); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_window), pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      const bool sorter = controller.SlideSorterMode();
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 16.0F), Tr(strings::btn_normal_view), pal, !sorter, true,
                        [controller] { controller.SetSlideSorterMode(false); }),
            FlatToolBtn(OfficeIcon(IconKind::Sorter, pal.accent, 16.0F), Tr(strings::btn_slide_sorter), pal, sorter, true,
                        [controller] { controller.SetSlideSorterMode(true); }),
            FlatToolBtn(OfficeIcon(IconKind::Notes, pal.accent, 16.0F), Tr(strings::btn_notes), pal, controller.ShowSpeakerNotes(), true,
                        [controller] { controller.SetShowSpeakerNotes(!controller.ShowSpeakerNotes()); }),
          }.With(Spacing(3.0F)),
          Tr(strings::grp_presentation_views), pal, false));
    }
  }

  return Column {
    Row { std::move(tab_row) }.With(
        Frame{.height = 36.0F},
        Spacing(4.0F),
        Padding(EdgeInsets::Symmetric(10.0F, 4.0F)),
        Background(pal.tab_strip),
        CrossAlign(CrossAxisAlignment::Center)),
    Column {
      ScrollView(
          Row { std::move(groups) }.With(
              Frame{.height = 78.0F},
              Padding(EdgeInsets::Symmetric(6.0F, 2.0F)),
              CrossAlign(CrossAxisAlignment::Center)))
          .ScrollAxis(Axis::Horizontal)
          .With(
              Frame{.height = 80.0F},
              Background(pal.surface),
              Border(Color::Rgb(210, 217, 227), 1.0F),
              CornerRadius(8.0F),
              Shadow{Color::Rgb(15, 23, 42, 0.06F), {0.0F, 1.0F}, 4.0F, 0.0F}),
    }.With(
        Padding(EdgeInsets{.top = 0.0F, .right = 8.0F, .bottom = 7.0F, .left = 8.0F}),
        Background(pal.ribbon_tray),
        CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View WordOutlineView(OfficeController controller) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Docx);
  const auto outline = controller.WordOutline();
  const std::size_t selected = controller.SelectedBlockIndex();

  Views items;
  items.Add(
      Row {
        Text(Tr(strings::nav_title))
            .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
        Spacer(),
        Text(std::to_string(outline.size()))
            .Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
      }.With(
          Padding(EdgeInsets::Symmetric(12.0F, 10.0F)),
          CrossAlign(CrossAxisAlignment::Center)));
  items.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));

  Views nav_rows;
  if (outline.empty()) {
    nav_rows.Add(
        Text(Tr(strings::nav_empty))
            .Style(TextStyle{Font::System(12.0F), pal.ink_muted})
            .With(Padding(12.0F)));
  } else {
    for (const auto& item : outline) {
      const bool active = (item.block_index == selected);
      const float indent = static_cast<float>(item.level > 0 ? item.level - 1 : 0) * 14.0F;
      nav_rows.Add(
          Row {
            Column {}.With(
                Frame{.width = 3.0F, .height = 22.0F},
                Background(active ? pal.accent : Color::Transparent()),
                CornerRadius(1.5F)),
            Text(item.title)
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{
                    Font::System(item.level == 1 ? 12.5F : 12.0F)
                        .WithWeight(active || item.level == 1 ? FontWeight::SemiBold : FontWeight::Regular),
                    active ? pal.accent_ink : pal.ink})
                .With(Grow(), Padding(EdgeInsets{.top = 5.0F, .right = 8.0F, .bottom = 5.0F, .left = 8.0F + indent})),
          }.With(
              Background(active ? pal.accent_soft : Color::Transparent()),
              CornerRadius(3.0F),
              CrossAlign(CrossAxisAlignment::Center),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([controller, idx = item.block_index] { controller.SelectBlock(idx); }));
    }
  }

  items.Add(
      ScrollView(Column { std::move(nav_rows) }.With(
          Spacing(2.0F), Padding(6.0F), CrossAlign(CrossAxisAlignment::Stretch)))
          .With(Grow(), ScrollBar()));

  return Column { std::move(items) }.With(
      Frame{.width = 216.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View WordCanvasView(OfficeController controller, WordViewOptions options) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Docx);
  auto doc = internal::ControllerAccess::SharedDoc(controller);
  if (!doc || !doc->Word()) {
    return Column { Text("No Word document loaded.").Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(32.0F), Grow(), Background(pal.desk_bg));
  }

  const WordDocument& word = *doc->Word();
  const float zoom = controller.Zoom();
  const bool page_mode = (controller.WordMode() == WordLayoutMode::PageLayout);
  const bool show_tracked = controller.ShowTrackedChanges();
  const bool show_ruler = options.show_ruler && controller.ShowRuler();
  const std::size_t sel_block = controller.SelectedBlockIndex();
  const auto matches = controller.SearchMatches();

  auto ctx_popup = UsePopup();
  auto mini_popup = UsePopup();
  auto mini_layer = UseState(std::make_shared<std::optional<LayerId>>());
  auto dismiss_mini = [mini_popup, mini_layer] {
    auto holder = static_cast<std::shared_ptr<std::optional<LayerId>>>(mini_layer);
    if (holder && holder->has_value()) {
      (void)mini_popup.Dismiss(**holder);
      holder->reset();
    }
  };
  auto app_handle = UseApplication();

  auto copy_to_clip = [controller, app_handle](bool cut) {
    const std::string t = cut ? controller.CutSelectionText() : controller.CopySelectionText();
    if (!t.empty()) {
      if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
        (void)cb->WriteText(t);
      }
    }
  };
  auto paste_from_clip = [controller, app_handle](bool plain_only = false) {
    if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
      if (auto sys = cb->ReadText(); sys && !sys->empty()) {
        controller.PasteRichAtSelection(*sys, plain_only);
      }
    }
  };

  auto open_selection_mini_bar = [mini_popup, mini_layer, dismiss_mini, pal, controller, copy_to_clip](Point pos) {
    dismiss_mini();
    const OfficeRun run_st = controller.ActiveWordRunStyle();
    auto holder = static_cast<std::shared_ptr<std::optional<LayerId>>>(mini_layer);
    const LayerId id = mini_popup.ShowAt(pos, [pal, controller, run_st, copy_to_clip](PopupContext ctx) -> View {
      return OfficePopoverShell(
          Row {
            MiniToggle("B", pal, run_st.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [controller] { controller.ToggleSelectedParagraphBold(); }),
            MiniToggle("I", pal, run_st.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                       [controller] { controller.ToggleSelectedParagraphItalic(); }),
            MiniToggle("U", pal, run_st.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                       [controller] { controller.ToggleSelectedParagraphUnderline(); }),
            MiniToggle("S", pal, run_st.strikethrough, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                       [controller] { controller.ToggleSelectedParagraphStrike(); }),
            Column {}.With(Frame{.width = 1.0F, .height = 16.0F}, Background(pal.hairline)),
            MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                       [controller] { controller.AdjustSelectedParagraphFontSize(2.0); }, 26.0F),
            MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [controller] { controller.AdjustSelectedParagraphFontSize(-2.0); }, 26.0F),
            MiniIconToggle(IconKind::Highlighter, pal, !run_st.highlight.empty(), true,
                           [controller, hl = run_st.highlight] {
                             controller.SetSelectedParagraphHighlight(hl.empty() ? "FFF59D" : "");
                           }, 24.0F),
            MiniToggle("A", pal, !run_st.color_rgb.empty(), true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [controller, col = run_st.color_rgb] {
                         controller.SetSelectedParagraphColor(col.empty() ? "C00000" : "");
                       }, 24.0F),
            Column {}.With(Frame{.width = 1.0F, .height = 16.0F}, Background(pal.hairline)),
            MiniIconToggle(IconKind::Copy, pal, false, true,
                           [copy_to_clip, ctx] {
                             copy_to_clip(false);
                             ctx.Dismiss();
                           }, 24.0F),
          }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Center)),
          286.0F, pal);
    }, PopupOptions{});
    if (holder) *holder = id;
  };

  auto open_word_para_ctx = [ctx_popup, pal, controller, copy_to_clip, paste_from_clip,
                             l_cut = Tr(strings::ctx_cut), l_copy = Tr(strings::ctx_copy), l_paste = Tr(strings::ctx_paste),
                             l_paste_plain = Tr(strings::ctx_paste_plain),
                             l_norm = Tr(strings::ctx_style_normal), l_h1 = Tr(strings::ctx_style_h1),
                             l_h2 = Tr(strings::ctx_style_h2), l_bul = Tr(strings::ctx_style_bullet),
                             l_ins_p = Tr(strings::ctx_insert_para_below), l_ins_t = Tr(strings::ctx_insert_table),
                             l_link = Tr(strings::ctx_edit_link),
                             l_cmt = Tr(strings::ctx_add_comment), l_clr = Tr(strings::ctx_clear_format),
                             l_del = Tr(strings::ctx_delete_para)](std::size_t blk_idx, Point pos) {
    const OfficeRun run_st = controller.ActiveWordRunStyle();
    auto mini = [pal, controller, run_st](const PopupContext&) -> View {
      return Row {
        MiniToggle("B", pal, run_st.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.ToggleSelectedParagraphBold(); }),
        MiniToggle("I", pal, run_st.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [controller] { controller.ToggleSelectedParagraphItalic(); }),
        MiniToggle("U", pal, run_st.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [controller] { controller.ToggleSelectedParagraphUnderline(); }),
        MiniToggle("S", pal, run_st.strikethrough, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                   [controller] { controller.ToggleSelectedParagraphStrike(); }),
        MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.AdjustSelectedParagraphFontSize(2.0); }, 26.0F),
        MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.AdjustSelectedParagraphFontSize(-2.0); }, 26.0F),
        MiniIconToggle(IconKind::Highlighter, pal, !run_st.highlight.empty(), true,
                       [controller, hl = run_st.highlight] {
                         controller.SetSelectedParagraphHighlight(hl.empty() ? "FFF59D" : "");
                       }, 24.0F),
      }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Center));
    };
    ShowOfficeContextMenuAt(ctx_popup, pos, pal, std::move(mini), {
        {.label = l_cut, .shortcut = "Ctrl+X", .icon = IconKind::Cut, .on_select = [copy_to_clip] { copy_to_clip(true); }},
        {.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [copy_to_clip] { copy_to_clip(false); }},
        {.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [paste_from_clip] { paste_from_clip(false); }},
        {.label = l_paste_plain, .icon = IconKind::Paste, .on_select = [paste_from_clip] { paste_from_clip(true); }},
        {.is_divider = true},
        {.label = l_norm, .icon = IconKind::PageLayout, .on_select = [controller] { controller.SetSelectedParagraphHeading(0); }},
        {.label = l_h1, .icon = IconKind::TextBox, .on_select = [controller] { controller.SetSelectedParagraphHeading(1); }},
        {.label = l_h2, .icon = IconKind::TextBox, .on_select = [controller] { controller.SetSelectedParagraphHeading(2); }},
        {.label = l_bul, .icon = IconKind::BulletList, .on_select = [controller] { controller.ToggleSelectedParagraphList(false); }},
        {.is_divider = true},
        {.label = l_ins_p, .icon = IconKind::ParaPlus, .on_select = [controller, blk_idx] {
          controller.InsertParagraphAfter(blk_idx);
        }},
        {.label = l_ins_t, .icon = IconKind::Table, .on_select = [controller] { controller.InsertTable(3, 3); }},
        {.label = l_link, .icon = IconKind::Link, .on_select = [ctx_popup, pal, controller, pos] {
          const OfficeRun cur_r = controller.ActiveWordRunStyle();
          const std::string sel_t = controller.ActiveWordSelection().HasRange() ? controller.CopySelectionText() : std::string{};
          ctx_popup.ShowAt(pos, [controller, pal, u = cur_r.hyperlink, l = sel_t](PopupContext ctx) -> View {
            return OfficePopoverShell(HyperlinkPopoverBody(controller, pal, ctx, u, l), 276.0F, pal);
          }, PopupOptions{});
        }},
        {.label = l_cmt, .icon = IconKind::Comment, .on_select = [controller] { controller.AddWordComment("Reviewer", "Review note"); }},
        {.label = l_clr, .icon = IconKind::Brush, .on_select = [controller] { controller.ClearSelectedParagraphFormatting(); }},
        {.is_divider = true},
        {.label = l_del, .icon = IconKind::Trash, .on_select = [controller] {
          controller.DeleteSelectedBlock();
        }},
    }, 238.0F);
  };

  auto open_word_table_ctx = [ctx_popup, pal, controller, copy_to_clip, paste_from_clip,
                              l_cut = Tr(strings::ctx_cut), l_copy = Tr(strings::ctx_copy), l_paste = Tr(strings::ctx_paste),
                              l_ra = Tr(strings::ctx_insert_row_above), l_rb = Tr(strings::ctx_insert_row_below),
                              l_cl = Tr(strings::ctx_insert_col_left), l_cr = Tr(strings::ctx_insert_col_right),
                              l_dr = Tr(strings::ctx_delete_row), l_dc = Tr(strings::ctx_delete_col),
                              l_mg = Tr(strings::ctx_merge_cells), l_sp = Tr(strings::ctx_split_cell),
                              l_bd = Tr(strings::ctx_toggle_borders), l_dt = Tr(strings::ctx_delete_table)](
                                 std::size_t blk_idx, std::size_t r, std::size_t c, Point pos) {
    const WordSelection cur_ws = controller.ActiveWordSelection();
    if (!cur_ws.in_table_cell || !cur_ws.HasRange() || cur_ws.focus_block != blk_idx) {
      controller.SelectTableCell(blk_idx, r, c);
    }
    const OfficeRun run_st = controller.ActiveWordRunStyle();
    auto mini = [pal, controller, blk_idx, r, c, run_st](const PopupContext&) -> View {
      return Row {
        MiniToggle("B", pal, run_st.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.ToggleSelectedParagraphBold(); }),
        MiniToggle("I", pal, run_st.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [controller] { controller.ToggleSelectedParagraphItalic(); }),
        MiniToggle("U", pal, run_st.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [controller] { controller.ToggleSelectedParagraphUnderline(); }),
        MiniIconToggle(IconKind::Highlighter, pal, !run_st.highlight.empty(), true,
                       [controller, hl = run_st.highlight] {
                         controller.SetSelectedParagraphHighlight(hl.empty() ? "FFF59D" : "");
                       }, 24.0F),
        Column {}.With(Frame{.width = 1.0F, .height = 16.0F}, Background(pal.hairline)),
        MiniIconToggle(IconKind::AlignLeft, pal, false, true,
                       [controller, blk_idx, r, c] { controller.SetTableCellAlign(blk_idx, r, c, ParagraphAlign::Left); }, 24.0F),
        MiniIconToggle(IconKind::AlignCenter, pal, false, true,
                       [controller, blk_idx, r, c] { controller.SetTableCellAlign(blk_idx, r, c, ParagraphAlign::Center); }, 24.0F),
        MiniIconToggle(IconKind::AlignRight, pal, false, true,
                       [controller, blk_idx, r, c] { controller.SetTableCellAlign(blk_idx, r, c, ParagraphAlign::Right); }, 24.0F),
        MiniIconToggle(IconKind::FillBucket, pal, false, true,
                       [controller, blk_idx, r, c] { controller.SetTableCellFill(blk_idx, r, c, "E8F0FE"); }, 24.0F),
      }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Center));
    };
    ShowOfficeContextMenuAt(ctx_popup, pos, pal, std::move(mini), {
        {.label = l_cut, .shortcut = "Ctrl+X", .icon = IconKind::Cut, .on_select = [copy_to_clip] { copy_to_clip(true); }},
        {.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [copy_to_clip] { copy_to_clip(false); }},
        {.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [paste_from_clip] { paste_from_clip(false); }},
        {.is_divider = true},
        {.label = l_ra, .icon = IconKind::RowPlus, .on_select = [controller, blk_idx, r] { controller.InsertTableRow(blk_idx, r, false); }},
        {.label = l_rb, .icon = IconKind::RowPlus, .on_select = [controller, blk_idx, r] { controller.InsertTableRow(blk_idx, r, true); }},
        {.label = l_cl, .icon = IconKind::ColPlus, .on_select = [controller, blk_idx, c] { controller.InsertTableColumn(blk_idx, c, false); }},
        {.label = l_cr, .icon = IconKind::ColPlus, .on_select = [controller, blk_idx, c] { controller.InsertTableColumn(blk_idx, c, true); }},
        {.is_divider = true},
        {.label = l_mg, .icon = IconKind::Table,
         .on_select = [controller, blk_idx] { controller.MergeSelectedTableCells(blk_idx); }},
        {.label = l_sp, .icon = IconKind::Grid, .on_select = [controller, blk_idx, r, c] { controller.SplitTableCell(blk_idx, r, c); }},
        {.is_divider = true},
        {.label = l_dr, .icon = IconKind::Trash, .on_select = [controller, blk_idx, r] { controller.DeleteTableRow(blk_idx, r); }},
        {.label = l_dc, .icon = IconKind::Trash, .on_select = [controller, blk_idx, c] { controller.DeleteTableColumn(blk_idx, c); }},
        {.label = l_bd, .icon = IconKind::Borders, .on_select = [controller, blk_idx] { controller.ToggleTableBorders(blk_idx); }},
        {.label = l_dt, .icon = IconKind::Trash, .on_select = [controller, blk_idx] {
          controller.SelectBlock(blk_idx);
          controller.DeleteSelectedBlock();
        }},
    }, 228.0F);
  };

  std::unordered_set<std::size_t> hit_set;
  hit_set.reserve(matches.size());
  for (const auto& m : matches) hit_set.insert(m.block_index);

  float base_page_w = options.page_width;
  float margin_x = 72.0F;
  float margin_y = 54.0F;
  if (!word.sections.empty()) {
    const auto& sec = word.sections.front();
    const float ratio = static_cast<float>(sec.width_pt / 595.3);
    base_page_w = (sec.landscape ? 1040.0F : options.page_width) * std::clamp(ratio, 0.85F, 1.35F);
    margin_x = static_cast<float>(std::clamp(sec.margin_left_pt, 24.0, 144.0));
    margin_y = static_cast<float>(std::clamp(sec.margin_top_pt, 24.0, 120.0));
  }
  if (!page_mode) {
    margin_x = 32.0F;
    margin_y = 28.0F;
  }
  const float paper_w = base_page_w * zoom;
  const float content_w = std::max(320.0F, (base_page_w - 2.0F * margin_x) * zoom);
  const Color paper_bg = word.page_color_rgb.empty() ? pal.surface : ParseHexColor(word.page_color_rgb, pal.surface);

  View document_surface;
  if (word.blocks.size() <= 400) {
    internal::WordEditorCallbacks editor_cbs{
        .on_paragraph_context_menu = [open_word_para_ctx, dismiss_mini](std::size_t idx, Point pos) {
          dismiss_mini();
          open_word_para_ctx(idx, pos);
        },
        .on_table_context_menu = [open_word_table_ctx, dismiss_mini](std::size_t idx, std::size_t r, std::size_t c, Point pos) {
          dismiss_mini();
          open_word_table_ctx(idx, r, c, pos);
        },
        .on_selection_toolbar = [open_selection_mini_bar](Point pos) {
          open_selection_mini_bar(pos);
        },
        .on_dismiss_selection_toolbar = [dismiss_mini] {
          dismiss_mini();
        },
        .on_link_activated = [app_handle](std::string_view url) {
          (void)url;
          (void)app_handle;
        },
    };
    document_surface = internal::WordRichDocumentSurface(controller, options, std::move(editor_cbs));
  } else {
    auto hits_snap = std::make_shared<std::unordered_set<std::size_t>>(std::move(hit_set));
    document_surface = VirtualList(
        word.blocks.size(),
        [doc, hits_snap, pal, paper_bg, zoom, page_mode, show_tracked, paper_w, margin_x, content_w,
         sel_block, controller](std::size_t idx) -> View {
          const auto& blk = doc->Word()->blocks[idx];
          View inner;
          if (blk.kind == BlockKind::Paragraph) {
            const bool is_hit = hits_snap->contains(idx);
            const bool is_sel = (idx == sel_block);
            const float base_sz = ParagraphBaseFontSize(blk.paragraph) * zoom;
            const FontWeight base_w = ParagraphBaseWeight(blk.paragraph);
            inner = Text(BuildParagraphAttributedText(blk.paragraph, zoom, show_tracked, pal))
                        .Align(ToTextAlign(blk.paragraph.align))
                        .Style(TextStyle{Font::System(base_sz).WithWeight(base_w), pal.ink})
                        .With(Padding(EdgeInsets::Symmetric(0.0F, 4.0F * zoom)),
                              Background(is_hit ? Color::Rgb(255, 245, 198)
                                                : (is_sel ? Color::Rgb(246, 250, 255) : Color::Transparent())))
                        .OnClick([controller, idx] { controller.SelectBlock(idx); });
          } else if (blk.kind == BlockKind::Table) {
            inner = RenderWordTable(blk.table, pal, content_w, zoom, false, false, idx,
                                    {static_cast<std::size_t>(-1), static_cast<std::size_t>(-1)},
                                    {}, {}, {});
          } else {
            inner = Column {}.With(Frame{.height = 8.0F});
          }
          if (page_mode) {
            return Row {
              Spacer(),
              Column { std::move(inner) }.With(
                  Frame{.width = paper_w},
                  Padding(EdgeInsets::Symmetric(margin_x * zoom, 2.0F * zoom)),
                  Background(paper_bg),
                  CrossAlign(CrossAxisAlignment::Stretch)),
              Spacer(),
            }.Key(idx);
          }
          return Column { std::move(inner) }
              .With(Padding(EdgeInsets::Symmetric(32.0F, 2.0F)), Background(paper_bg))
              .Key(idx);
        }).EstimatedItemExtent(32.0F).With(Grow(), Background(page_mode ? pal.desk_bg : paper_bg), ScrollBar());
  }

  Views root;
  if (page_mode && show_ruler) {
    root.Add(WordHorizontalRuler(controller, base_page_w, margin_x, zoom, pal, options.editable));
  }
  root.Add(std::move(document_surface));
  return Column { std::move(root) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View SpreadsheetFormulaBar(OfficeController controller, bool editable) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx);
  const CellSelection sel = controller.ActiveCellSelection();
  const std::string addr = sel.Address();
  const std::string formula_text = controller.ActiveFormulaBarText();
  const std::uint64_t rev = controller.Revision();

  auto input_val = UseState(TextEditingValue::FromText(formula_text));
  auto synced_addr = UseState(std::string(addr));
  auto synced_rev = UseState(std::uint64_t{rev});

  const std::string& prev_addr = synced_addr;
  if (prev_addr != addr || synced_rev != rev) {
    input_val = TextEditingValue::FromText(formula_text);
    synced_addr = addr;
    synced_rev = rev;
  }

  auto fx_theme = CompactInputTheme(pal.accent, true, 12.5F, FontWeight::Regular, pal.ink, 24.0F);

  return Row {
    Row {
      Text(addr)
          .Align(TextAlign::Center)
          .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Medium), pal.ink}),
    }.With(
        Frame{.width = 84.0F, .height = 26.0F},
        MainAlign(MainAxisAlignment::Center),
        CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)),
    Row {
      MiniIconToggle(IconKind::Close, pal, false, editable, [input_val, formula_text] {
        input_val = TextEditingValue::FromText(formula_text);
      }, 22.0F),
      MiniIconToggle(IconKind::Check, pal, false, editable, [controller, input_val] {
        controller.CommitFormulaBar(input_val->text);
      }, 22.0F),
      Text("fx")
          .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold).WithSlant(FontSlant::Italic),
                           pal.ink_secondary})
          .With(Padding(EdgeInsets::Symmetric(6.0F, 0.0F))),
    }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 0.0F)), CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)),
    Theme(fx_theme,
          TextField(input_val)
              .Placeholder("=SUM(B2:B4)")
              .OnChanged([input_val](const TextEditingValue& v) { input_val = v; })
              .OnSubmitted([controller, input_val] {
                controller.CommitFormulaBar(input_val->text);
                controller.MoveCellSelection(1, 0);
              })
              .With(Grow(), Padding(EdgeInsets::Symmetric(6.0F, 0.0F)), Enabled{editable})),
  }.With(
      Frame{.height = 28.0F},
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
View InCellSpreadsheetEditor(OfficeController controller, std::uint32_t r, std::uint32_t c,
                             std::string initial_text, float row_h, float col_w, float zoom,
                             OfficePalette pal, State<bool> editing_active) {
  auto val = UseState(TextEditingValue::FromText(initial_text));
  auto synced_rc = UseState(std::uint64_t{(static_cast<std::uint64_t>(r) << 32) | c});
  const std::uint64_t key = (static_cast<std::uint64_t>(r) << 32) | c;
  if (synced_rc != key) {
    val = TextEditingValue::FromText(initial_text);
    synced_rc = key;
  }
  auto theme = CompactInputTheme(pal.accent, true, 12.0F * zoom, FontWeight::Regular, pal.ink, row_h - 4.0F, {}, Color::White());
  return Row {
    Theme(theme,
          TextField(val)
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted([controller, r, c, val, editing_active] {
                controller.EditCell(r, c, val->text);
                editing_active = false;
                controller.MoveCellSelection(1, 0);
              })
              .With(Grow(), Padding(EdgeInsets::Symmetric(4.0F, 0.0F)))),
  }.With(
      Frame{.width = col_w, .height = row_h},
      Background(Color::White()),
      Border(pal.accent, 2.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View SpreadsheetGridView(OfficeController controller, SpreadsheetViewOptions options) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx);
  auto doc = internal::ControllerAccess::SharedDoc(controller);
  if (!doc || !doc->WorkbookData() || doc->WorkbookData()->sheets.empty()) {
    return Column { Text("No workbook loaded.").Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(24.0F), Grow(), Background(pal.surface));
  }

  auto editing_active = UseState(false);
  auto edit_row = UseState<std::uint32_t>(0);
  auto edit_col = UseState<std::uint32_t>(0);
  auto ctx_popup = UsePopup();
  auto app_handle = UseApplication();

  auto open_excel_ctx = [ctx_popup, pal, controller, app_handle,
                         l_cut = Tr(strings::ctx_cut), l_copy = Tr(strings::ctx_copy),
                         l_paste = Tr(strings::ctx_paste), l_clr = Tr(strings::ctx_clear_content),
                         l_ir = Tr(strings::btn_ins_row), l_ic = Tr(strings::btn_ins_col),
                         l_dr = Tr(strings::btn_del_row), l_dc = Tr(strings::btn_del_col),
                         l_sum = Tr(strings::ctx_auto_sum), l_asc = Tr(strings::ctx_sort_asc),
                         l_desc = Tr(strings::ctx_sort_desc), l_frz = Tr(strings::ctx_freeze_top)](Point pos) {
    auto mini = [pal, controller](const PopupContext&) -> View {
      return Row {
        MiniToggle("B", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.ToggleActiveCellBold(); }),
        MiniToggle("I", pal, false, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [controller] { controller.ToggleActiveCellItalic(); }),
        MiniToggle("U", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [controller] { controller.ToggleActiveCellUnderline(); }),
        MiniIconToggle(IconKind::AlignLeft, pal, false, true,
                       [controller] { controller.SetActiveCellAlign(ParagraphAlign::Left); }, 24.0F),
        MiniIconToggle(IconKind::AlignCenter, pal, false, true,
                       [controller] { controller.SetActiveCellAlign(ParagraphAlign::Center); }, 24.0F),
        MiniIconToggle(IconKind::AlignRight, pal, false, true,
                       [controller] { controller.SetActiveCellAlign(ParagraphAlign::Right); }, 24.0F),
        MiniToggle("%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [controller] { controller.FormatActiveCellNumber("percent"); }, 24.0F),
      }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(4.0F, 3.0F)), CrossAlign(CrossAxisAlignment::Center));
    };
    ShowOfficeContextMenuAt(ctx_popup, pos, pal, std::move(mini), {
        {.label = l_cut, .shortcut = "Ctrl+X", .icon = IconKind::Cut, .on_select = [controller, app_handle] {
          const std::string t = controller.CutSelectionText();
          if (!t.empty()) {
            if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) (void)cb->WriteText(t);
          }
        }},
        {.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [controller, app_handle] {
          const std::string t = controller.CopySelectionText();
          if (!t.empty()) {
            if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) (void)cb->WriteText(t);
          }
        }},
        {.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [controller, app_handle] {
          if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
            if (auto sys = cb->ReadText(); sys && !sys->empty()) controller.PasteTextAtSelection(*sys);
          }
        }},
        {.label = l_clr, .shortcut = "Del", .icon = IconKind::Close, .on_select = [controller] {
          controller.ClearActiveCell();
        }},
        {.is_divider = true},
        {.label = l_ir, .icon = IconKind::RowPlus, .on_select = [controller] { controller.InsertRowAtSelection(); }},
        {.label = l_ic, .icon = IconKind::ColPlus, .on_select = [controller] { controller.InsertColumnAtSelection(); }},
        {.label = l_dr, .icon = IconKind::Trash, .on_select = [controller] { controller.DeleteRowAtSelection(); }},
        {.label = l_dc, .icon = IconKind::Trash, .on_select = [controller] { controller.DeleteColumnAtSelection(); }},
        {.is_divider = true},
        {.label = l_sum, .icon = IconKind::AutoSum, .on_select = [controller] { controller.AutoSumActiveCell(); }},
        {.label = l_asc, .icon = IconKind::SortAsc, .on_select = [controller] { controller.SortActiveSheetByColumn(true); }},
        {.label = l_desc, .icon = IconKind::SortDesc, .on_select = [controller] { controller.SortActiveSheetByColumn(false); }},
        {.label = l_frz, .icon = IconKind::Freeze, .on_select = [controller] { controller.ToggleFreezeTopRow(); }},
    }, 232.0F);
  };

  const auto& sheets = doc->WorkbookData()->sheets;
  const std::size_t s_idx = std::min(controller.ActiveSheetIndex(), sheets.size() - 1);
  const Worksheet& ws = sheets[s_idx];
  const float zoom = controller.Zoom();
  const bool grid_lines = controller.ShowGridLines();
  const bool show_formulas = controller.ShowFormulas();
  const CellSelection sel = controller.ActiveCellSelection();
  const std::uint32_t sel_r0 = std::min(sel.anchor_row, sel.end_row);
  const std::uint32_t sel_r1 = std::max(sel.anchor_row, sel.end_row);
  const std::uint32_t sel_c0 = std::min(sel.anchor_col, sel.end_col);
  const std::uint32_t sel_c1 = std::max(sel.anchor_col, sel.end_col);

  const bool is_editing_cell = editing_active && options.editable &&
                               (edit_row == sel.anchor_row) && (edit_col == sel.anchor_col);

  const std::uint32_t total_rows = std::max(options.min_display_rows, ws.max_row + 10);
  const std::uint32_t total_cols = std::clamp(std::max(options.min_display_cols, ws.max_col + 2), 8U, 26U);
  const float row_h = std::max(24.0F, 26.0F * zoom);
  const float col_w = std::max(84.0F, 114.0F * zoom);
  const float hdr_w = std::max(44.0F, 48.0F * zoom);
  const float total_w = hdr_w + static_cast<float>(total_cols) * col_w;
  const bool top_frozen = (ws.frozen_rows > 0);

  auto row_lookup = internal::ControllerAccess::SheetRowLookup(controller, s_idx);
  const Color grid_col = grid_lines ? Color::Rgb(218, 223, 229) : Color::Transparent();

  View col_header = Canvas([total_cols, hdr_w, col_w, row_h, sel_c0, sel_c1, pal, zoom](PaintContext& p, Size s) {
    p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::Rgb(245, 247, 250));
    const StrokeStyle line{.width = 1.0F};
    p.DrawLine({0.0F, s.height - 0.5F}, {s.width, s.height - 0.5F}, pal.border_strong, line);
    p.DrawLine({hdr_w - 0.5F, 0.0F}, {hdr_w - 0.5F, s.height}, pal.border_strong, line);
    p.DrawRect({hdr_w - 10.0F, s.height - 10.0F, 7.0F, 7.0F}, Color::Rgb(198, 205, 214), CornerRadii{1.0F});
    for (std::uint32_t c = 1; c <= total_cols; ++c) {
      const float x = hdr_w + static_cast<float>(c - 1) * col_w;
      const bool active = (c >= sel_c0 && c <= sel_c1);
      if (active) {
        p.DrawRect({x, 0.0F, col_w, s.height}, pal.accent_soft);
        p.DrawRect({x, s.height - 2.0F, col_w, 2.0F}, pal.accent);
      }
      p.DrawLine({x + col_w - 0.5F, 0.0F}, {x + col_w - 0.5F, s.height}, Color::Rgb(218, 223, 229), line);
      p.DrawText({x, 0.0F, col_w, s.height}, CellAddress::ColumnToLetters(c),
                 TextStyle{Font::System(11.5F * zoom).WithWeight(active ? FontWeight::Bold : FontWeight::Medium),
                           active ? pal.accent_ink : pal.ink_secondary},
                 TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    }
  }).With(Frame{.width = total_w, .height = row_h}, PointerCursor(PointerCursorKind::Hand))
      .On<ViewEvents::Pointer>([controller, hdr_w, col_w, total_cols, total_rows, editing_active](const PointerEvent& ev) {
        if (ev.type != PointerEventType::Down) return;
        editing_active = false;
        if (ev.position.x > hdr_w) {
          const auto c = static_cast<std::uint32_t>((ev.position.x - hdr_w) / col_w) + 1;
          if (c <= total_cols) controller.SelectRange(1, c, std::min(total_rows, 50U), c);
        }
      });

  View grid_body = VirtualList(
      total_rows,
      [doc, s_idx, row_lookup, total_cols, row_h, col_w, hdr_w, total_w, zoom,
       grid_col, pal, sel, sel_r0, sel_r1, sel_c0, sel_c1, top_frozen, show_formulas,
       is_editing_cell, edit_row, edit_col, editing_active, options, controller, open_excel_ctx](std::size_t idx) -> View {
        const auto r = static_cast<std::uint32_t>(idx + 1);
        const bool row_in_sel = (r >= sel_r0 && r <= sel_r1);
        const bool row_has_inline_edit = is_editing_cell && (r == sel.anchor_row);

        View row_canvas = Canvas(
            [doc, s_idx, row_lookup, r, total_cols, hdr_w, col_w, zoom, grid_col, pal,
             sel, sel_r0, sel_r1, sel_c0, sel_c1, row_in_sel, top_frozen, show_formulas](PaintContext& p, Size s) {
              const auto& ws_ref = doc->WorkbookData()->sheets[s_idx];
              const SheetRow* sr = nullptr;
              if (auto it = row_lookup->find(r); it != row_lookup->end() && it->second < ws_ref.rows.size()) {
                sr = &ws_ref.rows[it->second];
              }
              const StrokeStyle line{.width = 1.0F};

              p.DrawRect({0.0F, 0.0F, hdr_w, s.height}, row_in_sel ? pal.accent_soft : Color::Rgb(245, 247, 250));
              if (row_in_sel) p.DrawRect({hdr_w - 2.0F, 0.0F, 2.0F, s.height}, pal.accent);
              p.DrawLine({hdr_w - 0.5F, 0.0F}, {hdr_w - 0.5F, s.height}, pal.border_strong, line);
              p.DrawLine({0.0F, s.height - 0.5F}, {hdr_w, s.height - 0.5F}, Color::Rgb(218, 223, 229), line);
              p.DrawText({0.0F, 0.0F, hdr_w, s.height}, std::to_string(r),
                         TextStyle{Font::System(11.0F * zoom).WithWeight(row_in_sel ? FontWeight::Bold : FontWeight::Regular),
                                   row_in_sel ? pal.accent_ink : pal.ink_secondary},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});

              p.DrawRect({hdr_w, 0.0F, s.width - hdr_w, s.height}, pal.surface);
              for (std::uint32_t c = 1; c <= total_cols; ++c) {
                const float x = hdr_w + static_cast<float>(c - 1) * col_w;
                p.DrawLine({x + col_w - 0.5F, 0.0F}, {x + col_w - 0.5F, s.height}, grid_col, line);
              }
              p.DrawLine({hdr_w, s.height - 0.5F}, {s.width, s.height - 0.5F},
                         (top_frozen && r == 1) ? pal.accent : grid_col,
                         StrokeStyle{.width = (top_frozen && r == 1) ? 1.5F : 1.0F});

              if (sr) {
                for (const auto& cell : sr->cells) {
                  if (cell.col < 1 || cell.col > total_cols) continue;
                  const float x = hdr_w + static_cast<float>(cell.col - 1) * col_w;
                  if (!cell.fill_rgb.empty()) {
                    p.DrawRect({x + 0.5F, 0.5F, col_w - 1.5F, s.height - 1.5F},
                               ParseHexColor(cell.fill_rgb, pal.surface));
                  }
                  const std::string disp = (show_formulas && !cell.formula.empty())
                                               ? ("=" + cell.formula)
                                               : std::string(cell.DisplayText());
                  if (disp.empty()) continue;
                  const bool is_num = (cell.type == CellValueType::Number || cell.numeric_value.has_value()) && !show_formulas;
                  const bool is_err = (cell.type == CellValueType::Error);
                  TextAlign ta = is_num ? TextAlign::Trailing : TextAlign::Leading;
                  if (cell.align != ParagraphAlign::Default) ta = ToTextAlign(cell.align);
                  const Color ink = is_err ? pal.danger
                                           : (!cell.text_rgb.empty() ? ParseHexColor(cell.text_rgb, pal.ink) : pal.ink);
                  const float csz = (cell.font_size_pt.has_value() ? static_cast<float>(*cell.font_size_pt) : 12.0F) * zoom;
                  p.PushClip({x + 2.0F, 0.0F, col_w - 4.0F, s.height});
                  p.DrawText({x + 6.0F, 0.0F, col_w - 12.0F, s.height}, disp,
                             TextStyle{MakeRunFont(cell.font_family, csz,
                                                   cell.bold ? FontWeight::Bold : FontWeight::Regular,
                                                   cell.italic ? FontSlant::Italic : FontSlant::Normal),
                                       ink,
                                       cell.underline ? TextDecoration::Underline : TextDecoration::None},
                             TextLayoutOptions{.align = ta, .vertical_align = TextVerticalAlign::Center,
                                               .wrap = cell.wrap_text ? TextWrap::Word : TextWrap::NoWrap});
                  p.PopClip();
                }
              }

              if (row_in_sel && sel_c0 <= total_cols) {
                const std::uint32_t c_end = std::min(sel_c1, total_cols);
                const float x0 = hdr_w + static_cast<float>(sel_c0 - 1) * col_w;
                const float sel_w = static_cast<float>(c_end - sel_c0 + 1) * col_w;
                const bool multi = (sel_r1 > sel_r0 || sel_c1 > sel_c0);
                if (multi) {
                  p.DrawRect({x0 + 1.0F, 0.0F, sel_w - 2.0F, s.height}, Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.10F});
                }
                const StrokeStyle b2{.width = 2.0F};
                p.DrawLine({x0 + 1.0F, 0.0F}, {x0 + 1.0F, s.height}, pal.accent, b2);
                p.DrawLine({x0 + sel_w - 1.0F, 0.0F}, {x0 + sel_w - 1.0F, s.height}, pal.accent, b2);
                if (r == sel_r0) p.DrawLine({x0, 1.0F}, {x0 + sel_w, 1.0F}, pal.accent, b2);
                if (r == sel_r1) {
                  p.DrawLine({x0, s.height - 1.0F}, {x0 + sel_w, s.height - 1.0F}, pal.accent, b2);
                  p.DrawRect({x0 + sel_w - 5.0F, s.height - 5.0F, 5.0F, 5.0F}, pal.accent);
                }
              }
            }).With(Frame{.width = total_w, .height = row_h}, PointerCursor(PointerCursorKind::Crosshair))
            .On<ViewEvents::Pointer>([controller, r, hdr_w, col_w, total_cols, sel, sel_r0, sel_r1, sel_c0, sel_c1,
                                      options, editing_active, edit_row, edit_col](const PointerEvent& ev) {
              if (ev.type != PointerEventType::Down) return;
              if (ev.changed_button == PointerButton::Secondary) {
                editing_active = false;
                if (ev.position.x > hdr_w) {
                  const auto c = static_cast<std::uint32_t>((ev.position.x - hdr_w) / col_w) + 1;
                  if (c >= 1 && c <= total_cols) {
                    const bool inside_sel = (r >= sel_r0 && r <= sel_r1 && c >= sel_c0 && c <= sel_c1);
                    if (!inside_sel) controller.SelectCell(r, c);
                  }
                }
                return;
              }
              if (ev.position.x <= hdr_w) {
                editing_active = false;
                controller.SelectRange(r, 1, r, total_cols);
                return;
              }
              const auto c = static_cast<std::uint32_t>((ev.position.x - hdr_w) / col_w) + 1;
              if (c < 1 || c > total_cols) return;
              if (ev.modifiers.shift) {
                editing_active = false;
                controller.SelectRange(sel.anchor_row, sel.anchor_col, r, c);
              } else if (options.editable && sel.anchor_row == r && sel.anchor_col == c &&
                         sel.end_row == r && sel.end_col == c) {
                edit_row = r;
                edit_col = c;
                editing_active = true;
              } else {
                editing_active = false;
                controller.SelectCell(r, c);
              }
            })
            .On<ViewEvents::ContextMenuRequested>([open_excel_ctx](Point pos) {
              open_excel_ctx(pos);
            });

        if (row_has_inline_edit && sel.anchor_col >= 1 && sel.anchor_col <= total_cols) {
          const float edit_x = hdr_w + static_cast<float>(sel.anchor_col - 1) * col_w;
          const std::string cur_txt = controller.ActiveFormulaBarText();
          return Stack {
            std::move(row_canvas),
            Row {
              Column {}.With(Frame{.width = edit_x}),
              InCellSpreadsheetEditor(controller, r, sel.anchor_col, cur_txt, row_h, col_w, zoom, pal, editing_active),
            }.With(Frame{.width = total_w, .height = row_h}),
          }.Key(idx).With(Frame{.width = total_w, .height = row_h});
        }
        return std::move(row_canvas).Key(idx);
      }).EstimatedItemExtent(row_h).With(Grow(), Background(pal.surface), ScrollBar());

  Views grid_col_views;
  grid_col_views.Add(std::move(col_header));
  grid_col_views.Add(std::move(grid_body));

  if (!ws.charts.empty()) {
    Views chart_strip;
    for (std::size_t ci = 0; ci < ws.charts.size(); ++ci) {
      chart_strip.Add(OfficeChartCard(
          ws.charts[ci], pal, 380.0F, zoom,
          [controller, ci](ChartKind k) { controller.SetSheetChartKind(ci, k); },
          [controller, ci] { controller.RemoveSheetChart(ci); }));
    }
    grid_col_views.Add(
        ScrollView(Row { std::move(chart_strip) }.With(Spacing(10.0F), Padding(10.0F)))
            .ScrollAxis(Axis::Horizontal)
            .With(Frame{.height = 250.0F}, Background(pal.chrome_bg), Border(pal.hairline, 1.0F)));
  }

  return Column { std::move(grid_col_views) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch))
      .On<ViewEvents::ScrollInput>([controller](const ScrollInputEvent& ev) {
        if (ev.modifiers.control) {
          if (ev.delta_y > 0.0F) controller.ZoomIn();
          else if (ev.delta_y < 0.0F) controller.ZoomOut();
          return true;
        }
        return false;
      });
}

[[huxerui::composable]]
huxerui::View SpreadsheetTabBar(OfficeController controller, bool allow_add) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx);
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->WorkbookData()) return Row {}.With(Frame{.height = 30.0F});

  const std::size_t active = controller.ActiveSheetIndex();
  Views tabs;
  tabs.Add(
      Row {
        OfficeIcon(IconKind::ChevronLeft, pal.ink_muted, 13.0F),
        OfficeIcon(IconKind::ChevronRight, pal.ink_muted, 13.0F),
      }.With(Spacing(2.0F), Padding(EdgeInsets::Symmetric(6.0F, 0.0F)), CrossAlign(CrossAxisAlignment::Center)));

  const auto& sheets = doc->WorkbookData()->sheets;
  for (std::size_t i = 0; i < sheets.size(); ++i) {
    const bool is_cur = (i == active);
    tabs.Add(
        Column {
          Row {
            Text(sheets[i].name)
                .Style(TextStyle{
                    Font::System(12.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                    is_cur ? pal.accent_ink : pal.ink_secondary}),
          }.With(
              Frame{.height = 26.0F},
              Padding(EdgeInsets::Symmetric(14.0F, 0.0F)),
              CrossAlign(CrossAxisAlignment::Center)),
          Column {}.With(
              Frame{.height = 2.0F},
              Background(is_cur ? pal.accent : Color::Transparent())),
        }.With(
            Background(is_cur ? pal.surface : Color::Transparent()),
            CornerRadius(CornerRadii{0.0F, 0.0F, 3.0F, 3.0F}),
            CrossAlign(CrossAxisAlignment::Stretch),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, i] { controller.SetActiveSheet(i); }));
  }

  if (allow_add) {
    tabs.Add(
        Row {
          OfficeIcon(IconKind::ZoomPlus, pal.ink_secondary, 13.0F),
        }.With(
            Frame{.width = 24.0F, .height = 24.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(pal.surface),
            Border(pal.hairline, 1.0F),
            CornerRadius(12.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, count = sheets.size()] {
              controller.AddSheet("Sheet " + std::to_string(count + 1));
            }));
  }
  tabs.Add(Spacer());

  return Row { std::move(tabs) }.With(
      Frame{.height = 30.0F},
      Spacing(2.0F),
      Padding(EdgeInsets::Symmetric(4.0F, 0.0F)),
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View SlideThumbnailListView(OfficeController controller, bool editable) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx);
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData()) return Column {}.With(Frame{.width = 192.0F});

  const auto& pres = *doc->PresentationData();
  const SlideVisualTheme theme = ResolveSlideTheme(pres.theme_id);
  const std::size_t active = controller.ActiveSlideIndex();
  auto thumb_ctx = UsePopup();

  auto open_thumb_ctx = [thumb_ctx, pal, controller,
                         l_new = Tr(strings::ctx_new_slide), l_dup = Tr(strings::ctx_dup_slide),
                         l_up = Tr(strings::ctx_move_up), l_dn = Tr(strings::ctx_move_down),
                         l_del = Tr(strings::ctx_delete_slide), l_play = Tr(strings::ctx_present_from_here)](
                            std::size_t slide_i, Point pos) {
    controller.SetActiveSlide(slide_i);
    ShowOfficeContextMenuAt(thumb_ctx, pos, pal, {}, {
        {.label = l_new, .icon = IconKind::SlidePlus, .on_select = [controller] { controller.AddSlide(); }},
        {.label = l_dup, .icon = IconKind::Duplicate, .on_select = [controller] { controller.DuplicateActiveSlide(); }},
        {.is_divider = true},
        {.label = l_up, .icon = IconKind::ArrowUp, .on_select = [controller] { controller.MoveActiveSlide(-1); }},
        {.label = l_dn, .icon = IconKind::ArrowDown, .on_select = [controller] { controller.MoveActiveSlide(1); }},
        {.is_divider = true},
        {.label = l_play, .icon = IconKind::Play, .on_select = [controller] { controller.SetPresenting(true); }},
        {.label = l_del, .icon = IconKind::Trash, .on_select = [controller] { controller.DeleteActiveSlide(); }},
    }, 212.0F);
  };

  Views header;
  header.Add(Text(Tr(strings::slides_title))
                 .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
  header.Add(Spacer());
  if (editable) {
    header.Add(MiniIconToggle(IconKind::SlidePlus, pal, false, true, [controller] {
      controller.AddSlide("New Slide", "Click to add slide content");
    }, 22.0F));
    header.Add(MiniIconToggle(IconKind::Duplicate, pal, false, true, [controller] {
      controller.DuplicateActiveSlide();
    }, 22.0F));
    header.Add(MiniIconToggle(IconKind::ArrowUp, pal, false, active > 0, [controller] {
      controller.MoveActiveSlide(-1);
    }, 20.0F));
    header.Add(MiniIconToggle(IconKind::ArrowDown, pal, false, active + 1 < pres.slides.size(), [controller] {
      controller.MoveActiveSlide(1);
    }, 20.0F));
    header.Add(MiniIconToggle(IconKind::Trash, pal, false, pres.slides.size() > 1, [controller] {
      controller.DeleteActiveSlide();
    }, 20.0F));
  }

  Views thumbs;
  for (std::size_t i = 0; i < pres.slides.size(); ++i) {
    const bool is_cur = (i == active);
    const auto& slide = pres.slides[i];
    const Color card_bg = slide.background_rgb.empty() ? theme.slide_bg : ParseHexColor(slide.background_rgb, theme.slide_bg);
    std::string body_preview;
    for (const auto& el : slide.elements) {
      if (el.kind == SlideElementKind::Body || el.kind == SlideElementKind::TextBox) {
        body_preview = el.PlainText();
        if (!body_preview.empty()) break;
      }
    }

    thumbs.Add(
        Row {
          Column {
            Text(std::to_string(i + 1))
                .Style(TextStyle{Font::System(11.0F).WithWeight(is_cur ? FontWeight::Bold : FontWeight::Regular),
                                 is_cur ? pal.accent : pal.ink_muted}),
            (slide.transition != "none" && !slide.transition.empty())
                ? OfficeIcon(IconKind::Sparkle, pal.accent, 10.0F)
                : View(Column {}.With(Frame{.height = 1.0F})),
          }.With(Frame{.width = 18.0F}, Spacing(3.0F), Padding(EdgeInsets{.top = 4.0F}),
                 CrossAlign(CrossAxisAlignment::Center)),
          Column {
            Column {}.With(Frame{.height = 4.0F}, Background(theme.stripe)),
            Column {
              Text(slide.title.empty() ? ("Slide " + std::to_string(i + 1)) : slide.title)
                  .LineLimit(1)
                  .Overflow(TextOverflow::Ellipsis)
                  .Style(TextStyle{Font::System(9.5F).WithWeight(FontWeight::Bold), theme.title_ink}),
              Text(body_preview.empty() ? " " : body_preview)
                  .LineLimit(3)
                  .Overflow(TextOverflow::Ellipsis)
                  .Style(TextStyle{Font::System(7.5F), theme.body_ink}),
            }.With(Spacing(3.0F), Padding(EdgeInsets::Symmetric(7.0F, 6.0F)), CrossAlign(CrossAxisAlignment::Stretch)),
          }.With(
              Frame{.width = 154.0F, .height = 90.0F},
              Background(card_bg),
              Border(is_cur ? pal.accent : pal.border_strong, is_cur ? 2.0F : 1.0F),
              CornerRadius(3.0F),
              CrossAlign(CrossAxisAlignment::Stretch)),
        }.Key(i).With(
            Spacing(4.0F),
            Padding(EdgeInsets::Symmetric(4.0F, 4.0F)),
            Background(is_cur ? pal.accent_soft : Color::Transparent()),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, i] { controller.SetActiveSlide(i); })
            .On<ViewEvents::ContextMenuRequested>([open_thumb_ctx, i](Point pos) {
              open_thumb_ctx(i, pos);
            }));
  }

  return Column {
    Row { std::move(header) }.With(
        Padding(EdgeInsets::Symmetric(8.0F, 8.0F)),
        CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    ScrollView(Column { std::move(thumbs) }.With(
        Spacing(4.0F), Padding(6.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), ScrollBar()),
  }.With(
      Frame{.width = 198.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View SlideStageView(OfficeController controller, bool editable) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx);
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) {
    return Column { Text("No presentation loaded.").Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(32.0F), Grow(), Background(pal.desk_bg));
  }

  const auto& pres = *doc->PresentationData();
  const SlideVisualTheme theme = ResolveSlideTheme(pres.theme_id);
  const float zoom = controller.Zoom();

  if (controller.SlideSorterMode()) {
    Views grid_rows;
    const std::size_t per_row = 3;
    for (std::size_t r0 = 0; r0 < pres.slides.size(); r0 += per_row) {
      Views row_cards;
      for (std::size_t i = r0; i < std::min(pres.slides.size(), r0 + per_row); ++i) {
        const auto& sl = pres.slides[i];
        const bool is_cur = (i == controller.ActiveSlideIndex());
        const Color card_bg = sl.background_rgb.empty() ? theme.slide_bg : ParseHexColor(sl.background_rgb, theme.slide_bg);
        row_cards.Add(
            Column {
              Column {}.With(Frame{.height = 5.0F}, Background(theme.stripe)),
              Column {
                Text(sl.title.empty() ? ("Slide " + std::to_string(i + 1)) : sl.title)
                    .LineLimit(2)
                    .Overflow(TextOverflow::Ellipsis)
                    .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::Bold), theme.title_ink}),
                Spacer(),
                Row {
                  Text(std::to_string(i + 1)).Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Bold), pal.accent}),
                  Spacer(),
                  Text(sl.layout_name.empty() ? Tr(strings::slides_title) : sl.layout_name)
                      .Style(TextStyle{Font::System(9.5F), theme.footer_ink}),
                },
              }.With(Grow(), Padding(12.0F), CrossAlign(CrossAxisAlignment::Stretch)),
            }.Key(i).With(
                Frame{.width = 260.0F, .height = 152.0F},
                Background(card_bg),
                Border(is_cur ? pal.accent : pal.border_strong, is_cur ? 2.5F : 1.0F),
                CornerRadius(6.0F),
                CrossAlign(CrossAxisAlignment::Stretch),
                PointerCursor(PointerCursorKind::Hand))
                .OnClick([controller, i] {
                  controller.SetActiveSlide(i);
                  controller.SetSlideSorterMode(false);
                }));
      }
      grid_rows.Add(Row { std::move(row_cards) }.With(Spacing(16.0F)));
    }
    return ScrollView(Column { std::move(grid_rows) }.With(Spacing(16.0F), Padding(24.0F)))
        .With(Grow(), Background(pal.desk_bg), ScrollBar());
  }

  const std::size_t idx = std::min(controller.ActiveSlideIndex(), pres.slides.size() - 1);
  const Slide& slide = pres.slides[idx];
  const Color slide_bg = slide.background_rgb.empty() ? theme.slide_bg : ParseHexColor(slide.background_rgb, theme.slide_bg);

  std::string body_joined;
  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::Body) {
      if (!body_joined.empty()) body_joined.push_back('\n');
      body_joined.append(el.PlainText());
    }
  }

  auto title_val = UseState(TextEditingValue::FromText(slide.title));
  auto body_val = UseState(TextEditingValue::FromText(body_joined));
  auto synced_idx = UseState(std::size_t{idx});
  auto last_title = UseState(std::string(slide.title));
  auto last_body = UseState(std::string(body_joined));
  auto edit_tbl_el = UseState<std::size_t>(static_cast<std::size_t>(-1));
  auto edit_tbl_r = UseState<std::size_t>(0);
  auto edit_tbl_c = UseState<std::size_t>(0);
  auto stage_ctx = UsePopup();
  auto app_handle = UseApplication();

  auto open_slide_ctx = [stage_ctx, pal, controller, app_handle,
                         l_copy = Tr(strings::ctx_copy), l_paste = Tr(strings::ctx_paste),
                         l_new = Tr(strings::ctx_new_slide), l_dup = Tr(strings::ctx_dup_slide),
                         l_tb = Tr(strings::ctx_insert_textbox), l_tbl = Tr(strings::ctx_insert_table),
                         l_ch = Tr(strings::ctx_insert_chart), l_play = Tr(strings::ctx_present_from_here),
                         l_del = Tr(strings::ctx_delete_slide)](Point pos) {
    ShowOfficeContextMenuAt(stage_ctx, pos, pal, {}, {
        {.label = l_copy, .shortcut = "Ctrl+C", .icon = IconKind::Copy, .on_select = [controller, app_handle] {
          const std::string t = controller.CopySelectionText();
          if (!t.empty()) {
            if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) (void)cb->WriteText(t);
          }
        }},
        {.label = l_paste, .shortcut = "Ctrl+V", .icon = IconKind::Paste, .on_select = [controller, app_handle] {
          if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
            if (auto sys = cb->ReadText(); sys && !sys->empty()) controller.PasteTextAtSelection(*sys);
          }
        }},
        {.is_divider = true},
        {.label = l_new, .icon = IconKind::SlidePlus, .on_select = [controller] { controller.AddSlide(); }},
        {.label = l_dup, .icon = IconKind::Duplicate, .on_select = [controller] { controller.DuplicateActiveSlide(); }},
        {.is_divider = true},
        {.label = l_tb, .icon = IconKind::TextBox, .on_select = [controller] { controller.AddTextBoxToActiveSlide(); }},
        {.label = l_tbl, .icon = IconKind::Table, .on_select = [controller] { controller.AddTableToActiveSlide(3, 3); }},
        {.label = l_ch, .icon = IconKind::Chart, .on_select = [controller] { controller.AddChartToActiveSlide(ChartKind::Bar, "Metrics"); }},
        {.is_divider = true},
        {.label = l_play, .icon = IconKind::Play, .on_select = [controller] { controller.SetPresenting(true); }},
        {.label = l_del, .icon = IconKind::Trash, .on_select = [controller] { controller.DeleteActiveSlide(); }},
    }, 224.0F);
  };

  const std::string& prev_t = last_title;
  const std::string& prev_b = last_body;
  if (synced_idx != idx) {
    title_val = TextEditingValue::FromText(slide.title);
    body_val = TextEditingValue::FromText(body_joined);
    last_title = slide.title;
    last_body = body_joined;
    synced_idx = idx;
    edit_tbl_el = static_cast<std::size_t>(-1);
  } else {
    if (prev_t != slide.title) {
      title_val = TextEditingValue::FromText(slide.title);
      last_title = slide.title;
    }
    if (prev_b != body_joined) {
      body_val = TextEditingValue::FromText(body_joined);
      last_body = body_joined;
    }
  }

  const float aspect_h_over_w = static_cast<float>(pres.slide_height_pt / std::max(1.0, pres.slide_width_pt));
  const float stage_w = std::clamp(static_cast<float>(pres.slide_width_pt) * 0.86F * zoom, 500.0F, 1280.0F);
  const float stage_h = stage_w * aspect_h_over_w;
  const bool is_title_layout = (slide.layout_name == "Title Slide" || slide.layout_name == "Section Header");
  const float inner_w = stage_w - 88.0F * zoom;

  Views stage_items;
  if (editable) {
    auto title_theme = CompactInputTheme(theme.stripe, true, (is_title_layout ? 32.0F : 26.0F) * zoom,
                                         FontWeight::Bold, theme.title_ink, 40.0F * zoom, {}, slide_bg);
    auto body_theme = CompactInputTheme(theme.stripe, true, 15.0F * zoom, FontWeight::Regular,
                                        theme.body_ink, 80.0F * zoom, {}, slide_bg);

    stage_items.Add(
        Theme(title_theme,
              TextField(title_val)
                  .Placeholder(Tr(strings::ppt_title_placeholder))
                  .Align(is_title_layout ? TextAlign::Center : TextAlign::Leading)
                  .OnChanged([controller, title_val, last_title](const TextEditingValue& v) {
                    title_val = v;
                    last_title = v.text;
                    controller.EditActiveSlideTitle(v.text);
                  })));
    stage_items.Add(Column {}.With(Frame{.height = 2.0F}, Background(theme.divider)));
    stage_items.Add(
        Theme(body_theme,
              TextField(body_val)
                  .Placeholder(Tr(strings::ppt_body_placeholder))
                  .Align(is_title_layout ? TextAlign::Center : TextAlign::Leading)
                  .LineLimits(TextFieldLineLimits::MultiLine(3, 8))
                  .OnChanged([controller, body_val, last_body](const TextEditingValue& v) {
                    body_val = v;
                    last_body = v.text;
                    controller.EditActiveSlideBody(v.text);
                  })));
  } else {
    stage_items.Add(
        Text(slide.title)
            .Align(is_title_layout ? TextAlign::Center : TextAlign::Leading)
            .Style(TextStyle{Font::System((is_title_layout ? 32.0F : 26.0F) * zoom).WithWeight(FontWeight::Bold),
                             theme.title_ink}));
    stage_items.Add(Column {}.With(Frame{.height = 2.0F}, Background(theme.divider)));
    stage_items.Add(
        Text(body_joined)
            .Align(is_title_layout ? TextAlign::Center : TextAlign::Leading)
            .Style(TextStyle{Font::System(15.0F * zoom), theme.body_ink}));
  }

  const std::size_t active_te = edit_tbl_el;
  const std::size_t active_tr = edit_tbl_r;
  const std::size_t active_tc = edit_tbl_c;
  for (std::size_t ei = 0; ei < slide.elements.size(); ++ei) {
    const auto& el = slide.elements[ei];
    if (el.kind == SlideElementKind::TextBox) {
      stage_items.Add(
          Row {
            Text(el.PlainText()).Style(TextStyle{Font::System(13.0F * zoom), theme.title_ink}).With(Grow()),
            editable ? MiniIconToggle(IconKind::Trash, pal, false, true,
                                      [controller, ei] { controller.RemoveSlideElement(ei); }, 22.0F)
                     : View(Column {}.With(Frame{.width = 1.0F})),
          }.With(
              Spacing(6.0F),
              Padding(10.0F * zoom),
              Background(Color{theme.stripe.red, theme.stripe.green, theme.stripe.blue, 0.12F}),
              Border(theme.stripe, 1.0F),
              CornerRadius(5.0F),
              CrossAlign(CrossAxisAlignment::Center)));
    } else if (el.kind == SlideElementKind::Picture && !el.image_id.empty()) {
      stage_items.Add(EmbeddedImageCard(
          *doc, el.image_id, el.alt_text, 70.0, inner_w, pal, editable, {},
          [controller, ei] { controller.RemoveSlideElement(ei); }));
    } else if (el.kind == SlideElementKind::Video && el.video) {
      stage_items.Add(EmbeddedVideoCard(
          *el.video, pal, inner_w * 0.78F, zoom,
          editable ? std::function<void()>([controller, ei] { controller.RemoveSlideElement(ei); })
                   : std::function<void()>{}));
    } else if (el.kind == SlideElementKind::Chart && el.chart) {
      stage_items.Add(OfficeChartCard(
          *el.chart, pal, inner_w, zoom,
          [controller, ei](ChartKind k) { controller.SetSlideChartKind(ei, k); },
          editable ? std::function<void()>([controller, ei] { controller.RemoveSlideElement(ei); })
                   : std::function<void()>{}));
    } else if (el.kind == SlideElementKind::Table && el.table) {
      const std::pair<std::size_t, std::size_t> cell_pair =
          (active_te == ei) ? std::make_pair(active_tr, active_tc)
                            : std::make_pair(static_cast<std::size_t>(-1), static_cast<std::size_t>(-1));
      const std::size_t last_r = el.table->rows.empty() ? 0 : el.table->rows.size() - 1;
      const std::size_t last_c = el.table->ColCount() > 0 ? el.table->ColCount() - 1 : 0;
      stage_items.Add(RenderWordTable(
          *el.table, pal, inner_w, zoom, editable, active_te == ei, ei + 500, cell_pair,
          [edit_tbl_el, edit_tbl_r, edit_tbl_c, ei](std::size_t r, std::size_t c) {
            edit_tbl_el = ei;
            edit_tbl_r = r;
            edit_tbl_c = c;
          },
          [controller, ei](std::size_t r, std::size_t c, std::string txt) {
            controller.EditActiveSlideTableCell(ei, r, c, std::move(txt));
          },
          [edit_tbl_el] { edit_tbl_el = static_cast<std::size_t>(-1); },
          [controller, ei, last_r] { controller.InsertSlideTableRow(ei, last_r, true); },
          [controller, ei, last_c] { controller.InsertSlideTableColumn(ei, last_c, true); }));
    }
  }

  stage_items.Add(Spacer());
  stage_items.Add(
      Row {
        Text(slide.layout_name.empty() ? Tr(strings::library_name) : slide.layout_name)
            .Style(TextStyle{Font::System(10.5F * zoom), theme.footer_ink}),
        Spacer(),
        Text(std::to_string(idx + 1) + " / " + std::to_string(pres.slides.size()))
            .Style(TextStyle{Font::System(10.5F * zoom), theme.footer_ink}),
      });

  bool has_extra_blocks = false;
  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::TextBox || el.kind == SlideElementKind::Picture ||
        el.kind == SlideElementKind::Video || el.kind == SlideElementKind::Chart ||
        el.kind == SlideElementKind::Table) {
      has_extra_blocks = true;
      break;
    }
  }
  View slide_card = Column {
    Column {}.With(Frame{.height = 6.0F * zoom}, Background(theme.stripe)),
    Column { std::move(stage_items) }.With(
        Grow(),
        Spacing(12.0F * zoom),
        Padding(EdgeInsets::Symmetric(44.0F * zoom, 30.0F * zoom)),
        CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(
      Frame{.width = stage_w,
            .height = !has_extra_blocks ? std::optional<float>(stage_h) : std::nullopt,
            .min_height = stage_h},
      Background(slide_bg),
      Border(pal.border_strong, 1.0F),
      Shadow{Color::Rgb(15, 23, 42, 0.09F), {0.0F, 3.0F}, 12.0F, 0.0F},
      CrossAlign(CrossAxisAlignment::Stretch))
      .On<ViewEvents::ContextMenuRequested>([open_slide_ctx](Point pos) {
        open_slide_ctx(pos);
      });

  return ScrollView(
      Column {
        Row {
          Spacer(),
          std::move(slide_card),
          Spacer(),
        },
      }.With(Padding(28.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .With(Grow(), Background(pal.desk_bg), ScrollBar())
      .On<ViewEvents::ScrollInput>([controller](const ScrollInputEvent& ev) {
        if (ev.modifiers.control) {
          if (ev.delta_y > 0.0F) controller.ZoomIn();
          else if (ev.delta_y < 0.0F) controller.ZoomOut();
          return true;
        }
        return false;
      });
}

[[huxerui::composable]]
huxerui::View SlideNotesView(OfficeController controller, bool editable) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx);
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) {
    return Column {}.With(Frame{.height = 0.0F});
  }
  const std::size_t idx = std::min(controller.ActiveSlideIndex(), doc->PresentationData()->slides.size() - 1);
  const std::string cur_notes = doc->PresentationData()->slides[idx].NotesText();

  auto notes_val = UseState(TextEditingValue::FromText(cur_notes));
  auto synced_idx = UseState(std::size_t{idx});
  if (synced_idx != idx) {
    notes_val = TextEditingValue::FromText(cur_notes);
    synced_idx = idx;
  }

  auto theme = CompactInputTheme(pal.accent, true, 12.0F, FontWeight::Regular, pal.ink_secondary, 26.0F);
  return Row {
    Text(Tr(strings::notes_label))
        .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary})
        .With(Padding(EdgeInsets::Symmetric(10.0F, 0.0F))),
    Column {}.With(Frame{.width = 1.0F, .height = 20.0F}, Background(pal.hairline)),
    Theme(theme,
          TextField(notes_val)
              .Placeholder("Click to add speaker notes...")
              .OnChanged([controller, notes_val](const TextEditingValue& v) {
                notes_val = v;
                controller.EditActiveSlideNotes(v.text);
              })
              .With(Grow(), Padding(EdgeInsets::Symmetric(8.0F, 0.0F)), Enabled{editable})),
  }.With(
      Frame{.height = 36.0F},
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeSearchBar(OfficeController controller) {
  const OfficePalette pal = PaletteFor(controller.Format());
  auto query_val = UseState(TextEditingValue::FromText(controller.SearchQuery()));
  auto replace_val = UseState(TextEditingValue::FromText(""));
  auto replaced_count = UseState<std::optional<std::size_t>>(std::nullopt);
  const auto matches = controller.SearchMatches();
  const std::size_t active = controller.ActiveSearchMatchIndex();

  std::string badge = Tr(strings::no_results);
  if (!matches.empty()) {
    badge = std::to_string(active + 1) + " / " + std::to_string(matches.size());
  }
  const std::optional<std::size_t> rc = replaced_count;
  if (rc.has_value()) {
    badge = UseString(StringVariant::Format(strings::replaced_fmt, *rc));
  }

  auto theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 24.0F);
  return Row {
    OfficeIcon(IconKind::Search, pal.ink_secondary, 14.0F),
    Theme(theme,
          TextField(query_val)
              .Placeholder(Tr(strings::search_placeholder))
              .OnChanged([controller, query_val, replaced_count](const TextEditingValue& v) {
                query_val = v;
                replaced_count = std::nullopt;
                controller.SetSearchQuery(v.text);
              })
              .OnSubmitted([controller] { controller.NextSearchMatch(); })
              .With(Frame{.width = 200.0F})),
    Text(badge).Style(TextStyle{Font::System(11.0F), matches.empty() ? pal.ink_muted : pal.accent_ink}),
    MiniIconToggle(IconKind::ChevronLeft, pal, false, !matches.empty(), [controller] { controller.PrevSearchMatch(); }, 22.0F),
    MiniIconToggle(IconKind::ChevronRight, pal, false, !matches.empty(), [controller] { controller.NextSearchMatch(); }, 22.0F),
    Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)),
    Theme(theme,
          TextField(replace_val)
              .Placeholder(Tr(strings::replace_placeholder))
              .OnChanged([replace_val](const TextEditingValue& v) { replace_val = v; })
              .With(Frame{.width = 175.0F})),
    MiniToggle(Tr(strings::replace_one), pal, false, !query_val->text.empty() && !matches.empty(), FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [controller, query_val, replace_val, replaced_count] {
                 if (!query_val->text.empty()) {
                   if (controller.ReplaceCurrentSearchMatch(replace_val->text)) {
                     replaced_count = std::size_t{1};
                   }
                 }
               }, 54.0F),
    MiniToggle(Tr(strings::replace_all), pal, false, !query_val->text.empty(), FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [controller, query_val, replace_val, replaced_count] {
                 if (!query_val->text.empty()) {
                   replaced_count = controller.ReplaceAll(query_val->text, replace_val->text);
                 }
               }, 78.0F),
    MiniIconToggle(IconKind::Close, pal, false, true, [controller, query_val, replace_val, replaced_count] {
      query_val = TextEditingValue::FromText("");
      replace_val = TextEditingValue::FromText("");
      replaced_count = std::nullopt;
      controller.SetSearchQuery("");
    }, 22.0F),
    Spacer(),
  }.With(
      Frame{.height = 36.0F},
      Spacing(6.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeStatusBar(OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt);
  const bool is_zh = (Tr(strings::use_cn_sizes) == "1");
  const DocumentStats st = controller.Stats();
  const float zoom = controller.Zoom();
  auto popup = UsePopup();
  auto wc_anchor = UseViewHandle();

  std::string left_summary;
  if (fmt == DocumentFormat::Docx) {
    left_summary = UseString(StringVariant::Format(
        strings::status_word_fmt,
        controller.ActiveWordPage(),
        controller.WordPageCount(),
        st.word_count,
        st.paragraph_count));
  } else if (fmt == DocumentFormat::Xlsx) {
    left_summary = Tr(strings::status_ready) + "  |  " +
                   UseString(StringVariant::Format(strings::status_sheet_fmt, st.sheet_count, st.cell_count));
    const SelectionMetrics m = controller.ActiveSelectionMetrics();
    if (m.numeric_count > 0) {
      left_summary += "  |  " + UseString(StringVariant::Format(
                                    strings::status_metrics_fmt,
                                    FormatMetricNum(m.sum), FormatMetricNum(m.average), m.non_empty_count));
    }
  } else if (fmt == DocumentFormat::Pptx) {
    const SlideVisualTheme t = ResolveSlideTheme(controller.PresentationTheme());
    left_summary = UseString(StringVariant::Format(
        strings::status_slide_fmt,
        controller.ActiveSlideIndex() + 1,
        std::max<std::size_t>(1, st.slide_count),
        is_zh ? t.name_zh : t.name_en));
  } else {
    left_summary = Tr(strings::status_ready);
  }

  const bool dirty = controller.IsDirty();
  const int pct = static_cast<int>(std::round(zoom * 100.0F));
  const float norm = std::clamp((zoom - 0.5F) / 2.5F, 0.0F, 1.0F);

  Views right_items;
  if (fmt == DocumentFormat::Docx) {
    const bool is_page = (controller.WordMode() == WordLayoutMode::PageLayout);
    right_items.Add(MiniIconToggle(IconKind::PageLayout, pal, is_page, true,
                                   [controller] { controller.SetWordMode(WordLayoutMode::PageLayout); }, 24.0F));
    right_items.Add(MiniIconToggle(IconKind::WebLayout, pal, !is_page, true,
                                   [controller] { controller.SetWordMode(WordLayoutMode::WebFlow); }, 24.0F));
  } else if (fmt == DocumentFormat::Pptx) {
    right_items.Add(MiniIconToggle(IconKind::Sorter, pal, controller.SlideSorterMode(), true,
                                   [controller] { controller.SetSlideSorterMode(!controller.SlideSorterMode()); }, 24.0F));
    right_items.Add(MiniIconToggle(IconKind::Play, pal, controller.IsPresenting(), true,
                                   [controller] { controller.SetPresenting(!controller.IsPresenting()); }, 24.0F));
  }
  right_items.Add(MiniIconToggle(IconKind::ZoomMinus, pal, false, true, [controller] { controller.ZoomOut(); }, 22.0F));
  right_items.Add(
      Canvas([norm, pal](PaintContext& p, Size s) {
        const float y = s.height * 0.5F;
        p.DrawLine({4.0F, y}, {s.width - 4.0F, y}, pal.border_strong, StrokeStyle{.width = 2.0F, .cap = StrokeCap::Round});
        const float x = 4.0F + norm * (s.width - 8.0F);
        p.DrawLine({4.0F, y}, {x, y}, pal.accent, StrokeStyle{.width = 2.0F, .cap = StrokeCap::Round});
        p.DrawCircle({x, y}, 4.5F, pal.accent);
      }).With(Frame{.width = 96.0F, .height = 18.0F}, PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller] { controller.ResetZoom(); }));
  right_items.Add(MiniIconToggle(IconKind::ZoomPlus, pal, false, true, [controller] { controller.ZoomIn(); }, 22.0F));
  right_items.Add(
      Text(std::to_string(pct) + "%")
          .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
          .With(Frame{.width = 38.0F}, PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller] { controller.ResetZoom(); }));

  const OfficeDocument* doc = controller.Document();
  const std::size_t n_pages = controller.WordPageCount();
  const std::size_t n_comments = (doc && doc->Word()) ? doc->Word()->comments.size() : 0;
  const std::size_t n_revs = (doc && doc->Word()) ? doc->Word()->tracked_changes.size() : 0;

  return Row {
    Row {
      Column {}.With(
          Frame{.width = 6.0F, .height = 6.0F},
          Background(dirty ? Color::Rgb(217, 119, 6) : pal.accent),
          CornerRadius(3.0F)),
      Text(dirty ? Tr(strings::status_modified) : Tr(strings::status_saved))
          .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Medium),
                           dirty ? Color::Rgb(180, 83, 9) : pal.accent_ink}),
    }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(left_summary).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    }.With(wc_anchor,
           Padding(EdgeInsets::Symmetric(6.0F, 2.0F)),
           CornerRadius(3.0F),
           PointerCursor(fmt == DocumentFormat::Docx ? PointerCursorKind::Hand : PointerCursorKind::Default))
        .OnClick([fmt, popup, wc_anchor, pal, st, n_pages, n_comments, n_revs,
                  t_wc = Tr(strings::word_count_title), l_pg = Tr(strings::word_count_pages),
                  l_wd = Tr(strings::word_count_words), l_pa = Tr(strings::word_count_paragraphs),
                  l_tb = Tr(strings::word_count_tables), l_cm = Tr(strings::word_count_comments),
                  l_rv = Tr(strings::word_count_revisions)] {
          if (fmt != DocumentFormat::Docx) return;
          popup.Show(wc_anchor, [pal, st, n_pages, n_comments, n_revs, t_wc, l_pg, l_wd, l_pa, l_tb, l_cm, l_rv](PopupContext) -> View {
            auto stat_row = [&](const std::string& k, std::size_t v) {
              return Row {
                Text(k).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
                Text(std::to_string(v)).Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
              }.With(Padding(EdgeInsets::Symmetric(8.0F, 3.0F)));
            };
            return OfficePopoverShell(
                Column {
                  Text(t_wc).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink})
                      .With(Padding(EdgeInsets::Symmetric(8.0F, 4.0F))),
                  Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
                  stat_row(l_pg, n_pages),
                  stat_row(l_wd, st.word_count),
                  stat_row(l_pa, st.paragraph_count),
                  stat_row(l_tb, st.table_count),
                  stat_row(l_cm, n_comments),
                  stat_row(l_rv, n_revs),
                }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch)),
                210.0F, pal);
          }, PopupOptions{.placement = {AnchorSide::Above, AnchorAlignment::Start}, .gap = 6.0F});
        }),
    Spacer(),
    Row { std::move(right_items) }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(
      Frame{.height = 26.0F},
      Spacing(12.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeInspectorView(OfficeController controller) {
  const OfficePalette pal = PaletteFor(controller.Format());
  auto tab = UseState<std::size_t>(0);
  auto cached_doc_ptr = UseState<std::uintptr_t>(0);
  auto cached_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));
  auto cached_tab = UseState<std::size_t>(static_cast<std::size_t>(-1));
  auto cached_text = UseState<std::string>("");
  auto new_comment_val = UseState(TextEditingValue::FromText(""));

  const OfficeDocument* doc = controller.Document();
  const std::uint64_t doc_rev = internal::ControllerAccess::DocRevision(controller);
  const std::uintptr_t doc_key = reinterpret_cast<std::uintptr_t>(doc);
  const std::size_t cur_tab = tab;

  if (doc && cur_tab != 0 && (cached_doc_ptr != doc_key || cached_rev != doc_rev || cached_tab != cur_tab)) {
    std::string rendered;
    if (cur_tab == 1) {
      rendered = controller.ExportMarkdown({.include_frontmatter = true, .max_rows_per_sheet = 60});
    } else if (cur_tab == 2) {
      std::vector<DocumentChunk> chunks;
      if (const Workbook* wb = doc->WorkbookData()) {
        OfficeDocument preview_doc = OfficeDocument::CreateWorkbook(doc->Metadata().title);
        preview_doc.Metadata() = doc->Metadata();
        auto& pwb = *preview_doc.WorkbookData();
        pwb.sheets.clear();
        for (const auto& sh : wb->sheets) {
          Worksheet ps = sh;
          if (ps.rows.size() > 40) ps.rows.resize(40);
          pwb.sheets.push_back(std::move(ps));
        }
        DocumentChunker chunker({.max_chars = 1200});
        chunks = chunker.Chunk(preview_doc);
      } else {
        chunks = controller.BuildLlmChunks({.max_chars = 1200});
      }
      if (chunks.size() > 8) chunks.resize(8);
      rendered = DocumentChunker::ToJson(chunks, true);
    } else {
      rendered = controller.ExportJson({.pretty = true, .max_rows_per_sheet = 60});
    }
    constexpr std::size_t kMaxPreviewBytes = 8000;
    if (rendered.size() > kMaxPreviewBytes) {
      SafeTruncateUtf8(rendered, kMaxPreviewBytes);
      rendered += "\n... (preview truncated)";
    }
    cached_text = std::move(rendered);
    cached_doc_ptr = doc_key;
    cached_rev = doc_rev;
    cached_tab = cur_tab;
  }

  Views body;
  if (!doc) {
    body.Add(Text("No document selected.").Style(TextStyle{Font::System(12.0F), pal.ink_muted}));
  } else if (cur_tab == 0) {
    const auto& meta = doc->Metadata();
    auto prop_row = [&](std::string k, const std::string& v) {
      return Row {
        Text(std::move(k)).Style(TextStyle{Font::System(11.5F), pal.ink_muted}).With(Frame{.width = 68.0F}),
        Text(v.empty() ? "-" : v).Style(TextStyle{Font::System(11.5F), pal.ink}).With(Grow()),
      }.With(Spacing(6.0F));
    };

    body.Add(Text(Tr(strings::insp_props))
                 .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
    body.Add(Column {
      prop_row(Tr(strings::insp_title), meta.title),
      prop_row(Tr(strings::insp_author), meta.creator),
      prop_row(Tr(strings::insp_format), FormatExtName(doc->Format())),
      prop_row(Tr(strings::insp_producer), meta.application.empty() ? "HuxerUI Lib-Office" : meta.application),
    }.With(Spacing(6.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F),
           CrossAlign(CrossAxisAlignment::Stretch)));

    if (const WordDocument* w = doc->Word()) {
      if (!w->tracked_changes.empty()) {
        body.Add(Text(Tr(strings::insp_tracked) + " (" + std::to_string(w->tracked_changes.size()) + ")")
                     .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
                     .With(Padding(EdgeInsets{.top = 6.0F})));
        body.Add(
            Row {
              MiniToggle(Tr(strings::btn_accept_all), pal, true, true, FontWeight::SemiBold, FontSlant::Normal,
                         TextDecoration::None, [controller] { controller.AcceptAllTrackedChanges(); }, 86.0F),
              MiniToggle(Tr(strings::btn_reject_all), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                         TextDecoration::None, [controller] { controller.RejectAllTrackedChanges(); }, 86.0F),
            }.With(Spacing(6.0F)));
        for (const auto& tc : w->tracked_changes) {
          const bool is_del = (tc.kind == TrackedChange::Kind::Deletion);
          const std::string author = tc.author.empty() ? "Author" : tc.author;
          const std::string action_hdr = UseString(StringVariant::Format(
              is_del ? strings::insp_deleted_by : strings::insp_inserted_by, author));
          body.Add(
              Row {
                Column {}.With(Frame{.width = 3.0F}, Background(is_del ? pal.danger : pal.accent)),
                Column {
                  Text(action_hdr)
                      .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold),
                                       is_del ? pal.danger : pal.accent_ink}),
                  Text(tc.text).Style(TextStyle{
                      Font::System(11.5F), pal.ink,
                      is_del ? TextDecoration::StrikeThrough : TextDecoration::Underline}),
                }.With(Grow(), Spacing(2.0F), Padding(EdgeInsets::Symmetric(8.0F, 6.0F))),
              }.With(Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(5.0F),
                     CrossAlign(CrossAxisAlignment::Stretch)));
        }
      }

      body.Add(Text(Tr(strings::insp_comments) + " (" + std::to_string(w->comments.size()) + ")")
                   .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
                   .With(Padding(EdgeInsets{.top = 6.0F})));

      auto c_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F, {}, pal.surface);
      body.Add(
          Row {
            Theme(c_theme,
                  TextField(new_comment_val)
                      .Placeholder(Tr(strings::insp_comment_hint))
                      .OnChanged([new_comment_val](const TextEditingValue& v) { new_comment_val = v; })
                      .OnSubmitted([controller, new_comment_val] {
                        if (!new_comment_val->text.empty()) {
                          controller.AddWordComment("You", new_comment_val->text);
                          new_comment_val = TextEditingValue::FromText("");
                        }
                      })
                      .With(Grow())),
            MiniToggle(Tr(strings::insp_add), pal, !new_comment_val->text.empty(), !new_comment_val->text.empty(),
                       FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                       [controller, new_comment_val] {
                         if (!new_comment_val->text.empty()) {
                           controller.AddWordComment("You", new_comment_val->text);
                           new_comment_val = TextEditingValue::FromText("");
                         }
                       }, 44.0F),
          }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));

      for (const auto& c : w->comments) {
        const std::string initial = SafeFirstUtf8CodePoint(c.author, "R");
        body.Add(
            Column {
              Row {
                Row {
                  Text(initial).Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Bold), Color::White()}),
                }.With(
                    Frame{.width = 20.0F, .height = 20.0F},
                    MainAlign(MainAxisAlignment::Center),
                    CrossAlign(CrossAxisAlignment::Center),
                    Background(pal.accent),
                    CornerRadius(10.0F)),
                Text(c.author.empty() ? "Reviewer" : c.author)
                    .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
              }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
              Text(c.text).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}),
            }.With(
                Spacing(5.0F),
                Padding(10.0F),
                Background(Color::Rgb(255, 252, 240)),
                Border(Color::Rgb(235, 218, 168), 1.0F),
                CornerRadius(6.0F),
                CrossAlign(CrossAxisAlignment::Stretch)));
      }
    }
  } else {
    const std::string& text = cached_text;
    body.Add(
        Text(text)
            .Style(TextStyle{Font::Monospace(11.0F), pal.ink})
            .With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F)));
  }

  const std::array<std::string, 4> tab_labels = {
      Tr(strings::insp_info), Tr(strings::insp_markdown),
      Tr(strings::insp_llm), Tr(strings::insp_json),
  };
  Views tab_bar;
  for (std::size_t i = 0; i < 4; ++i) {
    const bool active = (cur_tab == i);
    tab_bar.Add(
        Column {
          Text(tab_labels[i])
              .Align(TextAlign::Center)
              .Style(TextStyle{
                  Font::System(11.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                  active ? pal.accent_ink : pal.ink_secondary})
              .With(Padding(EdgeInsets::Symmetric(7.0F, 8.0F))),
          Column {}.With(Frame{.height = 2.0F}, Background(active ? pal.accent : Color::Transparent())),
        }.With(CrossAlign(CrossAxisAlignment::Stretch), PointerCursor(PointerCursorKind::Hand))
            .OnClick([tab, i] { tab = i; }));
  }
  tab_bar.Add(Spacer());

  return Column {
    Row { std::move(tab_bar) }.With(
        Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
        Background(pal.surface),
        Border(pal.hairline, 1.0F)),
    ScrollView(Column { std::move(body) }.With(
        Spacing(8.0F), Padding(12.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), ScrollBar()),
  }.With(
      Frame{.width = 284.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View OfficeView(OfficeController controller, OfficeViewOptions options) {
  const DocumentFormat fmt = controller.Format();
  if (fmt == DocumentFormat::Docx) {
    return WordCanvasView(controller, options.word);
  }
  if (fmt == DocumentFormat::Xlsx) {
    Views col;
    if (controller.ShowFormulaBar()) {
      col.Add(SpreadsheetFormulaBar(controller, options.spreadsheet.editable));
    }
    col.Add(SpreadsheetGridView(controller, options.spreadsheet));
    col.Add(SpreadsheetTabBar(controller, options.spreadsheet.editable));
    return Column { std::move(col) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }
  if (fmt == DocumentFormat::Pptx) {
    if (controller.IsPresenting()) {
      const OfficeDocument* doc = controller.Document();
      if (doc && doc->PresentationData() && !doc->PresentationData()->slides.empty()) {
        const auto& pres = *doc->PresentationData();
        const std::size_t idx = std::min(controller.ActiveSlideIndex(), pres.slides.size() - 1);
        const Slide& slide = pres.slides[idx];
        const SlideVisualTheme theme = ResolveSlideTheme(pres.theme_id);
        const Color sbg = slide.background_rgb.empty() ? theme.slide_bg : ParseHexColor(slide.background_rgb, theme.slide_bg);
        std::string body_txt;
        for (const auto& el : slide.elements) {
          if (el.kind == SlideElementKind::Body || el.kind == SlideElementKind::TextBox) {
            if (!body_txt.empty()) body_txt += "\n\n";
            body_txt += el.PlainText();
          }
        }
        return Column {
          Row {
            Spacer(),
            Column {
              Column {}.With(Frame{.height = 8.0F}, Background(theme.stripe)),
              Column {
                Text(slide.title).Style(TextStyle{Font::System(38.0F).WithWeight(FontWeight::Bold), theme.title_ink}),
                Column {}.With(Frame{.height = 2.0F}, Background(theme.divider)),
                Text(body_txt).Style(TextStyle{Font::System(20.0F), theme.body_ink}).With(Grow()),
                Row {
                  Text(std::to_string(idx + 1) + " / " + std::to_string(pres.slides.size()))
                      .Style(TextStyle{Font::System(12.0F), theme.footer_ink}),
                  Spacer(),
                },
              }.With(Grow(), Spacing(22.0F), Padding(54.0F), CrossAlign(CrossAxisAlignment::Stretch)),
            }.With(
                Frame{.width = 960.0F, .height = 540.0F},
                Background(sbg),
                CrossAlign(CrossAxisAlignment::Stretch),
                PointerCursor(PointerCursorKind::Hand))
                .OnClick([controller] { controller.NextSlide(); }),
            Spacer(),
          }.With(Grow(), CrossAlign(CrossAxisAlignment::Center)),
          Row {
            Spacer(),
            Row {
              Text(Tr(strings::btn_prev)).Style(TextStyle{
                  Font::System(12.0F).WithWeight(FontWeight::Medium),
                  idx > 0 ? Color::White() : Color::Rgb(110, 118, 130)}),
            }.With(Frame{.width = 70.0F, .height = 28.0F},
                   MainAlign(MainAxisAlignment::Center),
                   CrossAlign(CrossAxisAlignment::Center),
                   Background(idx > 0 ? Color::Rgb(42, 48, 60) : Color::Rgb(30, 34, 42)),
                   Border(Color::Rgb(62, 70, 86), 1.0F),
                   CornerRadius(4.0F),
                   PointerCursor(idx > 0 ? PointerCursorKind::Hand : PointerCursorKind::Default))
                .OnClick([controller, can = (idx > 0)] {
                  if (can) controller.PrevSlide();
                }),
            Text(std::to_string(idx + 1) + " / " + std::to_string(pres.slides.size()))
                .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Medium), Color::Rgb(220, 226, 236)})
                .With(Padding(EdgeInsets::Symmetric(8.0F, 0.0F))),
            Row {
              Text(Tr(strings::btn_next)).Style(TextStyle{
                  Font::System(12.0F).WithWeight(FontWeight::Medium),
                  idx + 1 < pres.slides.size() ? Color::White() : Color::Rgb(110, 118, 130)}),
            }.With(Frame{.width = 70.0F, .height = 28.0F},
                   MainAlign(MainAxisAlignment::Center),
                   CrossAlign(CrossAxisAlignment::Center),
                   Background(idx + 1 < pres.slides.size() ? Color::Rgb(42, 48, 60) : Color::Rgb(30, 34, 42)),
                   Border(Color::Rgb(62, 70, 86), 1.0F),
                   CornerRadius(4.0F),
                   PointerCursor(idx + 1 < pres.slides.size() ? PointerCursorKind::Hand : PointerCursorKind::Default))
                .OnClick([controller, can = (idx + 1 < pres.slides.size())] {
                  if (can) controller.NextSlide();
                }),
            Row {
              Text(Tr(strings::btn_exit_show)).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
            }.With(Frame{.width = 92.0F, .height = 28.0F},
                   MainAlign(MainAxisAlignment::Center),
                   CrossAlign(CrossAxisAlignment::Center),
                   Background(Color::Rgb(210, 71, 38)),
                   CornerRadius(4.0F),
                   PointerCursor(PointerCursorKind::Hand))
                .OnClick([controller] { controller.SetPresenting(false); }),
            Spacer(),
          }.With(Spacing(10.0F), Padding(12.0F), Background(Color::Rgb(24, 28, 36)), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Grow(), Background(Color::Rgb(14, 17, 22)), CrossAlign(CrossAxisAlignment::Stretch));
      }
    }

    Views stage_col;
    stage_col.Add(SlideStageView(controller, options.presentation.editable));
    if (options.presentation.show_notes && controller.ShowSpeakerNotes() && !controller.SlideSorterMode()) {
      stage_col.Add(SlideNotesView(controller, options.presentation.editable));
    }
    Views row;
    if (options.presentation.show_thumbnails && !controller.SlideSorterMode()) {
      row.Add(SlideThumbnailListView(controller, options.presentation.editable));
    }
    row.Add(Column { std::move(stage_col) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
    return Row { std::move(row) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }

  return Column {
    Text("Open or create a Word (.docx), Spreadsheet (.xlsx), or Presentation (.pptx) document.")
        .Style(TextStyle{Font::System(13.5F), Color::Rgb(108, 117, 128)}),
  }.With(
      Padding(40.0F),
      Grow(),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(Color::Rgb(234, 237, 242)));
}

} // namespace huxerui::office
