#include <huxerui/office/view.h>

#include "internal/comments.h"
#include "internal/controller_access.h"
#include "internal/document_text.h"
#include "internal/paint.h"
#include "internal/text_util.h"
#include "internal/para_layout.h"
#include "internal/view_chrome.h"
#include "internal/view_surfaces.h"
#include "internal/video.h"

#include <huxerui/animation.h>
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
#include <filesystem>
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

void AddDefaultSlide(const OfficeController& controller) {
  controller.Presentation().AddSlide(ActionText(strings::ctx_new_slide), ActionText(strings::ppt_body_placeholder));
}

std::string FormatExtName(DocumentFormat fmt) {
  switch (fmt) {
    case DocumentFormat::Docx: return "docx";
    case DocumentFormat::Xlsx: return "xlsx";
    case DocumentFormat::Pptx: return "pptx";
    default: return "office";
  }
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
    p.ink_disabled = Color::Rgb(84, 96, 116);
    if (fmt == DocumentFormat::Xlsx) {
      p.accent_soft = Color::Rgb(26, 62, 46);
      p.accent_border = Color::Rgb(54, 138, 96);
      p.accent_ink = Color::Rgb(110, 231, 183);
    } else if (fmt == DocumentFormat::Pptx) {
      p.accent_soft = Color::Rgb(68, 42, 34);
      p.accent_border = Color::Rgb(172, 90, 66);
      p.accent_ink = Color::Rgb(253, 186, 116);
    } else {
      p.accent_soft = Color::Rgb(44, 58, 82);
      p.accent_border = Color::Rgb(86, 124, 184);
      p.accent_ink = Color::Rgb(147, 197, 253);
    }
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
    p.ink_disabled = Color::Rgb(148, 168, 152);
  }
  return p;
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
  const bool light_ink = (0.299F * text_color.red + 0.587F * text_color.green + 0.114F * text_color.blue) > 0.55F;
  const Color def_bg = light_ink ? Color::Rgb(30, 34, 42) : Color::White();
  const Color def_border = light_ink ? Color::Rgb(70, 78, 92) : Color::Rgb(212, 218, 226);
  const Color def_hover_border = light_ink ? Color::Rgb(104, 114, 132) : Color::Rgb(165, 173, 184);
  tf.outlined.background = (bg == Color::Transparent()) ? (borderless ? Color::Transparent() : def_bg) : bg;
  tf.outlined.border = borderless ? Color::Transparent() : def_border;
  tf.outlined.hovered_border = borderless ? Color::Transparent() : def_hover_border;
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
  StringVariant label;
  int group; // 0=system, 1=cjk, 2=latin/mono
};

const std::array<FontCatalogEntry, 20> kFontCatalog = {{
    {"System", strings::font_system, 0},
    {"Microsoft YaHei", strings::font_yahei, 1},
    {"SimSun", strings::font_simsun, 1},
    {"SimHei", strings::font_simhei, 1},
    {"KaiTi", strings::font_kaiti, 1},
    {"FangSong", strings::font_fangsong, 1},
    {"DengXian", strings::font_dengxian, 1},
    {"STXihei", strings::font_stxihei, 1},
    {"Noto Sans SC", strings::font_noto_sc, 1},
    {"Calibri", "Calibri", 2},
    {"Segoe UI", "Segoe UI", 2},
    {"Arial", "Arial", 2},
    {"Times New Roman", "Times New Roman", 2},
    {"Georgia", "Georgia", 2},
    {"Cambria", "Cambria", 2},
    {"Verdana", "Verdana", 2},
    {"Tahoma", "Tahoma", 2},
    {"Consolas", "Consolas", 2},
    {"Courier New", "Courier New", 2},
    {"Cascadia Mono", "Cascadia Mono", 2},
}};

std::string FontDisplayName(std::string_view family) {
  if (family.empty() || family == "System") return Tr(strings::font_system);
  for (const auto& f : kFontCatalog) {
    if (family == f.family_id) return Tr(f.label);
  }
  return std::string(family);
}

struct ChineseFontSize {
  StringResource label;
  double pt;
};

const std::array<ChineseFontSize, 16> kChineseSizes = {{
    {strings::size_chu, 42.0}, {strings::size_xiaochu, 36.0}, {strings::size_yi, 26.0}, {strings::size_xiaoyi, 24.0},
    {strings::size_er, 22.0}, {strings::size_xiaoer, 18.0}, {strings::size_san, 16.0}, {strings::size_xiaosan, 15.0},
    {strings::size_si, 14.0}, {strings::size_xiaosi, 12.0}, {strings::size_wu, 10.5}, {strings::size_xiaowu, 9.0},
    {strings::size_liu, 7.5},  {strings::size_xiaoliu, 6.5},  {strings::size_qi, 5.5},  {strings::size_ba, 5.0},
}};

constexpr std::array<double, 16> kNumericSizes = {
    8.0, 9.0, 10.0, 10.5, 11.0, 12.0, 14.0, 16.0, 18.0, 20.0, 22.0, 24.0, 28.0, 36.0, 48.0, 72.0,
};

std::string FormatFontSizeLabel(double pt, bool use_cn_sizes) {
  if (use_cn_sizes) {
    for (const auto& cs : kChineseSizes) {
      if (std::fabs(pt - cs.pt) < 0.08) return Tr(cs.label);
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
        p.DrawBorder({w * 0.14F, h * 0.36F, w * 0.72F, h * 0.30F}, color, st, CornerRadii{2.0F});
        p.DrawBorder({w * 0.28F, h * 0.56F, w * 0.44F, h * 0.30F}, color, st, CornerRadii{1.0F});
        p.DrawLine({w * 0.36F, h * 0.68F}, {w * 0.64F, h * 0.68F}, color, thin);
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
      case IconKind::ChevronUp:
        p.DrawLine({w * 0.24F, h * 0.62F}, {w * 0.50F, h * 0.36F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.36F}, {w * 0.76F, h * 0.62F}, color, st);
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
      Background(pal.surface),
      Border(pal.border_strong, 1.0F),
      CornerRadius(7.0F),
      Shadow{.color = Color::Rgb(15, 23, 42, 0.14F), .blur_radius = 14.0F},
      CrossAlign(CrossAxisAlignment::Stretch));
}

static View BuildOfficeMenuRows(const PopupContext& ctx, const OfficePalette& pal,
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
                         std::string current_family,
                         std::string grp_sys, std::string grp_cjk, std::string grp_latin,
                         std::function<void(std::string)> on_pick) {
  popup.Show(anchor, [pal, current_family = std::move(current_family),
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
      const std::string fid(f.family_id);
      list.Add(
          Row {
            Text(f.label)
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
          Canvas([surf = pal.surface, br = pal.border_strong, danger = pal.danger](PaintContext& p, Size sz) {
            const Rect r{0.5F, 0.5F, sz.width - 1.0F, sz.height - 1.0F};
            p.DrawRect(r, surf, CornerRadii{2.0F});
            p.DrawLine({r.x + 2.0F, r.y + r.height - 2.0F}, {r.x + r.width - 2.0F, r.y + 2.0F},
                       danger, StrokeStyle{.width = 1.25F});
            p.DrawBorder(r, br, StrokeStyle{.width = 1.0F}, CornerRadii{2.0F});
          }).With(Frame{.width = 14.0F, .height = 14.0F}),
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
                Border(sel ? pal.accent : pal.border_strong, sel ? 2.0F : 0.75F),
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
  const Color fg = !enabled ? pal.ink_disabled : (active ? pal.accent_ink : pal.ink);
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
  const Color fg = !enabled ? pal.ink_disabled : (active ? pal.accent_ink : pal.ink);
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
  const Color fg = !enabled ? pal.ink_disabled : (active ? pal.accent_ink : pal.ink_secondary);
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
               std::function<void()> on_click, bool monospace) {
  const Font sample_font = monospace ? Font::Monospace(sample_sz).WithWeight(sample_w).WithSlant(slant)
                                     : Font::System(sample_sz).WithWeight(sample_w).WithSlant(slant);
  return Column {
    Text(std::move(sample))
        .LineLimit(1)
        .Style(TextStyle{sample_font, sample_col}),
    Text(std::move(caption))
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(9.5F), active ? pal.accent_ink : pal.ink_secondary}),
  }.With(
      Frame{.width = 58.0F, .height = 46.0F},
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

namespace {

constexpr float kRulerThickness = 22.0F;

struct RulerMark {
  WordRulerHandle handle;
  double value;
  float position;
  double minimum;
  double maximum;
  double signed_step;

  double DragValue(double delta) const {
    const double steps = std::round(delta / std::fabs(signed_step));
    if (steps == 0) return value;
    return std::clamp(value + steps * signed_step, minimum, std::max(minimum, maximum));
  }
};

struct RulerMarks {
  RulerMark start;
  RulerMark end;
  RulerMark first{};
  RulerMark left{};
  RulerMark right{};
  const OfficeParagraph* paragraph = nullptr;
};

struct RulerDrag {
  RulerMark mark;
  std::int64_t pointer;
  float origin;
  double preview;
  std::uint64_t revision;
  std::size_t block;
  WordRulerPage page;
};

class WordRulerExtension;

struct WordRulerVisualKey {
  WordRulerPage page;
  Axis axis = Axis::Horizontal;
  OfficePalette palette;
  bool editable = false;
  bool has_paragraph = false;
  double indent_left_pt = 0.0;
  double indent_right_pt = 0.0;
  double first_line_indent_pt = 0.0;
  std::vector<TabStop> tab_stops;
  bool operator==(const WordRulerVisualKey&) const = default;
};

struct WordRulerModifier {
  using Extension = WordRulerExtension;
  OfficeController controller;
  State<WordRulerPage> page;
  Axis axis;
  OfficePalette palette;
  bool editable;
  State<PointerCursorKind> cursor;
  WordRulerVisualKey visual_key;

  bool operator==(const WordRulerModifier& o) const {
    return controller == o.controller && axis == o.axis && palette == o.palette &&
           editable == o.editable && visual_key == o.visual_key;
  }
};

class WordRulerExtension final : public NodeExtension {
public:
  WordRulerExtension(ViewNode&, const WordRulerModifier& mod)
      : config_(mod), visual_key_(ComputeVisualKey(mod)) {
    AttachChangeListener();
  }

  ~WordRulerExtension() override {
    if (unsubscribe_) unsubscribe_();
  }

  void Update(ViewNode&, const WordRulerModifier& mod) {
    const bool had_drag = drag_.has_value();
    const bool need_rebind = (mod.controller != config_.controller || mod.axis != config_.axis);
    if (!mod.editable || need_rebind) {
      drag_.reset();
    }
    config_ = mod;
    if (need_rebind) AttachChangeListener();
    if (drag_ && !CurrentTarget()) drag_.reset();
    const WordRulerVisualKey next = ComputeVisualKey(config_);
    if (next != visual_key_ || had_drag != drag_.has_value()) {
      visual_key_ = next;
      InvalidatePaint();
    }
  }

  PaintInvalidation PrepareGeometry(ViewNode&, TextMeasurer& measurer) override {
    const auto& paper = config_.page->paper;
    if (paper.width <= 0.0F) return PaintInvalidation::None;
    const auto marks = Marks();
    const float start = marks.start.position;
    const float end = marks.end.position;
    const float step = (72.0F / 2.54F) * config_.page->point_scale;
    const int count = (step > 1.0F && end > start) ? static_cast<int>((end - start) / step) + 1 : 0;
    const Color ink_muted = config_.palette.ink_muted;
    const float label_w = Vertical() ? 16.0F : 20.0F;
    if (count > static_cast<int>(tick_layouts_.size()) || tick_ink_ != ink_muted ||
        std::fabs(tick_width_ - label_w) > 0.1F) {
      tick_layouts_.clear();
      tick_ink_ = ink_muted;
      tick_width_ = label_w;
      const TextStyle st{Font::System(9.0F), ink_muted};
      const TextLayoutOptions opts{.align = TextAlign::Center, .wrap = TextWrap::NoWrap};
      const int max_n = std::clamp(count, 0, 128);
      tick_layouts_.reserve(static_cast<std::size_t>(max_n));
      for (int i = 1; i <= max_n; ++i) {
        TextLayout tl = measurer.CreateTextLayout(AttributedText(std::to_string(i)), st, label_w, opts);
        const float h = tl.Metrics().size.height;
        tick_layouts_.push_back({std::move(tl), h});
      }
    }
    return PaintInvalidation::None;
  }

  bool HitTest(ViewNode& node, Point point) const override {
    return config_.editable && node.IsEnabled() && node.ContentBounds().Contains(point) &&
           config_.page->paper.width > 0.0F;
  }

  bool HoverHitTest(ViewNode& node, Point point) const override {
    return HitTest(node, point) && HitMark(Marks(), point).has_value();
  }

  void OnHover(ViewNode&, const HoverEvent& ev) override {
    config_.cursor = ev.type == HoverEventType::Leave ? PointerCursorKind::Default :
                     Vertical() ? PointerCursorKind::ResizeVertical : PointerCursorKind::ResizeHorizontal;
  }

  PointerResult OnPointer(ViewNode&, const PointerEvent& ev) override {
    const auto& ctrl = config_.controller;
    const float position = Vertical() ? ev.position.y : ev.position.x;
    if (!drag_) {
      if (ev.type != PointerEventType::Down || !config_.editable) return PointerResult::Ignored;
      if (ev.changed_button != PointerButton::Primary && ev.changed_button != PointerButton::None) {
        return PointerResult::Ignored;
      }
      const auto mark = HitMark(Marks(), ev.position);
      if (!mark) return PointerResult::Ignored;
      drag_ = RulerDrag{*mark, ev.pointer_id, position, mark->value, ControllerAccess::DocRevision(ctrl),
                        ctrl.Word().SelectedBlockIndex(), config_.page};
      return PointerResult::Capture;
    }
    if (drag_->pointer != ev.pointer_id) return PointerResult::Ignored;
    if (ev.type == PointerEventType::Up && ev.changed_button != PointerButton::Primary &&
        ev.changed_button != PointerButton::None) return PointerResult::Handled;
    const bool lost_button = ev.type == PointerEventType::Move && ev.device_kind == PointerDeviceKind::Mouse &&
                             !ev.IsButtonPressed(PointerButton::Primary);
    if (ev.type == PointerEventType::Cancel || lost_button || !CurrentTarget()) {
      drag_.reset();
    } else if (ev.type == PointerEventType::Move || ev.type == PointerEventType::Up) {
      const auto mark = drag_->mark;
      const double delta = (position - drag_->origin) / config_.page->point_scale;
      const double next = mark.DragValue(delta);
      if (ev.type == PointerEventType::Up) {
        drag_.reset();
        if (next != mark.value) ControllerAccess::SetWordRulerValue(ctrl, mark.handle, config_.page->section, next);
      } else {
        drag_->preview = next;
      }
    }
    InvalidatePaint();
    return PointerResult::Handled;
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    const auto& paper = config_.page->paper;
    if (paper.width <= 0) return;
    const auto marks = Marks();
    const auto& pal = config_.palette;
    const float start = marks.start.position;
    const float end = marks.end.position;
    const float extent = Vertical() ? paper.height : paper.width;
    const float origin = Vertical() ? paper.y : paper.x + kRulerThickness;
    const float thickness = kRulerThickness;
    const StrokeStyle tick{.width = 1.0F};
    const auto strip = [&](float pos, float length) {
      return Vertical() ? Rect{0, pos, thickness, length} : Rect{pos, 0, length, thickness};
    };
    const auto line = [&](float pos, float length, Color color) {
      if (Vertical()) paint.DrawLine({thickness - length, pos}, {thickness, pos}, color, tick);
      else paint.DrawLine({pos, thickness - length}, {pos, thickness}, color, tick);
    };
    paint.PushClip(node.ContentBounds());
    paint.DrawRect(strip(origin, extent), pal.chrome_bg);
    paint.DrawRect(strip(start, std::max(0.0F, end - start)), pal.surface);
    const float step = (72.0F / 2.54F) * config_.page->point_scale;
    for (int i = 1; start + i * step < end; ++i) {
      const float at = start + i * step;
      line(at, 6.0F, pal.ink_muted);
      line(at - step * 0.5F, 4.0F, pal.border_strong);
      if (step < 18.0F && i % 2 != 0) continue;
      const Rect label = Vertical() ? Rect{0, at - 6, 16, 12} : Rect{at - 10, 1, 20, 13};
      if (i >= 1 && static_cast<std::size_t>(i) <= tick_layouts_.size()) {
        const auto& tl = tick_layouts_[static_cast<std::size_t>(i - 1)];
        paint.DrawText({label.x, label.y + (label.height - tl.height) * 0.5F}, tl.layout);
      } else {
        paint.DrawText(label, std::to_string(i), TextStyle{Font::System(9.0F), pal.ink_muted},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
    }
    line(start, thickness, Vertical() ? pal.accent : pal.ink_muted);
    line(end, thickness, Vertical() ? pal.accent : pal.ink_muted);
    if (!Vertical()) {
      auto draw_down_marker = [&](float cx, float top_y, Color fill, Color stroke) {
        Path p;
        p.MoveTo({cx - 4.0F, top_y});
        p.LineTo({cx + 4.0F, top_y});
        p.LineTo({cx + 4.0F, top_y + 4.0F});
        p.LineTo({cx, top_y + 7.5F});
        p.LineTo({cx - 4.0F, top_y + 4.0F});
        p.Close();
        paint.FillPath(p, fill);
        paint.StrokePath(p, stroke, StrokeStyle{.width = 0.9F});
      };
      auto draw_up_marker = [&](float cx, float bot_y, Color fill, Color stroke) {
        Path p;
        p.MoveTo({cx, bot_y - 7.5F});
        p.LineTo({cx + 4.0F, bot_y - 4.0F});
        p.LineTo({cx + 4.0F, bot_y});
        p.LineTo({cx - 4.0F, bot_y});
        p.LineTo({cx - 4.0F, bot_y - 4.0F});
        p.Close();
        paint.FillPath(p, fill);
        paint.StrokePath(p, stroke, StrokeStyle{.width = 0.9F});
      };
      if (marks.paragraph) {
        PaintTabs(paint, marks.paragraph->tab_stops, start, end);
        // Word / WPS classic hourglass indent pointers (white fill + crisp slate/accent outline)
        const Color m_fill = pal.surface;
        const Color m_stroke = pal.ink_secondary;
        draw_down_marker(marks.first.position, 2.0F, m_fill, m_stroke);
        draw_up_marker(marks.left.position, 17.0F, m_fill, m_stroke);
        paint.DrawRect({marks.left.position - 4.0F, 17.5F, 8.0F, 3.0F}, m_fill);
        paint.DrawBorder({marks.left.position - 4.0F, 17.5F, 8.0F, 3.0F}, m_stroke, StrokeStyle{.width = 0.85F});
        draw_up_marker(marks.right.position, 19.5F, m_fill, m_stroke);
      }
    }
    paint.PopClip();
  }

private:
  bool Vertical() const { return config_.axis == Axis::Vertical; }

  bool CurrentTarget() const {
    WordRulerPage page = config_.page;
    if (!Vertical()) page.paper.y = drag_->page.paper.y;
    return drag_->page == page && drag_->revision == ControllerAccess::DocRevision(config_.controller) &&
           drag_->block == config_.controller.Word().SelectedBlockIndex();
  }

  RulerMarks Marks() const {
    const WordRulerPage& page = config_.page;
    const auto& paper = page.paper;
    const auto& margins = page.margins;
    const float point_scale = page.point_scale;
    const auto mark = [&](WordRulerHandle handle, double value, float origin, double step,
                          double minimum, double maximum) {
      if (drag_ && drag_->mark.handle == handle) value = drag_->preview;
      const float scale = step < 0 ? -point_scale : point_scale;
      return RulerMark{handle, value, origin + static_cast<float>(value) * scale, minimum, maximum, step};
    };
    if (Vertical()) {
      const double room = (paper.height - 120.0F) / point_scale;
      return {mark(WordRulerHandle::TopMargin, margins.top, paper.y, 4, 24, std::min(144.0, room - margins.bottom)),
              mark(WordRulerHandle::BottomMargin, margins.bottom, paper.y + paper.height, -4, 24, std::min(144.0, room - margins.top))};
    }
    const float x = paper.x + kRulerThickness;
    const double room = (paper.width - 80.0F) / point_scale;
    RulerMarks result{
        mark(WordRulerHandle::LeftMargin, margins.left, x, 4, 24, std::min(180.0, room - margins.right)),
        mark(WordRulerHandle::RightMargin, margins.right, x + paper.width, -4, 24, std::min(180.0, room - margins.left)),
    };
    const auto* doc = config_.controller.Document();
    const auto* word = doc ? doc->AsWord() : nullptr;
    const auto block = config_.controller.Word().SelectedBlockIndex();
    if (word && block < word->blocks.size() && word->blocks[block].kind == BlockKind::Paragraph) {
      const auto& p = word->blocks[block].paragraph;
      result.paragraph = &p;
      const double available = room - margins.left - margins.right;
      const double first = std::max(0.0, p.first_line_indent_pt);
      result.left = mark(WordRulerHandle::LeftIndent, p.indent_left_pt, result.start.position, 6, 0,
                         std::min(240.0, available - first - p.indent_right_pt));
      result.first = mark(WordRulerHandle::FirstLine, p.first_line_indent_pt, result.left.position, 6,
                          -std::clamp(p.indent_left_pt, 0.0, 72.0),
                          std::min(120.0, available - p.indent_left_pt - p.indent_right_pt));
      result.right = mark(WordRulerHandle::RightIndent, p.indent_right_pt, result.end.position, -6, 0,
                          std::min(240.0, available - first - p.indent_left_pt));
      result.first.position = std::max(result.start.position, result.first.position);
    }
    return result;
  }

  std::optional<RulerMark> HitMark(const RulerMarks& marks, Point pt) const {
    const float axis = Vertical() ? pt.y : pt.x;
    const auto near = [axis](RulerMark mark) { return std::fabs(axis - mark.position) <= 5.0F; };
    if (marks.paragraph) {
      if (pt.y < 9 && near(marks.first)) return marks.first;
      if (pt.y >= 14 && near(marks.left)) return marks.left;
      if (pt.y >= 9 && pt.y < 14 && near(marks.right)) return marks.right;
    }
    if (near(marks.start)) return marks.start;
    if (near(marks.end)) return marks.end;
    return std::nullopt;
  }

  void PaintTabs(PaintContext& p, const std::vector<TabStop>& tabs, float start, float end) const {
    for (const auto& ts : tabs) {
      const float tx = start + static_cast<float>(ts.position_pt) * config_.page->point_scale;
      if (tx < start || tx > end) continue;
      const Color tc = config_.palette.ink;
      const StrokeStyle ts_st{.width = 1.6F};
      const float by = kRulerThickness - 3.0F;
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
  }

  static WordRulerVisualKey ComputeVisualKey(const WordRulerModifier& mod) {
    WordRulerVisualKey vkey{
        .page = static_cast<WordRulerPage>(mod.page),
        .axis = mod.axis,
        .palette = mod.palette,
        .editable = mod.editable,
    };
    if (mod.axis == Axis::Horizontal) {
      ControllerAccess::SuppressObserveScope no_obs(mod.controller);
      const OfficeDocument* doc = mod.controller.Document();
      const WordDocument* word = doc ? doc->AsWord() : nullptr;
      const std::size_t block = mod.controller.Word().SelectedBlockIndex();
      if (word && block < word->blocks.size() && word->blocks[block].kind == BlockKind::Paragraph) {
        const auto& p = word->blocks[block].paragraph;
        vkey.has_paragraph = true;
        vkey.indent_left_pt = p.indent_left_pt;
        vkey.indent_right_pt = p.indent_right_pt;
        vkey.first_line_indent_pt = p.first_line_indent_pt;
        vkey.tab_stops = p.tab_stops;
      }
    }
    return vkey;
  }

  void AttachChangeListener() {
    if (unsubscribe_) {
      unsubscribe_();
      unsubscribe_ = nullptr;
    }
    if (!Vertical()) {
      unsubscribe_ = ControllerAccess::SubscribeChanges(config_.controller, [this] {
        const bool had_drag = drag_.has_value();
        if (drag_ && !CurrentTarget()) drag_.reset();
        const WordRulerVisualKey next = ComputeVisualKey(config_);
        if (next != visual_key_ || had_drag != drag_.has_value()) {
          visual_key_ = next;
          InvalidatePaint();
        }
      });
    }
  }

  struct CachedTickLabel {
    TextLayout layout;
    float height = 0.0F;
  };

  WordRulerModifier config_;
  WordRulerVisualKey visual_key_;
  std::optional<RulerDrag> drag_;
  std::function<void()> unsubscribe_;
  std::vector<CachedTickLabel> tick_layouts_;
  Color tick_ink_{};
  float tick_width_ = 0.0F;
};

} // namespace

[[huxerui::composable]]
View WordRuler(OfficeController controller, State<WordRulerPage> page, Axis axis,
               const OfficePalette& pal, bool editable) {
  const bool vertical = axis == Axis::Vertical;
  auto cursor = UseState(PointerCursorKind::Default);
  const WordRulerPage cur_page = page;
  WordRulerVisualKey vkey{
      .page = cur_page,
      .axis = axis,
      .palette = pal,
      .editable = editable,
  };
  View ruler = Column {}.With(
      vertical ? Frame{.width = kRulerThickness} : Frame{.height = kRulerThickness},
      Background(pal.chrome_bg), Border(pal.hairline, 1.0F), PointerCursor(cursor),
      WordRulerModifier{controller, page, axis, pal, editable, cursor, std::move(vkey)});
  if (vertical || !editable) return ruler;
  // Secondary presses arrive as raw window events, outside the primary drag recognizer.
  return std::move(ruler).On<ViewEvents::Pointer>([controller, page](const PointerEvent& ev) {
    if (ev.type != PointerEventType::Down || ev.changed_button != PointerButton::Secondary ||
        ev.IsButtonPressed(PointerButton::Primary)) return;
    const double x = (ev.position.x - page->window_x) / page->point_scale;
    if (x < page->margins.left || x > page->paper.width / page->point_scale - page->margins.right) return;
    const double pt = x - page->margins.left;
    if (controller.Word().RemoveTabStop(pt, 6.0)) return;
    const auto align = ev.modifiers.shift ? TabAlign::Right : ev.modifiers.control ? TabAlign::Center : TabAlign::Left;
    controller.Word().AddTabStop(std::round(pt / 6.0) * 6.0, align);
  });
}

SlideVisualTheme ResolveSlideTheme(SlideTheme id) {
  if (id == SlideTheme::OfficeBlue) {
    return {SlideTheme::OfficeBlue, strings::slide_theme_blue, Color::White(), Color::Rgb(43, 87, 154),
            Color::Rgb(43, 87, 154, 0.25F), Color::Rgb(23, 52, 99), Color::Rgb(58, 69, 84), Color::Rgb(132, 141, 152)};
  }
  if (id == SlideTheme::Emerald) {
    return {SlideTheme::Emerald, strings::slide_theme_green, Color::Rgb(248, 252, 249), Color::Rgb(33, 115, 70),
            Color::Rgb(33, 115, 70, 0.25F), Color::Rgb(20, 74, 45), Color::Rgb(54, 72, 62), Color::Rgb(116, 138, 126)};
  }
  if (id == SlideTheme::Midnight) {
    return {SlideTheme::Midnight, strings::slide_theme_midnight, Color::Rgb(20, 29, 46), Color::Rgb(79, 142, 247),
            Color::Rgb(255, 255, 255, 0.18F), Color::White(), Color::Rgb(203, 214, 232), Color::Rgb(142, 158, 184)};
  }
  if (id == SlideTheme::Royal) {
    return {SlideTheme::Royal, strings::slide_theme_purple, Color::Rgb(250, 248, 255), Color::Rgb(109, 40, 217),
            Color::Rgb(109, 40, 217, 0.22F), Color::Rgb(59, 20, 128), Color::Rgb(74, 64, 96), Color::Rgb(136, 124, 160)};
  }
  if (id == SlideTheme::Minimal) {
    return {SlideTheme::Minimal, strings::slide_theme_minimal, Color::White(), Color::Rgb(55, 65, 81),
            Color::Rgb(220, 224, 230), Color::Rgb(17, 24, 39), Color::Rgb(75, 85, 99), Color::Rgb(156, 163, 175)};
  }
  return {SlideTheme::WpsCoral, strings::slide_theme_coral, Color::White(), Color::Rgb(210, 71, 38),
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
  std::string init_title = Tr(strings::doc_quarterly);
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
    Row {
      MiniToggle(Tr(strings::btn_area_chart), pal, cur_kind == ChartKind::Area, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Area; }, 82.0F),
      MiniToggle(Tr(strings::btn_scatter_chart), pal, cur_kind == ChartKind::Scatter, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Scatter; }, 82.0F),
      MiniToggle(Tr(strings::btn_combo_chart), pal, cur_kind == ChartKind::Combo, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = ChartKind::Combo; }, 82.0F),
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
  std::string init_title = Tr(strings::btn_chart);
  ChartKind init_kind = ChartKind::Bar;
  std::string init_range = "A2:B6";
  std::string init_cats = Tr(strings::doc_apac) + ", " + Tr(strings::doc_emea) + ", " + Tr(strings::doc_americas);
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
    Row {
      MiniToggle(Tr(strings::btn_area_chart), pal, cur_kind == ChartKind::Area, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Area); }, 88.0F),
      MiniToggle(Tr(strings::btn_scatter_chart), pal, cur_kind == ChartKind::Scatter, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Scatter); }, 88.0F),
      MiniToggle(Tr(strings::btn_combo_chart), pal, cur_kind == ChartKind::Combo, true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [kind_st] { kind_st = static_cast<int>(ChartKind::Combo); }, 88.0F),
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
  bool init_shrink = false;
  int init_rot = 0;
  std::uint8_t init_indent = 0;
  CellBorderPreset init_border = CellBorderPreset::All;
  CellBorderStyle init_bstyle = CellBorderStyle::Thin;
  bool init_diag_dn = false;
  bool init_diag_up = false;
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
        init_shrink = c->shrink_to_fit;
        init_rot = c->text_rotation_deg;
        init_indent = c->indent_level;
        if (c->EffectiveBorderBottom() != CellBorderStyle::None) init_bstyle = c->EffectiveBorderBottom();
        else if (c->EffectiveBorderTop() != CellBorderStyle::None) init_bstyle = c->EffectiveBorderTop();
        init_diag_dn = (c->border_diag_down_style != CellBorderStyle::None);
        init_diag_up = (c->border_diag_up_style != CellBorderStyle::None);
        init_fill = c->fill_rgb;
      }
    }
  }

  auto num_st = UseState(init_num);
  auto ha_st = UseState(init_ha);
  auto va_st = UseState(init_va);
  auto wrap_st = UseState(init_wrap);
  auto shrink_st = UseState(init_shrink);
  auto rot_st = UseState(init_rot);
  auto indent_st = UseState<int>(static_cast<int>(init_indent));
  auto border_st = UseState(init_border);
  auto bstyle_st = UseState(init_bstyle);
  auto diag_dn_st = UseState(init_diag_dn);
  auto diag_up_st = UseState(init_diag_up);
  auto fill_st = UseState(init_fill);

  const NumberFormatPreset cur_num = num_st;
  const ParagraphAlign cur_ha = ha_st;
  const TableVerticalAlign cur_va = va_st;
  const bool cur_wrap = wrap_st;
  const bool cur_shrink = shrink_st;
  const int cur_rot = rot_st;
  const int cur_indent = indent_st;
  const CellBorderPreset cur_border = border_st;
  const CellBorderStyle cur_bstyle = bstyle_st;
  const bool cur_diag_dn = diag_dn_st;
  const bool cur_diag_up = diag_up_st;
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
      Text(Tr(strings::dlg_cell_border_style)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}).With(Grow()),
      MiniToggle(Tr(strings::border_thin), pal, cur_bstyle == CellBorderStyle::Thin, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Thin; }, 38.0F),
      MiniToggle(Tr(strings::border_medium), pal, cur_bstyle == CellBorderStyle::Medium, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Medium; }, 42.0F),
      MiniToggle(Tr(strings::border_thick), pal, cur_bstyle == CellBorderStyle::Thick, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Thick; }, 38.0F),
      MiniToggle(Tr(strings::border_dashed), pal, cur_bstyle == CellBorderStyle::Dashed, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Dashed; }, 42.0F),
      MiniToggle(Tr(strings::border_double), pal, cur_bstyle == CellBorderStyle::Double, true, FontWeight::Regular,
                 FontSlant::Normal, TextDecoration::None, [bstyle_st] { bstyle_st = CellBorderStyle::Double; }, 42.0F),
    }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_diagonal)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}).With(Grow()),
      MiniToggle("\\", pal, cur_diag_dn, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [diag_dn_st, cur_diag_dn] { diag_dn_st = !cur_diag_dn; }, 34.0F),
      MiniToggle("/", pal, cur_diag_up, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [diag_up_st, cur_diag_up] { diag_up_st = !cur_diag_up; }, 34.0F),
      Text(Tr(strings::dlg_cell_indent)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
      MiniToggle("-", pal, false, cur_indent > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [indent_st, cur_indent] { if (cur_indent > 0) indent_st = cur_indent - 1; }, 22.0F),
      Text(std::to_string(cur_indent)).Align(TextAlign::Center)
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Frame{.width = 20.0F}),
      MiniToggle("+", pal, false, cur_indent < 15, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                 [indent_st, cur_indent] { if (cur_indent < 15) indent_st = cur_indent + 1; }, 22.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_rotation)).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}).With(Grow()),
      MiniToggle("0\xC2\xB0", pal, cur_rot == 0, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 0; }, 34.0F),
      MiniToggle("45\xC2\xB0", pal, cur_rot == 45, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 45; }, 36.0F),
      MiniToggle("90\xC2\xB0", pal, cur_rot == 90, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 90; }, 36.0F),
      MiniToggle("-45\xC2\xB0", pal, cur_rot == -45, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = -45; }, 40.0F),
      MiniToggle("V", pal, cur_rot == 255, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [rot_st] { rot_st = 255; }, 28.0F),
    }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(Tr(strings::dlg_cell_fill)).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
      Row { std::move(fill_dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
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
      }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(2.0F, 2.0F)),
             CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
          .OnClick([wrap_st, cur_wrap] { wrap_st = !cur_wrap; }),
      Spacer(),
      Row {
        Row {
          cur_shrink ? OfficeIcon(IconKind::Check, Color::White(), 11.0F)
                     : View(Column {}.With(Frame{.width = 11.0F, .height = 11.0F})),
        }.With(
            Frame{.width = 16.0F, .height = 16.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(cur_shrink ? pal.accent : pal.surface),
            Border(cur_shrink ? pal.accent : pal.border_strong, 1.0F),
            CornerRadius(3.0F)),
        Text(Tr(strings::dlg_cell_shrink)).Style(TextStyle{Font::System(11.5F), pal.ink}),
      }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(2.0F, 2.0F)),
             CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
          .OnClick([shrink_st, cur_shrink] { shrink_st = !cur_shrink; }),
    }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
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
          .OnClick([controller, num_st, ha_st, va_st, wrap_st, shrink_st, rot_st, indent_st,
                    border_st, bstyle_st, diag_dn_st, diag_up_st, fill_st, init_wrap, init_shrink, ctx] {
            const NumberFormatPreset n = num_st;
            const ParagraphAlign ha = ha_st;
            const TableVerticalAlign va = va_st;
            const bool wr = wrap_st;
            const bool sh = shrink_st;
            const int rt = rot_st;
            const int ind = indent_st;
            const CellBorderPreset bd = border_st;
            const CellBorderStyle bs = bstyle_st;
            const bool ddn = diag_dn_st;
            const bool dup = diag_up_st;
            const std::string fl = fill_st;
            controller.Spreadsheet().FormatNumber(n);
            controller.Spreadsheet().SetActiveCellAlign(ha);
            controller.Spreadsheet().SetActiveCellVerticalAlign(va);
            controller.Spreadsheet().SetBorderStyle(bd, bs);
            controller.Spreadsheet().SetDiagonalBorders(
                ddn ? bs : CellBorderStyle::None,
                dup ? bs : CellBorderStyle::None);
            controller.Spreadsheet().SetActiveCellTextRotation(rt);
            controller.Spreadsheet().SetActiveCellIndent(static_cast<std::uint8_t>(std::clamp(ind, 0, 15)));
            controller.Spreadsheet().SetActiveCellFillColor(fl);
            if (wr != init_wrap) controller.Spreadsheet().ToggleActiveCellWrapText();
            if (sh != init_shrink) controller.Spreadsheet().ToggleActiveCellShrinkToFit();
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
  std::string author;
  if (const OfficeDocument* d = controller.Document(); d && d->AsWorkbook() && !d->AsWorkbook()->sheets.empty()) {
    const std::size_t si = std::min(controller.Spreadsheet().ActiveSheetIndex(), d->AsWorkbook()->sheets.size() - 1);
    const auto sel = controller.Spreadsheet().ActiveCellSelection();
    const auto& sheet = d->AsWorkbook()->sheets[si];
    if (const OfficeCell* c = sheet.CellAt(sel.anchor_row, sel.anchor_col); c && !c->comment.empty()) {
      init_cmt = c->comment;
      const CellPosition pos{sel.anchor_row, sel.anchor_col};
      for (const auto& comment : sheet.comments) {
        if (SheetCommentPosition(comment.anchor) == pos) {
          author = comment.author;
          break;
        }
      }
    }
  }
  auto val = UseState(TextEditingValue::FromText(init_cmt));
  auto apply = [controller, val, ctx, author] {
    controller.Spreadsheet().SetActiveCellComment(author, val->text);
    ctx.Dismiss();
  };
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(strings::dlg_cell_comment_title))
        .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_cell_comment_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted(apply)),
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
          .OnClick(apply),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View TocSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                            std::size_t block_index) {
  std::string init_title = Tr(strings::toc_title);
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
View FootnotePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx, bool is_endnote) {
  auto val = UseState(TextEditingValue::FromText(""));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  return Column {
    Text(Tr(is_endnote ? strings::btn_endnote : strings::dlg_fn_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_fn_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted([controller, val, ctx, is_endnote] {
                if (!val->text.empty()) {
                  if (is_endnote) controller.Word().InsertEndnote(val->text);
                  else controller.Word().InsertFootnote(val->text);
                }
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
          .OnClick([controller, val, ctx, is_endnote] {
            if (!val->text.empty()) {
              if (is_endnote) controller.Word().InsertEndnote(val->text);
              else controller.Word().InsertFootnote(val->text);
            }
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View ColumnFilterPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx, std::uint32_t col) {
  const auto vals = controller.Spreadsheet().DistinctColumnValues(col);
  auto query = UseState(TextEditingValue::FromText(""));
  auto init_selected = [&]() {
    std::vector<std::string> initial;
    if (const auto* doc = controller.Document(); doc && doc->AsWorkbook()) {
      const auto si = controller.Spreadsheet().ActiveSheetIndex();
      if (si < doc->AsWorkbook()->sheets.size()) {
        const auto& af = doc->AsWorkbook()->sheets[si].active_column_filters;
        if (auto it = af.find(col); it != af.end() && !it->second.empty()) {
          return it->second;
        }
      }
    }
    return vals;
  };
  auto selected = UseState<std::vector<std::string>>(init_selected());
  auto input_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 26.0F);
  const std::string q_low = ToLowerAscii(query->text);

  Views check_rows;
  std::size_t shown = 0;
  for (std::size_t i = 0; i < vals.size() && shown < 150; ++i) {
    const std::string& v = vals[i];
    if (!q_low.empty() && ToLowerAscii(v).find(q_low) == std::string::npos) continue;
    ++shown;
    const bool checked = std::find(selected->begin(), selected->end(), v) != selected->end();
    check_rows.Add(Row {
      Text(checked ? "\xE2\x98\x91" : "\xE2\x98\x90")
          .Style(TextStyle{Font::System(12.0F), checked ? pal.accent : pal.ink_muted}),
      Text(v.empty() ? "(Blanks)" : v).LineLimit(1)
          .Style(TextStyle{Font::System(11.5F), pal.ink}).With(Grow()),
    }.With(
        Spacing(6.0F),
        Padding(EdgeInsets::Symmetric(6.0F, 3.0F)),
        Background(checked ? pal.accent_soft : Color::Transparent()),
        CornerRadius(3.0F),
        CrossAlign(CrossAxisAlignment::Center),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([selected, v] {
          std::vector<std::string> next = selected;
          auto it = std::find(next.begin(), next.end(), v);
          if (it != next.end()) next.erase(it);
          else next.push_back(v);
          selected = std::move(next);
        }));
  }

  return Column {
    Row {
      MiniToggle(Tr(strings::btn_sort_az), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                 TextDecoration::None, [controller, col, ctx] {
                   controller.Spreadsheet().SelectCell(1, col);
                   controller.Spreadsheet().SortActiveSheetByColumn(true);
                   ctx.Dismiss();
                 }, 102.0F),
      MiniToggle(Tr(strings::btn_sort_za), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                 TextDecoration::None, [controller, col, ctx] {
                   controller.Spreadsheet().SelectCell(1, col);
                   controller.Spreadsheet().SortActiveSheetByColumn(false);
                   ctx.Dismiss();
                 }, 102.0F),
    }.With(Spacing(6.0F)),
    Theme(input_theme,
          TextField(query)
              .Placeholder(Tr(strings::filter_search_ph))
              .OnChanged([query](const TextEditingValue& v) { query = v; })),
    Row {
      MiniToggle(Tr(strings::filter_select_all), pal, selected->size() == vals.size(), true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [selected, vals] { selected = vals; }, 96.0F),
      MiniToggle(Tr(strings::filter_clear_all), pal, selected->empty(), true, FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [selected] { selected = std::vector<std::string>{}; }, 74.0F),
    }.With(Spacing(6.0F)),
    ScrollView(Column { std::move(check_rows) }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Frame{.height = 148.0F}, Padding(2.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
              CornerRadius(4.0F)),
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
          .OnClick([controller, col, selected, vals, ctx] {
            std::vector<std::string> chosen = selected;
            if (chosen.size() >= vals.size()) {
              controller.Spreadsheet().ApplyColumnFilter(col, {});
            } else if (!chosen.empty()) {
              controller.Spreadsheet().ApplyColumnFilter(col, std::move(chosen));
            }
            ctx.Dismiss();
          }),
    }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(Spacing(7.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View EquationPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                         std::optional<std::pair<std::size_t, std::size_t>> edit_target,
                         std::string initial_expr) {
  const std::string seed = initial_expr.empty()
                               ? std::string("x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}")
                               : std::move(initial_expr);
  auto val = UseState(TextEditingValue::FromText(seed));
  auto input_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
  auto commit = [controller, val, ctx, edit_target] {
    if (!val->text.empty()) {
      if (edit_target.has_value()) {
        controller.Word().EditEquation(edit_target->first, edit_target->second, val->text);
      } else {
        controller.Word().InsertEquation(val->text);
      }
    }
    ctx.Dismiss();
  };
  auto preset_btn = [&](std::string label, std::string formula) {
    return MiniToggle(std::move(label), pal, val->text == formula, true, FontWeight::Medium, FontSlant::Italic,
                      TextDecoration::None, [val, f = std::move(formula)] {
                        val = TextEditingValue::FromText(f);
                      }, 86.0F);
  };
  Views footer_row;
  if (edit_target.has_value()) {
    footer_row.Add(MiniToggle(Tr(strings::btn_delete), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                              TextDecoration::None, [controller, edit_target, ctx] {
                                controller.Word().DeleteEquation(edit_target->first, edit_target->second);
                                ctx.Dismiss();
                              }, 58.0F));
  }
  footer_row.Add(Spacer());
  footer_row.Add(MiniToggle(Tr(strings::btn_cancel), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                            TextDecoration::None, [ctx] { ctx.Dismiss(); }, 62.0F));
  footer_row.Add(Row {
    Text(Tr(strings::link_apply))
        .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
  }.With(
      Padding(EdgeInsets::Symmetric(14.0F, 5.0F)),
      Background(pal.accent),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(commit));

  return Column {
    Text(Tr(strings::dlg_eq_title))
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    Theme(input_theme,
          TextField(val)
              .Placeholder(Tr(strings::dlg_eq_placeholder))
              .OnChanged([val](const TextEditingValue& v) { val = v; })
              .OnSubmitted(commit)),
    Text(Tr(strings::dlg_eq_presets))
        .Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Medium), pal.ink_muted}),
    Row {
      preset_btn("Quadratic", "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}"),
      preset_btn("Matrix", "A = \\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"),
      preset_btn("E = mc²", "E = mc^2"),
    }.With(Spacing(4.0F)),
    Row {
      preset_btn("∑ Series", "\\sum_{i=1}^{n} x_i^2"),
      preset_btn("∫ Integral", "\\int_{0}^{1} x^2 \\, dx = \\frac{1}{3}"),
      preset_btn("Euler", "e^{i\\pi} + 1 = 0"),
    }.With(Spacing(4.0F)),
    Row { std::move(footer_row) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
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
            controller.Word().SetPageMargins(t, r, b, l);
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
            fs.char_scale_percent = static_cast<int>(
                std::llround(std::clamp(ParseDoubleSafe(sc_val->text, 100.0), 1.0, 600.0)));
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
          .OnClick([controller, cur, logo_val, hdr_val, ftr_val, acc_val, bg_val, num_st, ctx] {
            SlideMaster m = cur;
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
  auto pw_input = UseState(TextEditingValue::FromText(""));
  const int cur_nav = nav_tab;
  const OfficeThemeMode cur_theme = controller.ThemeMode();
  const bool is_protected = controller.IsPasswordProtected();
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
    Row {
      OfficeIcon(IconKind::Printer, Color::White(), 13.0F),
      Text(Tr(strings::menu_print_preview))
          .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Regular), Color::White()}),
    }.With(
        Spacing(8.0F),
        Padding(EdgeInsets::Symmetric(14.0F, 9.0F)),
        CrossAlign(CrossAxisAlignment::Center),
        CornerRadius(6.0F),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller] { controller.SetPrintPreviewOpen(true); }),
    Spacer(),
    Text(Tr(strings::bs_theme)).Style(TextStyle{Font::System(10.5F), Color::Rgb(255, 255, 255, 0.72F)}),
    [&]() -> View {
      auto theme_pill = [&](std::string lbl, OfficeThemeMode tm) -> View {
        const bool active = (cur_theme == tm);
        return Row {
          Text(std::move(lbl)).Style(TextStyle{
              Font::System(11.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Medium),
              Color::White()}),
        }.With(
            Padding(EdgeInsets::Symmetric(8.0F, 5.0F)),
            Background(active ? Color::Rgb(255, 255, 255, 0.28F) : Color::Rgb(255, 255, 255, 0.10F)),
            Border(active ? Color::Rgb(255, 255, 255, 0.75F) : Color::Rgb(255, 255, 255, 0.22F), 1.0F),
            CornerRadius(5.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, tm] { controller.SetThemeMode(tm); });
      };
      return Row {
        theme_pill(Tr(strings::theme_light), OfficeThemeMode::Light),
        theme_pill(Tr(strings::theme_dark), OfficeThemeMode::Dark),
        theme_pill(Tr(strings::theme_eyecare), OfficeThemeMode::EyeCare),
      }.With(Spacing(4.0F));
    }(),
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

    auto pw_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F);
    content.Add(
        Column {
          Row {
            Text(Tr(strings::bs_protect_title))
                .Style(TextStyle{Font::System(13.5F).WithWeight(FontWeight::SemiBold), pal.ink})
                .With(Grow()),
            Text(is_protected ? Tr(strings::bs_protect_active) : Tr(strings::bs_protect_none))
                .Style(TextStyle{
                    Font::System(11.0F).WithWeight(FontWeight::SemiBold),
                    is_protected ? pal.accent_ink : pal.ink_muted})
                .With(Padding(EdgeInsets::Symmetric(8.0F, 3.0F)),
                      Background(is_protected ? pal.accent_soft : pal.chrome_bg),
                      Border(is_protected ? pal.accent_border : pal.hairline, 1.0F),
                      CornerRadius(4.0F)),
          }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
          Text(Tr(strings::bs_protect_hint))
              .Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
          Row {
            Theme(pw_theme,
                  TextField(pw_input)
                      .Placeholder(Tr(strings::bs_protect_placeholder))
                      .OnChanged([pw_input](const TextEditingValue& v) { pw_input = v; })
                      .OnSubmitted([controller, pw_input] {
                        if (!pw_input->text.empty()) {
                          controller.SetDocumentPassword(pw_input->text);
                          pw_input = TextEditingValue::FromText("");
                        }
                      })
                      .With(Grow())),
            Row {
              Text(Tr(strings::bs_protect_set))
                  .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
            }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.accent), CornerRadius(4.0F),
                   PointerCursor(PointerCursorKind::Hand))
                .OnClick([controller, pw_input] {
                  if (!pw_input->text.empty()) {
                    controller.SetDocumentPassword(pw_input->text);
                    pw_input = TextEditingValue::FromText("");
                  }
                }),
            is_protected
                ? MiniToggle(Tr(strings::bs_protect_remove), pal, false, true, FontWeight::Medium,
                             FontSlant::Normal, TextDecoration::None,
                             [controller, pw_input] {
                               controller.SetDocumentPassword({});
                               pw_input = TextEditingValue::FromText("");
                             }, 72.0F)
                : View(Column {}.With(Frame{.width = 1.0F})),
          }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(8.0F), Padding(14.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
               CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Stretch)));
  }

  return Row {
    std::move(sidebar),
    ScrollView(Column { std::move(content) }.With(Spacing(12.0F), Padding(24.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), Background(pal.chrome_bg), ScrollBar()),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View OfficePrintPreviewView(OfficeController controller, OfficePalette pal) {
  auto paper_idx = UseState<int>(0);    // 0: A4, 1: Letter, 2: A3
  auto landscape = UseState<bool>(controller.Format() == DocumentFormat::Pptx);
  auto margin_idx = UseState<int>(0);   // 0: Normal (72), 1: Narrow (36), 2: Wide (96)
  auto page_idx = UseState<std::size_t>(0);
  auto preview_zoom = UseState<float>(0.85F);
  auto tasks = UseTaskScope();
  auto owner_win = UseWindow();
  std::shared_ptr<FilePicker> file_picker;
  try {
    file_picker = UseService<FilePicker>();
  } catch (...) {
  }
  std::shared_ptr<print::PrintService> print_service;
  try {
    print_service = UseService<print::PrintService>();
  } catch (...) {
  }

  const int cur_paper = paper_idx;
  const bool cur_land = landscape;
  const int cur_margin = margin_idx;
  const float cur_zoom = preview_zoom;

  Size portrait_sz{595.3F, 841.9F};
  if (cur_paper == 1) portrait_sz = {612.0F, 792.0F};
  else if (cur_paper == 2) portrait_sz = {841.9F, 1190.6F};
  const Size oriented_sz = cur_land ? Size{portrait_sz.height, portrait_sz.width} : portrait_sz;
  const float m_pt = (cur_margin == 1) ? 36.0F : ((cur_margin == 2) ? 96.0F : 72.0F);
  const float eff_m = (controller.Format() == DocumentFormat::Pptx) ? 24.0F : m_pt;
  const print::PageGeometry geom{
      .paper_size = oriented_sz,
      .printable_area = Rect{eff_m, eff_m, std::max(40.0F, oriented_sz.width - 2.0F * eff_m),
                             std::max(40.0F, oriented_sz.height - 2.0F * eff_m)},
      .orientation = cur_land ? print::Orientation::Landscape : print::Orientation::Portrait,
  };

  auto printable = controller.BuildPrintableDocument();
  std::vector<print::PagePainter> painters;
  if (printable.paginate) {
    auto res = printable.paginate(geom);
    if (res.Succeeded()) painters = std::move(res.Value());
  }
  const std::size_t total_pages = std::max<std::size_t>(1, painters.size());
  const std::size_t cur_page = std::min<std::size_t>(page_idx, total_pages - 1);
  if (page_idx != cur_page) page_idx = cur_page;

  const auto page_of_label = UseString(StringVariant::Format(strings::pp_page_of, cur_page + 1, total_pages));
  const float canvas_w = std::max(120.0F, oriented_sz.width * cur_zoom);
  const float canvas_h = std::max(120.0F, oriented_sz.height * cur_zoom);

  print::PagePainter active_painter = cur_page < painters.size() ? painters[cur_page] : print::PagePainter{};

  View controls = Column {
    Row {
      OfficeIcon(IconKind::ChevronLeft, pal.ink, 14.0F),
      Text(Tr(strings::pp_close)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
    }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(10.0F, 8.0F)), Background(pal.surface),
           Border(pal.hairline, 1.0F), CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Center),
           PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller] { controller.SetPrintPreviewOpen(false); }),
    Row {
      OfficeIcon(IconKind::Printer, Color::White(), 14.0F),
      Text(Tr(strings::pp_print_now)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
    }.With(Spacing(8.0F), Padding(EdgeInsets::Symmetric(12.0F, 9.0F)), Background(pal.accent), CornerRadius(6.0F),
           MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center),
           PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller, print_service, tasks, owner_win, portrait_sz, cur_land, eff_m] {
          if (!print_service) return;
          print::PrintOptions opts = controller.DefaultPrintOptions();
          opts.settings.paper_size = portrait_sz;
          opts.settings.orientation = cur_land ? print::Orientation::Landscape : print::Orientation::Portrait;
          opts.settings.margins = print::Margins{eff_m, eff_m, eff_m, eff_m};
          tasks.Launch([print_service, owner_win, controller, opts]() -> Task<void> {
            try {
              (void)co_await print_service->ShowDialogAsync(owner_win, controller.BuildPrintableDocument(), opts);
            } catch (...) {
            }
          });
        }),
    Row {
      OfficeIcon(IconKind::FileMenu, pal.accent, 14.0F),
      Text(Tr(strings::btn_export_pdf)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
    }.With(Spacing(8.0F), Padding(EdgeInsets::Symmetric(12.0F, 8.0F)), Background(pal.accent_soft),
           Border(pal.accent, 1.0F), CornerRadius(6.0F),
           MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center),
           PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller, file_picker, tasks, portrait_sz, cur_land, eff_m] {
          if (!file_picker || !file_picker->CanSaveFiles()) return;
          PdfExportOptions pdf_opts{
              .landscape = cur_land,
              .page_width_pt = static_cast<double>(portrait_sz.width),
              .page_height_pt = static_cast<double>(portrait_sz.height),
              .margin_pt = static_cast<double>(eff_m),
          };
          tasks.Launch([file_picker, controller, pdf_opts]() -> Task<void> {
            std::string base = controller.DisplayName().empty() ? std::string("document") : controller.DisplayName();
            if (const std::size_t dot = base.find_last_of('.'); dot != std::string::npos) base = base.substr(0, dot);
            const std::string pdf_name = base + ".pdf";
            std::error_code ec;
            const auto tmp_path = std::filesystem::temp_directory_path(ec) / ("huxerui_office_pdf_" + pdf_name);
            File tmp_file(tmp_path.string());
            if (!controller.ExportPdf(tmp_file, pdf_opts).Succeeded()) co_return;
            SaveFileOptions opts{
                .suggested_name = pdf_name,
                .filter = FilePickerFilter{.name = "PDF", .extensions = {"pdf"}},
            };
            (void)co_await file_picker->SaveFileAsync(tmp_file, opts);
          });
        }),
    Text(Tr(strings::pp_paper)).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
    Row {
      MiniToggle("A4", pal, cur_paper == 0, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [paper_idx] { paper_idx = 0; }, 62.0F),
      MiniToggle("Letter", pal, cur_paper == 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [paper_idx] { paper_idx = 1; }, 64.0F),
      MiniToggle("A3", pal, cur_paper == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [paper_idx] { paper_idx = 2; }, 62.0F),
    }.With(Spacing(4.0F)),
    Text(Tr(strings::pp_orient)).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::menu_portrait), pal, !cur_land, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [landscape] { landscape = false; }, 96.0F),
      MiniToggle(Tr(strings::menu_landscape), pal, cur_land, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [landscape] { landscape = true; }, 96.0F),
    }.With(Spacing(4.0F)),
    Text(Tr(strings::pp_margins)).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::pp_margin_normal), pal, cur_margin == 0, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [margin_idx] { margin_idx = 0; }, 62.0F),
      MiniToggle(Tr(strings::pp_margin_narrow), pal, cur_margin == 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [margin_idx] { margin_idx = 1; }, 64.0F),
      MiniToggle(Tr(strings::pp_margin_wide), pal, cur_margin == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [margin_idx] { margin_idx = 2; }, 62.0F),
    }.With(Spacing(4.0F)),
    Row {
      MiniToggle("<", pal, false, cur_page > 0, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [page_idx, cur_page] { if (cur_page > 0) page_idx = cur_page - 1; }, 32.0F),
      Text(page_of_label).Align(TextAlign::Center)
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::Medium), pal.ink}).With(Grow()),
      MiniToggle(">", pal, false, cur_page + 1 < total_pages, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [page_idx, cur_page, total_pages] { if (cur_page + 1 < total_pages) page_idx = cur_page + 1; }, 32.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      MiniToggle("60%", pal, std::fabs(cur_zoom - 0.60F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 0.60F; }, 46.0F),
      MiniToggle("85%", pal, std::fabs(cur_zoom - 0.85F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 0.85F; }, 46.0F),
      MiniToggle("100%", pal, std::fabs(cur_zoom - 1.00F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 1.00F; }, 48.0F),
      MiniToggle("125%", pal, std::fabs(cur_zoom - 1.25F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 1.25F; }, 48.0F),
    }.With(Spacing(4.0F)),
    Spacer(),
  }.With(Frame{.width = 232.0F}, Spacing(10.0F), Padding(16.0F), Background(pal.chrome_bg),
         Border(pal.hairline, 1.0F), CrossAlign(CrossAxisAlignment::Stretch));

  View page_stage = ScrollView(
      Column {
        Canvas([active_painter = std::move(active_painter), cur_zoom, geom](PaintContext& paint, Size sz) {
          const Rect b{0.0F, 0.0F, sz.width, sz.height};
          paint.DrawRect(b, Color::White());
          if (active_painter) {
            paint.PushTransform(Transform2D{.m11 = cur_zoom, .m22 = cur_zoom});
            paint.PushClip(geom.printable_area);
            active_painter(paint);
            paint.PopClip();
            paint.PopTransform();
          }
          paint.DrawBorder(b, Color::Rgb(186, 194, 206), StrokeStyle{.width = 1.0F});
        }).With(
            Frame{.width = canvas_w, .height = canvas_h},
            Shadow{.color = Color::Rgb(15, 23, 42, 0.16F), .blur_radius = 16.0F}),
      }.With(Padding(28.0F), MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center)))
      .With(Grow(), Background(pal.desk_bg), ScrollBar());

  return Row {
    std::move(controls),
    std::move(page_stage),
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
                               const State<StringVariant>& notice) {
  if (src_path.empty()) {
    notice = strings::video_no_source;
    return false;
  }
  try {
    const bool is_http = (src_path.rfind("http://", 0) == 0 || src_path.rfind("https://", 0) == 0);
    media::MediaSource src = is_http ? media::MediaSource(media::MediaHttpSource{.url = src_path})
                                     : media::MediaSource(File(src_path));
    if (!player.Load(std::move(src))) {
      notice = strings::video_unavailable;
      return false;
    }
    notice = StringVariant{};
    (void)player.Play();
    return true;
  } catch (const std::exception&) {
    notice = strings::video_error;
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
  auto notice = UseState(StringVariant{});

  player.OnProgress([progress](const media::MediaProgress& p) { progress = p; });
  player.OnError([notice](const media::MediaError& error) {
    using media::MediaErrorCode;
    switch (error.code) {
      case MediaErrorCode::NotFound: notice = strings::video_not_found; break;
      case MediaErrorCode::PermissionDenied:
      case MediaErrorCode::PlaybackNotAllowed: notice = strings::video_denied; break;
      case MediaErrorCode::InvalidSource: notice = strings::video_invalid; break;
      case MediaErrorCode::Unsupported: notice = strings::video_unsupported; break;
      case MediaErrorCode::Network: notice = strings::video_network; break;
      case MediaErrorCode::Decode: notice = strings::video_decode; break;
      case MediaErrorCode::Output: notice = strings::video_output; break;
      case MediaErrorCode::SeekFailed: notice = strings::video_seek; break;
      default: notice = strings::video_error; break;
    }
  });

  Lifecycle([=]() -> std::function<void()> {
    if (video.media_id.empty()) {
      (void)LoadOfficeVideoIntoPlayer(player, video.source_path, notice);
      return [player] { (void)player.Clear(); };
    }
    if (!doc) {
      notice = strings::video_unavailable;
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
          switch (prepared.Error().code) {
            case OfficeErrorCode::MissingRequiredPart: notice = strings::video_missing; break;
            case OfficeErrorCode::UnsupportedFormat: notice = strings::video_unsupported; break;
            default: notice = strings::video_prepare_error; break;
          }
          co_return;
        }
        playback->file = std::move(prepared.Value());
        (void)LoadOfficeVideoIntoPlayer(player, playback->file->Path(), notice);
      } catch (const std::exception&) {
        notice = strings::video_prepare_error;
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
  const StringVariant error = notice;
  const std::string err_txt = UseString(error);

  return Column {
    Row {
      OfficeIcon(IconKind::Video, pal.accent, 15.0F),
      Text(video.title.empty() ? Tr(strings::btn_video) : video.title)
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
        : View(Text(!video.media_id.empty() ? video.title : video.source_path.empty() ? Tr(strings::video_no_source) : video.source_path)
                   .Style(TextStyle{Font::System(10.5F), pal.ink_muted})),
  }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch));
}

#undef Tr
} // namespace huxerui::office::internal
