#include <huxerui/office/view.h>
#include "internal/controller_access.h"

#include <huxerui/huxerui.h>

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <memory>
#include <numeric>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace huxerui::office {

namespace {

using namespace huxerui;

struct OfficePalette {
  Color accent;
  Color accent_soft;
  Color accent_border;
  Color accent_ink;
  Color desk_bg = Color::Rgb(234, 237, 242);
  Color chrome_bg = Color::Rgb(246, 247, 249);
  Color surface = Color::White();
  Color hairline = Color::Rgb(220, 224, 230);
  Color gridline = Color::Rgb(226, 229, 234);
  Color border_strong = Color::Rgb(203, 209, 217);
  Color ink = Color::Rgb(31, 35, 40);
  Color ink_secondary = Color::Rgb(89, 98, 109);
  Color ink_muted = Color::Rgb(134, 143, 154);
  Color danger = Color::Rgb(196, 43, 28);
};

OfficePalette PaletteFor(DocumentFormat fmt) {
  OfficePalette p;
  if (fmt == DocumentFormat::Xlsx) {
    p.accent = Color::Rgb(33, 115, 70);
    p.accent_soft = Color::Rgb(228, 242, 234);
    p.accent_border = Color::Rgb(150, 204, 174);
    p.accent_ink = Color::Rgb(20, 82, 48);
  } else if (fmt == DocumentFormat::Pptx) {
    p.accent = Color::Rgb(210, 71, 38);
    p.accent_soft = Color::Rgb(252, 236, 232);
    p.accent_border = Color::Rgb(240, 179, 163);
    p.accent_ink = Color::Rgb(154, 46, 20);
  } else {
    p.accent = Color::Rgb(43, 87, 154);
    p.accent_soft = Color::Rgb(232, 241, 252);
    p.accent_border = Color::Rgb(166, 198, 238);
    p.accent_ink = Color::Rgb(27, 64, 120);
  }
  return p;
}

std::string FormatPct(float zoom) {
  return std::to_string(static_cast<int>(std::llround(zoom * 100.0F))) + "%";
}

std::string FormatNumShort(double v) {
  char buf[64];
  if (std::fabs(v - std::round(v)) < 1e-9 && std::fabs(v) < 1e12) {
    std::snprintf(buf, sizeof(buf), "%.0f", v);
  } else {
    std::snprintf(buf, sizeof(buf), "%.2f", v);
  }
  return buf;
}

std::optional<Color> ParseHexRgb(std::string_view hex) {
  if (hex.size() == 7 && hex[0] == '#') hex.remove_prefix(1);
  if (hex.size() != 6) return std::nullopt;
  auto nibble = [](char c) -> int {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return 10 + (c - 'a');
    if (c >= 'A' && c <= 'F') return 10 + (c - 'A');
    return -1;
  };
  int vals[6];
  for (int i = 0; i < 6; ++i) {
    vals[i] = nibble(hex[static_cast<std::size_t>(i)]);
    if (vals[i] < 0) return std::nullopt;
  }
  return Color::Rgb(
      static_cast<std::uint8_t>((vals[0] << 4) | vals[1]),
      static_cast<std::uint8_t>((vals[2] << 4) | vals[3]),
      static_cast<std::uint8_t>((vals[4] << 4) | vals[5]));
}

TextAlign ToTextAlign(ParagraphAlign a) {
  switch (a) {
    case ParagraphAlign::Center: return TextAlign::Center;
    case ParagraphAlign::Right: return TextAlign::Trailing;
    default: return TextAlign::Leading;
  }
}

ThemeDefinition CompactInputTheme(Color accent, bool borderless, float font_size,
                                  FontWeight weight = FontWeight::Regular,
                                  Color text_color = Color::Rgb(31, 35, 40),
                                  float min_height = 24.0F) {
  TextFieldStyle tf = TextFieldStyle::Default();
  tf.variant = TextFieldVariant::Outlined;
  tf.show_label = false;
  tf.text_style = TextStyle{Font::System(font_size).WithWeight(weight), text_color};
  tf.placeholder_style = TextStyle{Font::System(font_size), Color::Rgb(140, 148, 158)};
  tf.caret = accent;
  tf.selection = Color{accent.red, accent.green, accent.blue, 0.22F};
  tf.border_width = borderless ? 0.0F : 1.0F;
  tf.focused_border_width = borderless ? 0.0F : 1.5F;
  tf.padding = borderless ? EdgeInsets::Symmetric(2.0F, 2.0F) : EdgeInsets::Symmetric(7.0F, 3.0F);
  tf.outlined.background = borderless ? Color::Transparent() : Color::White();
  tf.outlined.border = borderless ? Color::Transparent() : Color::Rgb(208, 213, 221);
  tf.outlined.hovered_border = borderless ? Color::Transparent() : Color::Rgb(165, 173, 184);
  tf.outlined.focused_border = borderless ? Color::Transparent() : accent;
  tf.outlined.corner_radii = CornerRadii{borderless ? 0.0F : 3.0F};
  tf.outlined.minimum_height = min_height;
  ThemeDefinition def;
  def.Set(tf);
  return def;
}

ThemeDefinition OfficeSliderTheme(Color accent) {
  SliderStyle sl = SliderStyle::Default();
  sl.width = 96.0F;
  sl.height = 20.0F;
  sl.track_height = 2.0F;
  sl.inactive_track = Color::Rgb(198, 204, 212);
  sl.active_track = accent;
  sl.thumb = accent;
  sl.thumb_width = 10.0F;
  sl.thumb_height = 10.0F;
  sl.hovered_thumb_width = 12.0F;
  sl.hovered_thumb_height = 12.0F;
  sl.pressed_thumb_width = 12.0F;
  sl.pressed_thumb_height = 12.0F;
  sl.stop_indicator_size = 0.0F;
  ThemeDefinition def;
  def.Set(sl);
  return def;
}

enum class IconKind {
  Undo,
  Redo,
  AlignLeft,
  AlignCenter,
  AlignRight,
  BulletList,
  NumberList,
  Table,
  PageBreak,
  ParagraphPlus,
  Trash,
  PageLayout,
  WebLayout,
  Grid,
  AutoSum,
  SheetPlus,
  RowPlus,
  SlidePlus,
  Notes,
  Check,
  Close,
  Search,
  ZoomMinus,
  ZoomPlus,
  ChevronLeft,
  ChevronRight,
  ArrowUp,
  ArrowDown,
};

View OfficeIcon(IconKind kind, Color color, float size = 16.0F) {
  return Canvas([kind, color](PaintContext& p, Size s) {
    const float w = s.width;
    const float h = s.height;
    const StrokeStyle st{.width = 1.4F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
    const StrokeStyle thin{.width = 1.15F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};

    switch (kind) {
      case IconKind::Undo: {
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.68F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.42F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.42F, h * 0.62F}, color, st);
        p.DrawLine({w * 0.68F, h * 0.42F}, {w * 0.78F, h * 0.56F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.56F}, {w * 0.68F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.68F, h * 0.74F}, {w * 0.48F, h * 0.74F}, color, st);
        break;
      }
      case IconKind::Redo: {
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.32F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.58F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.58F, h * 0.62F}, color, st);
        p.DrawLine({w * 0.32F, h * 0.42F}, {w * 0.22F, h * 0.56F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.56F}, {w * 0.32F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.32F, h * 0.74F}, {w * 0.52F, h * 0.74F}, color, st);
        break;
      }
      case IconKind::AlignLeft: {
        p.DrawLine({w * 0.14F, h * 0.24F}, {w * 0.86F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.14F, h * 0.42F}, {w * 0.64F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.14F, h * 0.60F}, {w * 0.82F, h * 0.60F}, color, st);
        p.DrawLine({w * 0.14F, h * 0.78F}, {w * 0.56F, h * 0.78F}, color, st);
        break;
      }
      case IconKind::AlignCenter: {
        p.DrawLine({w * 0.14F, h * 0.24F}, {w * 0.86F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.42F}, {w * 0.76F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.60F}, {w * 0.84F, h * 0.60F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.78F}, {w * 0.72F, h * 0.78F}, color, st);
        break;
      }
      case IconKind::AlignRight: {
        p.DrawLine({w * 0.14F, h * 0.24F}, {w * 0.86F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.42F}, {w * 0.86F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.60F}, {w * 0.86F, h * 0.60F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.78F}, {w * 0.86F, h * 0.78F}, color, st);
        break;
      }
      case IconKind::BulletList: {
        for (float y : {0.26F, 0.50F, 0.74F}) {
          p.DrawCircle({w * 0.20F, h * y}, 1.5F, color);
          p.DrawLine({w * 0.36F, h * y}, {w * 0.86F, h * y}, color, st);
        }
        break;
      }
      case IconKind::NumberList: {
        for (float y : {0.26F, 0.50F, 0.74F}) {
          p.DrawLine({w * 0.16F, h * y}, {w * 0.24F, h * y}, color, st);
          p.DrawLine({w * 0.38F, h * y}, {w * 0.86F, h * y}, color, st);
        }
        break;
      }
      case IconKind::Table: {
        p.DrawBorder({w * 0.14F, h * 0.18F, w * 0.72F, h * 0.64F}, color, thin, CornerRadii{1.5F});
        p.DrawRect({w * 0.15F, h * 0.19F, w * 0.70F, h * 0.18F}, Color{color.red, color.green, color.blue, 0.18F});
        p.DrawLine({w * 0.14F, h * 0.38F}, {w * 0.86F, h * 0.38F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.60F}, {w * 0.86F, h * 0.60F}, color, thin);
        p.DrawLine({w * 0.42F, h * 0.18F}, {w * 0.42F, h * 0.82F}, color, thin);
        p.DrawLine({w * 0.66F, h * 0.18F}, {w * 0.66F, h * 0.82F}, color, thin);
        break;
      }
      case IconKind::PageBreak: {
        p.DrawBorder({w * 0.22F, h * 0.12F, w * 0.56F, h * 0.26F}, color, thin);
        p.DrawBorder({w * 0.22F, h * 0.62F, w * 0.56F, h * 0.26F}, color, thin);
        p.DrawLine({w * 0.12F, h * 0.50F}, {w * 0.88F, h * 0.50F}, color,
                   StrokeStyle{.width = 1.2F, .dash_pattern = {2.5F, 2.0F}});
        break;
      }
      case IconKind::ParagraphPlus: {
        p.DrawLine({w * 0.16F, h * 0.28F}, {w * 0.74F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.56F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.68F, h * 0.70F}, {w * 0.88F, h * 0.70F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.60F}, {w * 0.78F, h * 0.80F}, color, st);
        break;
      }
      case IconKind::Trash: {
        p.DrawLine({w * 0.20F, h * 0.28F}, {w * 0.80F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.18F}, {w * 0.62F, h * 0.18F}, color, st);
        p.DrawBorder({w * 0.28F, h * 0.28F, w * 0.44F, h * 0.54F}, color, thin, CornerRadii{1.5F});
        p.DrawLine({w * 0.44F, h * 0.42F}, {w * 0.44F, h * 0.68F}, color, thin);
        p.DrawLine({w * 0.56F, h * 0.42F}, {w * 0.56F, h * 0.68F}, color, thin);
        break;
      }
      case IconKind::PageLayout: {
        p.DrawBorder({w * 0.20F, h * 0.12F, w * 0.60F, h * 0.76F}, color, thin, CornerRadii{1.5F});
        p.DrawLine({w * 0.32F, h * 0.34F}, {w * 0.68F, h * 0.34F}, color, thin);
        p.DrawLine({w * 0.32F, h * 0.50F}, {w * 0.68F, h * 0.50F}, color, thin);
        p.DrawLine({w * 0.32F, h * 0.66F}, {w * 0.56F, h * 0.66F}, color, thin);
        break;
      }
      case IconKind::WebLayout: {
        p.DrawBorder({w * 0.12F, h * 0.18F, w * 0.76F, h * 0.64F}, color, thin, CornerRadii{2.0F});
        p.DrawLine({w * 0.12F, h * 0.36F}, {w * 0.88F, h * 0.36F}, color, thin);
        p.DrawLine({w * 0.24F, h * 0.52F}, {w * 0.76F, h * 0.52F}, color, thin);
        p.DrawLine({w * 0.24F, h * 0.66F}, {w * 0.64F, h * 0.66F}, color, thin);
        break;
      }
      case IconKind::Grid: {
        p.DrawBorder({w * 0.14F, h * 0.16F, w * 0.72F, h * 0.68F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.50F}, {w * 0.86F, h * 0.50F}, color, thin);
        p.DrawLine({w * 0.50F, h * 0.16F}, {w * 0.50F, h * 0.84F}, color, thin);
        break;
      }
      case IconKind::AutoSum: {
        p.DrawLine({w * 0.76F, h * 0.20F}, {w * 0.24F, h * 0.20F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.20F}, {w * 0.56F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.50F}, {w * 0.24F, h * 0.80F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.80F}, {w * 0.76F, h * 0.80F}, color, st);
        break;
      }
      case IconKind::SheetPlus:
      case IconKind::SlidePlus: {
        p.DrawBorder({w * 0.14F, h * 0.20F, w * 0.72F, h * 0.60F}, color, thin, CornerRadii{2.0F});
        p.DrawLine({w * 0.38F, h * 0.50F}, {w * 0.62F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.38F}, {w * 0.50F, h * 0.62F}, color, st);
        break;
      }
      case IconKind::RowPlus: {
        p.DrawBorder({w * 0.14F, h * 0.22F, w * 0.72F, h * 0.24F}, color, thin);
        p.DrawLine({w * 0.38F, h * 0.70F}, {w * 0.62F, h * 0.70F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.58F}, {w * 0.50F, h * 0.82F}, color, st);
        break;
      }
      case IconKind::Notes: {
        p.DrawBorder({w * 0.16F, h * 0.16F, w * 0.68F, h * 0.68F}, color, thin, CornerRadii{2.0F});
        p.DrawLine({w * 0.16F, h * 0.56F}, {w * 0.84F, h * 0.56F}, color, thin);
        p.DrawLine({w * 0.28F, h * 0.70F}, {w * 0.72F, h * 0.70F}, color, thin);
        break;
      }
      case IconKind::Check: {
        p.DrawLine({w * 0.20F, h * 0.52F}, {w * 0.42F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.74F}, {w * 0.82F, h * 0.28F}, color, st);
        break;
      }
      case IconKind::Close: {
        p.DrawLine({w * 0.26F, h * 0.26F}, {w * 0.74F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.74F, h * 0.26F}, {w * 0.26F, h * 0.74F}, color, st);
        break;
      }
      case IconKind::Search: {
        p.DrawArc({w * 0.44F, h * 0.44F}, w * 0.26F, 0.0F, 6.283F, color, st);
        p.DrawLine({w * 0.64F, h * 0.64F}, {w * 0.84F, h * 0.84F}, color, st);
        break;
      }
      case IconKind::ZoomMinus: {
        p.DrawLine({w * 0.22F, h * 0.50F}, {w * 0.78F, h * 0.50F}, color, st);
        break;
      }
      case IconKind::ZoomPlus: {
        p.DrawLine({w * 0.22F, h * 0.50F}, {w * 0.78F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        break;
      }
      case IconKind::ChevronLeft: {
        p.DrawLine({w * 0.62F, h * 0.24F}, {w * 0.36F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.50F}, {w * 0.62F, h * 0.76F}, color, st);
        break;
      }
      case IconKind::ChevronRight: {
        p.DrawLine({w * 0.38F, h * 0.24F}, {w * 0.64F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.64F, h * 0.50F}, {w * 0.38F, h * 0.76F}, color, st);
        break;
      }
      case IconKind::ArrowUp: {
        p.DrawLine({w * 0.50F, h * 0.78F}, {w * 0.50F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.44F}, {w * 0.50F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.72F, h * 0.44F}, {w * 0.50F, h * 0.22F}, color, st);
        break;
      }
      case IconKind::ArrowDown: {
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.56F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.72F, h * 0.56F}, {w * 0.50F, h * 0.78F}, color, st);
        break;
      }
    }
  }).With(Frame{.width = size, .height = size});
}

View FlatToolBtn(View graphic, const std::string& label, const OfficePalette& pal,
                 bool active, bool enabled, std::function<void()> on_click) {
  const Color bg = active ? pal.accent_soft : Color::Transparent();
  const Color bdr = active ? pal.accent_border : Color::Transparent();
  const Color fg = !enabled ? pal.ink_muted : (active ? pal.accent_ink : pal.ink);
  Views inner;
  inner.Add(std::move(graphic));
  if (!label.empty()) {
    inner.Add(Text(label).Style(TextStyle{Font::System(11.0F), fg}));
  }
  View v = Column { std::move(inner) }.With(
      Spacing(3.0F),
      Padding(EdgeInsets::Symmetric(8.0F, 4.0F)),
      Frame{.height = 50.0F, .min_width = 42.0F},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(bg),
      Border(bdr, 1.0F),
      CornerRadius(4.0F),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default),
      Enabled{enabled});
  if (enabled) {
    v = std::move(v).OnClick(std::move(on_click));
  }
  return v;
}

View MiniToggle(const std::string& label, const OfficePalette& pal, bool active,
                bool enabled, FontWeight weight, FontSlant slant, TextDecoration deco,
                std::function<void()> on_click, float width = 24.0F) {
  const Color bg = active ? pal.accent_soft : Color::Transparent();
  const Color bdr = active ? pal.accent_border : Color::Transparent();
  const Color fg = !enabled ? pal.ink_muted : (active ? pal.accent_ink : pal.ink);
  View v = Row {
    Text(label).Style(TextStyle{Font::System(12.0F).WithWeight(weight).WithSlant(slant), fg, deco}),
  }.With(
      Frame{.width = width, .height = 24.0F},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(bg),
      Border(bdr, 1.0F),
      CornerRadius(3.0F),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default),
      Enabled{enabled});
  if (enabled) {
    v = std::move(v).OnClick(std::move(on_click));
  }
  return v;
}

View MiniIconToggle(IconKind icon, const OfficePalette& pal, bool active, bool enabled,
                    std::function<void()> on_click, float box = 24.0F) {
  const Color bg = active ? pal.accent_soft : Color::Transparent();
  const Color bdr = active ? pal.accent_border : Color::Transparent();
  const Color fg = !enabled ? pal.ink_muted : (active ? pal.accent : pal.ink_secondary);
  View v = Row { OfficeIcon(icon, fg, 14.0F) }.With(
      Frame{.width = box, .height = box},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(bg),
      Border(bdr, 1.0F),
      CornerRadius(3.0F),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default),
      Enabled{enabled});
  if (enabled) {
    v = std::move(v).OnClick(std::move(on_click));
  }
  return v;
}

View RibbonGroup(View content, const std::string& caption, const OfficePalette& pal, bool divider = true) {
  Views cols;
  cols.Add(
      Column {
        Row { std::move(content) }.With(Frame{.height = 52.0F}, CrossAlign(CrossAxisAlignment::Center)),
        Text(caption).Style(TextStyle{Font::System(10.0F), pal.ink_muted}),
      }.With(
          Spacing(2.0F),
          Padding(EdgeInsets::Symmetric(8.0F, 2.0F)),
          CrossAlign(CrossAxisAlignment::Center)));
  if (divider) {
    cols.Add(
        Column {}.With(
            Frame{.width = 1.0F, .height = 56.0F},
            Background(pal.hairline)));
  }
  return Row { std::move(cols) }.With(CrossAlign(CrossAxisAlignment::Center));
}

View StyleCard(const std::string& sample, const std::string& name, float sample_size,
               FontWeight weight, Color sample_color, bool active, const OfficePalette& pal,
               std::function<void()> on_click) {
  return Column {
    Text(sample).Style(TextStyle{Font::System(sample_size).WithWeight(weight), sample_color}).LineLimit(1),
    Text(name).Style(TextStyle{Font::System(10.0F), active ? pal.accent_ink : pal.ink_secondary}).LineLimit(1),
  }.With(
      Frame{.width = 74.0F, .height = 48.0F},
      Padding(EdgeInsets::Symmetric(5.0F, 3.0F)),
      Spacing(2.0F),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : Color::White()),
      Border(active ? pal.accent : pal.hairline, active ? 1.5F : 1.0F),
      CornerRadius(3.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

View ColorSwatch(Color swatch, bool active, const OfficePalette& pal, std::function<void()> on_click) {
  return Row {
    Column {}.With(
        Frame{.width = 12.0F, .height = 12.0F},
        Background(swatch),
        Border(Color::Rgb(0, 0, 0, 0.22F), 1.0F),
        CornerRadius(2.0F)),
  }.With(
      Frame{.width = 20.0F, .height = 20.0F},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : Color::Transparent()),
      Border(active ? pal.accent : Color::Transparent(), 1.0F),
      CornerRadius(3.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

AttributedText BuildParagraphAttributedText(const OfficeParagraph& p, float zoom, bool show_tracked,
                                            const OfficePalette& pal) {
  std::vector<TextSpan> spans;
  if (p.list.has_value()) {
    std::string prefix(static_cast<std::size_t>(p.list->level) * 3, ' ');
    prefix.append(p.list->is_ordered ? "1.  " : "•  ");
    spans.push_back(TextSpan(std::move(prefix)).Style({.foreground = pal.ink_secondary}));
  }

  for (const auto& r : p.runs) {
    if (r.text.empty()) continue;
    if (r.is_deletion && !show_tracked) continue;

    TextSpanStyle st;
    if (r.bold) st.font_weight = FontWeight::Bold;
    if (r.italic) st.font_slant = FontSlant::Italic;
    if (r.font_size_pt.has_value()) {
      st.font_size = static_cast<float>(*r.font_size_pt * 1.25) * zoom;
    }
    TextDecoration deco = TextDecoration::None;
    if (r.underline) deco = deco | TextDecoration::Underline;
    if (r.strikethrough) deco = deco | TextDecoration::StrikeThrough;

    if (r.is_deletion) {
      st.foreground = pal.danger;
      deco = deco | TextDecoration::StrikeThrough;
      st.background = Color::Rgb(253, 236, 234);
    } else if (r.is_insertion && show_tracked) {
      st.foreground = pal.accent;
      deco = deco | TextDecoration::Underline;
      st.background = Color::Rgb(235, 243, 253);
    } else if (!r.color_rgb.empty()) {
      if (auto parsed = ParseHexRgb(r.color_rgb)) {
        st.foreground = *parsed;
      }
    }
    if (deco != TextDecoration::None) {
      st.decoration = deco;
    }
    spans.push_back(TextSpan(r.text).Style(st));
  }

  for (const auto& m : p.math_expressions) {
    spans.push_back(TextSpan(" " + m + " ").Style({
        .font_slant = FontSlant::Italic,
        .foreground = pal.accent_ink,
        .background = pal.accent_soft,
    }));
  }

  if (spans.empty()) {
    spans.push_back(TextSpan(" "));
  }
  return AttributedText(std::span<const TextSpan>(spans));
}

float ParagraphBaseFontSize(const OfficeParagraph& p) {
  if (p.heading_level == 1) return 22.0F;
  if (p.heading_level == 2) return 16.5F;
  if (p.heading_level == 3) return 14.0F;
  if (p.heading_level >= 4) return 13.5F;
  return 13.0F;
}

FontWeight ParagraphBaseWeight(const OfficeParagraph& p) {
  if (p.heading_level == 1) return FontWeight::Bold;
  if (p.heading_level == 2 || p.heading_level == 3) return FontWeight::SemiBold;
  if (p.heading_level >= 4) return FontWeight::Medium;
  return FontWeight::Regular;
}

View RenderWordTable(const OfficeTable& table, const OfficePalette& pal, float content_width, float zoom) {
  const std::size_t cols = std::max<std::size_t>(1, table.ColCount());
  const float col_w = std::max(72.0F * zoom, std::floor(content_width / static_cast<float>(cols)));

  Views rows_v;
  const std::size_t row_limit = std::min<std::size_t>(table.rows.size(), 200);
  for (std::size_t r = 0; r < row_limit; ++r) {
    const auto& row = table.rows[r];
    Views cells_v;
    for (std::size_t c = 0; c < row.cells.size(); ++c) {
      const auto& cell = row.cells[c];
      const std::string text = cell.is_merged_continuation ? std::string{} : cell.PlainText();
      const bool hdr = row.is_header_row || r == 0 || cell.is_header;
      const float cell_w = col_w * static_cast<float>(std::max<std::uint32_t>(1, cell.col_span));
      const Color bg = hdr ? Color::Rgb(240, 244, 249)
                           : ((r % 2 == 0) ? Color::Rgb(251, 252, 254) : Color::White());
      cells_v.Add(
          Column {
            Text(text)
                .Style(TextStyle{
                    Font::System(12.5F * zoom).WithWeight(hdr ? FontWeight::SemiBold : FontWeight::Regular),
                    hdr ? pal.accent_ink : pal.ink}),
          }.With(
              Frame{.width = cell_w},
              Padding(EdgeInsets::Symmetric(10.0F * zoom, 7.0F * zoom)),
              Background(bg),
              Border(pal.border_strong, 1.0F)));
    }
    rows_v.Add(Row { std::move(cells_v) }.With(CrossAlign(CrossAxisAlignment::Stretch)));
  }
  return Column { std::move(rows_v) }.With(
      Padding(EdgeInsets::Symmetric(0.0F, 6.0F * zoom)));
}

View WordHorizontalRuler(float page_width, float margin_x, float zoom, const OfficePalette& pal) {
  const float pw = page_width * zoom;
  const float mx = margin_x * zoom;
  return Row {
    Spacer(),
    Canvas([pw, mx, zoom, pal](PaintContext& p, Size s) {
      p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::Rgb(240, 242, 245));
      p.DrawRect({mx, 3.0F, std::max(0.0F, pw - 2.0F * mx), s.height - 6.0F}, Color::White());
      p.DrawLine({0.0F, s.height - 1.0F}, {s.width, s.height - 1.0F}, pal.hairline, StrokeStyle{.width = 1.0F});

      const float cm_px = 37.8F * zoom;
      const StrokeStyle tick{.width = 1.0F};
      const Color tick_col = Color::Rgb(150, 158, 168);
      const float printable_end = pw - mx;
      int cm = 0;
      for (float x = mx; x <= printable_end + 1.0F; x += cm_px * 0.25F) {
        const bool is_cm = (cm % 4 == 0);
        const bool is_half = (cm % 2 == 0);
        const float th = is_cm ? 8.0F : (is_half ? 5.5F : 3.5F);
        p.DrawLine({x, s.height - 3.0F - th}, {x, s.height - 3.0F}, tick_col, tick);
        if (is_cm && cm > 0) {
          p.DrawText({x - 8.0F, 2.0F, 16.0F, 12.0F}, std::to_string(cm / 4),
                     TextStyle{Font::System(9.0F), pal.ink_muted},
                     TextLayoutOptions{.align = TextAlign::Center});
        }
        ++cm;
      }

      // Left and right indent markers
      p.DrawRect({mx - 3.5F, 3.0F, 7.0F, 5.0F}, pal.accent, CornerRadii{1.0F});
      p.DrawRect({mx - 3.5F, s.height - 8.0F, 7.0F, 5.0F}, pal.accent, CornerRadii{1.0F});
      p.DrawRect({printable_end - 3.5F, s.height - 8.0F, 7.0F, 5.0F}, pal.accent, CornerRadii{1.0F});
    }).With(Frame{.width = pw, .height = 24.0F}),
    Spacer(),
  }.With(
      Frame{.height = 24.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F));
}

} // namespace

[[huxerui::composable]]
huxerui::View OfficeRibbonView(OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt);
  auto active_ribbon_tab = UseState<std::size_t>(0);

  const std::vector<std::string> tab_names =
      (fmt == DocumentFormat::Xlsx)
          ? std::vector<std::string>{"Home", "Insert", "Formulas", "View"}
          : (fmt == DocumentFormat::Pptx
                 ? std::vector<std::string>{"Home", "Insert", "Design", "View"}
                 : std::vector<std::string>{"Home", "Insert", "Layout", "Review", "View"});

  const std::size_t rtab = std::min<std::size_t>(active_ribbon_tab, tab_names.size() - 1);

  Views tab_row;
  for (std::size_t i = 0; i < tab_names.size(); ++i) {
    const bool selected = (i == rtab);
    tab_row.Add(
        Column {
          Text(tab_names[i])
              .Style(TextStyle{
                  Font::System(12.5F).WithWeight(selected ? FontWeight::SemiBold : FontWeight::Regular),
                  selected ? pal.accent : pal.ink})
              .With(Padding(EdgeInsets::Symmetric(14.0F, 5.0F))),
          Column {}.With(
              Frame{.width = 36.0F, .height = 2.5F},
              Background(selected ? pal.accent : Color::Transparent()),
              CornerRadius(1.5F)),
        }.With(
            CrossAlign(CrossAxisAlignment::Center),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([active_ribbon_tab, i] { active_ribbon_tab = i; }));
  }

  // Inspect selected Word paragraph formatting for live toggle highlights
  bool cur_bold = false;
  bool cur_italic = false;
  bool cur_under = false;
  bool cur_strike = false;
  bool cur_bullet = false;
  bool cur_ordered = false;
  ParagraphAlign cur_align = ParagraphAlign::Left;
  std::uint32_t cur_heading = 0;
  std::string cur_color;
  if (const OfficeDocument* doc = controller.Document(); doc && doc->Word()) {
    const std::size_t sel = controller.SelectedBlockIndex();
    if (sel < doc->Word()->blocks.size() && doc->Word()->blocks[sel].kind == BlockKind::Paragraph) {
      const auto& p = doc->Word()->blocks[sel].paragraph;
      cur_align = p.align;
      cur_heading = p.heading_level;
      cur_bullet = p.list.has_value() && !p.list->is_ordered;
      cur_ordered = p.list.has_value() && p.list->is_ordered;
      if (!p.runs.empty()) {
        cur_bold = p.runs.front().bold;
        cur_italic = p.runs.front().italic;
        cur_under = p.runs.front().underline;
        cur_strike = p.runs.front().strikethrough;
        cur_color = p.runs.front().color_rgb;
      }
    }
  }

  Views groups;
  if (rtab == 0) {
    // Home Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Undo, controller.CanUndo() ? pal.ink : pal.ink_muted, 18.0F),
                      "Undo", pal, false, controller.CanUndo(), [controller] { controller.Undo(); }),
          FlatToolBtn(OfficeIcon(IconKind::Redo, controller.CanRedo() ? pal.ink : pal.ink_muted, 18.0F),
                      "Redo", pal, false, controller.CanRedo(), [controller] { controller.Redo(); }),
        }.With(Spacing(2.0F)),
        "History", pal));

    if (fmt == DocumentFormat::Docx) {
      groups.Add(RibbonGroup(
          Column {
            Row {
              MiniToggle("B", pal, cur_bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.ToggleSelectedParagraphBold(); }),
              MiniToggle("I", pal, cur_italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                         [controller] { controller.ToggleSelectedParagraphItalic(); }),
              MiniToggle("U", pal, cur_under, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                         [controller] { controller.ToggleSelectedParagraphUnderline(); }),
              MiniToggle("S", pal, cur_strike, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                         [controller] { controller.ToggleSelectedParagraphStrike(); }),
              MiniToggle("A+", pal, false, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.AdjustSelectedParagraphFontSize(2.0); }, 28.0F),
              MiniToggle("A-", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller] { controller.AdjustSelectedParagraphFontSize(-2.0); }, 28.0F),
            }.With(Spacing(2.0F)),
            Row {
              ColorSwatch(Color::Rgb(31, 35, 40), cur_color.empty(), pal,
                          [controller] { controller.SetSelectedParagraphColor(""); }),
              ColorSwatch(Color::Rgb(43, 87, 154), cur_color == "2B579A", pal,
                          [controller] { controller.SetSelectedParagraphColor("2B579A"); }),
              ColorSwatch(Color::Rgb(196, 43, 28), cur_color == "C42B1C", pal,
                          [controller] { controller.SetSelectedParagraphColor("C42B1C"); }),
              ColorSwatch(Color::Rgb(33, 115, 70), cur_color == "217346", pal,
                          [controller] { controller.SetSelectedParagraphColor("217346"); }),
              ColorSwatch(Color::Rgb(120, 80, 168), cur_color == "7850A8", pal,
                          [controller] { controller.SetSelectedParagraphColor("7850A8"); }),
            }.With(Spacing(4.0F)),
          }.With(Spacing(4.0F)),
          "Font", pal));

      groups.Add(RibbonGroup(
          Column {
            Row {
              MiniIconToggle(IconKind::BulletList, pal, cur_bullet, true,
                             [controller] { controller.ToggleSelectedParagraphList(false); }),
              MiniIconToggle(IconKind::NumberList, pal, cur_ordered, true,
                             [controller] { controller.ToggleSelectedParagraphList(true); }),
            }.With(Spacing(2.0F)),
            Row {
              MiniIconToggle(IconKind::AlignLeft, pal, cur_align == ParagraphAlign::Left || cur_align == ParagraphAlign::Default, true,
                             [controller] { controller.SetSelectedParagraphAlign(ParagraphAlign::Left); }),
              MiniIconToggle(IconKind::AlignCenter, pal, cur_align == ParagraphAlign::Center, true,
                             [controller] { controller.SetSelectedParagraphAlign(ParagraphAlign::Center); }),
              MiniIconToggle(IconKind::AlignRight, pal, cur_align == ParagraphAlign::Right, true,
                             [controller] { controller.SetSelectedParagraphAlign(ParagraphAlign::Right); }),
            }.With(Spacing(2.0F)),
          }.With(Spacing(4.0F)),
          "Paragraph", pal));

      groups.Add(RibbonGroup(
          Row {
            StyleCard("AaBbCc", "Normal", 13.0F, FontWeight::Regular, pal.ink, cur_heading == 0, pal,
                      [controller] { controller.SetSelectedParagraphHeading(0); }),
            StyleCard("AaBbCc", "Heading 1", 15.0F, FontWeight::Bold, pal.accent, cur_heading == 1, pal,
                      [controller] { controller.SetSelectedParagraphHeading(1); }),
            StyleCard("AaBbCc", "Heading 2", 14.0F, FontWeight::SemiBold, pal.accent_ink, cur_heading == 2, pal,
                      [controller] { controller.SetSelectedParagraphHeading(2); }),
            StyleCard("AaBbCc", "Heading 3", 13.0F, FontWeight::Medium, pal.ink_secondary, cur_heading == 3, pal,
                      [controller] { controller.SetSelectedParagraphHeading(3); }),
          }.With(Spacing(4.0F)),
          "Styles", pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::ParagraphPlus, pal.accent, 18.0F), "Paragraph", pal, false, true,
                        [controller] { controller.AddParagraph("New paragraph text", 0); }),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 18.0F), "Table", pal, false, true,
                        [controller] { controller.InsertTable(3, 3); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 17.0F), "Delete", pal, false, true,
                        [controller] { controller.DeleteSelectedBlock(); }),
          }.With(Spacing(2.0F)),
          "Editing", pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 18.0F), "Insert Row", pal, false, true,
                        [controller] { controller.InsertRowAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::SheetPlus, pal.accent, 18.0F), "New Sheet", pal, false, true,
                        [controller] { controller.AddSheet({}); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 17.0F), "Clear Cell", pal, false, true,
                        [controller] { controller.ClearActiveCell(); }),
          }.With(Spacing(2.0F)),
          "Cells", pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.accent, 18.0F), "AutoSum", pal, false, true,
                        [controller] { controller.AutoSumActiveCell(); }),
            FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 18.0F), "Gridlines", pal, controller.ShowGridLines(), true,
                        [controller] { controller.SetShowGridLines(!controller.ShowGridLines()); }),
          }.With(Spacing(2.0F)),
          "Editing", pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SlidePlus, pal.accent, 18.0F), "New Slide", pal, false, true,
                        [controller] { controller.AddSlide("New Slide", "Click to add slide content"); }),
            FlatToolBtn(OfficeIcon(IconKind::ArrowUp, pal.ink, 17.0F), "Move Up", pal, false, true,
                        [controller] { controller.MoveActiveSlide(-1); }),
            FlatToolBtn(OfficeIcon(IconKind::ArrowDown, pal.ink, 17.0F), "Move Down", pal, false, true,
                        [controller] { controller.MoveActiveSlide(1); }),
            FlatToolBtn(OfficeIcon(IconKind::Trash, pal.danger, 17.0F), "Delete", pal, false, true,
                        [controller] { controller.DeleteActiveSlide(); }),
          }.With(Spacing(2.0F)),
          "Slides", pal));

      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Notes, pal.accent, 18.0F), "Notes", pal, controller.ShowSpeakerNotes(), true,
                        [controller] { controller.SetShowSpeakerNotes(!controller.ShowSpeakerNotes()); }),
          }.With(Spacing(2.0F)),
          "Show", pal, false));
    }
  } else if (rtab == 1) {
    // Insert Tab
    if (fmt == DocumentFormat::Docx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::ParagraphPlus, pal.accent, 18.0F), "Paragraph", pal, false, true,
                        [controller] { controller.AddParagraph("New paragraph text", 0); }),
            FlatToolBtn(OfficeIcon(IconKind::ParagraphPlus, pal.accent, 18.0F), "Heading 2", pal, false, true,
                        [controller] { controller.AddParagraph("New Section", 2); }),
            FlatToolBtn(OfficeIcon(IconKind::Table, pal.accent, 18.0F), "Table 3x3", pal, false, true,
                        [controller] { controller.InsertTable(3, 3); }),
            FlatToolBtn(OfficeIcon(IconKind::PageBreak, pal.accent, 18.0F), "Page Break", pal, false, true,
                        [controller] { controller.InsertPageBreak(); }),
          }.With(Spacing(4.0F)),
          "Insert Elements", pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::RowPlus, pal.accent, 18.0F), "Insert Row", pal, false, true,
                        [controller] { controller.InsertRowAtSelection(); }),
            FlatToolBtn(OfficeIcon(IconKind::SheetPlus, pal.accent, 18.0F), "Worksheet", pal, false, true,
                        [controller] { controller.AddSheet({}); }),
          }.With(Spacing(4.0F)),
          "Tables & Sheets", pal, false));
    } else {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::SlidePlus, pal.accent, 18.0F), "Title Slide", pal, false, true,
                        [controller] { controller.AddSlide("Section Title", "Subtitle or key takeaway"); }),
            FlatToolBtn(OfficeIcon(IconKind::SlidePlus, pal.accent, 18.0F), "Content Slide", pal, false, true,
                        [controller] { controller.AddSlide("Key Metrics", "- Item 1\n- Item 2\n- Item 3"); }),
          }.With(Spacing(4.0F)),
          "Slides", pal, false));
    }
  } else if (rtab == 2 && fmt == DocumentFormat::Docx) {
    // Word Layout Tab
    const bool is_page = (controller.WordMode() == WordLayoutMode::PageLayout);
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 18.0F), "Print Layout", pal, is_page, true,
                      [controller] { controller.SetWordMode(WordLayoutMode::PageLayout); }),
          FlatToolBtn(OfficeIcon(IconKind::WebLayout, pal.accent, 18.0F), "Web Layout", pal, !is_page, true,
                      [controller] { controller.SetWordMode(WordLayoutMode::WebFlow); }),
          FlatToolBtn(OfficeIcon(IconKind::PageBreak, pal.accent, 18.0F), "Page Break", pal, false, true,
                      [controller] { controller.InsertPageBreak(); }),
        }.With(Spacing(4.0F)),
        "Page Setup", pal, false));
  } else if (rtab == 3 && fmt == DocumentFormat::Docx) {
    // Word Review Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::Check, pal.accent, 18.0F), "Show Markup", pal, controller.ShowTrackedChanges(), true,
                      [controller] { controller.SetShowTrackedChanges(!controller.ShowTrackedChanges()); }),
          FlatToolBtn(OfficeIcon(IconKind::Check, Color::Rgb(33, 115, 70), 18.0F), "Accept All", pal, false, true,
                      [controller] { controller.AcceptAllTrackedChanges(); }),
          FlatToolBtn(OfficeIcon(IconKind::Close, pal.danger, 18.0F), "Reject All", pal, false, true,
                      [controller] { controller.RejectAllTrackedChanges(); }),
        }.With(Spacing(4.0F)),
        "Tracking & Review", pal, false));
  } else if (rtab == 2 && fmt == DocumentFormat::Xlsx) {
    // Formulas Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::AutoSum, pal.accent, 18.0F), "AutoSum", pal, false, true,
                      [controller] { controller.AutoSumActiveCell(); }),
        }.With(Spacing(4.0F)),
        "Function Library", pal, false));
  } else {
    // View / Design Tab
    groups.Add(RibbonGroup(
        Row {
          FlatToolBtn(OfficeIcon(IconKind::ZoomMinus, pal.ink, 17.0F), "Zoom Out", pal, false, true,
                      [controller] { controller.ZoomOut(); }),
          FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 17.0F), "100%", pal,
                      std::fabs(controller.Zoom() - 1.0F) < 0.02F, true,
                      [controller] { controller.ResetZoom(); }),
          FlatToolBtn(OfficeIcon(IconKind::ZoomPlus, pal.ink, 17.0F), "Zoom In", pal, false, true,
                      [controller] { controller.ZoomIn(); }),
        }.With(Spacing(4.0F)),
        "Zoom", pal));
    if (fmt == DocumentFormat::Docx) {
      const bool is_page = (controller.WordMode() == WordLayoutMode::PageLayout);
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::PageLayout, pal.accent, 18.0F), "Page View", pal, is_page, true,
                        [controller] { controller.SetWordMode(WordLayoutMode::PageLayout); }),
            FlatToolBtn(OfficeIcon(IconKind::WebLayout, pal.accent, 18.0F), "Web View", pal, !is_page, true,
                        [controller] { controller.SetWordMode(WordLayoutMode::WebFlow); }),
          }.With(Spacing(4.0F)),
          "Document Views", pal, false));
    } else if (fmt == DocumentFormat::Xlsx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Grid, pal.accent, 18.0F), "Gridlines", pal, controller.ShowGridLines(), true,
                        [controller] { controller.SetShowGridLines(!controller.ShowGridLines()); }),
          }.With(Spacing(4.0F)),
          "Show", pal, false));
    } else if (fmt == DocumentFormat::Pptx) {
      groups.Add(RibbonGroup(
          Row {
            FlatToolBtn(OfficeIcon(IconKind::Notes, pal.accent, 18.0F), "Speaker Notes", pal, controller.ShowSpeakerNotes(), true,
                        [controller] { controller.SetShowSpeakerNotes(!controller.ShowSpeakerNotes()); }),
          }.With(Spacing(4.0F)),
          "Show", pal, false));
    }
  }

  return Column {
    Row { std::move(tab_row) }.With(
        Padding(EdgeInsets::Symmetric(8.0F, 0.0F)),
        Background(pal.surface),
        Border(pal.hairline, 1.0F)),
    Row { std::move(groups) }.With(
        Frame{.height = 76.0F},
        Padding(EdgeInsets::Symmetric(6.0F, 3.0F)),
        Background(pal.surface),
        Border(pal.hairline, 1.0F),
        CrossAlign(CrossAxisAlignment::Center)),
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
        Text("Navigation")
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
        Text("Headings added to the document will appear here.")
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
              .OnClick([controller, idx = item.block_index] {
                controller.SelectBlock(idx);
              }));
    }
  }

  items.Add(
      ScrollView(Column { std::move(nav_rows) }.With(
          Spacing(2.0F), Padding(6.0F), CrossAlign(CrossAxisAlignment::Stretch)))
          .With(Grow(), ScrollBar()));

  return Column { std::move(items) }.With(
      Frame{.width = 224.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View InlineWordParagraphEditor(OfficeController controller, std::size_t idx, std::string initial_text,
                               float base_sz, FontWeight base_w, ParagraphAlign align,
                               float top_gap, float bot_gap, OfficePalette pal,
                               State<std::size_t> editing_block) {
  auto edit_buf = UseState(TextEditingValue::FromText(initial_text));
  auto synced_idx = UseState(std::size_t{idx});
  if (synced_idx != idx) {
    edit_buf = TextEditingValue::FromText(initial_text);
    synced_idx = idx;
  }

  auto inline_theme = CompactInputTheme(pal.accent, true, base_sz, base_w, pal.ink, base_sz + 10.0F);
  return Row {
    Column {}.With(
        Frame{.width = 2.5F, .min_height = base_sz + 10.0F},
        Background(pal.accent),
        CornerRadius(1.5F)),
    Theme(inline_theme,
          TextField(edit_buf)
              .LineLimits(TextFieldLineLimits::MultiLine(1, 8))
              .Align(ToTextAlign(align))
              .OnChanged([edit_buf](const TextEditingValue& v) { edit_buf = v; })
              .OnSubmitted([controller, idx, edit_buf, editing_block] {
                controller.EditParagraphText(idx, edit_buf->text);
                editing_block = static_cast<std::size_t>(-1);
              })
              .With(Grow())),
  }.With(
      Spacing(6.0F),
      Padding(EdgeInsets{.top = top_gap, .bottom = bot_gap}),
      Background(Color::Rgb(245, 249, 255)),
      CornerRadius(2.0F),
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
  const std::size_t sel_block = controller.SelectedBlockIndex();
  const auto matches = controller.SearchMatches();

  auto editing_block = UseState<std::size_t>(static_cast<std::size_t>(-1));
  const std::size_t active_edit = editing_block;

  std::unordered_set<std::size_t> hit_set;
  hit_set.reserve(matches.size());
  for (const auto& m : matches) hit_set.insert(m.block_index);

  const float margin_x = page_mode ? 72.0F : 32.0F;
  const float paper_w = options.page_width * zoom;
  const float content_w = std::max(320.0F, (options.page_width - 2.0F * margin_x) * zoom);

  auto render_block = [&](std::size_t idx, const DocumentBlock& blk) -> View {
    const bool is_sel = (idx == sel_block);
    const bool is_hit = hit_set.contains(idx);
    const bool is_editing = (options.editable && idx == active_edit && blk.kind == BlockKind::Paragraph);

    if (blk.kind == BlockKind::Paragraph) {
      const float base_sz = ParagraphBaseFontSize(blk.paragraph) * zoom;
      const FontWeight base_w = ParagraphBaseWeight(blk.paragraph);
      const float top_gap = (blk.paragraph.heading_level == 1) ? 4.0F * zoom
                            : (blk.paragraph.heading_level >= 2 ? 12.0F * zoom : 3.0F * zoom);
      const float bot_gap = (blk.paragraph.heading_level == 1) ? 10.0F * zoom : 5.0F * zoom;

      if (is_editing) {
        return InlineWordParagraphEditor(controller, idx, blk.paragraph.PlainText(),
                                         base_sz, base_w, blk.paragraph.align,
                                         top_gap, bot_gap, pal, editing_block);
      }

      const Color bg = is_hit ? Color::Rgb(255, 245, 198)
                              : (is_sel ? Color::Rgb(246, 250, 255) : Color::Transparent());
      const Color left_bar = is_sel ? Color::Rgb(43, 87, 154, 0.45F) : Color::Transparent();

      return Row {
        Column {}.With(Frame{.width = 2.0F}, Background(left_bar)),
        Text(BuildParagraphAttributedText(blk.paragraph, zoom, show_tracked, pal))
            .Align(ToTextAlign(blk.paragraph.align))
            .Style(TextStyle{Font::System(base_sz).WithWeight(base_w), pal.ink})
            .With(Grow(), Padding(EdgeInsets{.top = 3.0F, .right = 4.0F, .bottom = 3.0F, .left = 6.0F})),
      }.With(
          Padding(EdgeInsets{.top = top_gap, .bottom = bot_gap}),
          Background(bg),
          CornerRadius(2.0F),
          CrossAlign(CrossAxisAlignment::Stretch),
          PointerCursor(options.editable ? PointerCursorKind::Text : PointerCursorKind::Default))
          .OnClick([controller, idx, options, editing_block] {
            controller.SelectBlock(idx);
            if (options.editable) {
              editing_block = idx;
            }
          });
    }

    if (blk.kind == BlockKind::Table) {
      return RenderWordTable(blk.table, pal, content_w, zoom);
    }

    if (blk.kind == BlockKind::TextBox) {
      Views tb;
      for (const auto& p : blk.textbox_paragraphs) {
        tb.Add(Text(BuildParagraphAttributedText(p, zoom, show_tracked, pal))
                   .Style(TextStyle{Font::System(12.5F * zoom), pal.ink}));
      }
      return Column { std::move(tb) }.With(
          Spacing(4.0F),
          Padding(12.0F * zoom),
          Background(Color::Rgb(248, 250, 252)),
          Border(pal.border_strong, 1.0F),
          CornerRadius(3.0F));
    }

    if (blk.kind == BlockKind::PageBreak) {
      return Row {
        Column {}.With(Grow(), Frame{.height = 1.0F}, Background(pal.border_strong)),
        Text("Page Break").Style(TextStyle{Font::System(10.5F), pal.ink_muted}),
        Column {}.With(Grow(), Frame{.height = 1.0F}, Background(pal.border_strong)),
      }.With(Spacing(10.0F), Padding(EdgeInsets::Symmetric(0.0F, 14.0F * zoom)),
             CrossAlign(CrossAxisAlignment::Center));
    }

    return Column {}.With(Frame{.height = 8.0F});
  };

  View document_surface;
  if (word.blocks.size() <= 200) {
    Views page_blocks;
    page_blocks.Reserve(word.blocks.size());
    for (std::size_t i = 0; i < word.blocks.size(); ++i) {
      page_blocks.Add(render_block(i, word.blocks[i]).Key(i));
    }
    View paper = Column { std::move(page_blocks) }.With(
        Frame{.width = page_mode ? std::optional<float>(paper_w) : std::nullopt,
              .min_height = page_mode ? std::optional<float>(1040.0F * zoom) : std::nullopt},
        Padding(EdgeInsets::Symmetric(margin_x * zoom, (page_mode ? 58.0F : 28.0F) * zoom)),
        Background(pal.surface),
        Border(page_mode ? pal.border_strong : Color::Transparent(), page_mode ? 1.0F : 0.0F),
        CrossAlign(CrossAxisAlignment::Stretch));

    if (page_mode) {
      document_surface = ScrollView(
          Row {
            Spacer(),
            Column { std::move(paper) }.With(
                Padding(EdgeInsets{.right = 2.0F, .bottom = 3.0F}),
                Background(Color::Rgb(215, 220, 228))),
            Spacer(),
          }.With(Padding(EdgeInsets::Symmetric(20.0F, 22.0F))))
          .With(Grow(), Background(pal.desk_bg), ScrollBar());
    } else {
      document_surface = ScrollView(std::move(paper))
          .With(Grow(), Background(pal.surface), ScrollBar());
    }
  } else {
    auto hits_snap = std::make_shared<std::unordered_set<std::size_t>>(std::move(hit_set));

    document_surface = VirtualList(
        word.blocks.size(),
        [doc, hits_snap, pal, zoom, page_mode, show_tracked, paper_w, margin_x, content_w,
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
            inner = RenderWordTable(blk.table, pal, content_w, zoom);
          } else {
            inner = Column {}.With(Frame{.height = 8.0F});
          }

          if (page_mode) {
            return Row {
              Spacer(),
              Column { std::move(inner) }.With(
                  Frame{.width = paper_w},
                  Padding(EdgeInsets::Symmetric(margin_x * zoom, 2.0F * zoom)),
                  Background(pal.surface),
                  CrossAlign(CrossAxisAlignment::Stretch)),
              Spacer(),
            }.Key(idx);
          }
          return Column { std::move(inner) }
              .With(Padding(EdgeInsets::Symmetric(32.0F, 2.0F)), Background(pal.surface))
              .Key(idx);
        }).EstimatedItemExtent(32.0F).With(Grow(), Background(page_mode ? pal.desk_bg : pal.surface), ScrollBar());
  }

  Views root;
  if (page_mode && options.show_ruler) {
    root.Add(WordHorizontalRuler(options.page_width, margin_x, zoom, pal));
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
        Frame{.width = 80.0F, .height = 26.0F},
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
              .Placeholder("Enter value or formula (e.g. =SUM(B2:B4))")
              .OnChanged([input_val](const TextEditingValue& v) { input_val = v; })
              .OnSubmitted([controller, input_val] {
                controller.CommitFormulaBar(input_val->text);
              })
              .With(Grow(), Padding(EdgeInsets::Symmetric(6.0F, 0.0F)), Enabled{editable})),
  }.With(
      Frame{.height = 28.0F},
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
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

  const auto& sheets = doc->WorkbookData()->sheets;
  const std::size_t s_idx = std::min(controller.ActiveSheetIndex(), sheets.size() - 1);
  const Worksheet& ws = sheets[s_idx];
  const float zoom = controller.Zoom();
  const CellSelection sel = controller.ActiveCellSelection();
  const bool gridlines = controller.ShowGridLines();

  const std::uint32_t total_rows = std::max(options.min_display_rows, ws.max_row + 15);
  const std::uint32_t total_cols = std::min<std::uint32_t>(
      std::max(options.min_display_cols, ws.max_col + 4), 26);

  // Zero-copy O(1) shared lookup table cached on OfficeController
  auto row_lookup = internal::ControllerAccess::SheetRowLookup(controller, s_idx);

  const float col_w = std::max(88.0F, options.default_col_width) * zoom;
  const float row_h = std::max(24.0F, options.row_height - 4.0F) * zoom;
  const float rh_w = 46.0F * zoom;
  const float total_w = rh_w + col_w * static_cast<float>(total_cols);
  const Color grid_col = gridlines ? pal.gridline : Color::White();

  // Single-Canvas column header bar (Select-All triangle + A, B, C, ...)
  View col_header_bar = Canvas([pal, total_cols, col_w, row_h, rh_w, zoom, active_col = sel.anchor_col](
                                   PaintContext& p, Size s) {
    p.DrawRect({0.0F, 0.0F, s.width, s.height}, pal.chrome_bg);
    Path tri;
    tri.MoveTo({rh_w - 4.0F, row_h - 4.0F});
    tri.LineTo({rh_w - 13.0F, row_h - 4.0F});
    tri.LineTo({rh_w - 4.0F, row_h - 13.0F});
    tri.Close();
    p.FillPath(tri, Color::Rgb(185, 192, 200));

    const StrokeStyle line_st{.width = 1.0F};
    p.DrawLine({rh_w, 0.0F}, {rh_w, row_h}, pal.border_strong, line_st);
    const TextLayoutOptions center_opt{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center, .wrap = TextWrap::NoWrap};

    for (std::uint32_t c = 1; c <= total_cols; ++c) {
      const float x = rh_w + static_cast<float>(c - 1) * col_w;
      const bool active = (c == active_col);
      if (active) {
        p.DrawRect({x, 0.0F, col_w, row_h}, pal.accent_soft);
        p.DrawRect({x, row_h - 2.5F, col_w, 2.5F}, pal.accent);
      }
      p.DrawText({x, 0.0F, col_w, row_h}, CellAddress::ColumnToLetters(c),
                 TextStyle{Font::System(11.5F * zoom).WithWeight(active ? FontWeight::Bold : FontWeight::Regular),
                           active ? pal.accent : pal.ink_secondary},
                 center_opt);
      p.DrawLine({x + col_w, 0.0F}, {x + col_w, row_h}, pal.border_strong, line_st);
    }
    p.DrawLine({0.0F, row_h - 0.5F}, {s.width, row_h - 0.5F}, pal.border_strong, line_st);
  }).With(Frame{.width = total_w, .height = row_h});

  // 1 Canvas per visible row (80x fewer ViewNodes than per-cell views!)
  View virtual_rows = VirtualList(
      static_cast<std::size_t>(total_rows),
      [doc, s_idx, row_lookup, sel, total_cols, pal, zoom, col_w, row_h, rh_w, total_w, grid_col, controller](
          std::size_t row_idx_0) -> View {
        const auto rnum = static_cast<std::uint32_t>(row_idx_0 + 1);
        const bool row_active = (rnum == sel.anchor_row);
        const std::uint32_t active_col = row_active ? sel.anchor_col : 0;

        return Canvas([doc, s_idx, row_lookup, rnum, row_active, active_col, total_cols, pal, zoom, col_w,
                       row_h, rh_w, grid_col](PaintContext& p, Size s) {
                 const SheetRow* row_ptr = nullptr;
                 if (row_lookup) {
                   if (auto it = row_lookup->find(rnum); it != row_lookup->end()) {
                     const auto& rows = doc->WorkbookData()->sheets[s_idx].rows;
                     if (it->second < rows.size()) row_ptr = &rows[it->second];
                   }
                 }

                 const StrokeStyle grid_st{.width = 1.0F};
                 const StrokeStyle hdr_st{.width = 1.0F};
                 const TextLayoutOptions center_opt{
                     .align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center, .wrap = TextWrap::NoWrap};
                 const TextLayoutOptions lead_opt{
                     .align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center, .wrap = TextWrap::NoWrap};
                 const TextLayoutOptions trail_opt{
                     .align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center, .wrap = TextWrap::NoWrap};

                 p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::White());
                 if (rnum == 1 && row_ptr && !row_ptr->cells.empty()) {
                   p.DrawRect({rh_w, 0.0F, s.width - rh_w, s.height}, Color::Rgb(245, 248, 246));
                 }

                 p.DrawRect({0.0F, 0.0F, rh_w, row_h}, row_active ? pal.accent_soft : pal.chrome_bg);
                 if (row_active) {
                   p.DrawRect({rh_w - 2.5F, 0.0F, 2.5F, row_h}, pal.accent);
                 }
                 p.DrawText({0.0F, 0.0F, rh_w, row_h}, std::to_string(rnum),
                            TextStyle{Font::System(11.5F * zoom)
                                          .WithWeight(row_active ? FontWeight::Bold : FontWeight::Regular),
                                      row_active ? pal.accent : pal.ink_secondary},
                            center_opt);
                 p.DrawLine({0.0F, row_h - 0.5F}, {rh_w, row_h - 0.5F}, pal.border_strong, hdr_st);
                 p.DrawLine({rh_w - 0.5F, 0.0F}, {rh_w - 0.5F, row_h}, pal.border_strong, hdr_st);

                 if (grid_col != Color::White()) {
                   p.DrawLine({rh_w, row_h - 0.5F}, {s.width, row_h - 0.5F}, grid_col, grid_st);
                   for (std::uint32_t c = 1; c <= total_cols; ++c) {
                     const float x = rh_w + static_cast<float>(c) * col_w;
                     p.DrawLine({x - 0.5F, 0.0F}, {x - 0.5F, row_h}, grid_col, grid_st);
                   }
                 }

                 if (row_ptr) {
                   const float pad_x = 6.0F * zoom;
                   const Font cell_font = Font::System(12.0F * zoom)
                                              .WithWeight(rnum == 1 ? FontWeight::SemiBold : FontWeight::Regular);
                   for (const auto& cell : row_ptr->cells) {
                     if (cell.col < 1 || cell.col > total_cols) continue;
                     const std::string_view sv = cell.DisplayText();
                     if (sv.empty()) continue;
                     const float x = rh_w + static_cast<float>(cell.col - 1) * col_w;
                     const Rect text_rect{x + pad_x, 0.0F, std::max(4.0F, col_w - 2.0F * pad_x), row_h};
                     p.PushClip(text_rect);
                     p.DrawText(text_rect, std::string(sv),
                                TextStyle{cell_font, cell.type == CellValueType::Error ? pal.danger : pal.ink},
                                cell.numeric_value.has_value() ? trail_opt : lead_opt);
                     p.PopClip();
                   }
                 }

                 if (row_active && active_col >= 1 && active_col <= total_cols) {
                   const float x = rh_w + static_cast<float>(active_col - 1) * col_w;
                   p.DrawBorder({x, 0.0F, col_w, row_h}, pal.accent, StrokeStyle{.width = 2.0F});
                   p.DrawRect({x + col_w - 6.0F, row_h - 6.0F, 6.0F, 6.0F}, pal.accent);
                   p.DrawBorder({x + col_w - 6.0F, row_h - 6.0F, 6.0F, 6.0F}, Color::White(),
                                StrokeStyle{.width = 1.0F});
                 }
               })
            .With(Frame{.width = total_w, .height = row_h}, PointerCursor(PointerCursorKind::Default))
            .On<ViewEvents::Pointer>([controller, rnum, rh_w, col_w, total_cols](const PointerEvent& ev) {
              if (ev.type == PointerEventType::Down && ev.changed_button == PointerButton::Primary) {
                if (ev.position.x >= rh_w) {
                  const auto col = static_cast<std::uint32_t>((ev.position.x - rh_w) / col_w) + 1;
                  if (col >= 1 && col <= total_cols) {
                    controller.SelectCell(rnum, col);
                  }
                }
              }
            })
            .Key(rnum);
      }).ItemExtent(row_h).With(Grow(), Background(pal.surface), ScrollBar());

  return ScrollView(
      Column {
        std::move(col_header_bar),
        std::move(virtual_rows),
      }.With(Frame{.width = total_w}, Grow()))
      .ScrollAxis(Axis::Horizontal)
      .With(Grow(), Background(pal.surface));
}

[[huxerui::composable]]
huxerui::View SpreadsheetTabBar(OfficeController controller, bool allow_add) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx);
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->WorkbookData()) return Row {};

  const auto& sheets = doc->WorkbookData()->sheets;
  const std::size_t active = controller.ActiveSheetIndex();

  Views tabs;
  tabs.Add(
      Row {
        MiniIconToggle(IconKind::ChevronLeft, pal, false, active > 0, [controller, active] {
          if (active > 0) controller.SetActiveSheet(active - 1);
        }, 20.0F),
        MiniIconToggle(IconKind::ChevronRight, pal, false, active + 1 < sheets.size(),
                       [controller, active, total = sheets.size()] {
                         if (active + 1 < total) controller.SetActiveSheet(active + 1);
                       }, 20.0F),
      }.With(Padding(EdgeInsets::Symmetric(6.0F, 0.0F))));

  for (std::size_t i = 0; i < sheets.size(); ++i) {
    const bool selected = (i == active);
    const std::string label =
        sheets[i].name + (sheets[i].visibility != SheetVisibility::Visible ? " (Hidden)" : "");
    tabs.Add(
        Column {
          Row {
            Text(label)
                .Style(TextStyle{
                    Font::System(12.0F).WithWeight(selected ? FontWeight::SemiBold : FontWeight::Regular),
                    selected ? pal.accent : pal.ink_secondary}),
          }.With(
              Padding(EdgeInsets::Symmetric(14.0F, 4.0F)),
              CrossAlign(CrossAxisAlignment::Center)),
          Column {}.With(
              Frame{.width = 48.0F, .height = selected ? 2.5F : 0.0F},
              Background(pal.accent)),
        }.With(
            Frame{.height = 28.0F},
            MainAlign(MainAxisAlignment::SpaceBetween),
            CrossAlign(CrossAxisAlignment::Center),
            Background(selected ? pal.surface : Color::Transparent()),
            Border(selected ? pal.hairline : Color::Transparent(), selected ? 1.0F : 0.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, i] { controller.SetActiveSheet(i); }));
  }

  if (allow_add) {
    tabs.Add(
        Row { OfficeIcon(IconKind::ZoomPlus, pal.ink_secondary, 12.0F) }.With(
            Frame{.width = 22.0F, .height = 22.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Border(pal.border_strong, 1.0F),
            CornerRadius(11.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller] { controller.AddSheet({}); }));
  }

  return Row { std::move(tabs) }.With(
      Frame{.height = 28.0F},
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
  if (!doc || !doc->PresentationData()) return Column {};

  const auto& slides = doc->PresentationData()->slides;
  const std::size_t active = controller.ActiveSlideIndex();

  Views root;
  if (editable) {
    root.Add(
        Row {
          Text("Slides").Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
          Spacer(),
          MiniIconToggle(IconKind::SlidePlus, pal, false, true, [controller] { controller.AddSlide(); }, 22.0F),
          MiniIconToggle(IconKind::ArrowUp, pal, false, active > 0, [controller] { controller.MoveActiveSlide(-1); }, 22.0F),
          MiniIconToggle(IconKind::ArrowDown, pal, false, active + 1 < slides.size(), [controller] { controller.MoveActiveSlide(1); }, 22.0F),
          MiniIconToggle(IconKind::Trash, pal, false, slides.size() > 1, [controller] { controller.DeleteActiveSlide(); }, 22.0F),
        }.With(
            Spacing(2.0F),
            Padding(EdgeInsets::Symmetric(10.0F, 7.0F)),
            CrossAlign(CrossAxisAlignment::Center)));
    root.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
  }

  Views thumbs;
  for (std::size_t i = 0; i < slides.size(); ++i) {
    const auto& sl = slides[i];
    const bool selected = (i == active);
    const std::string title = sl.title.empty() ? ("Slide " + std::to_string(sl.index)) : sl.title;
    std::string preview_line;
    bool has_table = false;
    for (const auto& el : sl.elements) {
      if (el.kind == SlideElementKind::Table) has_table = true;
      if (preview_line.empty() && (el.kind == SlideElementKind::Body || el.kind == SlideElementKind::TextBox)) {
        preview_line = el.PlainText();
      }
    }

    thumbs.Add(
        Row {
          Text(std::to_string(sl.index))
              .Align(TextAlign::Trailing)
              .Style(TextStyle{
                  Font::System(11.0F).WithWeight(selected ? FontWeight::Bold : FontWeight::Regular),
                  selected ? pal.accent : pal.ink_muted})
              .With(Frame{.width = 20.0F}),
          Canvas([title, preview_line, has_table, pal, selected](PaintContext& p, Size s) {
            p.DrawRect({0.0F, 0.0F, s.width, s.height}, Color::White(), CornerRadii{2.0F});
            p.DrawRect({0.0F, 0.0F, s.width, 5.0F}, pal.accent);
            p.PushClip({8.0F, 12.0F, s.width - 16.0F, 18.0F});
            p.DrawText({8.0F, 12.0F, s.width - 16.0F, 18.0F}, title,
                       TextStyle{Font::System(9.5F).WithWeight(FontWeight::Bold), pal.ink},
                       TextLayoutOptions{.wrap = TextWrap::NoWrap});
            p.PopClip();
            p.DrawLine({8.0F, 32.0F}, {s.width - 8.0F, 32.0F}, pal.hairline, StrokeStyle{.width = 0.8F});
            if (!preview_line.empty()) {
              p.PushClip({8.0F, 37.0F, s.width - 16.0F, 38.0F});
              p.DrawText({8.0F, 37.0F, s.width - 16.0F, 38.0F}, preview_line,
                         TextStyle{Font::System(7.5F), pal.ink_secondary},
                         TextLayoutOptions{.wrap = TextWrap::Word});
              p.PopClip();
            }
            if (has_table) {
              p.DrawRect({8.0F, s.height - 20.0F, 36.0F, 12.0F}, pal.accent_soft);
              p.DrawBorder({8.0F, s.height - 20.0F, 36.0F, 12.0F}, pal.accent_border, StrokeStyle{.width = 0.8F});
            }
            p.DrawBorder({0.0F, 0.0F, s.width, s.height},
                         selected ? pal.accent : pal.border_strong,
                         StrokeStyle{.width = selected ? 2.2F : 1.0F}, CornerRadii{2.0F});
          }).With(
              Frame{.width = 158.0F, .height = 90.0F},
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([controller, i] { controller.SetActiveSlide(i); }),
        }.With(
            Spacing(6.0F),
            Padding(EdgeInsets::Symmetric(4.0F, 4.0F)),
            Background(selected ? pal.accent_soft : Color::Transparent()),
            CornerRadius(4.0F),
            CrossAlign(CrossAxisAlignment::Start)));
  }

  root.Add(
      ScrollView(Column { std::move(thumbs) }.With(
          Spacing(6.0F), Padding(8.0F), CrossAlign(CrossAxisAlignment::Stretch)))
          .With(Grow(), ScrollBar()));

  return Column { std::move(root) }.With(
      Frame{.width = 212.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
huxerui::View SlideStageView(OfficeController controller, bool editable) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx);
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) {
    return Column { Text("No slides in presentation.").Style(TextStyle{Font::System(13.0F), pal.ink_muted}) }
        .With(Padding(24.0F), Grow(), Background(pal.desk_bg));
  }

  const auto& pres = *doc->PresentationData();
  const std::size_t idx = std::min(controller.ActiveSlideIndex(), pres.slides.size() - 1);
  const Slide& slide = pres.slides[idx];
  const float zoom = controller.Zoom();
  const std::uint64_t rev = controller.Revision();

  std::string body_joined;
  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::Body || el.kind == SlideElementKind::TextBox) {
      if (!body_joined.empty()) body_joined.push_back('\n');
      body_joined.append(el.PlainText());
    }
  }

  auto title_val = UseState(TextEditingValue::FromText(slide.title));
  auto body_val = UseState(TextEditingValue::FromText(body_joined));
  auto synced_idx = UseState(std::size_t{idx});
  auto synced_rev = UseState(std::uint64_t{rev});

  if (synced_idx != idx || synced_rev != rev) {
    title_val = TextEditingValue::FromText(slide.title);
    body_val = TextEditingValue::FromText(body_joined);
    synced_idx = idx;
    synced_rev = rev;
  }

  const float stage_w = std::clamp(static_cast<float>(pres.slide_width_pt) * 0.86F * zoom, 520.0F, 1280.0F);
  const float stage_h = stage_w * (9.0F / 16.0F);

  Views stage_items;
  if (editable) {
    auto title_theme = CompactInputTheme(pal.accent, true, 26.0F * zoom, FontWeight::Bold, pal.ink, 38.0F * zoom);
    auto body_theme = CompactInputTheme(pal.accent, true, 15.0F * zoom, FontWeight::Regular, pal.ink_secondary, 120.0F * zoom);

    stage_items.Add(
        Theme(title_theme,
              TextField(title_val)
                  .Placeholder("Click to add title")
                  .OnChanged([title_val](const TextEditingValue& v) { title_val = v; })
                  .OnSubmitted([controller, title_val] { controller.EditActiveSlideTitle(title_val->text); })));
    stage_items.Add(Column {}.With(Frame{.height = 2.0F}, Background(pal.accent_soft)));
    stage_items.Add(
        Theme(body_theme,
              TextField(body_val)
                  .Placeholder("Click to add content")
                  .LineLimits(TextFieldLineLimits::MultiLine(5, 12))
                  .OnChanged([body_val](const TextEditingValue& v) { body_val = v; })
                  .OnSubmitted([controller, title_val, body_val] {
                    controller.EditActiveSlideTitle(title_val->text);
                    controller.EditActiveSlideBody(body_val->text);
                  })
                  .With(Grow())));

    const bool slide_modified = (title_val->text != slide.title || body_val->text != body_joined);
    if (slide_modified) {
      stage_items.Add(
          Row {
            Spacer(),
            MiniToggle("Save Slide", pal, true, true, FontWeight::SemiBold, FontSlant::Normal,
                       TextDecoration::None, [controller, title_val, body_val] {
                         controller.EditActiveSlideTitle(title_val->text);
                         controller.EditActiveSlideBody(body_val->text);
                       }, 80.0F),
          });
    }
  } else {
    stage_items.Add(
        Text(slide.title)
            .Style(TextStyle{Font::System(26.0F * zoom).WithWeight(FontWeight::Bold), pal.ink}));
    stage_items.Add(Column {}.With(Frame{.height = 2.0F}, Background(pal.accent_soft)));
    stage_items.Add(
        Text(body_joined)
            .Style(TextStyle{Font::System(15.0F * zoom), pal.ink_secondary})
            .With(Grow()));
  }

  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::Table && el.table) {
      stage_items.Add(RenderWordTable(*el.table, pal, stage_w - 88.0F * zoom, zoom));
    }
  }

  return ScrollView(
      Row {
        Spacer(),
        Column {
          Column {}.With(Frame{.height = 6.0F * zoom}, Background(pal.accent)),
          Column { std::move(stage_items) }.With(
              Grow(),
              Spacing(14.0F * zoom),
              Padding(EdgeInsets::Symmetric(44.0F * zoom, 32.0F * zoom)),
              CrossAlign(CrossAxisAlignment::Stretch)),
          Row {
            Text(pres.slides[idx].layout_name.empty() ? "WPS Presentation" : pres.slides[idx].layout_name)
                .Style(TextStyle{Font::System(10.0F * zoom), pal.ink_muted}),
            Spacer(),
            Text(std::to_string(slide.index) + " / " + std::to_string(pres.slides.size()))
                .Style(TextStyle{Font::System(10.0F * zoom), pal.ink_muted}),
          }.With(Padding(EdgeInsets::Symmetric(24.0F * zoom, 10.0F * zoom))),
        }.With(
            Frame{.width = stage_w, .height = stage_h},
            Background(pal.surface),
            Border(pal.border_strong, 1.0F),
            CrossAlign(CrossAxisAlignment::Stretch)),
        Spacer(),
      }.With(Padding(28.0F)))
      .With(Grow(), Background(pal.desk_bg), ScrollBar());
}

[[huxerui::composable]]
huxerui::View SlideNotesView(OfficeController controller, bool editable) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx);
  const OfficeDocument* doc = controller.Document();
  if (!doc || !doc->PresentationData() || doc->PresentationData()->slides.empty()) return Row {};

  const std::size_t idx =
      std::min(controller.ActiveSlideIndex(), doc->PresentationData()->slides.size() - 1);
  const std::string notes = doc->PresentationData()->slides[idx].NotesText();
  const std::uint64_t rev = controller.Revision();

  auto notes_val = UseState(TextEditingValue::FromText(notes));
  auto synced_idx = UseState(std::size_t{idx});
  auto synced_rev = UseState(std::uint64_t{rev});

  if (synced_idx != idx || synced_rev != rev) {
    notes_val = TextEditingValue::FromText(notes);
    synced_idx = idx;
    synced_rev = rev;
  }

  auto notes_theme = CompactInputTheme(pal.accent, true, 12.0F, FontWeight::Regular, pal.ink_secondary, 26.0F);
  return Row {
    Text("Notes")
        .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink_muted})
        .With(Padding(EdgeInsets::Symmetric(10.0F, 0.0F))),
    Column {}.With(Frame{.width = 1.0F, .height = 20.0F}, Background(pal.hairline)),
    Theme(notes_theme,
          TextField(notes_val)
              .Placeholder("Click to add speaker notes...")
              .OnChanged([notes_val](const TextEditingValue& v) { notes_val = v; })
              .OnSubmitted([controller, notes_val] { controller.EditActiveSlideNotes(notes_val->text); })
              .With(Grow(), Padding(EdgeInsets::Symmetric(8.0F, 0.0F)), Enabled{editable})),
    MiniIconToggle(IconKind::Check, pal, false, editable, [controller, notes_val] {
      controller.EditActiveSlideNotes(notes_val->text);
    }, 24.0F),
  }.With(
      Frame{.height = 38.0F},
      Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeSearchBar(OfficeController controller) {
  const OfficePalette pal = PaletteFor(controller.Format());
  auto query = UseState(TextEditingValue::FromText(controller.SearchQuery()));
  const auto matches = controller.SearchMatches();
  const std::size_t active = controller.ActiveSearchMatchIndex();

  const std::string badge =
      matches.empty() ? "No results"
                      : (std::to_string(active + 1) + " of " + std::to_string(matches.size()));

  auto find_theme = CompactInputTheme(pal.accent, false, 12.5F, FontWeight::Regular, pal.ink, 26.0F);

  return Row {
    OfficeIcon(IconKind::Search, pal.ink_secondary, 15.0F),
    Theme(find_theme,
          TextField(query)
              .Placeholder("Find in document...")
              .OnChanged([controller, query](const TextEditingValue& v) {
                query = v;
                controller.SetSearchQuery(v.text);
              })
              .OnSubmitted([controller] { controller.NextSearchMatch(); })
              .With(Frame{.width = 240.0F})),
    Text(badge).Style(TextStyle{Font::System(11.5F), pal.ink_muted}),
    MiniIconToggle(IconKind::ChevronLeft, pal, false, !matches.empty(),
                   [controller] { controller.PrevSearchMatch(); }, 22.0F),
    MiniIconToggle(IconKind::ChevronRight, pal, false, !matches.empty(),
                   [controller] { controller.NextSearchMatch(); }, 22.0F),
    MiniIconToggle(IconKind::Close, pal, false, !query->text.empty(), [controller, query] {
      query = TextEditingValue::FromText("");
      controller.SetSearchQuery({});
    }, 22.0F),
    Spacer(),
  }.With(
      Frame{.height = 36.0F},
      Spacing(8.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 4.0F)),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
huxerui::View OfficeStatusBar(OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt);
  const DocumentStats st = controller.Stats();

  std::string left_stats;
  if (fmt == DocumentFormat::Docx) {
    left_stats = "Page 1 of 1   |   " + std::to_string(st.word_count) + " words   |   " +
                 std::to_string(st.paragraph_count) + " paragraphs";
  } else if (fmt == DocumentFormat::Xlsx) {
    const auto m = controller.ActiveSelectionMetrics();
    left_stats = "Ready   |   " + std::to_string(st.sheet_count) + " sheets   |   " +
                 std::to_string(st.cell_count) + " cells";
    if (m.numeric_count > 0) {
      left_stats += "   |   SUM: " + FormatNumShort(m.sum) +
                    "   AVG: " + FormatNumShort(m.average) +
                    "   COUNT: " + std::to_string(m.numeric_count);
    }
  } else if (fmt == DocumentFormat::Pptx) {
    left_stats = "Slide " + std::to_string(controller.ActiveSlideIndex() + 1) + " of " +
                 std::to_string(st.slide_count);
  } else {
    left_stats = "Ready";
  }

  Views right_items;
  if (fmt == DocumentFormat::Docx) {
    const bool is_page = (controller.WordMode() == WordLayoutMode::PageLayout);
    right_items.Add(MiniIconToggle(IconKind::PageLayout, pal, is_page, true, [controller] {
      controller.SetWordMode(WordLayoutMode::PageLayout);
    }, 20.0F));
    right_items.Add(MiniIconToggle(IconKind::WebLayout, pal, !is_page, true, [controller] {
      controller.SetWordMode(WordLayoutMode::WebFlow);
    }, 20.0F));
    right_items.Add(Column {}.With(Frame{.width = 1.0F, .height = 14.0F}, Background(pal.hairline)));
  }

  right_items.Add(MiniIconToggle(IconKind::ZoomMinus, pal, false, true, [controller] { controller.ZoomOut(); }, 18.0F));
  right_items.Add(
      Theme(OfficeSliderTheme(pal.accent),
            Slider(controller.Zoom())
                .Range(0.5F, 2.5F)
                .Step(0.05F)
                .OnChanged([controller](float v) { controller.SetZoom(v); })));
  right_items.Add(MiniIconToggle(IconKind::ZoomPlus, pal, false, true, [controller] { controller.ZoomIn(); }, 18.0F));
  right_items.Add(
      Text(FormatPct(controller.Zoom()))
          .Align(TextAlign::Trailing)
          .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
          .With(Frame{.width = 38.0F}, PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller] { controller.ResetZoom(); }));

  return Row {
    Row {
      Column {}.With(Frame{.width = 7.0F, .height = 7.0F}, Background(pal.accent), CornerRadius(3.5F)),
      Text(controller.IsDirty() ? "Modified" : "Saved")
          .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Medium), pal.accent_ink}),
    }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)),
    Text(left_stats).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    Spacer(),
    Row { std::move(right_items) }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(
      Frame{.height = 26.0F},
      Spacing(14.0F),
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
      rendered.resize(kMaxPreviewBytes);
      rendered += "\n... (preview truncated — use Export API for complete document)";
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
    auto prop_row = [&](const std::string& k, const std::string& v) {
      return Row {
        Text(k).Style(TextStyle{Font::System(11.5F), pal.ink_muted}).With(Frame{.width = 74.0F}),
        Text(v.empty() ? "-" : v)
            .Style(TextStyle{Font::System(11.5F), pal.ink})
            .With(Grow()),
      }.With(Padding(EdgeInsets::Symmetric(0.0F, 2.0F)));
    };

    body.Add(Text("Document Properties")
                 .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
    body.Add(
        Column {
          prop_row("Title", meta.title),
          prop_row("Author", meta.creator),
          prop_row("Format", std::string(FormatName(doc->Format()))),
          prop_row("Producer", std::string(ProducerName(doc->Producer().producer))),
        }.With(
            Padding(10.0F),
            Spacing(3.0F),
            Background(pal.surface),
            Border(pal.hairline, 1.0F),
            CornerRadius(4.0F),
            CrossAlign(CrossAxisAlignment::Stretch)));

    if (const WordDocument* w = doc->Word()) {
      if (!w->tracked_changes.empty()) {
        body.Add(
            Row {
              Text("Tracked Changes (" + std::to_string(w->tracked_changes.size()) + ")")
                  .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
              Spacer(),
            }.With(Padding(EdgeInsets{.top = 6.0F})));

        body.Add(
            Row {
              MiniToggle("Accept All", pal, true, true, FontWeight::Medium, FontSlant::Normal,
                         TextDecoration::None, [controller] { controller.AcceptAllTrackedChanges(); }, 86.0F),
              MiniToggle("Reject All", pal, false, true, FontWeight::Medium, FontSlant::Normal,
                         TextDecoration::None, [controller] { controller.RejectAllTrackedChanges(); }, 86.0F),
            }.With(Spacing(6.0F)));

        for (const auto& tc : w->tracked_changes) {
          const bool is_del = (tc.kind == TrackedChange::Kind::Deletion);
          body.Add(
              Row {
                Column {}.With(
                    Frame{.width = 3.0F, .min_height = 28.0F},
                    Background(is_del ? pal.danger : pal.accent)),
                Column {
                  Text((tc.author.empty() ? "Reviewer" : tc.author) + (is_del ? " deleted" : " inserted"))
                      .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold),
                                       is_del ? pal.danger : pal.accent_ink}),
                  Text(tc.text)
                      .Style(TextStyle{Font::System(11.5F), pal.ink,
                                       is_del ? TextDecoration::StrikeThrough : TextDecoration::Underline}),
                }.With(Grow(), Spacing(2.0F), Padding(EdgeInsets::Symmetric(8.0F, 5.0F))),
              }.With(
                  Background(pal.surface),
                  Border(pal.hairline, 1.0F),
                  CornerRadius(3.0F)));
        }
      }

      if (!w->comments.empty()) {
        body.Add(Text("Comments (" + std::to_string(w->comments.size()) + ")")
                     .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
                     .With(Padding(EdgeInsets{.top = 6.0F})));
        for (const auto& c : w->comments) {
          const std::string initial = c.author.empty() ? "R" : c.author.substr(0, 1);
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
                  Spacing(6.0F),
                  Padding(10.0F),
                  Background(pal.surface),
                  Border(Color::Rgb(234, 212, 138), 1.0F),
                  CornerRadius(4.0F),
                  CrossAlign(CrossAxisAlignment::Stretch)));
        }
      }
    }
  } else {
    const std::string& preview_str = cached_text;
    body.Add(
        Text(preview_str)
            .Style(TextStyle{Font::Monospace(11.0F), pal.ink})
            .With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(4.0F)));
  }

  const std::vector<std::string> insp_tabs = {"Info", "Markdown", "LLM", "JSON"};
  Views tab_strip;
  for (std::size_t i = 0; i < insp_tabs.size(); ++i) {
    const bool sel = (i == cur_tab);
    tab_strip.Add(
        Column {
          Text(insp_tabs[i])
              .Style(TextStyle{
                  Font::System(11.5F).WithWeight(sel ? FontWeight::SemiBold : FontWeight::Regular),
                  sel ? pal.accent : pal.ink_secondary})
              .With(Padding(EdgeInsets::Symmetric(10.0F, 7.0F))),
          Column {}.With(
              Frame{.width = 34.0F, .height = 2.0F},
              Background(sel ? pal.accent : Color::Transparent())),
        }.With(
            CrossAlign(CrossAxisAlignment::Center),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([tab, i] { tab = i; }));
  }

  return Column {
    Row { std::move(tab_strip) }.With(
        Background(pal.surface),
        Border(pal.hairline, 1.0F)),
    ScrollView(
        Column { std::move(body) }
            .With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), ScrollBar()),
  }.With(
      Frame{.width = 290.0F},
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
    return Column {
      SpreadsheetFormulaBar(controller, options.spreadsheet.editable),
      SpreadsheetGridView(controller, options.spreadsheet),
      SpreadsheetTabBar(controller, options.spreadsheet.editable),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }
  if (fmt == DocumentFormat::Pptx) {
    Views stage_col;
    stage_col.Add(SlideStageView(controller, options.presentation.editable));
    if (options.presentation.show_notes && controller.ShowSpeakerNotes()) {
      stage_col.Add(SlideNotesView(controller, options.presentation.editable));
    }
    Views row;
    if (options.presentation.show_thumbnails) {
      row.Add(SlideThumbnailListView(controller, options.presentation.editable));
    }
    row.Add(Column { std::move(stage_col) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
    return Row { std::move(row) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }

  return Column {
    Text("Open or create a Word (.docx), Spreadsheet (.xlsx), or Presentation (.pptx) document.")
        .Style(TextStyle{Font::System(14.0F), Color::Rgb(134, 143, 154)}),
  }.With(Padding(40.0F), Grow(), MainAlign(MainAxisAlignment::Center),
         CrossAlign(CrossAxisAlignment::Center), Background(Color::Rgb(234, 237, 242)));
}

} // namespace huxerui::office
