#include "render/slide_theme.h"
#include <huxerui/office/view.h>

#include "core/comments.h"
#include "controller/controller_access.h"
#include "core/temporary_file.h"
#include "core/document_text.h"
#include "render/paint.h"
#include "core/text_util.h"
#include "render/para_layout.h"
#include "view/view_chrome.h"
#include "view/view_surfaces.h"
#include "core/video.h"

#include <huxerui/animation.h>
#include <huxerui/app.h>
#include <huxerui/bitmap.h>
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
#include <huxerui/transfer.h>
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
    p.danger = Color::Rgb(248, 113, 113);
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
  tf.label_placement = TextFieldLabelPlacement::Hidden;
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
  tf.outlined.focused_shadow.reset();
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

// Bespoke WPS/Office Fluent Popover Chrome (replaces generic Material menus)
View OfficePopoverShell(View content, float width, const OfficePalette& pal) {
  return Column { std::move(content) }.With(
      Frame{.width = width},
      Padding(5.0F),
      Background(pal.surface),
      Border(pal.border_strong, 1.0F),
      CornerRadius(7.0F),
      ClipChildren(),
      Shadow{.color = Color::Rgb(15, 23, 42, 0.14F), .blur_radius = 14.0F},
      CrossAlign(CrossAxisAlignment::Stretch));
}

View OfficeAdaptivePopoverShell(View content, float min_width, const OfficePalette& pal, float max_width) {
  return Column { std::move(content) }.With(
      Frame{.min_width = min_width, .max_width = std::max(min_width, max_width)},
      Padding(5.0F),
      Background(pal.surface),
      Border(pal.border_strong, 1.0F),
      CornerRadius(7.0F),
      ClipChildren(),
      Shadow{.color = Color::Rgb(15, 23, 42, 0.14F), .blur_radius = 14.0F},
      CrossAlign(CrossAxisAlignment::Stretch));
}

class OfficeMenuRowLayout final : public Layout<OfficeMenuRowLayout> {
public:
  using Layout::Layout;

  static LayoutResult Measure(LayoutContext& context, ViewNode& node, Constraints constraints) {
    const Constraints loose = constraints.Loose();
    if (node.ChildCount() == 1) {
      ViewNode& content = node.ChildAt(0);
      const Size content_size = context.Measure(content, loose);
      const Size size = constraints.Constrain(content_size);
      LayoutResult result;
      result.Place(content, {0.0F, (size.height - content_size.height) * 0.5F});
      result.SetSize(size);
      return result;
    }
    ViewNode& content = node.ChildAt(0);
    ViewNode& trailing = node.ChildAt(1);
    const Size trailing_size = context.Measure(trailing, loose);
    const float spacing = node.Spacing();
    Constraints content_constraints = loose;
    if (content_constraints.HasBoundedWidth()) {
      content_constraints.max_width = std::max(0.0F, content_constraints.max_width - trailing_size.width - spacing);
    }
    const Size content_size = context.Measure(content, content_constraints);
    const Size size = constraints.Constrain({
        content_size.width + spacing + trailing_size.width,
        std::max(content_size.height, trailing_size.height),
    });
    LayoutResult result;
    result.Place(content, {0.0F, (size.height - content_size.height) * 0.5F});
    result.Place(trailing, {std::max(0.0F, size.width - trailing_size.width), (size.height - trailing_size.height) * 0.5F});
    result.SetSize(size);
    return result;
  }
};

static View OfficeMenuDivider(const OfficePalette& pal, float inset_x) {
  return Column {
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
  }.With(Padding(EdgeInsets::Symmetric(inset_x, 3.0F)), CrossAlign(CrossAxisAlignment::Stretch));
}

static View BuildOfficeMenuRows(const PopupContext& ctx, const OfficePalette& pal,
                                const std::vector<OfficeMenuOption>& options) {
  Views rows;
  for (std::size_t i = 0; i < options.size(); ++i) {
    const auto& opt = options[i];
    if (opt.is_divider) {
      rows.Add(OfficeMenuDivider(pal, 6.0F));
      continue;
    }
    Views leading;
    if (opt.icon.has_value()) {
      leading.Add(OfficeIcon(*opt.icon, opt.checked ? pal.accent_ink : pal.ink_secondary, 14.0F));
    }
    if (opt.subtitle.empty()) {
      leading.Add(Text(opt.label)
                      .LineLimit(1)
                      .Overflow(TextOverflow::Ellipsis)
                      .Style(TextStyle{
                          Font::System(12.0F).WithWeight(opt.checked ? FontWeight::SemiBold : FontWeight::Regular),
                          opt.checked ? pal.accent_ink : pal.ink}));
    } else {
      leading.Add(Column {
        Text(opt.label)
            .LineLimit(1)
            .Overflow(TextOverflow::Ellipsis)
            .Style(TextStyle{
                Font::System(12.0F).WithWeight(opt.checked ? FontWeight::SemiBold : FontWeight::Medium),
                opt.checked ? pal.accent_ink : pal.ink}),
        Text(opt.subtitle)
            .LineLimit(1)
            .Overflow(TextOverflow::Ellipsis)
            .Style(TextStyle{Font::System(10.0F), pal.ink_muted}),
      }.With(Spacing(1.0F), CrossAlign(CrossAxisAlignment::Start)));
    }
    View leading_view = Row { std::move(leading) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center));

    Views trailing;
    if (!opt.shortcut.empty()) {
      trailing.Add(Text(opt.shortcut)
                       .LineLimit(1)
                       .Style(TextStyle{Font::System(10.5F), pal.ink_muted}));
    }
    if (opt.checked) {
      trailing.Add(OfficeIcon(IconKind::Check, pal.accent_ink, 13.0F));
    }

    const float row_h = opt.subtitle.empty() ? 28.0F : 40.0F;
    Views row_parts;
    row_parts.Add(std::move(leading_view));
    if (trailing.Size() > 0) {
      row_parts.Add(Row { std::move(trailing) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));
    }
    rows.Add(
        OfficeMenuRowLayout(std::move(row_parts)).With(
            Frame{.height = row_h},
            Spacing(12.0F),
            Padding(EdgeInsets::Symmetric(9.0F, 0.0F)),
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
    return OfficeAdaptivePopoverShell(
               ScrollView(BuildOfficeMenuRows(ctx, pal, *shared_opts))
                   .ScrollAxis(Axis::Vertical)
                   .With(Frame{.max_height = 500.0F}, ScrollBar()),
               width, pal)
        .Key("office.menu_popup");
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
      body.Add(OfficeMenuDivider(pal, 4.0F));
    }
    body.Add(ScrollView(BuildOfficeMenuRows(ctx, pal, *shared_opts))
                 .ScrollAxis(Axis::Vertical)
                 .With(Frame{.max_height = 480.0F}, ScrollBar()));
    return OfficeAdaptivePopoverShell(
        Column { std::move(body) }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch)),
        width, pal).Key("office.context_menu");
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
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{MakeRunFont(fid, 12.5F, active ? FontWeight::SemiBold : FontWeight::Regular, FontSlant::Normal),
                                 active ? pal.accent_ink : pal.ink})
                .With(Grow()),
            active ? OfficeIcon(IconKind::Check, pal.accent_ink, 13.0F)
                   : View(Column {}.With(Frame{.width = 13.0F})),
          }.With(
              Frame{.height = 27.0F},
              Spacing(6.0F),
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
          current_hex.empty() ? OfficeIcon(IconKind::Check, pal.accent_ink, 12.0F)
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
              Border(sel ? pal.accent : pal.border_strong, sel ? 2.0F : 0.75F),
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
                  .Overflow(TextOverflow::Ellipsis)
                  .Align(TextAlign::Center)
                  .Style(TextStyle{Font::System(10.0F), active ? pal.accent_ink : pal.ink_secondary}),
            }.With(
                Frame{.width = 90.0F},
                Spacing(3.0F),
                Padding(4.0F),
                Background(active ? pal.accent_soft : Color::Transparent()),
                CornerRadius(4.0F),
                ClipChildren(),
                CrossAlign(CrossAxisAlignment::Center),
                PointerCursor(PointerCursorKind::Hand))
                .OnClick([ctx, on_pick, id] {
                  on_pick(id);
                  ctx.Dismiss();
                }));
      }
      grid_rows.Add(Row { std::move(row) }.With(Spacing(6.0F)));
    }
    return OfficePopoverShell(Column { std::move(grid_rows) }.With(Spacing(6.0F), Padding(4.0F)), 304.0F, pal)
        .Key("office.slide_layout_popup");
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
            .LineLimit(1)
            .Align(TextAlign::Center)
            .Style(TextStyle{Font::System(10.0F), pal.ink_muted}),
      }.With(
          Padding(EdgeInsets{.top = 2.0F, .right = 8.0F, .bottom = 2.0F, .left = 8.0F}),
          CrossAlign(CrossAxisAlignment::Center)));
  if (divider) {
    out.Add(Column {
      Column {}.With(Frame{.width = 1.0F, .height = 58.0F}, Background(pal.hairline)),
    }.With(MainAlign(MainAxisAlignment::Center)));
  }
  return Row { std::move(out) }.With(CrossAlign(CrossAxisAlignment::Stretch));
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
  View btn = Column {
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
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default));
  if (enabled) {
    btn = std::move(btn).OnClick(std::move(on_click));
  }
  return btn;
}

View MiniToggle(std::string label, const OfficePalette& pal, bool active, bool enabled,
                FontWeight weight, FontSlant slant, TextDecoration deco,
                std::function<void()> on_click, float width) {
  const Color fg = !enabled ? pal.ink_disabled : (active ? pal.accent_ink : pal.ink);
  View btn = Row {
    Text(std::move(label))
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(11.5F).WithWeight(weight).WithSlant(slant), fg, deco}),
  }.With(
      Frame{.width = width, .height = 24.0F},
      Padding(EdgeInsets::Symmetric(2.0F, 0.0F)),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : Color::Transparent()),
      Border(active ? pal.accent_border : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      ClipChildren(),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default));
  if (enabled) {
    btn = std::move(btn).OnClick(std::move(on_click));
  }
  return btn;
}

View MiniIconToggle(IconKind icon, const OfficePalette& pal, bool active, bool enabled,
                    std::function<void()> on_click, float width) {
  const Color fg = !enabled ? pal.ink_disabled : (active ? pal.accent_ink : pal.ink_secondary);
  View btn = Row {
    OfficeIcon(icon, fg, 14.0F),
  }.With(
      Frame{.width = width, .height = 24.0F},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.accent_soft : Color::Transparent()),
      Border(active ? pal.accent_border : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default));
  if (enabled) {
    btn = std::move(btn).OnClick(std::move(on_click));
  }
  return btn;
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

SlideVisualTheme ResolveSlideTheme(SlideTheme id) {
  const auto palette = ResolveSlidePalette(id);
  auto name = strings::slide_theme_coral;
  switch (id) {
    case SlideTheme::OfficeBlue: name = strings::slide_theme_blue; break;
    case SlideTheme::Emerald: name = strings::slide_theme_green; break;
    case SlideTheme::Midnight: name = strings::slide_theme_midnight; break;
    case SlideTheme::Royal: name = strings::slide_theme_purple; break;
    case SlideTheme::Minimal: name = strings::slide_theme_minimal; break;
    case SlideTheme::WpsCoral: name = strings::slide_theme_coral; break;
  }
  return {id, name, palette.slide_bg, palette.stripe, palette.divider, palette.title_ink,
          palette.body_ink, palette.footer_ink};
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
    if (!is_http && !File(src_path).Exists()) {
      notice = strings::video_missing;
      return false;
    }
    media::MediaSource src = is_http ? media::MediaSource(media::MediaHttpSource{.url = src_path})
                                     : media::MediaSource(File(src_path));
    if (!player.Prepare(std::move(src))) {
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
  auto progress = UseState(media::MediaPlaybackProgress{});
  auto notice = UseState(StringVariant{});
  auto seek_pointer = UseState<std::optional<std::int64_t>>(std::nullopt);

  player.OnProgress([progress](const media::MediaPlaybackProgress& p) { progress = p; });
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

  const media::MediaPlayerStatus st = player.Status();
  const media::MediaPlaybackProgress cur_prog = progress;
  const bool is_playing = (st.phase == media::MediaPlaybackPhase::Playing || st.play_when_ready);
  const bool is_muted = st.muted;
  const double pos_s = cur_prog.position.count();
  const double dur_s = cur_prog.duration ? cur_prog.duration->count()
                                         : (st.duration ? st.duration->count() : 0.0);
  const float frac = (dur_s > 0.05) ? static_cast<float>(std::clamp(pos_s / dur_s, 0.0, 1.0)) : 0.0F;
  const std::string time_lbl = FormatMediaMMSS(pos_s) + " / " +
                               (dur_s > 0.05 ? FormatMediaMMSS(dur_s) : (video.duration_text.empty() ? "00:00" : video.duration_text));
  const StringVariant error = notice;
  const std::string err_txt = UseString(error);

  auto seek_w = UseState<std::shared_ptr<float>>(std::make_shared<float>(412.0F));
  std::shared_ptr<float> seek_width_ref = seek_w;
  return ScrollView(
      Column {
        Row {
          OfficeIcon(IconKind::Video, pal.accent_ink, 15.0F),
          Text(video.title.empty() ? Tr(strings::btn_video) : video.title)
              .LineLimit(1)
              .Overflow(TextOverflow::Ellipsis)
              .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink})
              .With(Grow()),
          MiniIconToggle(IconKind::Close, pal, false, true, [ctx] { ctx.Dismiss(); }, 22.0F),
        }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
        Column {
          media::VideoSurface(player, media::VideoSurfaceProperties{.fit = ImageFit::Contain})
              .With(Grow()),
        }.With(Frame{.height = 224.0F}, Background(Color::Rgb(14, 18, 26)),
               Border(pal.hairline, 1.0F), CornerRadius(6.0F), ClipChildren(),
               CrossAlign(CrossAxisAlignment::Stretch)),
        Canvas([frac, pal, seek_width_ref](PaintContext& p, Size sz) {
          if (sz.width > 1.0F) *seek_width_ref = sz.width;
          const float cy = sz.height * 0.5F;
          p.DrawRect({0.0F, cy - 2.0F, sz.width, 4.0F}, pal.hairline, CornerRadii{2.0F});
          if (frac > 0.001F) {
            p.DrawRect({0.0F, cy - 2.0F, sz.width * frac, 4.0F}, pal.accent, CornerRadii{2.0F});
          }
          p.DrawCircle({std::clamp(sz.width * frac, 4.0F, std::max(4.0F, sz.width - 4.0F)), cy}, 5.0F, pal.accent);
        }).With(Frame{.height = 14.0F}, PointerCursor(PointerCursorKind::Hand))
            .On<ViewEvents::Pointer>([player, dur_s, seek_pointer, seek_width_ref](const PointerEvent& ev) {
              if (dur_s <= 0.05) return;
              if (ev.type == PointerEventType::Cancel) {
                seek_pointer = std::nullopt;
                return;
              }
              if (ev.type == PointerEventType::Down &&
                  (ev.changed_button == PointerButton::Primary || ev.changed_button == PointerButton::None)) {
                seek_pointer = ev.pointer_id;
                return;
              }
              const std::optional<std::int64_t> active_id = seek_pointer;
              if (!active_id.has_value() || *active_id != ev.pointer_id) return;
              const float denom = std::max(1.0F, *seek_width_ref);
              const float f = std::clamp(ev.position.x / denom, 0.0F, 1.0F);
              if (ev.type == PointerEventType::Move) {
                (void)player.SeekTo(media::MediaTime{dur_s * static_cast<double>(f)}, media::MediaSeekMode::Fast);
              } else if (ev.type == PointerEventType::Up) {
                seek_pointer = std::nullopt;
                (void)player.SeekTo(media::MediaTime{dur_s * static_cast<double>(f)}, media::MediaSeekMode::Default);
              }
            }),
        Row {
          MiniToggle(is_playing ? Tr(strings::video_pause) : Tr(strings::video_play), pal, is_playing, true,
                     FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                     [player, is_playing, retry, st_phase = st.phase] {
                       if (is_playing) {
                         (void)player.Pause();
                       } else if (st_phase == media::MediaPlaybackPhase::Empty || st_phase == media::MediaPlaybackPhase::Failed) {
                         retry = static_cast<unsigned>(retry) + 1;
                       } else {
                         (void)player.Play();
                       }
                     }, 62.0F),
          MiniToggle(is_muted ? Tr(strings::video_unmute) : Tr(strings::video_mute), pal, is_muted, true,
                     FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                     [player, is_muted] { (void)player.SetMuted(!is_muted); }, 68.0F),
          Spacer(),
          Text(time_lbl).LineLimit(1).Style(TextStyle{Font::Monospace(11.0F), pal.ink_secondary}),
        }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
        !err_txt.empty()
            ? View(Text(err_txt).LineLimit(1).Overflow(TextOverflow::Ellipsis).Style(TextStyle{Font::System(11.0F), pal.danger}))
            : View(Text(!video.media_id.empty() ? video.title : video.source_path.empty() ? Tr(strings::video_no_source) : video.source_path)
                       .LineLimit(1)
                       .Overflow(TextOverflow::Ellipsis)
                       .Style(TextStyle{Font::System(10.5F), pal.ink_muted})),
      }.With(Spacing(8.0F), Padding(10.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .ScrollAxis(Axis::Vertical)
      .With(Frame{.max_height = 380.0F}, ScrollBar());
}

#undef Tr
} // namespace huxerui::office::internal
