#include "internal/slide_theme.h"

#include "internal/paint.h"

namespace huxerui::office::internal {

SlidePalette ResolveSlidePalette(SlideTheme id) {
  if (id == SlideTheme::OfficeBlue) {
    return {Color::White(), Color::Rgb(43, 87, 154), Color::Rgb(24, 52, 98), Color::Rgb(50, 59, 72),
            Color::Rgb(215, 226, 242), Color::Rgb(118, 128, 144)};
  }
  if (id == SlideTheme::Emerald) {
    return {Color::Rgb(251, 253, 252), Color::Rgb(33, 115, 70), Color::Rgb(20, 74, 44), Color::Rgb(52, 62, 56),
            Color::Rgb(206, 232, 217), Color::Rgb(108, 125, 115)};
  }
  if (id == SlideTheme::Midnight) {
    return {Color::Rgb(18, 25, 41), Color::Rgb(96, 165, 250), Color::Rgb(248, 250, 252), Color::Rgb(203, 213, 225),
            Color::Rgb(51, 65, 85), Color::Rgb(148, 163, 184)};
  }
  if (id == SlideTheme::Royal) {
    return {Color::Rgb(252, 250, 255), Color::Rgb(124, 58, 237), Color::Rgb(59, 26, 120), Color::Rgb(62, 55, 78),
            Color::Rgb(226, 215, 252), Color::Rgb(126, 118, 148)};
  }
  if (id == SlideTheme::Minimal) {
    return {Color::White(), Color::Rgb(31, 41, 55), Color::Rgb(17, 24, 39), Color::Rgb(55, 65, 81),
            Color::Rgb(229, 231, 235), Color::Rgb(156, 163, 175)};
  }
  return {Color::White(), Color::Rgb(210, 71, 38), Color::Rgb(31, 35, 40), Color::Rgb(62, 70, 82),
          Color::Rgb(244, 216, 208), Color::Rgb(136, 144, 156)};
}

SlidePalette ResolveSlidePalette(const Presentation& pres) {
  SlidePalette theme = ResolveSlidePalette(pres.theme);
  theme.slide_bg = ParseHexColor(pres.master.background_rgb, theme.slide_bg);
  if (!pres.master.accent_rgb.empty()) {
    theme.stripe = ParseHexColor(pres.master.accent_rgb, theme.stripe);
  }
  if (!pres.master.title_color_rgb.empty()) {
    theme.title_ink = ParseHexColor(pres.master.title_color_rgb, theme.title_ink);
  }
  if (!pres.master.body_color_rgb.empty()) {
    theme.body_ink = ParseHexColor(pres.master.body_color_rgb, theme.body_ink);
  }
  if (pres.master.title_font_size_pt.has_value()) {
    theme.master_title_size_pt = static_cast<float>(*pres.master.title_font_size_pt);
  }
  if (pres.master.body_font_size_pt.has_value()) {
    theme.master_body_size_pt = static_cast<float>(*pres.master.body_font_size_pt);
  }
  theme.master_font_family = pres.master.font_family;
  return theme;
}

SlidePalette ResolveSlidePalette(const Presentation& pres, const Slide& slide) {
  auto theme = ResolveSlidePalette(pres);
  const auto inherited = ParseHexColor(slide.inherited_background_rgb, theme.slide_bg);
  theme.slide_bg = ParseHexColor(slide.background_rgb, inherited);
  return theme;
}

} // namespace huxerui::office::internal
