#pragma once

#include <huxerui/color.h>
#include <huxerui/office/presentation/model.h>

namespace huxerui::office::internal {

struct SlidePalette {
  Color slide_bg;
  Color stripe;
  Color title_ink;
  Color body_ink;
  Color divider;
  Color footer_ink;
  std::optional<float> master_title_size_pt;
  std::optional<float> master_body_size_pt;
  std::string master_font_family;
};

SlidePalette ResolveSlidePalette(SlideTheme id);

SlidePalette ResolveSlidePalette(const Presentation& pres);

SlidePalette ResolveSlidePalette(const Presentation& pres, const Slide& slide);

} // namespace huxerui::office::internal
