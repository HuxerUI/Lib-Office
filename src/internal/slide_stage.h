#pragma once

#include <cstddef>
#include <functional>
#include <optional>

#include <huxerui/geometry.h>
#include <huxerui/office/view.h>
#include <huxerui/paint.h>
#include <huxerui/view.h>

namespace huxerui::office::internal {

struct SlideStageCallbacks {
  std::function<void(std::optional<std::size_t> element_index, Point window_pos)> on_context_menu;
  std::function<void(std::size_t element_index, Rect stage_local_rect)> on_double_click_element;
};

void PaintSlideContent(PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                       const Presentation& pres, Rect stage_rect,
                       std::optional<std::size_t> skip_element = std::nullopt);

[[huxerui::composable]]
huxerui::View SlideStageSurface(OfficeController controller, bool editable,
                                SlideStageCallbacks callbacks = {});

[[huxerui::composable]]
huxerui::View SlideshowPlayerSurface(OfficeController controller, std::string prev_label,
                                     std::string next_label, std::string laser_label,
                                     std::string exit_label);

} // namespace huxerui::office::internal
