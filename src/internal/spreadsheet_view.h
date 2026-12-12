#pragma once

#include <functional>

#include <huxerui/geometry.h>
#include <huxerui/office/view.h>
#include <huxerui/view.h>

namespace huxerui::office::internal {

struct SpreadsheetSurfaceCallbacks {
  std::function<void(Point window_pos)> on_context_menu;
  std::function<void(std::uint32_t col, Point window_pos)> on_filter_column;
};

[[huxerui::composable]]
huxerui::View SpreadsheetGridSurface(OfficeController controller, SpreadsheetViewOptions options,
                                     SpreadsheetSurfaceCallbacks callbacks = {});

} // namespace huxerui::office::internal
