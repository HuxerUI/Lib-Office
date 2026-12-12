#pragma once

#include <functional>

#include <huxerui/geometry.h>
#include <huxerui/office/view.h>
#include <huxerui/view.h>

namespace huxerui::office::internal {

enum class SpreadsheetContextTarget : std::uint8_t {
  Cell = 0,
  RowHeader,
  ColHeader,
  Chart,
};

struct SpreadsheetSurfaceCallbacks {
  std::function<void(SpreadsheetContextTarget target, std::uint32_t row, std::uint32_t col, Point window_pos)> on_context_menu;
  std::function<void(std::uint32_t col, Point window_pos)> on_filter_column;
  std::function<void(std::size_t chart_index, Point window_pos)> on_edit_chart;
};

View SpreadsheetGridSurface(OfficeController controller, SpreadsheetViewOptions options,
                                     SpreadsheetSurfaceCallbacks callbacks = {});

} // namespace huxerui::office::internal
