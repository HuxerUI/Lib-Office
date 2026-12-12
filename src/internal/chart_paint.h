#pragma once

#include "huxerui/office/model.h"
#include <huxerui/paint.h>

namespace huxerui::office::internal {

/// @brief Formats a compact chart axis or data-label number (e.g. "12.5k", "1.2M", "42").
std::string FormatChartValue(double value);

/// @brief Paints the plot area of an OfficeChart (Pie wedges, clustered Bar, or multi-series Line) with axes, legend, and optional data labels.
void PaintOfficeChartPlot(PaintContext& paint,
                          const OfficeChart& chart,
                          Rect area,
                          float scale,
                          Color accent,
                          Color ink,
                          Color muted,
                          Color grid_line);

} // namespace huxerui::office::internal
