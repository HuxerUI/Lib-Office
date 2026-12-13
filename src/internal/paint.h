#pragma once

#include <string_view>

#include <huxerui/office/model.h>
#include <huxerui/paint.h>
#include <huxerui/text.h>

namespace huxerui::office::internal {

/// Parses RRGGBB with an optional '#' prefix. Invalid colors use the caller's fallback.
Color ParseHexColor(std::string_view hex, Color fallback);

TextAlign ToTextAlign(ParagraphAlign align);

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
