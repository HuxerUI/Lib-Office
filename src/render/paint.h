#pragma once

#include <string>
#include <string_view>

#include <huxerui/office/model.h>
#include <huxerui/paint.h>
#include <huxerui/text.h>

namespace huxerui::office::internal {

// Paint callbacks may run off the UI thread. Resolve the locale before capturing the label.
std::string FormatPaintLabel(std::string pattern, std::string_view value);

/// Parses RRGGBB with an optional '#' prefix. Invalid colors use the caller's fallback.
Color ParseHexColor(std::string_view hex, Color fallback);

TextAlign ToTextAlign(ParagraphAlign align);

/// @brief Paints the plot area of an OfficeChart (Pie wedges, clustered Bar, or multi-series Line) with axes, legend, and optional data labels.
void PaintOfficeChartPlot(PaintContext& paint,
                          const std::string& series_label,
                          const OfficeChart& chart,
                          Rect area,
                          float scale,
                          Color accent,
                          Color ink,
                          Color muted,
                          Color grid_line);

} // namespace huxerui::office::internal
