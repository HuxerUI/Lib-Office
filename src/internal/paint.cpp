#include "internal/paint.h"

#include <huxerui/charts.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdint>
#include <string>
#include <type_traits>
#include <utility>
#include <vector>

namespace huxerui::office::internal {

std::string FormatPaintLabel(std::string pattern, std::string_view value) {
  if (const auto pos = pattern.find("{0}"); pos != std::string::npos) pattern.replace(pos, 3, value);
  return pattern;
}

namespace {

Color SeriesPaletteColor(std::size_t idx, Color accent) {
  const std::array<Color, 6> colors = {{
      accent,
      Color::Rgb(43, 87, 154),
      Color::Rgb(210, 71, 38),
      Color::Rgb(217, 119, 6),
      Color::Rgb(124, 58, 237),
      Color::Rgb(14, 165, 233),
  }};
  const auto slot = idx % colors.size();
  if (slot != 0 && colors[slot] == accent) return Color::Rgb(33, 115, 70);
  return colors[slot];
}

void PaintPie(PaintContext& paint, const OfficeChart& chart, Rect area, Color primary,
              const ChartPaintOptions& options) {
  // Office leaves pies with no positive values blank.
  if (std::none_of(chart.values.begin(), chart.values.end(), [](double v) { return std::isfinite(v) && v > 0; })) {
    return;
  }

  PieChartSpec spec;
  spec.legend.visible = chart.show_legend && area.width >= 150.0F * options.scale;
  spec.data_labels.visible = chart.show_data_labels;
  std::vector<PieDatum> slices;
  slices.reserve(chart.values.size());
  for (std::size_t i = 0; i < chart.values.size(); ++i) {
    const auto key = std::to_string(i + 1);
    const auto label = i < chart.categories.size() ? chart.categories[i] : "S" + key;
    const double value = chart.values[i];
    slices.push_back({key, label, std::isfinite(value) && value > 0 ? value : 0.0});
    Color color = SeriesPaletteColor(i, primary);
    if (chart.style_index && *chart.style_index == 1) {
      const float gray = 0.22F + 0.63F * static_cast<float>(i) / std::max(1.0F, static_cast<float>(chart.values.size() - 1));
      color = {gray, gray, gray, 1.0F};
    }
    spec.slice_styles[key].fill = Brush(color);
  }
  spec.data = PieChartData(std::move(slices));
  ChartPainter(std::move(spec)).Paint(paint, area, options);
}

template <typename Spec>
void PaintSeries(PaintContext& paint, const std::string& series_label, const OfficeChart& chart, Rect area, Color primary,
                 const ChartPaintOptions& options, Spec spec) {
  std::size_t count = chart.values.size();
  for (const auto& extra : chart.extra_series) count = std::max(count, extra.values.size());

  // Labels can repeat or be absent in OOXML. Use position for identity across all series.
  std::vector<ChartCategory> categories;
  categories.reserve(count);
  for (std::size_t i = 0; i < count; ++i) {
    categories.push_back({std::to_string(i), i < chart.categories.size() ? chart.categories[i] : ""});
  }

  std::vector<CategorySeries> series;
  auto add_series = [&](std::size_t index, const std::string& name, const std::vector<double>& values, Color color) {
    std::vector<CategoryDatum> samples;
    samples.reserve(values.size());
    for (std::size_t i = 0; i < values.size(); ++i) {
      if (!std::isfinite(values[i])) continue;
      const auto& key = categories[i].key;
      samples.push_back({key, key, values[i]});
    }
    if (samples.empty()) return;
    const auto key = std::to_string(index + 1);
    series.emplace_back(key, name.empty() ? FormatPaintLabel(series_label, key) : name, std::move(samples));
    auto& style = spec.series_styles[key];
    style.stroke = Brush(color);
    if constexpr (std::is_same_v<Spec, BarChartSpec>) style.fill = Brush(color);
    else if constexpr (std::is_same_v<Spec, AreaChartSpec>) style.fill = Brush(Color{color.red, color.green, color.blue, 0.32F});
  };

  add_series(0, chart.series_name, chart.values, primary);
  for (std::size_t i = 0; i < chart.extra_series.size(); ++i) {
    const auto& extra = chart.extra_series[i];
    add_series(i + 1, extra.name, extra.values, ParseHexColor(extra.color_rgb, SeriesPaletteColor(i + 1, primary)));
  }
  if (series.empty()) return;

  spec.legend.visible = chart.show_legend && series.size() > 1 && area.height >= 72.0F * options.scale;
  spec.legend.placement = ChartLegendPlacement::Top;
  spec.data_labels.visible = chart.show_data_labels;
  spec.data = CategoryChartData(std::move(categories), std::move(series));
  ChartPainter(std::move(spec)).Paint(paint, area, options);
}

void PaintScatter(PaintContext& paint, const std::string& series_label, const OfficeChart& chart, Rect area,
                  Color primary, const ChartPaintOptions& options) {
  ScatterChartSpec spec;
  spec.x_axis = ChartAxis::Linear().IncludeZero();
  spec.y_axis = ChartAxis::Linear().IncludeZero();
  std::vector<ScatterSeries> series;
  auto add_series = [&](std::size_t index, const std::string& name, const std::vector<double>& values, Color color) {
    std::vector<ScatterDatum> pts;
    pts.reserve(values.size());
    for (std::size_t i = 0; i < values.size(); ++i) {
      if (!std::isfinite(values[i])) continue;
      double x = static_cast<double>(i + 1);
      if (i < chart.categories.size() && !chart.categories[i].empty()) {
        try {
          std::size_t consumed = 0;
          const double parsed = std::stod(chart.categories[i], &consumed);
          if (consumed == chart.categories[i].size() && std::isfinite(parsed)) x = parsed;
        } catch (...) {}
      }
      pts.push_back({std::to_string(i), x, values[i], std::nullopt});
    }
    if (pts.empty()) return;
    const auto key = std::to_string(index + 1);
    series.emplace_back(key, name.empty() ? FormatPaintLabel(series_label, key) : name, std::move(pts));
    auto& st = spec.series_styles[key];
    st.marker.shape = ChartMarkerShape::Circle;
    st.marker.visible = true;
    st.marker.fill = Brush(color);
    st.marker.stroke = Brush(Color::White());
  };
  add_series(0, chart.series_name, chart.values, primary);
  for (std::size_t i = 0; i < chart.extra_series.size(); ++i) {
    const auto& extra = chart.extra_series[i];
    add_series(i + 1, extra.name, extra.values, ParseHexColor(extra.color_rgb, SeriesPaletteColor(i + 1, primary)));
  }
  if (series.empty()) return;
  spec.legend.visible = chart.show_legend && series.size() > 1 && area.height >= 72.0F * options.scale;
  spec.legend.placement = ChartLegendPlacement::Top;
  spec.data_labels.visible = chart.show_data_labels;
  spec.data = ScatterChartData(std::move(series));
  ChartPainter(std::move(spec)).Paint(paint, area, options);
}

} // namespace

Color ParseHexColor(std::string_view hex, Color fallback) {
  if (!hex.empty() && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() != 6) return fallback;
  auto nib = [](char ch) -> int {
    if (ch >= '0' && ch <= '9') return ch - '0';
    if (ch >= 'a' && ch <= 'f') return 10 + (ch - 'a');
    if (ch >= 'A' && ch <= 'F') return 10 + (ch - 'A');
    return -1;
  };
  int v[6];
  for (int i = 0; i < 6; ++i) {
    v[i] = nib(hex[i]);
    if (v[i] < 0) return fallback;
  }
  return Color::Rgb(static_cast<std::uint8_t>((v[0] << 4) | v[1]),
                    static_cast<std::uint8_t>((v[2] << 4) | v[3]),
                    static_cast<std::uint8_t>((v[4] << 4) | v[5]));
}

TextAlign ToTextAlign(ParagraphAlign align) {
  switch (align) {
    case ParagraphAlign::Center: return TextAlign::Center;
    case ParagraphAlign::Right: return TextAlign::Trailing;
    default: return TextAlign::Leading;
  }
}

void PaintOfficeChartPlot(PaintContext& paint,
                          const std::string& series_label,
                          const OfficeChart& chart,
                          Rect area,
                          float scale,
                          Color accent,
                          Color ink,
                          Color muted,
                          Color grid_line) {
  if (!std::isfinite(scale) || scale <= 0.0F || area.width < 16.0F * scale || area.height < 16.0F * scale) return;

  const Color primary = ParseHexColor(chart.accent_rgb, accent);
  ChartPaintOptions options;
  options.scale = scale;
  options.chart_theme.common.axis = {
      .line = Color::Rgb(190, 199, 212),
      .grid = grid_line,
      .text = TextStyle{Font::System(8.5F), muted},
  };
  options.chart_theme.common.legend.text = TextStyle{Font::System(9.0F), ink};

  switch (chart.kind) {
    case ChartKind::Bar:
      {
        BarChartSpec spec;
        if (chart.horizontal_bars) spec.orientation = ChartOrientation::Horizontal;
        if (chart.stacked) spec.mode = chart.percent_stacked ? BarMode::PercentStacked : BarMode::Stacked;
        PaintSeries(paint, series_label, chart, area, primary, options, std::move(spec));
        break;
      }
    case ChartKind::Line: {
      LineChartSpec spec;
      spec.y_axis = ChartAxis::Linear().IncludeZero();
      spec.style.marker = {.shape = ChartMarkerShape::Circle, .visible = true, .stroke = Brush(Color::White())};
      PaintSeries(paint, series_label, chart, area, primary, options, std::move(spec));
      break;
    }
    case ChartKind::Pie:
      PaintPie(paint, chart, area, primary, options);
      break;
    case ChartKind::Area: {
      AreaChartSpec spec;
      spec.y_axis = ChartAxis::Linear().IncludeZero();
      if (chart.stacked) spec.mode = chart.percent_stacked ? AreaMode::PercentStacked : AreaMode::Stacked;
      PaintSeries(paint, series_label, chart, area, primary, options, std::move(spec));
      break;
    }
    case ChartKind::Scatter:
      PaintScatter(paint, series_label, chart, area, primary, options);
      break;
  }
}

} // namespace huxerui::office::internal
