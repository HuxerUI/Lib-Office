#include "internal/paint.h"

#include <huxerui/charts.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdint>
#include <cstdio>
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

std::string FormatAxisTick(double v) {
  if (!std::isfinite(v)) return "0";
  const double av = std::fabs(v);
  char buf[32];
  if (av >= 1e6) std::snprintf(buf, sizeof(buf), "%.1fM", v / 1e6);
  else if (av >= 1e4) std::snprintf(buf, sizeof(buf), "%.0fK", v / 1e3);
  else if (av >= 1e3) std::snprintf(buf, sizeof(buf), "%.1fK", v / 1e3);
  else if (std::fabs(v - std::round(v)) < 1e-6) std::snprintf(buf, sizeof(buf), "%.0f", std::round(v));
  else std::snprintf(buf, sizeof(buf), "%.1f", v);
  return std::string(buf);
}

void ComputeAxisRange(double data_min, double data_max, double& out_min, double& out_max) {
  out_min = std::min(0.0, data_min);
  out_max = std::max(0.0, data_max);
  if (out_max - out_min < 1e-9) {
    out_max = out_min + 1.0;
  }
  const double span = out_max - out_min;
  const double mag = std::pow(10.0, std::floor(std::log10(span)));
  const double norm = span / mag;
  double step = mag;
  if (norm <= 1.5) step = 0.25 * mag;
  else if (norm <= 3.0) step = 0.5 * mag;
  else if (norm <= 6.0) step = 1.0 * mag;
  else step = 2.0 * mag;
  out_min = std::floor(out_min / step) * step;
  out_max = std::ceil(out_max / step) * step;
  if (out_max <= out_min) out_max = out_min + step;
}

void PaintComboOrDualAxis(PaintContext& paint, const std::string& series_label, const OfficeChart& chart, Rect area,
                          float scale, Color primary, Color ink, Color muted, Color grid_line) {
  struct PlotSeries {
    std::string name;
    ChartKind kind = ChartKind::Bar;
    bool secondary = false;
    const std::vector<double>* values = nullptr;
    Color color;
  };
  std::vector<PlotSeries> items;
  std::size_t count = chart.values.size();
  if (!chart.values.empty()) {
    items.push_back(PlotSeries{
        .name = chart.series_name.empty() ? FormatPaintLabel(series_label, "1") : chart.series_name,
        .kind = chart.EffectivePrimaryKind(),
        .secondary = false,
        .values = &chart.values,
        .color = primary,
    });
  }
  for (std::size_t i = 0; i < chart.extra_series.size(); ++i) {
    const auto& ex = chart.extra_series[i];
    if (ex.values.empty()) continue;
    count = std::max(count, ex.values.size());
    items.push_back(PlotSeries{
        .name = ex.name.empty() ? FormatPaintLabel(series_label, std::to_string(i + 2)) : ex.name,
        .kind = chart.EffectiveExtraSeriesKind(i),
        .secondary = ex.secondary_axis,
        .values = &ex.values,
        .color = ParseHexColor(ex.color_rgb, SeriesPaletteColor(i + 1, primary)),
    });
  }
  if (items.empty() || count == 0) return;

  const bool has_secondary = std::any_of(items.begin(), items.end(), [](const PlotSeries& s) { return s.secondary; });
  const bool show_legend = chart.show_legend && items.size() > 1 && area.height >= 72.0F * scale;

  const float top_pad = show_legend ? (20.0F * scale) : (6.0F * scale);
  const float bottom_pad = 22.0F * scale;
  const float left_pad = (chart.primary_axis_title.empty() ? 38.0F : 46.0F) * scale;
  const float right_pad = has_secondary ? ((chart.secondary_axis_title.empty() ? 38.0F : 46.0F) * scale) : (10.0F * scale);
  if (area.width <= left_pad + right_pad + 16.0F * scale || area.height <= top_pad + bottom_pad + 16.0F * scale) {
    return;
  }

  const Rect plot{area.x + left_pad, area.y + top_pad, area.width - left_pad - right_pad, area.height - top_pad - bottom_pad};

  // Legend row
  if (show_legend) {
    float lx = plot.x;
    const float ly = area.y + 3.0F * scale;
    const float sw = 9.0F * scale;
    for (const auto& s : items) {
      const std::string lbl = (has_secondary && s.secondary) ? (s.name + " (R)") : s.name;
      if (s.kind == ChartKind::Line) {
        paint.DrawLine({lx, ly + 6.0F * scale}, {lx + sw, ly + 6.0F * scale}, s.color, StrokeStyle{.width = 2.0F * scale});
        paint.DrawCircle({lx + sw * 0.5F, ly + 6.0F * scale}, 2.4F * scale, s.color);
      } else {
        paint.DrawRect({lx, ly + 2.0F * scale, sw, 8.0F * scale}, s.color, CornerRadii{2.0F * scale});
      }
      const float est_w = std::min(120.0F * scale, std::max(36.0F * scale, static_cast<float>(lbl.size()) * 5.6F * scale));
      paint.DrawText({lx + sw + 4.0F * scale, ly, est_w, 14.0F * scale}, lbl,
                     TextStyle{Font::System(8.5F * scale), ink},
                     TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
      lx += sw + est_w + 8.0F * scale;
      if (lx > plot.x + plot.width - 20.0F * scale) break;
    }
  }

  // Compute primary & secondary numeric domains
  double p_min = 0.0, p_max = 0.0;
  double s_min = 0.0, s_max = 0.0;
  bool p_init = false, s_init = false;
  for (const auto& s : items) {
    for (double v : *s.values) {
      if (!std::isfinite(v)) continue;
      if (s.secondary) {
        if (!s_init) { s_min = s_max = v; s_init = true; }
        else { s_min = std::min(s_min, v); s_max = std::max(s_max, v); }
      } else {
        if (!p_init) { p_min = p_max = v; p_init = true; }
        else { p_min = std::min(p_min, v); p_max = std::max(p_max, v); }
      }
    }
  }
  double y1_min = 0.0, y1_max = 1.0, y2_min = 0.0, y2_max = 1.0;
  ComputeAxisRange(p_min, p_max, y1_min, y1_max);
  if (has_secondary) ComputeAxisRange(s_min, s_max, y2_min, y2_max);

  auto map_y = [&](double v, bool sec) -> float {
    const double lo = sec ? y2_min : y1_min;
    const double hi = sec ? y2_max : y1_max;
    const double frac = std::clamp((v - lo) / std::max(1e-9, hi - lo), 0.0, 1.0);
    return plot.y + plot.height - static_cast<float>(frac) * plot.height;
  };

  // Gridlines + left & right axis ticks
  const Color axis_col = Color::Rgb(190, 199, 212);
  constexpr int kTicks = 4;
  for (int t = 0; t <= kTicks; ++t) {
    const float frac = static_cast<float>(t) / static_cast<float>(kTicks);
    const float gy = plot.y + plot.height - frac * plot.height;
    paint.DrawLine({plot.x, gy}, {plot.x + plot.width, gy}, grid_line, StrokeStyle{.width = 1.0F * scale});
    const double pv = y1_min + (y1_max - y1_min) * static_cast<double>(frac);
    paint.DrawText({area.x + 2.0F * scale, gy - 7.0F * scale, left_pad - 6.0F * scale, 14.0F * scale},
                   FormatAxisTick(pv), TextStyle{Font::System(8.0F * scale), muted},
                   TextLayoutOptions{.align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center});
    if (has_secondary) {
      const double sv = y2_min + (y2_max - y2_min) * static_cast<double>(frac);
      paint.DrawText({plot.x + plot.width + 4.0F * scale, gy - 7.0F * scale, right_pad - 6.0F * scale, 14.0F * scale},
                     FormatAxisTick(sv), TextStyle{Font::System(8.0F * scale), muted},
                     TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
    }
  }
  paint.DrawLine({plot.x, plot.y}, {plot.x, plot.y + plot.height}, axis_col, StrokeStyle{.width = 1.0F * scale});
  paint.DrawLine({plot.x, plot.y + plot.height}, {plot.x + plot.width, plot.y + plot.height}, axis_col,
                 StrokeStyle{.width = 1.0F * scale});
  if (has_secondary) {
    paint.DrawLine({plot.x + plot.width, plot.y}, {plot.x + plot.width, plot.y + plot.height}, axis_col,
                   StrokeStyle{.width = 1.0F * scale});
  }

  const float slot_w = plot.width / static_cast<float>(count);

  // Layer 1: Area series
  for (const auto& s : items) {
    if (s.kind != ChartKind::Area || s.values->size() < 2) continue;
    const float base_y = map_y(0.0, s.secondary);
    Path fill_path;
    Path line_path;
    bool started = false;
    float last_x = plot.x;
    for (std::size_t i = 0; i < s.values->size(); ++i) {
      const double v = (*s.values)[i];
      if (!std::isfinite(v)) continue;
      const float px = plot.x + (static_cast<float>(i) + 0.5F) * slot_w;
      const float py = map_y(v, s.secondary);
      if (!started) {
        fill_path.MoveTo({px, base_y});
        fill_path.LineTo({px, py});
        line_path.MoveTo({px, py});
        started = true;
      } else {
        fill_path.LineTo({px, py});
        line_path.LineTo({px, py});
      }
      last_x = px;
    }
    if (started) {
      fill_path.LineTo({last_x, base_y});
      fill_path.Close();
      paint.FillPath(fill_path, Color{s.color.red, s.color.green, s.color.blue, 0.28F});
      paint.StrokePath(line_path, s.color, StrokeStyle{.width = 1.8F * scale});
    }
  }

  // Layer 2: Clustered Bar/Column series
  std::vector<const PlotSeries*> bar_series;
  for (const auto& s : items) {
    if (s.kind != ChartKind::Line && s.kind != ChartKind::Area && s.kind != ChartKind::Scatter) {
      bar_series.push_back(&s);
    }
  }
  if (!bar_series.empty()) {
    const float group_w = slot_w * 0.68F;
    const float gap = 2.0F * scale;
    const float bar_w = std::max(3.0F * scale, (group_w - gap * static_cast<float>(bar_series.size() - 1)) /
                                                   static_cast<float>(bar_series.size()));
    for (std::size_t bi = 0; bi < bar_series.size(); ++bi) {
      const PlotSeries& s = *bar_series[bi];
      const float zero_y = map_y(0.0, s.secondary);
      for (std::size_t i = 0; i < s.values->size(); ++i) {
        const double v = (*s.values)[i];
        if (!std::isfinite(v)) continue;
        const float bx = plot.x + static_cast<float>(i) * slot_w + (slot_w - group_w) * 0.5F +
                         static_cast<float>(bi) * (bar_w + gap);
        const float vy = map_y(v, s.secondary);
        const float top = std::min(vy, zero_y);
        const float h = std::max(1.5F * scale, std::fabs(zero_y - vy));
        paint.DrawRect({bx, top, bar_w, h}, s.color, CornerRadii{2.0F * scale, 2.0F * scale, 0.0F, 0.0F});
        if (chart.show_data_labels) {
          paint.DrawText({bx - 8.0F * scale, top - 13.0F * scale, bar_w + 16.0F * scale, 12.0F * scale},
                         FormatAxisTick(v), TextStyle{Font::System(7.5F * scale), ink},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        }
      }
    }
  }

  // Layer 3: Line & Scatter series
  for (const auto& s : items) {
    if (s.kind != ChartKind::Line && s.kind != ChartKind::Scatter) continue;
    if (s.kind == ChartKind::Line) {
      Path line_path;
      bool started = false;
      for (std::size_t i = 0; i < s.values->size(); ++i) {
        const double v = (*s.values)[i];
        if (!std::isfinite(v)) { started = false; continue; }
        const float px = plot.x + (static_cast<float>(i) + 0.5F) * slot_w;
        const float py = map_y(v, s.secondary);
        if (!started) { line_path.MoveTo({px, py}); started = true; }
        else line_path.LineTo({px, py});
      }
      paint.StrokePath(line_path, s.color, StrokeStyle{.width = 2.0F * scale});
    }
    for (std::size_t i = 0; i < s.values->size(); ++i) {
      const double v = (*s.values)[i];
      if (!std::isfinite(v)) continue;
      const float px = plot.x + (static_cast<float>(i) + 0.5F) * slot_w;
      const float py = map_y(v, s.secondary);
      paint.DrawCircle({px, py}, 3.6F * scale, Color::White());
      paint.DrawCircle({px, py}, 2.6F * scale, s.color);
      if (chart.show_data_labels) {
        paint.DrawText({px - 18.0F * scale, py - 15.0F * scale, 36.0F * scale, 12.0F * scale},
                       FormatAxisTick(v), TextStyle{Font::System(7.5F * scale), s.color},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
    }
  }

  // Category axis labels
  for (std::size_t i = 0; i < count; ++i) {
    const std::string lbl = (i < chart.categories.size()) ? chart.categories[i] : ("#" + std::to_string(i + 1));
    const float cx = plot.x + static_cast<float>(i) * slot_w;
    paint.DrawText({cx, plot.y + plot.height + 3.0F * scale, slot_w, 16.0F * scale}, lbl,
                   TextStyle{Font::System(8.0F * scale), muted},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
  }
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

  if (chart.IsComboOrDualAxis()) {
    PaintComboOrDualAxis(paint, series_label, chart, area, scale, primary, ink, muted, grid_line);
    return;
  }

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
    case ChartKind::Combo:
      PaintComboOrDualAxis(paint, series_label, chart, area, scale, primary, ink, muted, grid_line);
      break;
  }
}

} // namespace huxerui::office::internal
