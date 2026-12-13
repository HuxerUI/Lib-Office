#include "internal/paint.h"

#include <huxerui/vector.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <string>
#include <vector>

namespace huxerui::office::internal {

namespace {

constexpr float kPi = 3.14159265358979323846F;
constexpr float kTwoPi = 6.28318530717958647692F;

Color SeriesPaletteColor(std::size_t idx, Color accent) {
  const std::array<Color, 6> colors = {{
      accent,
      Color::Rgb(43, 87, 154),
      Color::Rgb(210, 71, 38),
      Color::Rgb(217, 119, 6),
      Color::Rgb(124, 58, 237),
      Color::Rgb(14, 165, 233),
  }};
  return colors[idx % colors.size()];
}

double NiceCeiling(double raw_max) {
  if (raw_max <= 1e-9) return 1.0;
  const double exp10 = std::pow(10.0, std::floor(std::log10(raw_max)));
  const double frac = raw_max / exp10;
  double nice = 10.0;
  if (frac <= 1.0) nice = 1.0;
  else if (frac <= 1.5) nice = 1.5;
  else if (frac <= 2.0) nice = 2.0;
  else if (frac <= 2.5) nice = 2.5;
  else if (frac <= 3.0) nice = 3.0;
  else if (frac <= 4.0) nice = 4.0;
  else if (frac <= 5.0) nice = 5.0;
  else if (frac <= 6.0) nice = 6.0;
  else if (frac <= 8.0) nice = 8.0;
  return nice * exp10;
}

Path BuildPieWedgePath(Point center, float radius, float start_rad, float sweep_rad) {
  Path path;
  if (radius <= 0.5F || sweep_rad <= 1e-4F) return path;
  if (sweep_rad >= kTwoPi - 1e-3F) {
    const Point top{center.x, center.y - radius};
    const Point bot{center.x, center.y + radius};
    path.MoveTo(top)
        .ArcTo({radius, radius}, 0.0F, ArcSize::Large, ArcDirection::Clockwise, bot)
        .ArcTo({radius, radius}, 0.0F, ArcSize::Large, ArcDirection::Clockwise, top)
        .Close();
    return path;
  }
  const float end_rad = start_rad + sweep_rad;
  const Point p0{center.x + std::cos(start_rad) * radius, center.y + std::sin(start_rad) * radius};
  const Point p1{center.x + std::cos(end_rad) * radius, center.y + std::sin(end_rad) * radius};
  const ArcSize arc_sz = (sweep_rad > kPi) ? ArcSize::Large : ArcSize::Small;
  path.MoveTo(center)
      .LineTo(p0)
      .ArcTo({radius, radius}, 0.0F, arc_sz, ArcDirection::Clockwise, p1)
      .Close();
  return path;
}

struct PlotSeriesView {
  std::string name;
  const std::vector<double>* values = nullptr;
  Color color;
};

std::string FormatChartValue(double value) {
  const double av = std::fabs(value);
  char buf[48];
  if (av >= 1'000'000.0) {
    std::snprintf(buf, sizeof(buf), "%.1fM", value / 1'000'000.0);
  } else if (av >= 10'000.0) {
    std::snprintf(buf, sizeof(buf), "%.0fk", value / 1'000.0);
  } else if (av >= 1'000.0) {
    std::snprintf(buf, sizeof(buf), "%.1fk", value / 1'000.0);
  } else if (std::fabs(value - std::round(value)) < 1e-6) {
    std::snprintf(buf, sizeof(buf), "%.0f", value);
  } else {
    std::snprintf(buf, sizeof(buf), "%.1f", value);
  }
  return buf;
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
                          const OfficeChart& chart,
                          Rect area,
                          float scale,
                          Color accent,
                          Color ink,
                          Color muted,
                          Color grid_line) {
  if (area.width < 16.0F || area.height < 16.0F || chart.values.empty()) return;
  const float s = std::clamp(scale, 0.45F, 2.5F);
  const Color primary = chart.accent_rgb.empty() ? accent : ParseHexColor(chart.accent_rgb, accent);

  if (chart.kind == ChartKind::Pie) {
    double total = 0.0;
    for (double v : chart.values) total += std::max(0.0, v);
    if (total <= 1e-9) return;

    const bool show_leg = chart.show_legend && area.width >= 150.0F * s;
    const float pie_zone_w = show_leg ? (area.width * 0.56F) : area.width;
    const Point center{area.x + pie_zone_w * 0.5F, area.y + area.height * 0.5F};
    const float rad = std::max(10.0F, std::min(pie_zone_w, area.height) * 0.44F);

    float angle = -kPi * 0.5F;
    const StrokeStyle sep_stroke{.width = std::max(0.75F, 1.4F * s)};
    const std::size_t n = chart.values.size();
    for (std::size_t i = 0; i < n; ++i) {
      const double pos_v = std::max(0.0, chart.values[i]);
      const float frac = static_cast<float>(pos_v / total);
      const float sweep = frac * kTwoPi;
      const Color col = SeriesPaletteColor(i, primary);
      if (sweep > 1e-4F) {
        Path wedge = BuildPieWedgePath(center, rad, angle, sweep);
        paint.FillPath(wedge, col);
        if (n > 1) {
          paint.StrokePath(wedge, Color::White(), sep_stroke);
        }
        if (chart.show_data_labels && sweep >= 0.32F && rad >= 28.0F * s) {
          const float mid = angle + sweep * 0.5F;
          const float lr = rad * 0.64F;
          const float lx = center.x + std::cos(mid) * lr;
          const float ly = center.y + std::sin(mid) * lr;
          char pbuf[24];
          std::snprintf(pbuf, sizeof(pbuf), "%.0f%%", frac * 100.0F);
          paint.DrawText({lx - 18.0F * s, ly - 7.0F * s, 36.0F * s, 14.0F * s}, pbuf,
                         TextStyle{Font::System(std::max(6.5F, 8.8F * s)).WithWeight(FontWeight::SemiBold),
                                   Color::White()},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        }
      }
      angle += sweep;
    }

    if (show_leg) {
      const float leg_x = area.x + pie_zone_w + 6.0F * s;
      const float leg_w = std::max(24.0F, area.x + area.width - leg_x);
      const float row_h = 17.0F * s;
      const std::size_t max_rows = std::min<std::size_t>(
          n, std::max<std::size_t>(1, static_cast<std::size_t>(area.height / row_h)));
      const float start_y = area.y + std::max(0.0F, (area.height - static_cast<float>(max_rows) * row_h) * 0.5F);
      for (std::size_t i = 0; i < max_rows; ++i) {
        const float ry = start_y + static_cast<float>(i) * row_h;
        const float pct = static_cast<float>(std::max(0.0, chart.values[i]) / total) * 100.0F;
        paint.DrawRect({leg_x, ry + 4.0F * s, 8.0F * s, 8.0F * s}, SeriesPaletteColor(i, primary),
                       CornerRadii{2.0F * s});
        char pbuf[24];
        std::snprintf(pbuf, sizeof(pbuf), " %.0f%%", pct);
        const std::string lbl =
            (i < chart.categories.size() ? chart.categories[i] : ("S" + std::to_string(i + 1))) + pbuf;
        paint.DrawText({leg_x + 12.0F * s, ry, std::max(0.0F, leg_w - 12.0F * s), row_h}, lbl,
                       TextStyle{Font::System(std::max(6.5F, 9.2F * s)), ink},
                       TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
      }
    }
    return;
  }

  std::vector<PlotSeriesView> series_list;
  series_list.push_back(PlotSeriesView{
      .name = chart.series_name.empty() ? "Series 1" : chart.series_name,
      .values = &chart.values,
      .color = primary,
  });
  for (std::size_t si = 0; si < chart.extra_series.size(); ++si) {
    const auto& es = chart.extra_series[si];
    if (es.values.empty()) continue;
    const Color fallback = SeriesPaletteColor(si + 1, primary);
    series_list.push_back(PlotSeriesView{
        .name = es.name.empty() ? ("Series " + std::to_string(si + 2)) : es.name,
        .values = &es.values,
        .color = es.color_rgb.empty() ? fallback : ParseHexColor(es.color_rgb, fallback),
    });
  }

  const bool multi_series = (series_list.size() > 1);
  const bool draw_legend = chart.show_legend && multi_series && area.height >= 72.0F * s;
  const float legend_h = draw_legend ? (18.0F * s) : 0.0F;

  if (draw_legend) {
    float lx = area.x + 36.0F * s;
    const float ly = area.y;
    for (const auto& sv : series_list) {
      if (lx + 24.0F * s > area.x + area.width) break;
      paint.DrawRect({lx, ly + 4.0F * s, 8.0F * s, 8.0F * s}, sv.color, CornerRadii{2.0F * s});
      const float label_w = std::min(90.0F * s, std::max(28.0F * s, static_cast<float>(sv.name.size()) * 6.2F * s));
      paint.DrawText({lx + 11.0F * s, ly, label_w, legend_h}, sv.name,
                     TextStyle{Font::System(std::max(6.5F, 8.8F * s)), muted},
                     TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
      lx += 16.0F * s + label_w;
    }
  }

  std::size_t n = chart.values.size();
  double raw_max = 0.0;
  for (const auto& sv : series_list) {
    n = std::max(n, sv.values->size());
    for (double v : *sv.values) raw_max = std::max(raw_max, std::fabs(v));
  }
  const double y_max = NiceCeiling(raw_max);

  const float y_axis_w = (area.width >= 120.0F * s) ? (36.0F * s) : 4.0F;
  const float x_axis_h = (area.height >= 64.0F * s) ? (18.0F * s) : 4.0F;
  const float top_pad = (chart.show_data_labels ? 12.0F : 4.0F) * s;
  const Rect plot{
      area.x + y_axis_w,
      area.y + legend_h + top_pad,
      std::max(16.0F, area.width - y_axis_w - 6.0F * s),
      std::max(16.0F, area.height - legend_h - top_pad - x_axis_h),
  };

  constexpr int kTicks = 4;
  const StrokeStyle grid_stroke{.width = std::max(0.5F, 0.9F * s)};
  for (int g = 0; g <= kTicks; ++g) {
    const float frac = static_cast<float>(g) / static_cast<float>(kTicks);
    const float gy = plot.y + plot.height * frac;
    const Color line_c = (g == kTicks) ? Color::Rgb(190, 199, 212) : grid_line;
    paint.DrawLine({plot.x, gy}, {plot.x + plot.width, gy}, line_c, grid_stroke);
    if (y_axis_w >= 24.0F * s) {
      const double tick_v = y_max * (1.0 - static_cast<double>(frac));
      paint.DrawText({area.x, gy - 6.5F * s, y_axis_w - 5.0F * s, 13.0F * s}, FormatChartValue(tick_v),
                     TextStyle{Font::System(std::max(6.0F, 8.5F * s)), muted},
                     TextLayoutOptions{.align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center});
    }
  }

  const float slot_w = plot.width / static_cast<float>(std::max<std::size_t>(1, n));
  const float baseline = plot.y + plot.height;

  if (chart.kind == ChartKind::Bar) {
    const std::size_t scount = series_list.size();
    const float group_w = std::clamp(slot_w * (multi_series ? 0.72F : 0.56F), 8.0F * s, 56.0F * s);
    const float gap = multi_series ? (2.0F * s) : 0.0F;
    const float bw = std::max(3.0F, (group_w - gap * static_cast<float>(scount - 1)) / static_cast<float>(scount));
    for (std::size_t i = 0; i < n; ++i) {
      const float gx = plot.x + static_cast<float>(i) * slot_w + (slot_w - group_w) * 0.5F;
      for (std::size_t si = 0; si < scount; ++si) {
        const auto& vals = *series_list[si].values;
        if (i >= vals.size()) continue;
        const double v = vals[i];
        const float ratio = static_cast<float>(std::clamp(std::fabs(v) / y_max, 0.0, 1.0));
        const float bh = std::max(2.0F, ratio * plot.height);
        const float bx = gx + static_cast<float>(si) * (bw + gap);
        const float by = baseline - bh;
        const Color col = multi_series ? series_list[si].color
                                       : ((n <= 6) ? SeriesPaletteColor(i, primary) : primary);
        paint.DrawRect({bx, by, bw, bh}, col, CornerRadii{3.0F * s, 3.0F * s, 0.0F, 0.0F});
        if (chart.show_data_labels && bw >= 12.0F * s) {
          paint.DrawText({bx - 6.0F * s, by - 12.0F * s, bw + 12.0F * s, 11.0F * s}, FormatChartValue(v),
                         TextStyle{Font::System(std::max(6.0F, 8.0F * s)), muted},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Bottom});
        }
      }
    }
  } else {
    const StrokeStyle line_stroke{.width = std::max(1.2F, 2.0F * s)};
    const float dot_r = std::max(2.0F, 3.4F * s);
    for (std::size_t si = 0; si < series_list.size(); ++si) {
      const auto& vals = *series_list[si].values;
      const Color col = series_list[si].color;
      Point prev{};
      for (std::size_t i = 0; i < vals.size(); ++i) {
        const float ratio = static_cast<float>(std::clamp(std::fabs(vals[i]) / y_max, 0.0, 1.0));
        const Point pt{plot.x + (static_cast<float>(i) + 0.5F) * slot_w, baseline - ratio * plot.height};
        if (i > 0) paint.DrawLine(prev, pt, col, line_stroke);
        paint.DrawCircle(pt, dot_r, col);
        paint.DrawCircle(pt, dot_r * 0.45F, Color::White());
        if (chart.show_data_labels) {
          paint.DrawText({pt.x - 20.0F * s, pt.y - 14.0F * s, 40.0F * s, 11.0F * s}, FormatChartValue(vals[i]),
                         TextStyle{Font::System(std::max(6.0F, 8.0F * s)), muted},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Bottom});
        }
        prev = pt;
      }
    }
  }

  if (x_axis_h >= 12.0F * s) {
    for (std::size_t i = 0; i < std::min(n, chart.categories.size()); ++i) {
      paint.DrawText({plot.x + static_cast<float>(i) * slot_w, baseline + 2.0F * s, slot_w, x_axis_h - 2.0F * s},
                     chart.categories[i], TextStyle{Font::System(std::max(6.0F, 8.8F * s)), muted},
                     TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
    }
  }
}

} // namespace huxerui::office::internal
