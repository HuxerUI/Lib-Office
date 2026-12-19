#include "internal/sheet_chart_binding.h"

#include "internal/document_text.h"

#include <algorithm>

namespace huxerui::office::internal {

namespace {

namespace strings = huxerui_office::strings;

std::string DefaultSeriesName(std::size_t number) {
  return DocumentText(StringVariant::Format(strings::chart_series_fmt, number), "Series " + std::to_string(number));
}

} // namespace

std::optional<SheetChartBinding> SheetChartBinding::Read(const Worksheet& sheet, std::string_view ref) {
  const auto range = CellAddress::ParseRange(ref);
  if (!range) return std::nullopt;
  const auto r0 = std::min(range->start.row, range->end.row);
  const auto c0 = std::min(range->start.col, range->end.col);
  const auto r1 = std::max(range->start.row, range->end.row);
  const auto c1 = std::max(range->start.col, range->end.col);

  const std::uint32_t label_col = c0;
  const std::uint32_t search_c0 = (c1 > c0) ? (c0 + 1) : c0;
  const std::uint32_t search_c1 = std::min(c1, search_c0 + 7U);
  const auto r_end = std::min(r1, std::max(sheet.max_row, r0));
  std::vector<std::uint32_t> num_cols;
  for (std::uint32_t col = search_c0; col <= search_c1; ++col) {
    for (std::uint32_t r = r0; r <= r_end; ++r) {
      if (const OfficeCell* vc = sheet.CellAt(r, col); vc && vc->numeric_value.has_value()) {
        num_cols.push_back(col);
        break;
      }
    }
  }
  if (num_cols.empty()) return std::nullopt;
  const std::uint32_t first_val_col = num_cols.front();
  std::uint32_t data_r0 = r0;
  SheetChartBinding binding;
  if (r_end > r0) {
    if (const OfficeCell* h = sheet.CellAt(r0, first_val_col);
        h && !h->numeric_value.has_value() && !h->DisplayText().empty()) {
      binding.primary_name = std::string(h->DisplayText());
      data_r0 = r0 + 1;
    }
  }
  for (std::uint32_t r = data_r0; r <= r_end; ++r) {
    const OfficeCell* vc = sheet.CellAt(r, first_val_col);
    if (!vc || !vc->numeric_value.has_value()) continue;
    const OfficeCell* lc = (label_col != first_val_col) ? sheet.CellAt(r, label_col) : nullptr;
    binding.categories.push_back(lc && !lc->DisplayText().empty() ? std::string(lc->DisplayText())
                                                                : "R" + std::to_string(r));
    binding.values.push_back(*vc->numeric_value);
  }
  if (binding.values.empty()) return std::nullopt;
  for (std::size_t ni = 1; ni < num_cols.size(); ++ni) {
    const std::uint32_t col = num_cols[ni];
    ChartSeries s;
    if (data_r0 > r0) {
      if (const OfficeCell* h = sheet.CellAt(r0, col); h && !h->DisplayText().empty()) s.name = std::string(h->DisplayText());
    }
    if (s.name.empty()) s.name = DefaultSeriesName(ni + 1);
    for (std::uint32_t r = data_r0; r <= r_end; ++r) {
      const OfficeCell* vc0 = sheet.CellAt(r, first_val_col);
      if (!vc0 || !vc0->numeric_value.has_value()) continue;
      const OfficeCell* vc = sheet.CellAt(r, col);
      s.values.push_back((vc && vc->numeric_value.has_value()) ? *vc->numeric_value : 0.0);
    }
    if (!s.values.empty()) binding.extras.push_back(std::move(s));
  }
  binding.source = CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1);
  return binding;
}

void SheetChartBinding::Apply(OfficeChart& chart) && {
  for (std::size_t i = 0; i < extras.size(); ++i) {
    auto& series = extras[i];
    if (i < chart.extra_series.size()) {
      const auto& previous = chart.extra_series[i];
      series.color_rgb = previous.color_rgb;
      series.kind_override = previous.kind_override;
      series.secondary_axis = previous.secondary_axis;
    } else if (chart.kind == ChartKind::Combo) {
      series.kind_override = ChartKind::Line;
      series.secondary_axis = true;
    }
  }
  chart.source_range = std::move(source);
  if (!primary_name.empty()) chart.series_name = std::move(primary_name);
  chart.categories = std::move(categories);
  chart.values = std::move(values);
  chart.extra_series = std::move(extras);
  chart.series_ranges.clear();
}

void SheetChartBinding::Refresh(Worksheet& sheet) {
  for (auto& chart : sheet.charts) {
    // Imported charts can have independent category and series formulas.
    if (chart.source_range.empty() || !chart.series_ranges.empty()) continue;
    if (auto binding = Read(sheet, chart.source_range)) {
      // Additional series entered by hand are not part of the bound range.
      if (binding->extras.size() < chart.extra_series.size()) {
        binding->extras.insert(binding->extras.end(), chart.extra_series.begin() + binding->extras.size(),
                               chart.extra_series.end());
      }
      std::move(*binding).Apply(chart);
    }
  }
}

} // namespace huxerui::office::internal
