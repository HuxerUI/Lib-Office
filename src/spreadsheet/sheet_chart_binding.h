#pragma once

#include <huxerui/office/spreadsheet/model.h>

namespace huxerui::office::internal {

struct SheetChartBinding {
  std::string source;
  std::string primary_name;
  std::vector<std::string> categories;
  std::vector<double> values;
  std::vector<ChartSeries> extras;

  static std::optional<SheetChartBinding> Read(const Worksheet& sheet, std::string_view ref);

  static void Refresh(Worksheet& sheet);

  void Apply(OfficeChart& chart) &&;
};

} // namespace huxerui::office::internal
