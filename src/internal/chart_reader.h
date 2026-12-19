#pragma once

#include <huxerui/office/model.h>
#include <pugixml.hpp>

namespace huxerui::office::internal {

struct DrawingTheme;

struct ChartReader {
  pugi::xml_node chart_space;
  const DrawingTheme* theme = nullptr;
  bool worksheet = false;

  bool Read(OfficeChart& chart) const;

private:
  std::string SeriesColor(pugi::xml_node series, const OfficeChart& chart, std::size_t index) const;

  void ReadCategories(pugi::xml_node series, OfficeChart& chart) const;
};

} // namespace huxerui::office::internal
