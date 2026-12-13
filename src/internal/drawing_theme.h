#pragma once

#include <algorithm>
#include <array>
#include <charconv>
#include <cmath>
#include <cstdio>

#include "internal/opc.h"

namespace huxerui::office::internal {

// DrawingML and Excel tints adjust HSL luminance while retaining hue and saturation.
inline std::string AdjustLuminance(std::string rgb, double factor, double offset) {
  if (rgb.size() != 6 || (factor == 1 && offset == 0)) return rgb;
  std::array<double, 3> channels{};
  for (int i = 0; i < 3; ++i) {
    int v = 0;
    auto start = rgb.data() + 2 * i;
    if (std::from_chars(start, start + 2, v, 16).ec != std::errc{}) return {};
    channels[i] = v / 255.0;
  }
  const auto [lo, hi] = std::minmax_element(channels.begin(), channels.end());
  const double l = (*lo + *hi) / 2.0;
  const double target = std::clamp(l * factor + offset, 0.0, 1.0);
  const double ratio = std::min(target, 1 - target) / std::max(1e-9, std::min(l, 1 - l));
  for (auto& c : channels) c = std::clamp(target + (c - l) * ratio, 0.0, 1.0);
  char hex[8];
  std::snprintf(hex, sizeof(hex), "%02X%02X%02X", static_cast<unsigned>(channels[0] * 255 + 0.5),
                static_cast<unsigned>(channels[1] * 255 + 0.5), static_cast<unsigned>(channels[2] * 255 + 0.5));
  return hex;
}

struct DrawingTheme {
  static constexpr std::array<std::string_view, 12> keys{
      "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"};
  std::array<std::string, 12> colors{"FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D",
                                     "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080"};
  std::string major_font;
  std::string minor_font;
  std::string major_east_asian;
  std::string minor_east_asian;
  std::unordered_map<std::string, std::string> mapping{
      {"bg1", "lt1"}, {"bg2", "lt2"}, {"tx1", "dk1"}, {"tx2", "dk2"}};

  void Load(pugi::xml_node root) {
    auto scheme = FindDescendantLocal(root, "clrScheme");
    for (std::size_t i = 0; i < keys.size(); ++i) {
      auto color = FindChildLocal(scheme, keys[i]).first_child();
      auto value = AttrLocal(color, NodeLocalName(color) == "sysClr" ? "lastClr" : "val");
      if (value && value->size() == 6) colors[i] = *value;
    }
    auto fonts = FindDescendantLocal(root, "fontScheme");
    auto asian = [](pugi::xml_node font) -> std::string {
      auto name = AttrLocal(FindChildLocal(font, "ea"), "typeface");
      if (name && !name->empty()) return std::string(*name);
      for (auto child : font.children()) {
        if (AttrLocal(child, "script") == "Hans") return child.attribute("typeface").value();
      }
      return {};
    };
    major_east_asian = asian(FindChildLocal(fonts, "majorFont"));
    minor_east_asian = asian(FindChildLocal(fonts, "minorFont"));
    major_font = FindChildLocal(FindChildLocal(fonts, "majorFont"), "latin").attribute("typeface").value();
    minor_font = FindChildLocal(FindChildLocal(fonts, "minorFont"), "latin").attribute("typeface").value();
  }

  std::string Resolve(pugi::xml_node fill) const {
    auto node = fill.first_child();
    const auto kind = NodeLocalName(node);
    std::string value = node.attribute("val").value();
    if (kind == "schemeClr") {
      if (auto it = mapping.find(value); it != mapping.end()) value = it->second;
      auto key = std::find(keys.begin(), keys.end(), value);
      if (key == keys.end()) return {};
      value = colors[key - keys.begin()];
    } else if (kind == "sysClr") value = node.attribute("lastClr").value();
    else if (kind != "srgbClr") return {};
    double factor = 1, offset = 0;
    for (auto op : node.children()) {
      const auto name = NodeLocalName(op);
      const double v = op.attribute("val").as_double() / 100000.0;
      if (name == "lumMod" || name == "shade" || name == "tint") {
        factor *= v;
        offset *= v;
        if (name == "tint") offset += 1 - v;
      } else if (name == "lumOff") offset += v;
    }
    return AdjustLuminance(value, factor, offset);
  }
};

struct SpreadsheetPalette {
  DrawingTheme theme;
  std::vector<std::string> indexed{
      "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
      "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
      "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
      "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
      "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
      "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
      "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
      "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"};

  void LoadIndexed(pugi::xml_node root) {
    std::size_t i = 0;
    for (auto node : FindChildLocal(FindChildLocal(root, "colors"), "indexedColors").children()) {
      if (i == indexed.size()) break;
      indexed[i++] = Resolve(node);
    }
  }

  std::string Resolve(pugi::xml_node node) const {
    std::string rgb = node.attribute("rgb").value();
    if (rgb.size() == 8) rgb.erase(0, 2);
    if (auto idx = node.attribute("theme"); idx && idx.as_uint() < theme.colors.size()) rgb = theme.colors[idx.as_uint()];
    if (auto idx = node.attribute("indexed"); idx && idx.as_uint() < indexed.size()) rgb = indexed[idx.as_uint()];
    const double tint = std::clamp(node.attribute("tint").as_double(), -1.0, 1.0);
    return rgb.size() == 6 ? AdjustLuminance(rgb, 1 - std::abs(tint), std::max(0.0, tint)) : std::string{};
  }
};

} // namespace huxerui::office::internal
