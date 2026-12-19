#include "internal/chart_reader.h"

#include "internal/drawing_theme.h"
#include "internal/xml_util.h"

#include <algorithm>
#include <cmath>
#include <unordered_set>

namespace huxerui::office::internal {

std::string ChartReader::SeriesColor(pugi::xml_node ser, const OfficeChart& ch, std::size_t si) const {
  auto sp = FindChildLocal(ser, "spPr");
  auto fill = FindChildLocal(sp, "solidFill");
  if (!fill) fill = FindChildLocal(FindChildLocal(sp, "ln"), "solidFill");
  if (!theme) return std::string(AttrLocal(FindDescendantLocal(sp, "srgbClr"), "val").value_or(""));
  std::string srgb = theme->Resolve(fill);
  if (srgb.empty() && ch.style_index) {
    const auto style = (*ch.style_index - 1) % 8;
    if (style == 0) srgb = AdjustLuminance(theme->colors[1], 0.9, 0.1 + 0.12 * (si % 6));
    else if (style == 1) srgb = theme->colors[4 + si % 6];
    else {
      const auto& accent = theme->colors[style + 2];
      const double tint = 0.25 * (si % 5) - 0.2;
      srgb = AdjustLuminance(accent, 1 - std::abs(tint), std::max(0.0, tint));
    }
  }
  return srgb;
}

void ChartReader::ReadCategories(pugi::xml_node ser, OfficeChart& ch) const {
  pugi::xml_node cat = FindChildLocal(ser, "cat");
  if (!cat) cat = FindChildLocal(ser, "xVal");
  if (cat) {
    if (worksheet) ch.source_range = InnerText(FindDescendantLocal(cat, "f"));
    pugi::xml_node cache = FindChildLocal(cat, "strLit");
    if (!cache) { if (auto sr = FindChildLocal(cat, "strRef")) cache = FindChildLocal(sr, "strCache"); }
    if (!cache) cache = FindChildLocal(cat, "numLit");
    if (!cache) cache = FindChildLocal(FindChildLocal(cat, "numRef"), "numCache");
    if (!cache) cache = FindDescendantLocal(cat, "lvl");
    if (cache) {
      for (pugi::xml_node pt : cache.children()) {
        if (pt.type() == pugi::node_element && NodeLocalName(pt) == "pt") {
          if (auto v = FindChildLocal(pt, "v")) ch.categories.push_back(InnerText(v));
        }
      }
    }
  }
}

bool ChartReader::Read(OfficeChart& ch) const {
  pugi::xml_node croot = FindChildLocal(chart_space, "chart");
  if (!croot) return false;
  if (auto style = FindDescendantLocal(chart_space, "style")) {
    const auto index = style.attribute("val").as_uint();
    if (index > 0) ch.style_index = index > 100 && index <= 148 ? index - 100 : index;
  }
  auto collect_local = [](auto&& self, pugi::xml_node node, std::string_view local, std::string& out) -> void {
    if (node.type() == pugi::node_element && NodeLocalName(node) == local) out += node.text().as_string();
    for (pugi::xml_node child : node.children()) self(self, child, local, out);
  };
  if (auto tn = FindChildLocal(croot, "title")) {
    std::string t;
    collect_local(collect_local, tn, "t", t);
    if (t.empty()) collect_local(collect_local, tn, "v", t);
    ch.title = std::move(t);
  }
  ch.show_legend = static_cast<bool>(FindChildLocal(croot, "legend"));
  pugi::xml_node plot = FindChildLocal(croot, "plotArea");
  if (!plot) return false;
  std::unordered_set<std::string> sec_ax_ids;
  std::size_t val_ax_seen = 0;
  for (pugi::xml_node child : plot.children()) {
    if (child.type() != pugi::node_element || NodeLocalName(child) != "valAx") continue;
    const std::string ax_id = std::string(AttrLocal(FindChildLocal(child, "axId"), "val").value_or(""));
    const std::string_view ax_pos = AttrLocal(FindChildLocal(child, "axPos"), "val").value_or("");
    const bool is_sec = (ax_pos == "r" || ax_pos == "t" || val_ax_seen > 0);
    std::string ax_title;
    if (auto tn = FindChildLocal(child, "title")) {
      collect_local(collect_local, tn, "t", ax_title);
      if (ax_title.empty()) collect_local(collect_local, tn, "v", ax_title);
    }
    if (is_sec) {
      if (!ax_id.empty()) sec_ax_ids.insert(ax_id);
      if (!ax_title.empty() && ch.secondary_axis_title.empty()) ch.secondary_axis_title = std::move(ax_title);
    } else if (!ax_title.empty() && ch.primary_axis_title.empty()) {
      ch.primary_axis_title = std::move(ax_title);
    }
    ++val_ax_seen;
  }
  struct PlotNode {
    ChartKind kind = ChartKind::Bar;
    pugi::xml_node node;
    bool secondary = false;
  };
  std::vector<PlotNode> plot_nodes;
  for (pugi::xml_node child : plot.children()) {
    if (child.type() != pugi::node_element) continue;
    const std::string_view cn = NodeLocalName(child);
    std::optional<ChartKind> ck;
    if (cn == "doughnutChart") ck = ChartKind::Doughnut;
    else if (cn == "pieChart" || cn == "pie3DChart") ck = ChartKind::Pie;
    else if (cn == "radarChart") ck = ChartKind::Radar;
    else if (cn == "areaChart" || cn == "area3DChart") ck = ChartKind::Area;
    else if (cn == "scatterChart" || cn == "bubbleChart") ck = ChartKind::Scatter;
    else if (cn == "lineChart" || cn == "line3DChart") ck = ChartKind::Line;
    else if (cn == "barChart" || cn == "bar3DChart") ck = ChartKind::Bar;
    if (!ck) continue;
    bool is_sec = false;
    for (pugi::xml_node axref : child.children()) {
      if (axref.type() == pugi::node_element && NodeLocalName(axref) == "axId") {
        if (auto aid = AttrLocal(axref, "val"); aid && sec_ax_ids.contains(std::string(*aid))) is_sec = true;
      }
    }
    plot_nodes.push_back(PlotNode{*ck, child, is_sec});
  }
  if (plot_nodes.empty()) return false;
  const ChartKind primary_kind = plot_nodes.front().kind;
  ch.kind = primary_kind;
  bool mixed_kinds = false;
  for (const auto& pn : plot_nodes) {
    if (pn.kind != primary_kind) mixed_kinds = true;
  }
  ch.horizontal_bars = AttrLocal(FindChildLocal(plot_nodes.front().node, "barDir"), "val") == "bar";
  auto grouping = AttrLocal(FindChildLocal(plot_nodes.front().node, "grouping"), "val");
  ch.percent_stacked = grouping == "percentStacked";
  ch.stacked = grouping == "stacked" || ch.percent_stacked;
  std::size_t si = 0;
  for (const auto& pn : plot_nodes) {
    if (auto dlbls = FindChildLocal(pn.node, "dLbls")) {
      if (auto sv = FindChildLocal(dlbls, "showVal")) {
        const std::string_view val = AttrLocal(sv, "val").value_or("1");
        if (val != "0" && val != "false") ch.show_data_labels = true;
      }
    }
    for (pugi::xml_node ser : pn.node.children()) {
      if (ser.type() != pugi::node_element || NodeLocalName(ser) != "ser") continue;
      if (FindChildLocal(ser, "trendline")) ch.show_trendline = true;
      std::string sname;
      if (auto tx = FindChildLocal(ser, "tx")) collect_local(collect_local, tx, "v", sname);
      auto srgb = SeriesColor(ser, ch, si);
      if (si == 0) ReadCategories(ser, ch);
      std::vector<double> vals;
      pugi::xml_node val = FindChildLocal(ser, "val");
      if (!val) val = FindChildLocal(ser, "yVal");
      if (worksheet) ch.series_ranges.push_back(InnerText(FindDescendantLocal(val, "f")));
      if (val) {
        pugi::xml_node cache = FindChildLocal(val, "numLit");
        if (!cache) { if (auto nr = FindChildLocal(val, "numRef")) cache = FindChildLocal(nr, "numCache"); }
        if (cache) {
          for (pugi::xml_node pt : cache.children()) {
            if (pt.type() == pugi::node_element && NodeLocalName(pt) == "pt") {
              if (auto v = FindChildLocal(pt, "v")) vals.push_back(v.text().as_double());
            }
          }
        }
      }
      if (si == 0) { ch.series_name = std::move(sname); ch.accent_rgb = std::move(srgb); ch.values = std::move(vals); }
      else if (!vals.empty() || (worksheet && !ch.series_ranges.back().empty())) {
        std::optional<ChartKind> ov;
        if (mixed_kinds || pn.kind != primary_kind) ov = pn.kind;
        ch.extra_series.push_back(ChartSeries{
            .name = std::move(sname),
            .values = std::move(vals),
            .color_rgb = std::move(srgb),
            .kind_override = ov,
            .secondary_axis = pn.secondary,
        });
      }
      ++si;
    }
  }
  if (mixed_kinds) ch.kind = ChartKind::Combo;
  if (std::all_of(ch.series_ranges.begin(), ch.series_ranges.end(), [](const auto& ref) { return ref.empty(); })) {
    ch.series_ranges.clear();
  }
  return true;
}

} // namespace huxerui::office::internal
