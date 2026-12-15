#include "internal/drawing_theme.h"
#include "internal/format_parsers.h"
#include "internal/comment_threads.h"
#include "internal/text_util.h"

#include <algorithm>
#include <charconv>
#include <mutex>
#include <unordered_map>
#include <unordered_set>

namespace huxerui::office::internal {

namespace {

constexpr double kEmuPerPoint = 12700.0;

std::optional<std::int64_t> ParseI64(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t')) s.remove_prefix(1);
  if (s.empty()) return std::nullopt;
  std::int64_t v = 0;
  const auto res = std::from_chars(s.data(), s.data() + s.size(), v);
  if (res.ec == std::errc{}) return v;
  return std::nullopt;
}

std::optional<int> ParseInt(std::string_view s) {
  if (auto v = ParseI64(s)) return static_cast<int>(*v);
  return std::nullopt;
}

void AddUnique(std::vector<std::string>& vec, std::string_view val) {
  if (val.empty()) return;
  if (std::find(vec.begin(), vec.end(), val) == vec.end()) vec.emplace_back(val);
}

OfficeParagraph ParseDrawingParagraph(pugi::xml_node p_node,
                                      const RelationshipMap& rels,
                                      std::vector<std::string>* fonts_used) {
  OfficeParagraph para;
  para.line_spacing = 1.0;
  if (auto ppr = FindChildLocal(p_node, "pPr")) {
    para.indent_left_pt = ppr.attribute("marL").as_double() / kEmuPerPoint;
    para.indent_right_pt = ppr.attribute("marR").as_double() / kEmuPerPoint;
    para.first_line_indent_pt = ppr.attribute("indent").as_double() / kEmuPerPoint;
    auto points = [&](const char* name) {
      return FindChildLocal(FindChildLocal(ppr, name), "spcPts").attribute("val").as_double() / 100.0;
    };
    para.space_before_pt = points("spcBef");
    para.space_after_pt = points("spcAft");
    if (double line = points("lnSpc"); line > 0) para.line_height = {LineHeightRule::Exact, line};
    auto spacing = FindChildLocal(FindChildLocal(ppr, "lnSpc"), "spcPct");
    if (spacing) para.line_spacing = spacing.attribute("val").as_double(100000) / 100000;
    if (auto algn = AttrLocal(ppr, "algn")) {
      if (*algn == "l") para.align = ParagraphAlign::Left;
      else if (*algn == "ctr") para.align = ParagraphAlign::Center;
      else if (*algn == "r") para.align = ParagraphAlign::Right;
      else if (*algn == "just") para.align = ParagraphAlign::Justify;
    }
    std::uint32_t lvl = 0;
    if (auto l = AttrLocal(ppr, "lvl")) {
      if (auto n = ParseInt(*l); n && *n >= 0) lvl = static_cast<std::uint32_t>(std::min<std::int64_t>(*n, 16));
    }
    const bool no_bu = static_cast<bool>(FindChildLocal(ppr, "buNone"));
    const bool auto_bu = static_cast<bool>(FindChildLocal(ppr, "buAutoNum"));
    const bool char_bu = static_cast<bool>(FindChildLocal(ppr, "buChar"));
    if (!no_bu && (auto_bu || char_bu || lvl > 0)) {
      para.list = ListInfo{.is_ordered = auto_bu, .level = lvl, .marker = auto_bu ? "1." : "-"};
    }
  }

  for (pugi::xml_node c : p_node.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ln == "r" || ln == "fld") {
      OfficeRun run;
      if (auto rpr = FindChildLocal(c, "rPr")) {
        if (auto b = AttrLocal(rpr, "b")) run.bold = (*b == "1" || *b == "true");
        if (auto i = AttrLocal(rpr, "i")) run.italic = (*i == "1" || *i == "true");
        if (auto u = AttrLocal(rpr, "u")) run.underline = (*u != "none");
        if (auto s = AttrLocal(rpr, "strike")) run.strikethrough = (*s != "noStrike");
        if (auto sz = AttrLocal(rpr, "sz")) {
          if (auto h = ParseInt(*sz); h && *h > 0) run.font_size_pt = static_cast<double>(*h) / 100.0;
        }
        if (auto latin = FindChildLocal(rpr, "latin")) {
          if (auto tf = AttrLocal(latin, "typeface")) {
            run.font_family = std::string(*tf);
            if (fonts_used) AddUnique(*fonts_used, *tf);
          }
        }
        if (auto ea = FindChildLocal(rpr, "ea")) {
          if (auto tf = AttrLocal(ea, "typeface")) {
            run.east_asia_font = std::string(*tf);
            if (fonts_used) AddUnique(*fonts_used, *tf);
          }
        }
        if (auto hl = FindChildLocal(rpr, "hlinkClick")) {
          if (auto rid = AttrRelId(hl)) {
            if (auto it = rels.find(std::string(*rid)); it != rels.end()) {
              run.hyperlink = it->second.resolved_target;
            }
          }
        }
        if (auto sf = FindChildLocal(rpr, "solidFill")) {
          if (auto srgb = FindChildLocal(sf, "srgbClr")) {
            if (auto v = AttrLocal(srgb, "val")) run.color_rgb = std::string(*v);
          }
        }
      }
      if (auto t = FindChildLocal(c, "t")) run.text = InnerText(t);
      if (!run.text.empty()) para.runs.push_back(std::move(run));
    } else if (ln == "br") {
      para.runs.push_back(OfficeRun{.text = "\n"});
    }
  }
  return para;
}

std::vector<OfficeParagraph> ParseTextBody(pugi::xml_node tx_body,
                                           const RelationshipMap& rels,
                                           std::vector<std::string>* fonts_used) {
  std::vector<OfficeParagraph> out;
  for (pugi::xml_node c : tx_body.children()) {
    if (c.type() == pugi::node_element && NodeLocalName(c) == "p") {
      auto p = ParseDrawingParagraph(c, rels, fonts_used);
      if (!p.IsEmpty()) out.push_back(std::move(p));
    }
  }
  return out;
}

void ParseTransform(pugi::xml_node sp_pr, SlideElement& el) {
  if (!sp_pr) return;
  auto xfrm = FindChildLocal(sp_pr, "xfrm");
  if (!xfrm) return;
  el.flip_horizontal = xfrm.attribute("flipH").as_bool();
  el.flip_vertical = xfrm.attribute("flipV").as_bool();
  if (auto rot = AttrLocal(xfrm, "rot")) {
    if (auto v = ParseI64(*rot)) el.rotation_deg = static_cast<double>(*v) / 60000.0;
  }
  if (auto off = FindChildLocal(xfrm, "off")) {
    if (auto x = AttrLocal(off, "x")) if (auto v = ParseI64(*x)) el.x_pt = *v / kEmuPerPoint;
    if (auto y = AttrLocal(off, "y")) if (auto v = ParseI64(*y)) el.y_pt = *v / kEmuPerPoint;
  }
  if (auto ext = FindChildLocal(xfrm, "ext")) {
    if (auto cx = AttrLocal(ext, "cx")) if (auto v = ParseI64(*cx)) el.width_pt = *v / kEmuPerPoint;
    if (auto cy = AttrLocal(ext, "cy")) if (auto v = ParseI64(*cy)) el.height_pt = *v / kEmuPerPoint;
  }
}

std::optional<double> ParsePptDouble(std::string_view sv) {
  if (sv.empty()) return std::nullopt;
  try {
    return std::stod(std::string(sv));
  } catch (...) {
    return std::nullopt;
  }
}

void ParseDescrMeta(std::string_view descr, SlideElement& el) {
  std::size_t pos = 0;
  while (pos < descr.size()) {
    const std::size_t semi = descr.find(';', pos);
    const std::string_view tok = (semi == std::string_view::npos) ? descr.substr(pos) : descr.substr(pos, semi - pos);
    if (tok.rfind("group=", 0) == 0) el.group_id = std::string(tok.substr(6));
    else if (tok == "borderless=1") el.borderless = true;
    else if (tok == "anim=appear") el.entrance_animation = EntranceAnimation::Appear;
    else if (tok == "anim=fade") el.entrance_animation = EntranceAnimation::Fade;
    else if (tok == "anim=fly_in") el.entrance_animation = EntranceAnimation::FlyIn;
    else if (tok == "anim=pulse") el.entrance_animation = EntranceAnimation::Pulse;
    else if (tok == "anim=fade_out") el.entrance_animation = EntranceAnimation::FadeOut;
    else if (tok == "anim=motion_path") el.entrance_animation = EntranceAnimation::MotionPath;
    else if (tok.rfind("mdx=", 0) == 0) {
      if (auto v = ParsePptDouble(tok.substr(4))) el.motion_dx_pt = *v;
    } else if (tok.rfind("mdy=", 0) == 0) {
      if (auto v = ParsePptDouble(tok.substr(4))) el.motion_dy_pt = *v;
    } else if (tok == "audio=1") {
      el.kind = SlideElementKind::Audio;
      if (!el.audio) el.audio.emplace();
    } else if (tok.rfind("atitle=", 0) == 0) {
      if (!el.audio) el.audio.emplace();
      el.audio->title = std::string(tok.substr(7));
    } else if (tok.rfind("asrc=", 0) == 0) {
      if (!el.audio) el.audio.emplace();
      el.audio->source_path = std::string(tok.substr(5));
    } else if (tok.rfind("adur=", 0) == 0) {
      if (!el.audio) el.audio.emplace();
      el.audio->duration_text = std::string(tok.substr(5));
    } else if (tok.rfind("amime=", 0) == 0) {
      if (!el.audio) el.audio.emplace();
      el.audio->mime_type = std::string(tok.substr(6));
    } else if (tok == "aloop=1") {
      if (!el.audio) el.audio.emplace();
      el.audio->loop = true;
    } else if (tok == "aacross=1") {
      if (!el.audio) el.audio.emplace();
      el.audio->play_across_slides = true;
    } else if (tok == "aauto=1") {
      if (!el.audio) el.audio.emplace();
      el.audio->auto_play = true;
    }
    else if (tok == "trig=with") el.animation_trigger = AnimationTrigger::WithPrevious;
    else if (tok == "trig=after") el.animation_trigger = AnimationTrigger::AfterPrevious;
    else if (tok == "trig=click") el.animation_trigger = AnimationTrigger::OnClick;
    else if (tok.rfind("dur=", 0) == 0) {
      if (auto v = ParsePptDouble(tok.substr(4)); v && std::isfinite(*v)) {
        el.animation_duration_ms = static_cast<std::uint32_t>(std::clamp(*v, 100.0, 10000.0));
      }
    } else if (tok.rfind("delay=", 0) == 0) {
      if (auto v = ParsePptDouble(tok.substr(6)); v && std::isfinite(*v)) {
        el.animation_delay_ms = static_cast<std::uint32_t>(std::clamp(*v, 0.0, 10000.0));
      }
    } else if (tok.rfind("ord=", 0) == 0) {
      if (auto v = ParsePptDouble(tok.substr(4)); v && std::isfinite(*v)) {
        el.animation_order = static_cast<std::uint32_t>(std::clamp(*v, 0.0, 100000.0));
      }
    }
    if (semi == std::string_view::npos) break;
    pos = semi + 1;
  }
}

void ParseShapeStyle(pugi::xml_node sp_pr, bool is_placeholder, bool is_txbox, SlideElement& el) {
  if (!sp_pr) return;
  if (auto sf = FindChildLocal(sp_pr, "solidFill")) {
    if (auto srgb = FindChildLocal(sf, "srgbClr")) {
      if (auto v = AttrLocal(srgb, "val")) el.fill_rgb = std::string(*v);
      if (auto alpha = FindChildLocal(srgb, "alpha")) {
        if (auto av = AttrLocal(alpha, "val")) {
          if (auto n = ParsePptDouble(*av)) el.opacity = std::clamp(*n / 100000.0, 0.1, 1.0);
        }
      }
    }
  } else if (auto gf = FindChildLocal(sp_pr, "gradFill")) {
    if (auto gslst = FindChildLocal(gf, "gsLst")) {
      int stop_i = 0;
      for (pugi::xml_node gs : gslst.children()) {
        if (gs.type() != pugi::node_element || NodeLocalName(gs) != "gs") continue;
        if (auto srgb = FindChildLocal(gs, "srgbClr")) {
          if (auto v = AttrLocal(srgb, "val")) {
            if (stop_i == 0) el.fill_rgb = std::string(*v);
            else el.gradient_end_rgb = std::string(*v);
          }
          if (stop_i == 0) {
            if (auto alpha = FindChildLocal(srgb, "alpha")) {
              if (auto av = AttrLocal(alpha, "val")) {
                if (auto n = ParsePptDouble(*av)) el.opacity = std::clamp(*n / 100000.0, 0.1, 1.0);
              }
            }
          }
        }
        ++stop_i;
      }
    }
    if (auto lin = FindChildLocal(gf, "lin")) {
      if (auto ang = AttrLocal(lin, "ang")) {
        if (auto n = ParsePptDouble(*ang); n && std::isfinite(*n)) {
          double deg = std::fmod(*n / 60000.0, 360.0);
          if (deg < 0.0) deg += 360.0;
          el.gradient_angle_deg = deg;
        }
      }
    }
  }
  if (auto ln = FindChildLocal(sp_pr, "ln")) {
    if (auto sf = FindChildLocal(ln, "solidFill")) {
      if (auto srgb = FindChildLocal(sf, "srgbClr")) {
        if (auto v = AttrLocal(srgb, "val")) el.stroke_rgb = std::string(*v);
      }
    }
    if (auto pd = FindChildLocal(ln, "prstDash")) {
      const std::string_view dv = AttrLocal(pd, "val").value_or("");
      if (!dv.empty() && dv != "solid") el.dashed_stroke = true;
    }
  }
  if (auto eff = FindChildLocal(sp_pr, "effectLst")) {
    if (FindChildLocal(eff, "outerShdw")) el.has_shadow = true;
  }
  if (!is_placeholder) {
    if (auto cg = FindChildLocal(sp_pr, "custGeom")) {
      if (auto plst = FindChildLocal(cg, "pathLst")) {
        for (pugi::xml_node pnode : plst.children()) {
          if (pnode.type() != pugi::node_element || NodeLocalName(pnode) != "path") continue;
          CustomGeometryPath gp;
          gp.width = pnode.attribute("w").as_double(0.0);
          gp.height = pnode.attribute("h").as_double(0.0);
          if (auto f = AttrLocal(pnode, "fill"); f && *f == "none") gp.fill = false;
          if (auto s = AttrLocal(pnode, "stroke"); s && (*s == "0" || *s == "false")) gp.stroke = false;
          double max_x = 0.0, max_y = 0.0;
          auto track_pt = [&](double x, double y) {
            max_x = std::max(max_x, x);
            max_y = std::max(max_y, y);
          };
          for (pugi::xml_node cmd : pnode.children()) {
            if (cmd.type() != pugi::node_element) continue;
            const std::string_view cn = NodeLocalName(cmd);
            if (cn == "moveTo") {
              if (auto pt = FindChildLocal(cmd, "pt")) {
                const double x = pt.attribute("x").as_double(0.0);
                const double y = pt.attribute("y").as_double(0.0);
                track_pt(x, y);
                gp.commands.push_back(CustomPathCommand{.op = CustomPathOp::MoveTo, .x = x, .y = y});
              }
            } else if (cn == "lnTo") {
              if (auto pt = FindChildLocal(cmd, "pt")) {
                const double x = pt.attribute("x").as_double(0.0);
                const double y = pt.attribute("y").as_double(0.0);
                track_pt(x, y);
                gp.commands.push_back(CustomPathCommand{.op = CustomPathOp::LineTo, .x = x, .y = y});
              }
            } else if (cn == "cubicBezTo") {
              std::vector<std::pair<double, double>> pts;
              for (pugi::xml_node pt : cmd.children()) {
                if (pt.type() == pugi::node_element && NodeLocalName(pt) == "pt") {
                  const double x = pt.attribute("x").as_double(0.0);
                  const double y = pt.attribute("y").as_double(0.0);
                  track_pt(x, y);
                  pts.emplace_back(x, y);
                }
              }
              if (pts.size() >= 3) {
                gp.commands.push_back(CustomPathCommand{
                    .op = CustomPathOp::CubicTo,
                    .x = pts[2].first, .y = pts[2].second,
                    .x1 = pts[0].first, .y1 = pts[0].second,
                    .x2 = pts[1].first, .y2 = pts[1].second,
                });
              }
            } else if (cn == "quadBezTo") {
              std::vector<std::pair<double, double>> pts;
              for (pugi::xml_node pt : cmd.children()) {
                if (pt.type() == pugi::node_element && NodeLocalName(pt) == "pt") {
                  const double x = pt.attribute("x").as_double(0.0);
                  const double y = pt.attribute("y").as_double(0.0);
                  track_pt(x, y);
                  pts.emplace_back(x, y);
                }
              }
              if (pts.size() >= 2) {
                gp.commands.push_back(CustomPathCommand{
                    .op = CustomPathOp::QuadTo,
                    .x = pts[1].first, .y = pts[1].second,
                    .x1 = pts[0].first, .y1 = pts[0].second,
                });
              }
            } else if (cn == "arcTo") {
              const double wr = cmd.attribute("wR").as_double(0.0);
              const double hr = cmd.attribute("hR").as_double(0.0);
              const double st = cmd.attribute("stAng").as_double(0.0) / 60000.0;
              const double sw = cmd.attribute("swAng").as_double(0.0) / 60000.0;
              gp.commands.push_back(CustomPathCommand{
                  .op = CustomPathOp::ArcTo, .x = wr, .y = hr, .x1 = st, .y1 = sw,
              });
            } else if (cn == "close") {
              gp.commands.push_back(CustomPathCommand{.op = CustomPathOp::Close});
            }
          }
          if (gp.width <= 0.0) gp.width = (max_x > 0.0) ? max_x : std::max(1.0, el.width_pt * kEmuPerPoint);
          if (gp.height <= 0.0) gp.height = (max_y > 0.0) ? max_y : std::max(1.0, el.height_pt * kEmuPerPoint);
          if (!gp.commands.empty()) el.custom_paths.push_back(std::move(gp));
        }
      }
      if (!el.custom_paths.empty()) {
        el.kind = SlideElementKind::Shape;
      }
    }
    if (auto pg = FindChildLocal(sp_pr, "prstGeom")) {
      if (auto prst = AttrLocal(pg, "prst")) {
        if (*prst == "roundRect") el.shape_kind = SlideShapeKind::RoundedRect;
        else if (*prst == "ellipse") el.shape_kind = SlideShapeKind::Ellipse;
        else if (*prst == "rightArrow") el.shape_kind = SlideShapeKind::ArrowRight;
        else if (*prst == "leftArrow") el.shape_kind = SlideShapeKind::ArrowLeft;
        else if (*prst == "upArrow") el.shape_kind = SlideShapeKind::ArrowUp;
        else if (*prst == "downArrow") el.shape_kind = SlideShapeKind::ArrowDown;
        else if (*prst == "triangle" || *prst == "rtTriangle") el.shape_kind = SlideShapeKind::Triangle;
        else if (*prst == "diamond") el.shape_kind = SlideShapeKind::Diamond;
        else if (*prst == "pentagon" || *prst == "homePlate") el.shape_kind = SlideShapeKind::Pentagon;
        else if (*prst == "hexagon") el.shape_kind = SlideShapeKind::Hexagon;
        else if (*prst == "star5" || *prst == "star4" || *prst == "star6") el.shape_kind = SlideShapeKind::Star5;
        else if (*prst == "wedgeRectCallout" || *prst == "wedgeRoundRectCallout" || *prst == "callout1") {
          el.shape_kind = SlideShapeKind::CalloutRect;
        } else if (*prst == "cloud" || *prst == "cloudCallout") el.shape_kind = SlideShapeKind::Cloud;
        else if (*prst == "snipRoundRect" || *prst == "round2SameRect") el.shape_kind = SlideShapeKind::Badge;
        else if (*prst == "line") el.shape_kind = SlideShapeKind::Line;
        else if (*prst == "leftRightArrow") el.shape_kind = SlideShapeKind::DoubleArrow;
        else if (*prst == "straightConnector1" || *prst == "bentConnector3") el.shape_kind = SlideShapeKind::Connector;
        else if (*prst == "rect" && !is_txbox && (!el.fill_rgb.empty() || !el.stroke_rgb.empty())) {
          el.shape_kind = SlideShapeKind::Rectangle;
        }
        if (el.shape_kind != SlideShapeKind::None) {
          el.kind = SlideElementKind::Shape;
        }
      }
    }
  }
}

std::optional<OfficeChart> ParsePptChartPart(const PackageImpl& pkg, const std::string& chart_path,
                                                    const DrawingTheme& theme) {
  auto cxml = pkg.ReadXmlPart(chart_path);
  if (!cxml.Succeeded()) return std::nullopt;
  pugi::xml_node croot = FindChildLocal(cxml.Value().document_element(), "chart");
  if (!croot) return std::nullopt;
  OfficeChart ch;
  if (auto style = FindDescendantLocal(cxml.Value().document_element(), "style")) {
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
  if (!plot) return std::nullopt;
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
  struct PptPlotNode {
    ChartKind kind = ChartKind::Bar;
    pugi::xml_node node;
    bool secondary = false;
  };
  std::vector<PptPlotNode> plot_nodes;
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
    plot_nodes.push_back(PptPlotNode{*ck, child, is_sec});
  }
  if (plot_nodes.empty()) return std::nullopt;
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
      auto sp = FindChildLocal(ser, "spPr");
      auto fill = FindChildLocal(sp, "solidFill");
      if (!fill) fill = FindChildLocal(FindChildLocal(sp, "ln"), "solidFill");
      std::string srgb = theme.Resolve(fill);
      if (srgb.empty() && ch.style_index) {
        const auto style = (*ch.style_index - 1) % 8;
        if (style == 0) srgb = AdjustLuminance(theme.colors[1], 0.9, 0.1 + 0.12 * (si % 6));
        else if (style == 1) srgb = theme.colors[4 + si % 6];
        else {
          const auto& accent = theme.colors[style + 2];
          const double tint = 0.25 * (si % 5) - 0.2;
          srgb = AdjustLuminance(accent, 1 - std::abs(tint), std::max(0.0, tint));
        }
      }
      if (si == 0) {
        pugi::xml_node cat = FindChildLocal(ser, "cat");
        if (!cat) cat = FindChildLocal(ser, "xVal");
        if (cat) {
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
      std::vector<double> vals;
      pugi::xml_node val = FindChildLocal(ser, "val");
      if (!val) val = FindChildLocal(ser, "yVal");
      if (val) {
        pugi::xml_node cache = FindChildLocal(val, "numLit");
        if (!cache) { if (auto nr = FindChildLocal(val, "numRef")) cache = FindChildLocal(nr, "numCache"); }
        if (cache) {
          for (pugi::xml_node pt : cache.children()) {
            if (pt.type() == pugi::node_element && NodeLocalName(pt) == "pt") {
              if (auto v = FindChildLocal(pt, "v")) vals.push_back(ParsePptDouble(InnerText(v)).value_or(0.0));
            }
          }
        }
      }
      if (si == 0) { ch.series_name = std::move(sname); ch.accent_rgb = std::move(srgb); ch.values = std::move(vals); }
      else if (!vals.empty()) {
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
  return ch;
}

OfficeTable ParseDrawingTable(pugi::xml_node tbl_node,
                              const DrawingTheme& theme,
                              const RelationshipMap& rels,
                              std::vector<std::string>* fonts_used) {
  OfficeTable table;
  const auto props = FindChildLocal(tbl_node, "tblPr");
  table.style_id = InnerText(FindChildLocal(props, "tableStyleId"));
  table.banded_rows = props.attribute("bandRow").as_bool();
  for (auto col : FindChildLocal(tbl_node, "tblGrid").children()) {
    if (NodeLocalName(col) == "gridCol") table.col_widths_pt.push_back(col.attribute("w").as_double() / kEmuPerPoint);
  }
  bool first = props.attribute("firstRow").as_bool(!props);
  for (pugi::xml_node tr : tbl_node.children()) {
    if (tr.type() != pugi::node_element || NodeLocalName(tr) != "tr") continue;
    OfficeTableRow row;
    row.is_header_row = first;
    row.min_height_pt = tr.attribute("h").as_double() / kEmuPerPoint;
    row.exact_height = row.min_height_pt > 0;
    for (pugi::xml_node tc : tr.children()) {
      if (tc.type() != pugi::node_element || NodeLocalName(tc) != "tc") continue;
      OfficeTableCell cell;
      cell.is_header = first;
      if (auto gs = AttrLocal(tc, "gridSpan")) {
        if (auto n = ParseInt(*gs); n && *n >= 1) cell.col_span = static_cast<std::uint32_t>(std::min<std::int64_t>(*n, 1024));
      }
      if (auto rs = AttrLocal(tc, "rowSpan")) {
        if (auto n = ParseInt(*rs); n && *n >= 1) cell.row_span = static_cast<std::uint32_t>(std::min<std::int64_t>(*n, 1024));
      }
      if (auto hm = AttrLocal(tc, "hMerge"); hm && (*hm == "1" || *hm == "true")) cell.is_merged_continuation = true;
      if (auto vm = AttrLocal(tc, "vMerge"); vm && (*vm == "1" || *vm == "true")) cell.is_merged_continuation = true;
      if (auto txb = FindChildLocal(tc, "txBody")) cell.paragraphs = ParseTextBody(txb, rels, fonts_used);
      if (auto tc_pr = FindChildLocal(tc, "tcPr")) {
        cell.margins = TableCellMargins{tc_pr.attribute("marL").as_double(91440) / kEmuPerPoint,
                                        tc_pr.attribute("marR").as_double(91440) / kEmuPerPoint,
                                        tc_pr.attribute("marT").as_double(45720) / kEmuPerPoint,
                                        tc_pr.attribute("marB").as_double(45720) / kEmuPerPoint};
        if (AttrLocal(tc_pr, "anchor") == "ctr") cell.vertical_align = TableVerticalAlign::Center;
        if (AttrLocal(tc_pr, "anchor") == "b") cell.vertical_align = TableVerticalAlign::Bottom;
        if (FindChildLocal(tc_pr, "noFill")) cell.background_rgb = theme.colors[0];
        if (auto sf = FindChildLocal(tc_pr, "solidFill")) {
          if (auto srgb = FindChildLocal(sf, "srgbClr")) {
            if (auto v = AttrLocal(srgb, "val")) cell.background_rgb = std::string(*v);
          }
        }
      }
      row.cells.push_back(std::move(cell));
    }
    table.rows.push_back(std::move(row));
    first = false;
  }
  return table;
}

pugi::xml_node Placeholder(pugi::xml_node shape) {
  return FindChildLocal(FindChildLocal(shape.first_child(), "nvPr"), "ph");
}

pugi::xml_node MatchPlaceholder(pugi::xml_node tree, pugi::xml_node ph, bool master) {
  if (!ph) return {};
  const auto role = [](pugi::xml_node node) -> std::string_view {
    const auto kind = AttrLocal(node, "type").value_or("obj");
    if (kind == "title" || kind == "ctrTitle") return "title";
    if (kind == "dt" || kind == "ftr" || kind == "sldNum" || kind == "hdr") return kind;
    return "body";
  };
  const bool has_idx = static_cast<bool>(ph.attribute("idx"));
  const unsigned want_idx = ph.attribute("idx").as_uint();
  pugi::xml_node role_fallback;
  for (auto shape : tree.children()) {
    auto other = Placeholder(shape);
    if (!other) continue;
    if (master) {
      if (role(ph) == role(other)) return shape;
    } else {
      if (has_idx && other.attribute("idx") && other.attribute("idx").as_uint() == want_idx) return shape;
      if (!role_fallback && role(ph) == role(other)) role_fallback = shape;
    }
  }
  return role_fallback;
}

void InheritProperties(pugi::xml_node target, pugi::xml_node source) {
  if (!source || !target) return;
  for (auto attr : source.attributes()) {
    if (!target.attribute(attr.name())) target.append_copy(attr);
  }
  for (auto value : source.children()) {
    const auto name = NodeLocalName(value);
    if ((name == "buNone" || name == "buChar" || name == "buAutoNum") &&
        (FindChildLocal(target, "buNone") || FindChildLocal(target, "buChar") || FindChildLocal(target, "buAutoNum"))) continue;
    if (!FindChildLocal(target, name)) target.append_copy(value);
    else if (name == "defRPr") InheritProperties(FindChildLocal(target, name), value);
  }
}

void ResolveSlideTheme(pugi::xml_node node, const DrawingTheme& theme) {
  for (auto child : node.children()) {
    const auto name = NodeLocalName(child);
    if (name == "schemeClr" || name == "sysClr" || name == "srgbClr") {
      const auto rgb = theme.Resolve(node);
      if (!rgb.empty()) {
        child.set_name("a:srgbClr");
        child.attribute("val").set_value(rgb.c_str());
      }
    } else if (name == "latin" || name == "ea") {
      auto attr = child.attribute("typeface");
      const std::string_view face = attr.value();
      if (face == "+mj-ea") attr.set_value(theme.major_east_asian.c_str());
      else if (face == "+mn-ea") attr.set_value(theme.minor_east_asian.c_str());
      else if (face.starts_with("+mj-")) attr.set_value(theme.major_font.c_str());
      else if (face.starts_with("+mn-")) attr.set_value(theme.minor_font.c_str());
    } else ResolveSlideTheme(child, theme);
  }
}

void ApplySlideLayout(pugi::xml_node tree, pugi::xml_node layout, pugi::xml_node master,
                      pugi::xml_node styles, const DrawingTheme& theme) {
  for (auto shape : tree.children()) {
    const auto kind = NodeLocalName(shape);
    if (kind == "grpSp") {
      ApplySlideLayout(shape, {}, {}, styles, theme);
      continue;
    }
    if (kind != "sp" && kind != "pic" && kind != "graphicFrame" && kind != "cxnSp") continue;
    const auto ph = Placeholder(shape);
    const auto layout_shape = MatchPlaceholder(layout, ph, false);
    const auto master_shape = MatchPlaceholder(master, layout_shape ? Placeholder(layout_shape) : ph, true);
    auto props = FindChildLocal(shape, "spPr");
    if (!props && kind != "graphicFrame") props = shape.append_child("p:spPr");
    auto body = FindChildLocal(shape, "txBody");
    auto body_props = FindChildLocal(body, "bodyPr");
    if (body && !body_props) body_props = body.prepend_child("a:bodyPr");
    for (auto parent : {layout_shape, master_shape}) {
      if (!parent) continue;
      auto from = FindChildLocal(parent, "spPr");
      if (kind == "graphicFrame" && !FindChildLocal(shape, "xfrm")) shape.append_copy(FindChildLocal(from, "xfrm"));
      for (auto child : from.children()) {
        const auto name = NodeLocalName(child);
        if (name == "solidFill" && FindChildLocal(props, "noFill")) continue;
        if (!FindChildLocal(props, name)) props.append_copy(child);
      }
      InheritProperties(body_props, FindChildLocal(FindChildLocal(parent, "txBody"), "bodyPr"));
    }
    const auto role = AttrLocal(ph, "type").value_or("obj");
    const bool title = role == "title" || role == "ctrTitle";
    auto defaults = FindChildLocal(styles, title ? "titleStyle" : (ph ? "bodyStyle" : "otherStyle"));
    const auto style = FindChildLocal(shape, "style");
    const auto fill_ref = FindChildLocal(style, "fillRef");
    if (!FindChildLocal(props, "solidFill") && !FindChildLocal(props, "noFill") &&
        !FindChildLocal(props, "gradFill") && fill_ref.attribute("idx").as_uint() > 0) {
      props.append_child("a:solidFill").append_copy(fill_ref.first_child());
    }
    for (auto p : body.children()) {
      if (NodeLocalName(p) != "p") continue;
      auto ppr = FindChildLocal(p, "pPr");
      if (!ppr) ppr = p.prepend_child("a:pPr");
      const auto level = "lvl" + std::to_string(1 + std::min(8U, ppr.attribute("lvl").as_uint())) + "pPr";
      for (auto ancestor : {shape, layout_shape, master_shape}) {
        auto list = FindChildLocal(FindChildLocal(ancestor, "txBody"), "lstStyle");
        InheritProperties(ppr, FindChildLocal(list, level));
        InheritProperties(ppr, FindChildLocal(list, "defPPr"));
      }
      InheritProperties(ppr, FindChildLocal(defaults, level));
      InheritProperties(ppr, FindChildLocal(defaults, "defPPr"));
      for (auto run : p.children()) {
        if (NodeLocalName(run) != "r" && NodeLocalName(run) != "fld") continue;
        auto rpr = FindChildLocal(run, "rPr");
        if (!rpr) rpr = run.prepend_child("a:rPr");
        InheritProperties(rpr, FindChildLocal(ppr, "defRPr"));
        if (!FindChildLocal(rpr, "solidFill")) {
          auto ref = FindChildLocal(style, "fontRef");
          if (ref.first_child()) rpr.append_child("a:solidFill").append_copy(ref.first_child());
        }
      }
    }
    ResolveSlideTheme(shape, theme);
  }
}

void ReadPlaceholder(pugi::xml_node node, SlideElement& el) {
  if (auto ph = Placeholder(node)) {
    el.placeholder_type = ph.attribute("type").as_string("obj");
    if (auto idx = ph.attribute("idx")) el.placeholder_index = idx.as_uint();
  }
}

void ParseShapeTree(const PackageImpl& pkg,
                    std::vector<MediaAsset>* media,
                    bool extract_media_bytes,
                    std::vector<std::string>* fonts_used,
                    pugi::xml_node tree,
                    const RelationshipMap& rels,
                    std::vector<SlideElement>& out, const DrawingTheme& theme,
                    int depth = 0, std::vector<std::string>* visited_parts = nullptr,
                    bool keep_empty_placeholders = false) {
  if (depth > 16) return;
  struct PendingCxnRef {
    std::size_t elem_idx = 0;
    std::string st_id;
    std::uint8_t st_site = 1;
    std::string end_id;
    std::uint8_t end_site = 3;
  };
  std::vector<PendingCxnRef> pending_cxns;
  for (pugi::xml_node c : tree.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ln == "AlternateContent") {
      if (auto ch = FindChildLocal(c, "Choice")) {
        ParseShapeTree(pkg, media, extract_media_bytes, fonts_used, ch, rels, out, theme, depth + 1, visited_parts);
      } else if (auto fb = FindChildLocal(c, "Fallback")) {
        ParseShapeTree(pkg, media, extract_media_bytes, fonts_used, fb, rels, out, theme, depth + 1, visited_parts);
      }
      continue;
    }
    if (ln == "sp" || ln == "cxnSp") {
      SlideElement el;
      ReadPlaceholder(c, el);
      el.kind = (ln == "cxnSp") ? SlideElementKind::Shape : SlideElementKind::TextBox;
      if (ln == "cxnSp") el.shape_kind = SlideShapeKind::Connector;
      bool is_placeholder = false;
      bool is_txbox = false;
      std::string cxn_st_id;
      std::uint8_t cxn_st_site = 1;
      std::string cxn_end_id;
      std::uint8_t cxn_end_site = 3;
      if (auto nv = FindChildLocal(c, ln == "cxnSp" ? "nvCxnSpPr" : "nvSpPr")) {
        if (auto cnv = FindChildLocal(nv, "cNvPr")) {
          if (auto id = AttrLocal(cnv, "id")) el.id = std::string(*id);
          if (auto nm = AttrLocal(cnv, "name")) el.name = std::string(*nm);
          if (auto ds = AttrLocal(cnv, "descr")) ParseDescrMeta(*ds, el);
          if (auto hl = FindChildLocal(cnv, "hlinkClick")) {
            if (auto hrid = AttrRelId(hl)) {
              if (auto it = rels.find(std::string(*hrid)); it != rels.end()) {
                el.hyperlink = it->second.is_external ? it->second.raw_target : it->second.resolved_target;
              }
            }
          }
        }
        if (auto cnv_sp = FindChildLocal(nv, "cNvSpPr")) {
          if (auto tb = AttrLocal(cnv_sp, "txBox"); tb && (*tb == "1" || *tb == "true")) is_txbox = true;
        }
        if (auto cnv_cxn = FindChildLocal(nv, "cNvCxnSpPr")) {
          if (auto st = FindChildLocal(cnv_cxn, "stCxn")) {
            if (auto sid = AttrLocal(st, "id")) cxn_st_id = std::string(*sid);
            cxn_st_site = static_cast<std::uint8_t>(st.attribute("idx").as_uint(1) % 4);
          }
          if (auto en = FindChildLocal(cnv_cxn, "endCxn")) {
            if (auto eid = AttrLocal(en, "id")) cxn_end_id = std::string(*eid);
            cxn_end_site = static_cast<std::uint8_t>(en.attribute("idx").as_uint(3) % 4);
          }
        }
        if (auto nvpr = FindChildLocal(nv, "nvPr")) {
          if (auto ph = FindChildLocal(nvpr, "ph")) {
            is_placeholder = true;
            auto t = AttrLocal(ph, "type").value_or("body");
            if (t == "title" || t == "ctrTitle") el.kind = SlideElementKind::Title;
            else if (t == "subTitle") el.kind = SlideElementKind::Subtitle;
            else el.kind = SlideElementKind::Body;
          }
        }
      }
      const bool is_audio_el = (el.kind == SlideElementKind::Audio);
      pugi::xml_node sp_pr = FindChildLocal(c, "spPr");
      ParseTransform(sp_pr, el);
      ParseShapeStyle(sp_pr, is_placeholder, is_txbox, el);
      if (is_audio_el) el.kind = SlideElementKind::Audio;
      if (ln == "cxnSp") {
        el.kind = SlideElementKind::Shape;
        el.shape_kind = SlideShapeKind::Connector;
      }
      if (auto txb = FindChildLocal(c, "txBody")) {
        if (auto body = FindChildLocal(txb, "bodyPr")) {
          auto& frame = el.text_frame.emplace();
          frame.insets.left = body.attribute("lIns").as_double(91440) / kEmuPerPoint;
          frame.insets.right = body.attribute("rIns").as_double(91440) / kEmuPerPoint;
          frame.insets.top = body.attribute("tIns").as_double(45720) / kEmuPerPoint;
          frame.insets.bottom = body.attribute("bIns").as_double(45720) / kEmuPerPoint;
          auto anchor = AttrLocal(body, "anchor");
          if (anchor == "ctr") frame.anchor = TableVerticalAlign::Center;
          else if (anchor == "b") frame.anchor = TableVerticalAlign::Bottom;
          auto vert = AttrLocal(body, "vert");
          if (vert == "vert") frame.rotation_deg = 90;
          else if (vert == "vert270") frame.rotation_deg = -90;
          frame.wrap = AttrLocal(body, "wrap") != "none";
          auto fit = FindChildLocal(body, "normAutofit");
          frame.font_scale = std::clamp(fit.attribute("fontScale").as_double(100000) / 100000, 0.01, 1.0);
        }
        el.paragraphs = ParseTextBody(txb, rels, fonts_used);
        if (!el.paragraphs.empty()) {
          if (el.paragraphs.front().align != ParagraphAlign::Default) {
            el.align = el.paragraphs.front().align;
          }
          for (const auto& r : el.paragraphs.front().runs) {
            if (!r.color_rgb.empty() && el.text_rgb.empty()) el.text_rgb = r.color_rgb;
            if (r.font_size_pt.has_value() && !el.font_size_pt.has_value()) el.font_size_pt = r.font_size_pt;
          }
        }
      }
      if (!el.paragraphs.empty() || el.kind == SlideElementKind::Shape || el.kind == SlideElementKind::Audio ||
          !el.fill_rgb.empty() || (keep_empty_placeholders && !el.placeholder_type.empty())) {
        const std::size_t pushed_idx = out.size();
        out.push_back(std::move(el));
        if (!cxn_st_id.empty() || !cxn_end_id.empty()) {
          pending_cxns.push_back(PendingCxnRef{
              .elem_idx = pushed_idx,
              .st_id = std::move(cxn_st_id),
              .st_site = cxn_st_site,
              .end_id = std::move(cxn_end_id),
              .end_site = cxn_end_site,
          });
        }
      }
    } else if (ln == "pic") {
      SlideElement el;
      ReadPlaceholder(c, el);
      el.kind = SlideElementKind::Picture;
      if (auto nv = FindChildLocal(c, "nvPicPr")) {
        if (auto cnv = FindChildLocal(nv, "cNvPr")) {
          if (auto id = AttrLocal(cnv, "id")) el.id = std::string(*id);
          if (auto nm = AttrLocal(cnv, "name")) el.name = std::string(*nm);
          if (auto d = AttrLocal(cnv, "descr"); d && !d->empty()) el.alt_text = std::string(*d);
          else el.alt_text = el.name;
        }
      }
      auto picture_props = FindChildLocal(c, "spPr");
      ParseTransform(picture_props, el);
      ParseShapeStyle(picture_props, true, false, el);
      const auto props = FindChildLocal(FindChildLocal(c, "nvPicPr"), "nvPr");
      const auto file = FindChildLocal(props, "videoFile");
      const auto metadata = FindDescendantLocal(props, "video");
      const auto embedded = FindDescendantLocal(props, "media");
      const OpcRelationship* source = nullptr;
      for (auto id : {AttrLocal(embedded, "embed"), AttrLocal(file, "link"), AttrLocal(embedded, "link")}) {
        if (!id) continue;
        auto it = rels.find(std::string(*id));
        if (it == rels.end()) continue;
        if (!it->second.type.ends_with("/media") && !it->second.type.ends_with("/video")) continue;
        source = &it->second;
        break;
      }
      if (file || metadata || (source && pkg.ContentTypeForPart(source->resolved_target).starts_with("video/"))) {
        el.kind = SlideElementKind::Video;
        OfficeVideo video{.title = el.name, .width_pt = el.width_pt, .height_pt = el.height_pt};
        video.duration_text = AttrLocal(metadata, "duration").value_or("");
        video.mime_type = AttrLocal(metadata, "mime").value_or("video/mp4");
        if (source) pkg.ResolveVideo(video, *source, media, extract_media_bytes);
        el.video = std::move(video);
      } else if (auto blip = FindDescendantLocal(c, "blip")) {
        auto crop = FindChildLocal(blip.parent(), "srcRect");
        el.crop = {crop.attribute("l").as_double() / 100000.0, crop.attribute("r").as_double() / 100000.0,
                   crop.attribute("t").as_double() / 100000.0, crop.attribute("b").as_double() / 100000.0};
        auto rid = AttrLocal(blip, "embed");
        if (!rid) rid = AttrLocal(blip, "link");
        if (rid && media) {
          if (auto it = rels.find(std::string(*rid)); it != rels.end() && !it->second.is_external) {
            el.image_id = pkg.FindOrRegisterMedia(
                *media, it->second.resolved_target, extract_media_bytes, el.alt_text,
                el.width_pt > 0 ? std::optional<double>(el.width_pt) : std::nullopt,
                el.height_pt > 0 ? std::optional<double>(el.height_pt) : std::nullopt);
          }
        }
      }
      out.push_back(std::move(el));
    } else if (ln == "graphicFrame") {
      SlideElement el;
      ReadPlaceholder(c, el);
      el.kind = SlideElementKind::Shape;
      if (auto nv = FindChildLocal(c, "nvGraphicFramePr")) {
        if (auto cnv = FindChildLocal(nv, "cNvPr")) {
          if (auto id = AttrLocal(cnv, "id")) el.id = std::string(*id);
          if (auto nm = AttrLocal(cnv, "name")) el.name = std::string(*nm);
          if (auto ds = AttrLocal(cnv, "descr")) ParseDescrMeta(*ds, el);
        }
      }
      ParseTransform(c, el);
      if (auto tbl = FindDescendantLocal(c, "tbl")) {
        el.kind = SlideElementKind::Table;
        el.table = ParseDrawingTable(tbl, theme, rels, fonts_used);
        out.push_back(std::move(el));
      } else if (auto ch_node = FindDescendantLocal(c, "chart")) {
        el.kind = SlideElementKind::Chart;
        if (auto crid = AttrRelId(ch_node)) {
          if (auto it = rels.find(std::string(*crid)); it != rels.end() && !it->second.is_external) {
            el.source_chart_part = it->second.resolved_target;
            el.chart = ParsePptChartPart(pkg, el.source_chart_part, theme);
          }
        }
        out.push_back(std::move(el));
      } else if (auto rel_ids = FindDescendantLocal(c, "relIds")) {
        el.kind = SlideElementKind::Diagram;
        std::string drawing_part;
        std::string data_part;
        if (auto dm_rid = AttrLocal(rel_ids, "dm")) {
          if (auto it = rels.find(std::string(*dm_rid)); it != rels.end() && !it->second.is_external) {
            data_part = it->second.resolved_target;
          }
        }
        // Method A: Follow dataModelExt/@relId inside data*.xml -> slide relationship to drawing*.xml
        if (!data_part.empty()) {
          if (auto dxml = pkg.ReadXmlPart(data_part); dxml.Succeeded()) {
            if (auto ext = FindDescendantLocal(dxml.Value().document_element(), "dataModelExt")) {
              if (auto drid = AttrLocal(ext, "relId")) {
                if (auto it = rels.find(std::string(*drid)); it != rels.end() && !it->second.is_external) {
                  drawing_part = it->second.resolved_target;
                }
              }
            }
          }
        }
        // Method B: Direct slide relationship of type .../diagramDrawing
        if (drawing_part.empty()) {
          for (const auto& [rid, rel] : rels) {
            if (!rel.is_external && ToLowerAscii(rel.type).ends_with("/diagramdrawing")) {
              drawing_part = rel.resolved_target;
              break;
            }
          }
        }
        if (!drawing_part.empty() && depth < 8) {
          std::vector<std::string> local_visited;
          std::vector<std::string>* vp = visited_parts ? visited_parts : &local_visited;
          if (std::find(vp->begin(), vp->end(), drawing_part) == vp->end()) {
            vp->push_back(drawing_part);
            if (auto dr_xml = pkg.ReadXmlPart(drawing_part); dr_xml.Succeeded()) {
              const RelationshipMap dr_rels = pkg.LoadRelationships(drawing_part);
              pugi::xml_node dr_root = dr_xml.Value().document_element();
              ResolveSlideTheme(dr_root, theme);
              if (auto dsp_tree = FindChildLocal(dr_root, "spTree")) {
                ParseShapeTree(pkg, media, extract_media_bytes, fonts_used, dsp_tree, dr_rels, el.children, theme,
                               depth + 1, vp);
              }
            }
          }
        }
        // Fallback: synthesize labeled process nodes from data*.xml ptLst when drawing*.xml is absent
        if (el.children.empty() && !data_part.empty()) {
          if (auto dxml = pkg.ReadXmlPart(data_part); dxml.Succeeded()) {
            std::vector<std::string> node_texts;
            if (auto ptlst = FindDescendantLocal(dxml.Value().document_element(), "ptLst")) {
              for (pugi::xml_node pt : ptlst.children()) {
                if (pt.type() != pugi::node_element || NodeLocalName(pt) != "pt") continue;
                const std::string_view ptype = AttrLocal(pt, "type").value_or("node");
                if (ptype == "doc" || ptype == "pres" || ptype == "parTrans" || ptype == "sibTrans") continue;
                if (auto tnode = FindChildLocal(pt, "t")) {
                  const auto paras = ParseTextBody(tnode, rels, fonts_used);
                  std::string combined;
                  for (const auto& p : paras) {
                    if (!combined.empty()) combined.push_back('\n');
                    combined += p.PlainText();
                  }
                  if (!combined.empty()) node_texts.push_back(std::move(combined));
                }
              }
            }
            if (!node_texts.empty()) {
              const double ew = el.width_pt > 1.0 ? el.width_pt : 640.0;
              const double eh = el.height_pt > 1.0 ? el.height_pt : 220.0;
              const double gap = 14.0;
              const double nw = std::max(40.0, (ew - gap * static_cast<double>(node_texts.size() - 1)) /
                                                   static_cast<double>(node_texts.size()));
              static constexpr const char* kPalette[6] = {"2B579A", "217346", "D24726", "7C3AED", "0284C7", "D97706"};
              for (std::size_t ni = 0; ni < node_texts.size(); ++ni) {
                SlideElement node;
                node.kind = SlideElementKind::Shape;
                node.shape_kind = SlideShapeKind::RoundedRect;
                node.name = "SmartArtNode" + std::to_string(ni + 1);
                node.x_pt = static_cast<double>(ni) * (nw + gap);
                node.y_pt = eh * 0.15;
                node.width_pt = nw;
                node.height_pt = eh * 0.70;
                node.fill_rgb = kPalette[ni % 6];
                node.text_rgb = "FFFFFF";
                node.align = ParagraphAlign::Center;
                node.paragraphs.push_back(OfficeParagraph{
                    .runs = {OfficeRun{.text = node_texts[ni], .bold = true, .color_rgb = "FFFFFF"}},
                    .align = ParagraphAlign::Center,
                });
                el.children.push_back(std::move(node));
              }
            }
          }
        }
        if (!el.children.empty()) {
          double min_x = el.children.front().x_pt;
          double min_y = el.children.front().y_pt;
          double max_x = min_x + el.children.front().width_pt;
          double max_y = min_y + el.children.front().height_pt;
          for (const auto& ch : el.children) {
            min_x = std::min(min_x, ch.x_pt);
            min_y = std::min(min_y, ch.y_pt);
            max_x = std::max(max_x, ch.x_pt + ch.width_pt);
            max_y = std::max(max_y, ch.y_pt + ch.height_pt);
          }
          el.child_x_pt = min_x;
          el.child_y_pt = min_y;
          el.child_width_pt = std::max(1.0, max_x - min_x);
          el.child_height_pt = std::max(1.0, max_y - min_y);
          SmartArtDiagram sa;
          sa.layout = SmartArtLayout::Process;
          for (const auto& ch : el.children) {
            if (ch.name.rfind("SmartArtConn", 0) == 0) continue;
            const std::string txt = ch.PlainText();
            if (!txt.empty()) {
              sa.nodes.push_back(SmartArtNode{.text = txt, .fill_rgb = ch.fill_rgb});
            }
          }
          if (!sa.nodes.empty()) el.smart_art = std::move(sa);
        }
        out.push_back(std::move(el));
      }
    } else if (ln == "grpSp") {
      SlideElement grp;
      grp.kind = SlideElementKind::Group;
      std::string grp_descr;
      if (auto nv = FindChildLocal(c, "nvGrpSpPr")) {
        if (auto cnv = FindChildLocal(nv, "cNvPr")) {
          if (auto id = AttrLocal(cnv, "id")) grp.id = std::string(*id);
          if (auto nm = AttrLocal(cnv, "name")) grp.name = std::string(*nm);
          if (auto ds = AttrLocal(cnv, "descr")) grp_descr = std::string(*ds);
        }
      }
      const auto props = FindChildLocal(c, "grpSpPr");
      ParseTransform(props, grp);
      const auto xfrm = FindChildLocal(props, "xfrm");
      const auto origin = FindChildLocal(xfrm, "chOff");
      const auto extent = FindChildLocal(xfrm, "chExt");
      grp.child_x_pt = origin.attribute("x").as_double() / kEmuPerPoint;
      grp.child_y_pt = origin.attribute("y").as_double() / kEmuPerPoint;
      grp.child_width_pt = extent.attribute("cx").as_double() / kEmuPerPoint;
      grp.child_height_pt = extent.attribute("cy").as_double() / kEmuPerPoint;
      ParseShapeTree(pkg, media, extract_media_bytes, fonts_used, c, rels, grp.children, theme, depth + 1, visited_parts);
      if (grp_descr.rfind("smartart=", 0) == 0) {
        grp.kind = SlideElementKind::Diagram;
        SmartArtDiagram sa;
        if (grp_descr.find("smartart=list") != std::string::npos) sa.layout = SmartArtLayout::List;
        else if (grp_descr.find("smartart=cycle") != std::string::npos) sa.layout = SmartArtLayout::Cycle;
        else if (grp_descr.find("smartart=hierarchy") != std::string::npos) sa.layout = SmartArtLayout::Hierarchy;
        else if (grp_descr.find("smartart=pyramid") != std::string::npos) sa.layout = SmartArtLayout::Pyramid;
        else sa.layout = SmartArtLayout::Process;
        for (const auto& ch : grp.children) {
          if (ch.name.rfind("SmartArtConn", 0) == 0) continue;
          const std::string txt = ch.PlainText();
          if (!txt.empty()) {
            sa.nodes.push_back(SmartArtNode{.text = txt, .fill_rgb = ch.fill_rgb});
          }
        }
        if (!sa.nodes.empty()) grp.smart_art = std::move(sa);
      }
      if (!grp.children.empty()) out.push_back(std::move(grp));
    }
  }
  if (!pending_cxns.empty()) {
    std::unordered_map<std::string, std::size_t> id_to_idx;
    for (std::size_t i = 0; i < out.size(); ++i) {
      if (!out[i].id.empty()) id_to_idx[out[i].id] = i;
    }
    for (const auto& pc : pending_cxns) {
      if (pc.elem_idx >= out.size()) continue;
      if (!pc.st_id.empty()) {
        if (auto it = id_to_idx.find(pc.st_id); it != id_to_idx.end() && it->second != pc.elem_idx) {
          out[pc.elem_idx].connect_start_element = it->second;
          out[pc.elem_idx].connect_start_site = pc.st_site;
        }
      }
      if (!pc.end_id.empty()) {
        if (auto it = id_to_idx.find(pc.end_id); it != id_to_idx.end() && it->second != pc.elem_idx) {
          out[pc.elem_idx].connect_end_element = it->second;
          out[pc.elem_idx].connect_end_site = pc.end_site;
        }
      }
    }
  }
}

struct SlideLayer {
  std::string part;
  pugi::xml_document xml;
  RelationshipMap rels;

  pugi::xml_node Root() const { return xml.document_element(); }

  pugi::xml_node Content() const { return FindChildLocal(Root(), "cSld"); }

  pugi::xml_node Tree() const { return FindChildLocal(Content(), "spTree"); }

  void Load(const PackageImpl& pkg, const RelationshipMap& parent, std::string_view suffix) {
    for (const auto& [id, rel] : parent) {
      if (rel.is_external || !rel.type.ends_with(suffix)) continue;
      auto data = pkg.ReadXmlPart(rel.resolved_target);
      if (!data.Succeeded()) continue;
      xml = std::move(data.Value());
      part = rel.resolved_target;
      rels = pkg.LoadRelationships(part);
      break;
    }
  }
};

void ApplyTableStyle(OfficeTable& table, pugi::xml_node styles, const DrawingTheme& theme) {
  if (table.style_id.empty()) return;
  pugi::xml_node style;
  for (auto node : styles.children()) {
    if (AttrLocal(node, "styleId") == table.style_id) { style = node; break; }
  }
  if (!style) return;
  auto whole = FindChildLocal(style, "wholeTbl");
  auto borders = FindChildLocal(FindChildLocal(whole, "tcStyle"), "tcBdr");
  auto inside = FindChildLocal(FindChildLocal(borders, "insideH"), "ln");
  if (FindChildLocal(inside, "noFill")) table.show_borders = false;
  auto color = [&](pugi::xml_node region) {
    auto fill = FindChildLocal(FindChildLocal(region, "tcStyle"), "fill");
    auto solid = FindChildLocal(fill, "solidFill");
    auto rgb = theme.Resolve(solid);
    if (auto alpha = FindChildLocal(solid.first_child(), "alpha")) {
      const double a = alpha.attribute("val").as_double(100000) / 100000;
      rgb = AdjustLuminance(rgb, a, 1 - a);
    }
    return rgb;
  };
  const bool header = !table.rows.empty() && table.rows.front().is_header_row;
  for (std::size_t i = 0; i < table.rows.size(); ++i) {
    auto& row = table.rows[i];
    auto region = row.is_header_row ? FindChildLocal(style, "firstRow") :
        table.banded_rows ? FindChildLocal(style, (i - header) % 2 ? "band2H" : "band1H") : whole;
    auto bg = color(region);
    if (bg.empty()) bg = color(whole);
    if (bg.empty()) bg = "FFFFFF";
    auto tx = FindChildLocal(region, "tcTxStyle");
    for (auto& cell : row.cells) {
      if (cell.background_rgb.empty()) cell.background_rgb = bg;
      if (tx.attribute("b").as_bool() || AttrLocal(tx, "b") == "on") {
        for (auto& p : cell.paragraphs) for (auto& run : p.runs) run.bold = true;
      }
    }
  }
}

void ReadSlideLayers(const PackageImpl& pkg, pugi::xml_node root, const RelationshipMap& rels,
                     std::vector<MediaAsset>* media, bool extract, std::vector<std::string>* fonts, Slide& slide) {
  SlideLayer layout, master, theme_part;
  layout.Load(pkg, rels, "/slideLayout");
  master.Load(pkg, layout.rels, "/slideMaster");
  theme_part.Load(pkg, master.rels, "/theme");
  DrawingTheme theme;
  if (theme_part.Root()) theme.Load(theme_part.Root());
  slide.layout_name = layout.Content().attribute("name").value();
  auto info = FindChildLocal(FindChildLocal(master.Tree(), "nvGrpSpPr"), "cNvPr");
  if (!std::string_view(info.attribute("descr").value()).starts_with("slideNum=")) slide.layout_part = layout.part;
  auto content = FindChildLocal(root, "cSld");
  auto tree = FindChildLocal(content, "spTree");
  auto styles = FindChildLocal(master.Root(), "txStyles");
  for (auto layer : {master.Root(), layout.Root(), root}) {
    auto map = FindChildLocal(layer, "clrMap");
    if (!map) map = FindChildLocal(FindChildLocal(layer, "clrMapOvr"), "overrideClrMapping");
    for (auto attr : map.attributes()) theme.mapping[attr.name()] = attr.value();
  }
  auto background = [&](pugi::xml_node csld) {
    auto bg = FindChildLocal(csld, "bg");
    auto fill = FindChildLocal(FindChildLocal(bg, "bgPr"), "solidFill");
    return theme.Resolve(fill ? fill : FindChildLocal(bg, "bgRef"));
  };
  slide.background_rgb = background(content);
  if (!slide.layout_part.empty()) {
    slide.inherited_background_rgb = background(layout.Content());
    if (slide.inherited_background_rgb.empty()) slide.inherited_background_rgb = background(master.Content());
    ApplySlideLayout(tree, layout.Tree(), master.Tree(), styles, theme);
    for (auto* layer : {&master, &layout}) {
      if (layer == &master && (!layout.Root().attribute("showMasterSp").as_bool(true) ||
                                !root.attribute("showMasterSp").as_bool(true))) continue;
      auto art = layer->Tree();
      for (auto shape = art.first_child(); shape;) {
        auto next = shape.next_sibling();
        if (Placeholder(shape)) art.remove_child(shape);
        shape = next;
      }
      ApplySlideLayout(art, {}, {}, styles, theme);
      ParseShapeTree(pkg, media, extract, fonts, art, layer->rels, slide.inherited_elements, theme);
    }
  }
  ParseShapeTree(pkg, media, extract, fonts, tree, rels, slide.elements, theme);
  if (FindDescendantLocal(tree, "tbl")) {
    auto styles_xml = pkg.ReadXmlPart("ppt/tableStyles.xml");
    if (styles_xml.Succeeded()) {
      auto apply = [&](auto&& self, SlideElement& el) -> void {
        if (el.table) ApplyTableStyle(*el.table, styles_xml.Value().document_element(), theme);
        for (auto& child : el.children) self(self, child);
      };
      for (auto& el : slide.elements) apply(apply, el);
    }
  }
}

struct PptxSharedContext {
  std::shared_ptr<PackageImpl> pkg;
  double width_pt = 960.0;
  double height_pt = 540.0;
  SlideMaster master;
  std::vector<SlideSummary> summaries;
  std::unordered_map<std::string, std::string> comment_authors;
};

OfficeResult<std::shared_ptr<PptxSharedContext>> LoadPptxContext(std::shared_ptr<PackageImpl> pkg) {
  const std::string main_path = pkg->MainPartPath();
  auto xml = pkg->ReadXmlPart(main_path);
  if (!xml.Succeeded()) {
    return OfficeResult<std::shared_ptr<PptxSharedContext>>::Failure(std::move(xml.Error()));
  }

  auto ctx = std::make_shared<PptxSharedContext>();
  ctx->pkg = std::move(pkg);
  const RelationshipMap pres_rels = ctx->pkg->LoadRelationships(main_path);
  pugi::xml_node root = xml.Value().document_element();

  if (auto sz = FindChildLocal(root, "sldSz")) {
    if (auto cx = AttrLocal(sz, "cx")) if (auto v = ParseI64(*cx); v && *v > 0) ctx->width_pt = *v / kEmuPerPoint;
    if (auto cy = AttrLocal(sz, "cy")) if (auto v = ParseI64(*cy); v && *v > 0) ctx->height_pt = *v / kEmuPerPoint;
  }

  std::string master_part;
  for (const auto& [rid, rel] : pres_rels) {
    if (!rel.is_external && ToLowerAscii(rel.type).ends_with("/slidemaster")) {
      master_part = rel.resolved_target;
      break;
    }
  }
  if (master_part.empty() &&
      ctx->pkg->Store().FindEntry("ppt/slideMasters/slideMaster1.xml", ctx->pkg->Options().wps_compatibility_mode)) {
    master_part = "ppt/slideMasters/slideMaster1.xml";
  }
  if (!master_part.empty()) {
    if (auto mxml = ctx->pkg->ReadXmlPart(master_part); mxml.Succeeded()) {
      pugi::xml_node mroot = mxml.Value().document_element();
      const RelationshipMap mrels = ctx->pkg->LoadRelationships(master_part);
      DrawingTheme mtheme;
      for (const auto& [rid, rel] : mrels) {
        if (!rel.is_external && ToLowerAscii(rel.type).ends_with("/theme")) {
          if (auto txml = ctx->pkg->ReadXmlPart(rel.resolved_target); txml.Succeeded()) {
            mtheme.Load(txml.Value().document_element());
          }
          break;
        }
      }
      if (auto cmap = FindChildLocal(mroot, "clrMap")) {
        for (auto attr : cmap.attributes()) mtheme.mapping[attr.name()] = attr.value();
      }
      if (auto csld = FindChildLocal(mroot, "cSld")) {
        if (auto bg = FindChildLocal(csld, "bg")) {
          if (auto bgpr = FindChildLocal(bg, "bgPr")) {
            if (auto sf = FindChildLocal(bgpr, "solidFill")) {
              const std::string rgb = mtheme.Resolve(sf);
              if (!rgb.empty() && rgb != "FFFFFF") ctx->master.background_rgb = rgb;
            }
          }
        }
        if (auto tree = FindChildLocal(csld, "spTree")) {
          if (auto nv = FindChildLocal(tree, "nvGrpSpPr")) {
            if (auto cnv = FindChildLocal(nv, "cNvPr")) {
              if (auto ds = AttrLocal(cnv, "descr")) {
                std::size_t pos = 0;
                const std::string_view sv = *ds;
                while (pos < sv.size()) {
                  const std::size_t semi = sv.find(';', pos);
                  const std::string_view tok = (semi == std::string_view::npos) ? sv.substr(pos) : sv.substr(pos, semi - pos);
                  if (tok == "slideNum=0") ctx->master.show_slide_number = false;
                  else if (tok == "slideNum=1") ctx->master.show_slide_number = true;
                  else if (tok.rfind("accent=", 0) == 0) ctx->master.accent_rgb = std::string(tok.substr(7));
                  else if (tok.rfind("bg=", 0) == 0) ctx->master.background_rgb = std::string(tok.substr(3));
                  else if (tok.rfind("font=", 0) == 0) ctx->master.font_family = std::string(tok.substr(5));
                  else if (tok.rfind("logo=", 0) == 0) ctx->master.logo_text = std::string(tok.substr(5));
                  else if (tok.rfind("header=", 0) == 0) ctx->master.header_text = std::string(tok.substr(7));
                  else if (tok.rfind("footer=", 0) == 0) ctx->master.footer_text = std::string(tok.substr(7));
                  else if (tok.rfind("titleSz=", 0) == 0) {
                    if (auto v = ParsePptDouble(tok.substr(8)); v && *v >= 8.0 && *v <= 144.0) ctx->master.title_font_size_pt = *v;
                  } else if (tok.rfind("bodySz=", 0) == 0) {
                    if (auto v = ParsePptDouble(tok.substr(7)); v && *v >= 6.0 && *v <= 144.0) ctx->master.body_font_size_pt = *v;
                  } else if (tok.rfind("titleRgb=", 0) == 0) ctx->master.title_color_rgb = std::string(tok.substr(9));
                  else if (tok.rfind("bodyRgb=", 0) == 0) ctx->master.body_color_rgb = std::string(tok.substr(8));
                  if (semi == std::string_view::npos) break;
                  pos = semi + 1;
                }
              }
            }
          }
          // Parse standard OOXML <p:txStyles> titleStyle / bodyStyle defaults when not overridden
          if (auto txstyles = FindChildLocal(mroot, "txStyles")) {
            auto read_txstyle = [&](std::string_view style_name, std::optional<double>& sz_out,
                                    std::string& rgb_out, bool capture_font) {
              pugi::xml_node st = FindChildLocal(txstyles, style_name);
              if (!st) return;
              pugi::xml_node ppr = FindChildLocal(st, "lvl1pPr");
              if (!ppr) ppr = FindChildLocal(st, "defPPr");
              pugi::xml_node rpr = FindChildLocal(ppr, "defRPr");
              if (!rpr) return;
              if (!sz_out.has_value()) {
                if (auto sz = AttrLocal(rpr, "sz")) {
                  if (auto v = ParsePptDouble(*sz); v && *v >= 600.0 && *v <= 14400.0) sz_out = *v / 100.0;
                }
              }
              if (rgb_out.empty()) {
                if (auto sf = FindChildLocal(rpr, "solidFill")) {
                  const std::string rgb = mtheme.Resolve(sf);
                  if (!rgb.empty()) rgb_out = rgb;
                }
              }
              if (capture_font && ctx->master.font_family.empty()) {
                if (auto lat = FindChildLocal(rpr, "latin")) {
                  if (auto tf = AttrLocal(lat, "typeface"); tf && !tf->empty()) {
                    std::string face(*tf);
                    if (face.starts_with("+mj-")) face = mtheme.major_font;
                    else if (face.starts_with("+mn-")) face = mtheme.minor_font;
                    if (!face.empty()) ctx->master.font_family = std::move(face);
                  }
                }
              }
            };
            read_txstyle("titleStyle", ctx->master.title_font_size_pt, ctx->master.title_color_rgb, true);
            read_txstyle("bodyStyle", ctx->master.body_font_size_pt, ctx->master.body_color_rgb, true);
          }
          std::vector<SlideElement> parsed_master_els;
          ParseShapeTree(*ctx->pkg, nullptr, false, nullptr, tree, mrels, parsed_master_els, mtheme, 0, nullptr, true);
          for (auto& mel : parsed_master_els) {
            if (mel.placeholder_type.empty()) {
              ctx->master.elements.push_back(std::move(mel));
            } else {
              if (mel.placeholder_type == "ftr" && ctx->master.footer_text.empty()) {
                const std::string ft = mel.PlainText();
                if (!ft.empty()) ctx->master.footer_text = ft;
              }
              ctx->master.placeholders.push_back(std::move(mel));
            }
          }
          // Parse linked Slide Layouts referenced by this SlideMaster
          std::vector<std::pair<std::string, std::string>> layout_rels;
          for (const auto& [lrid, lrel] : mrels) {
            if (!lrel.is_external && lrel.type.ends_with("/slideLayout")) {
              layout_rels.emplace_back(lrel.resolved_target, lrid);
            }
          }
          std::sort(layout_rels.begin(), layout_rels.end());
          for (const auto& [lpath, _] : layout_rels) {
            auto lxml = ctx->pkg->ReadXmlPart(lpath);
            if (!lxml.Succeeded()) continue;
            pugi::xml_node lroot = lxml.Value().document_element();
            pugi::xml_node lcsld = FindChildLocal(lroot, "cSld");
            if (!lcsld) continue;
            SlideLayoutTemplate tpl;
            if (auto nm = AttrLocal(lcsld, "name")) tpl.name = std::string(*nm);
            const std::string_view ltype = AttrLocal(lroot, "type").value_or("blank");
            if (ltype == "title") tpl.kind = SlideLayout::TitleSlide;
            else if (ltype == "obj") tpl.kind = SlideLayout::TitleAndContent;
            else if (ltype == "twoObj") tpl.kind = SlideLayout::TwoColumn;
            else if (ltype == "secHead") tpl.kind = SlideLayout::SectionHeader;
            else if (ltype == "picTx") tpl.kind = SlideLayout::PictureAndCaption;
            else tpl.kind = SlideLayout::Blank;
            if (auto lbg = FindChildLocal(lcsld, "bg")) {
              if (auto lbgpr = FindChildLocal(lbg, "bgPr")) {
                if (auto lsf = FindChildLocal(lbgpr, "solidFill")) {
                  tpl.background_rgb = mtheme.Resolve(lsf);
                }
              }
            }
            if (auto ltree = FindChildLocal(lcsld, "spTree")) {
              const RelationshipMap lrels = ctx->pkg->LoadRelationships(lpath);
              ParseShapeTree(*ctx->pkg, nullptr, false, nullptr, ltree, lrels, tpl.elements, mtheme, 0, nullptr, true);
            }
            ctx->master.layouts.push_back(std::move(tpl));
          }
        }
      }
    }
  }

  if (ctx->pkg->Store().FindEntry("ppt/commentAuthors.xml", ctx->pkg->Options().wps_compatibility_mode)) {
    ReadCommentAuthors(*ctx->pkg, "ppt/commentAuthors.xml", "name", ctx->comment_authors);
  }
  for (const auto& [id, rel] : pres_rels) {
    if (!rel.is_external && ToLowerAscii(rel.type).ends_with("/authors")) {
      ReadCommentAuthors(*ctx->pkg, rel.resolved_target, "name", ctx->comment_authors);
    }
  }

  if (auto sld_list = FindChildLocal(root, "sldIdLst")) {
    for (pugi::xml_node snode : sld_list.children()) {
      if (snode.type() != pugi::node_element || NodeLocalName(snode) != "sldId") continue;
      auto rid = AttrRelId(snode);
      if (!rid) continue;
      auto it = pres_rels.find(std::string(*rid));
      if (it == pres_rels.end() || it->second.is_external) continue;

      SlideSummary sum;
      sum.index = ctx->summaries.size();
      if (auto sid = AttrLocal(snode, "id")) sum.slide_id = std::string(*sid);
      sum.part_path = it->second.resolved_target;
      ctx->summaries.push_back(std::move(sum));
    }
  }
  return OfficeResult<std::shared_ptr<PptxSharedContext>>::Success(std::move(ctx));
}

OfficeResult<Slide> ReadSingleSlide(const PptxSharedContext& ctx,
                                    std::size_t slide_index,
                                    std::vector<MediaAsset>* media,
                                    bool extract_media_bytes,
                                    std::vector<std::string>* fonts_used,
                                    bool include_comments) {
  if (slide_index >= ctx.summaries.size()) {
    return OfficeResult<Slide>::Failure(
        {OfficeErrorCode::InvalidArgument, "Slide index out of range", {}, std::nullopt});
  }
  const auto& sum = ctx.summaries[slide_index];
  auto xml = ctx.pkg->ReadXmlPart(sum.part_path);
  if (!xml.Succeeded()) return OfficeResult<Slide>::Failure(std::move(xml.Error()));

  Slide slide;
  slide.index = static_cast<std::uint32_t>(slide_index + 1);
  slide.slide_id = sum.slide_id;
  pugi::xml_node root = xml.Value().document_element();
  if (auto show = AttrLocal(root, "show"); show && (*show == "0" || *show == "false")) {
    slide.hidden = true;
  }

  const RelationshipMap srels = ctx.pkg->LoadRelationships(sum.part_path);
  ReadSlideLayers(*ctx.pkg, root, srels, media, extract_media_bytes, fonts_used, slide);
  auto parse_transition_node = [&](pugi::xml_node tr) -> bool {
    if (!tr) return false;
    for (pugi::xml_node ch : tr.children()) {
      if (ch.type() != pugi::node_element) continue;
      const std::string_view tname = NodeLocalName(ch);
      if (tname == "fade") slide.transition = SlideTransitionEffect::Fade;
      else if (tname == "push") slide.transition = SlideTransitionEffect::Push;
      else if (tname == "wipe") slide.transition = SlideTransitionEffect::Wipe;
      else if (tname == "zoom") slide.transition = SlideTransitionEffect::Zoom;
      else if (tname == "morph") slide.transition = SlideTransitionEffect::Morph;
      else continue;
      return true;
    }
    return false;
  };
  if (!parse_transition_node(FindChildLocal(root, "transition"))) {
    for (pugi::xml_node ch : root.children()) {
      if (ch.type() != pugi::node_element || NodeLocalName(ch) != "AlternateContent") continue;
      if (auto choice = FindChildLocal(ch, "Choice")) {
        if (parse_transition_node(FindChildLocal(choice, "transition"))) break;
      }
      if (auto fb = FindChildLocal(ch, "Fallback")) {
        if (parse_transition_node(FindChildLocal(fb, "transition"))) break;
      }
    }
  }
  if (auto timing = FindChildLocal(root, "timing")) {
    struct TimingInherited {
      EntranceAnimation anim = EntranceAnimation::None;
      AnimationTrigger trigger = AnimationTrigger::OnClick;
      std::uint32_t duration_ms = 500;
      std::uint32_t delay_ms = 0;
    };
    std::uint32_t next_ord = 1;
    auto walk_timing = [&](auto&& self, pugi::xml_node node, TimingInherited inh) -> void {
      if (node.type() != pugi::node_element) return;
      const std::string_view ln = NodeLocalName(node);
      TimingInherited cur = inh;
      if (ln == "cTn") {
        const auto pcls = AttrLocal(node, "presetClass");
        const auto pid = AttrLocal(node, "presetID");
        if (pcls) {
          if (*pcls == "exit") cur.anim = EntranceAnimation::FadeOut;
          else if (*pcls == "emph") cur.anim = EntranceAnimation::Pulse;
          else if (*pcls == "path") cur.anim = EntranceAnimation::MotionPath;
          else if (*pcls == "entr") {
            if (pid && *pid == "2") cur.anim = EntranceAnimation::FlyIn;
            else if (pid && *pid == "10") cur.anim = EntranceAnimation::Fade;
            else cur.anim = EntranceAnimation::Appear;
          }
          if (auto nt = AttrLocal(node, "nodeType")) {
            if (*nt == "withEffect") cur.trigger = AnimationTrigger::WithPrevious;
            else if (*nt == "afterEffect") cur.trigger = AnimationTrigger::AfterPrevious;
            else cur.trigger = AnimationTrigger::OnClick;
          }
          if (auto dur = AttrLocal(node, "dur")) {
            if (auto v = ParsePptDouble(*dur); v && *v >= 100.0) {
              cur.duration_ms = static_cast<std::uint32_t>(std::clamp(*v, 100.0, 10000.0));
            }
          }
          if (auto st = FindChildLocal(node, "stCondLst")) {
            if (auto cond = FindChildLocal(st, "cond")) {
              if (auto dly = AttrLocal(cond, "delay")) {
                if (auto v = ParsePptDouble(*dly); v && *v >= 0.0) {
                  cur.delay_ms = static_cast<std::uint32_t>(std::clamp(*v, 0.0, 10000.0));
                }
              }
            }
          }
        }
      } else if (ln == "spTgt" && cur.anim != EntranceAnimation::None) {
        if (auto spid = AttrLocal(node, "spid")) {
          for (auto& el : slide.elements) {
            if (el.id == *spid) {
              if (el.entrance_animation == EntranceAnimation::None) {
                el.entrance_animation = cur.anim;
                el.animation_trigger = cur.trigger;
                el.animation_duration_ms = cur.duration_ms;
                el.animation_delay_ms = cur.delay_ms;
              }
              if (el.animation_order == 0) el.animation_order = next_ord++;
            }
          }
        }
      }
      for (pugi::xml_node ch : node.children()) self(self, ch, cur);
    };
    walk_timing(walk_timing, timing, TimingInherited{});
  }
  for (const auto& el : slide.elements) {
    if (el.kind == SlideElementKind::Title) {
      slide.title = el.PlainText();
      break;
    }
  }

  for (const auto& [rid, rel] : srels) {
    if (rel.is_external) continue;
    const std::string lt = ToLowerAscii(rel.type);
    if (lt.ends_with("/notesslide")) {
      if (auto nxml = ctx.pkg->ReadXmlPart(rel.resolved_target); nxml.Succeeded()) {
        const RelationshipMap nrels = ctx.pkg->LoadRelationships(rel.resolved_target);
        if (auto ncsld = FindChildLocal(nxml.Value().document_element(), "cSld")) {
          if (auto ntree = FindChildLocal(ncsld, "spTree")) {
            for (pugi::xml_node sp : ntree.children()) {
              if (sp.type() != pugi::node_element || NodeLocalName(sp) != "sp") continue;
              bool skip = false;
              if (auto nv = FindChildLocal(sp, "nvSpPr")) {
                if (auto nvpr = FindChildLocal(nv, "nvPr")) {
                  if (auto ph = FindChildLocal(nvpr, "ph")) {
                    if (auto t = AttrLocal(ph, "type");
                        t && (*t == "sldNum" || *t == "sldImg" || *t == "hdr" || *t == "ftr")) {
                      skip = true;
                    }
                  }
                }
              }
              if (skip) continue;
              if (auto txb = FindChildLocal(sp, "txBody")) {
                auto paras = ParseTextBody(txb, nrels, fonts_used);
                for (auto& p : paras) slide.notes.push_back(std::move(p));
              }
            }
          }
        }
      }
    } else if (include_comments && lt.ends_with("/comments")) {
      if (auto cxml = ctx.pkg->ReadXmlPart(rel.resolved_target); cxml.Succeeded()) {
        for (pugi::xml_node cm : cxml.Value().document_element().children()) {
          if (cm.type() != pugi::node_element || NodeLocalName(cm) != "cm") continue;
          OfficeComment c;
          c.anchor = "slide:" + std::to_string(slide.index);
          auto author = [&](pugi::xml_node node) {
            auto id = std::string(AttrLocal(node, "authorId").value_or(""));
            auto it = ctx.comment_authors.find(id);
            return it == ctx.comment_authors.end() ? std::string{} : it->second;
          };
          auto body = [&](pugi::xml_node node) {
            std::string text;
            if (auto t = FindChildLocal(node, "text")) return InnerText(t);
            for (const auto& p : ParseTextBody(FindChildLocal(node, "txBody"), srels, nullptr)) {
              if (!text.empty()) text.push_back('\n');
              text += p.PlainText();
            }
            return text;
          };
          c.author = author(cm);
          c.id = AttrLocal(cm, "id").value_or(AttrLocal(cm, "idx").value_or(""));
          c.date = AttrLocal(cm, "created").value_or(AttrLocal(cm, "dt").value_or(""));
          const auto status = AttrLocal(cm, "status").value_or("");
          c.resolved = status == "resolved" || status == "closed";
          c.text = body(cm);
          for (auto reply : FindChildLocal(cm, "replyLst").children()) {
            if (NodeLocalName(reply) != "reply") continue;
            auto name = author(reply);
            auto text = body(reply);
            if (!name.empty() && name != c.author) text.insert(0, name + ": ");
            c.replies.push_back(std::move(text));
          }
          if (!c.text.empty() || !c.replies.empty() || c.resolved) slide.comments.push_back(std::move(c));
        }
      }
    }
  }
  return OfficeResult<Slide>::Success(std::move(slide));
}

} // namespace

bool MatchesSourceChart(const PackageImpl& pkg, const Slide& slide, const SlideElement& element) {
  if (!element.chart || !element.source_chart_part.starts_with("ppt/charts/")) return false;
  SlideLayer master, theme_part;
  master.Load(pkg, pkg.LoadRelationships(slide.layout_part), "/slideMaster");
  theme_part.Load(pkg, master.rels, "/theme");
  DrawingTheme theme;
  if (theme_part.Root()) theme.Load(theme_part.Root());
  for (auto attr : FindChildLocal(master.Root(), "clrMap").attributes()) theme.mapping[attr.name()] = attr.value();
  return ParsePptChartPart(pkg, element.source_chart_part, theme) == element.chart;
}

OfficeResult<void> ParsePptxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc) {
  auto shared_pkg = std::shared_ptr<PackageImpl>(const_cast<PackageImpl*>(&pkg), [](PackageImpl*) {});
  auto ctx_res = LoadPptxContext(std::move(shared_pkg));
  if (!ctx_res.Succeeded()) return OfficeResult<void>::Failure(std::move(ctx_res.Error()));

  const auto& ctx = *ctx_res.Value();
  Presentation& pres = *doc.AsPresentation();
  pres.slide_width_pt = ctx.width_pt;
  pres.slide_height_pt = ctx.height_pt;
  pres.master = ctx.master;

  for (std::size_t i = 0; i < ctx.summaries.size(); ++i) {
    auto s = ReadSingleSlide(ctx, i, &doc.Media(), options.extract_media_bytes, &pres.fonts_used,
                             options.include_comments);
    if (!s.Succeeded()) continue;
    if (s.Value().hidden && !options.include_hidden_content) continue;
    pres.slides.push_back(std::move(s.Value()));
  }
  return OfficeResult<void>::Success();
}

} // namespace huxerui::office::internal

namespace huxerui::office {

struct PresentationReader::Impl {
  std::shared_ptr<internal::PptxSharedContext> ctx;
  std::mutex summary_mutex;
};

PresentationReader::PresentationReader(std::shared_ptr<Impl> impl) : impl_(std::move(impl)) {}
PresentationReader::PresentationReader(PresentationReader&&) noexcept = default;
PresentationReader& PresentationReader::operator=(PresentationReader&&) noexcept = default;
PresentationReader::~PresentationReader() = default;

std::size_t PresentationReader::SlideCount() const noexcept {
  return impl_->ctx->summaries.size();
}

double PresentationReader::SlideWidthPt() const noexcept {
  return impl_->ctx->width_pt;
}

double PresentationReader::SlideHeightPt() const noexcept {
  return impl_->ctx->height_pt;
}

std::vector<SlideSummary> PresentationReader::SlideSummaries() const {
  std::lock_guard lock(impl_->summary_mutex);
  return impl_->ctx->summaries;
}

OfficeResult<Slide> PresentationReader::ReadSlide(std::size_t slide_index) const {
  auto result = internal::ReadSingleSlide(*impl_->ctx, slide_index, nullptr, false, nullptr, true);
  if (result.Succeeded()) {
    std::lock_guard lock(impl_->summary_mutex);
    auto& summary = impl_->ctx->summaries[slide_index];
    summary.title_preview = result.Value().title;
    summary.hidden = result.Value().hidden;
  }
  return result;
}

OfficeResult<PresentationReader> OfficePackage::OpenPresentationReader() const {
  if (impl_->Format() != DocumentFormat::Pptx) {
    return OfficeResult<PresentationReader>::Failure(
        {OfficeErrorCode::UnsupportedFormat, "Package is not a PPTX presentation", {}, std::nullopt});
  }
  auto ctx = internal::LoadPptxContext(impl_);
  if (!ctx.Succeeded()) return OfficeResult<PresentationReader>::Failure(std::move(ctx.Error()));
  auto impl = std::make_shared<PresentationReader::Impl>();
  impl->ctx = std::move(ctx.Value());
  return OfficeResult<PresentationReader>::Success(PresentationReader(std::move(impl)));
}

} // namespace huxerui::office
