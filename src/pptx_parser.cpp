#include "internal/format_parsers.h"
#include "internal/comment_threads.h"
#include "internal/text_util.h"

#include <algorithm>
#include <charconv>
#include <mutex>
#include <unordered_map>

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
  if (auto ppr = FindChildLocal(p_node, "pPr")) {
    if (auto algn = AttrLocal(ppr, "algn")) {
      if (*algn == "l") para.align = ParagraphAlign::Left;
      else if (*algn == "ctr") para.align = ParagraphAlign::Center;
      else if (*algn == "r") para.align = ParagraphAlign::Right;
      else if (*algn == "just") para.align = ParagraphAlign::Justify;
    }
    std::uint32_t lvl = 0;
    if (auto l = AttrLocal(ppr, "lvl")) {
      if (auto n = ParseInt(*l); n && *n >= 0) lvl = static_cast<std::uint32_t>(*n);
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
    if (auto pg = FindChildLocal(sp_pr, "prstGeom")) {
      if (auto prst = AttrLocal(pg, "prst")) {
        if (*prst == "roundRect") el.shape_kind = SlideShapeKind::RoundedRect;
        else if (*prst == "ellipse") el.shape_kind = SlideShapeKind::Ellipse;
        else if (*prst == "rightArrow") el.shape_kind = SlideShapeKind::ArrowRight;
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

std::optional<OfficeChart> ParsePptChartPart(const PackageImpl& pkg, const std::string& chart_path) {
  auto cxml = pkg.ReadXmlPart(chart_path);
  if (!cxml.Succeeded()) return std::nullopt;
  pugi::xml_node croot = FindChildLocal(cxml.Value().document_element(), "chart");
  if (!croot) return std::nullopt;
  OfficeChart ch;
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
  pugi::xml_node type_node;
  for (pugi::xml_node child : plot.children()) {
    if (child.type() != pugi::node_element) continue;
    const std::string_view cn = NodeLocalName(child);
    if (cn == "pieChart" || cn == "pie3DChart" || cn == "doughnutChart") { ch.kind = ChartKind::Pie; type_node = child; break; }
    if (cn == "lineChart" || cn == "line3DChart" || cn == "areaChart") { ch.kind = ChartKind::Line; type_node = child; break; }
    if (cn == "barChart" || cn == "bar3DChart") { ch.kind = ChartKind::Bar; type_node = child; break; }
  }
  if (!type_node) return std::nullopt;
  if (auto dlbls = FindChildLocal(type_node, "dLbls")) {
    if (auto sv = FindChildLocal(dlbls, "showVal")) {
      const std::string_view val = AttrLocal(sv, "val").value_or("1");
      ch.show_data_labels = (val != "0" && val != "false");
    }
  }
  std::size_t si = 0;
  for (pugi::xml_node ser : type_node.children()) {
    if (ser.type() != pugi::node_element || NodeLocalName(ser) != "ser") continue;
    std::string sname;
    if (auto tx = FindChildLocal(ser, "tx")) collect_local(collect_local, tx, "v", sname);
    std::string srgb;
    if (auto sp = FindChildLocal(ser, "spPr")) {
      if (auto sf = FindChildLocal(sp, "solidFill")) {
        if (auto clr = FindChildLocal(sf, "srgbClr")) {
          if (auto v = AttrLocal(clr, "val")) srgb = std::string(*v);
        }
      }
    }
    if (si == 0) {
      if (auto cat = FindChildLocal(ser, "cat")) {
        pugi::xml_node cache = FindChildLocal(cat, "strLit");
        if (!cache) { if (auto sr = FindChildLocal(cat, "strRef")) cache = FindChildLocal(sr, "strCache"); }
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
    if (auto val = FindChildLocal(ser, "val")) {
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
    else if (!vals.empty()) ch.extra_series.push_back(ChartSeries{std::move(sname), std::move(vals), std::move(srgb)});
    ++si;
  }
  return ch;
}

OfficeTable ParseDrawingTable(pugi::xml_node tbl_node,
                              const RelationshipMap& rels,
                              std::vector<std::string>* fonts_used) {
  OfficeTable table;
  bool first = true;
  for (pugi::xml_node tr : tbl_node.children()) {
    if (tr.type() != pugi::node_element || NodeLocalName(tr) != "tr") continue;
    OfficeTableRow row;
    row.is_header_row = first;
    for (pugi::xml_node tc : tr.children()) {
      if (tc.type() != pugi::node_element || NodeLocalName(tc) != "tc") continue;
      OfficeTableCell cell;
      cell.is_header = first;
      if (auto gs = AttrLocal(tc, "gridSpan")) if (auto n = ParseInt(*gs); n && *n >= 1) cell.col_span = static_cast<std::uint32_t>(*n);
      if (auto rs = AttrLocal(tc, "rowSpan")) if (auto n = ParseInt(*rs); n && *n >= 1) cell.row_span = static_cast<std::uint32_t>(*n);
      if (auto hm = AttrLocal(tc, "hMerge"); hm && (*hm == "1" || *hm == "true")) cell.is_merged_continuation = true;
      if (auto vm = AttrLocal(tc, "vMerge"); vm && (*vm == "1" || *vm == "true")) cell.is_merged_continuation = true;
      if (auto txb = FindChildLocal(tc, "txBody")) cell.paragraphs = ParseTextBody(txb, rels, fonts_used);
      if (auto tc_pr = FindChildLocal(tc, "tcPr")) {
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

void ParseShapeTree(const PackageImpl& pkg,
                    std::vector<MediaAsset>* media,
                    bool extract_media_bytes,
                    std::vector<std::string>* fonts_used,
                    pugi::xml_node tree,
                    const RelationshipMap& rels,
                    std::vector<SlideElement>& out) {
  for (pugi::xml_node c : tree.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ln == "AlternateContent") {
      if (auto ch = FindChildLocal(c, "Choice")) {
        ParseShapeTree(pkg, media, extract_media_bytes, fonts_used, ch, rels, out);
      } else if (auto fb = FindChildLocal(c, "Fallback")) {
        ParseShapeTree(pkg, media, extract_media_bytes, fonts_used, fb, rels, out);
      }
      continue;
    }
    if (ln == "sp") {
      SlideElement el;
      el.kind = SlideElementKind::TextBox;
      bool is_placeholder = false;
      bool is_txbox = false;
      if (auto nv = FindChildLocal(c, "nvSpPr")) {
        if (auto cnv = FindChildLocal(nv, "cNvPr")) {
          if (auto id = AttrLocal(cnv, "id")) el.id = std::string(*id);
          if (auto nm = AttrLocal(cnv, "name")) el.name = std::string(*nm);
          if (auto ds = AttrLocal(cnv, "descr")) ParseDescrMeta(*ds, el);
        }
        if (auto cnv_sp = FindChildLocal(nv, "cNvSpPr")) {
          if (auto tb = AttrLocal(cnv_sp, "txBox"); tb && (*tb == "1" || *tb == "true")) is_txbox = true;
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
      pugi::xml_node sp_pr = FindChildLocal(c, "spPr");
      ParseTransform(sp_pr, el);
      ParseShapeStyle(sp_pr, is_placeholder, is_txbox, el);
      if (auto txb = FindChildLocal(c, "txBody")) {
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
      if (!el.paragraphs.empty() || el.kind == SlideElementKind::Shape || !el.fill_rgb.empty()) {
        out.push_back(std::move(el));
      }
    } else if (ln == "pic") {
      SlideElement el;
      el.kind = SlideElementKind::Picture;
      if (auto nv = FindChildLocal(c, "nvPicPr")) {
        if (auto cnv = FindChildLocal(nv, "cNvPr")) {
          if (auto id = AttrLocal(cnv, "id")) el.id = std::string(*id);
          if (auto nm = AttrLocal(cnv, "name")) el.name = std::string(*nm);
          if (auto d = AttrLocal(cnv, "descr"); d && !d->empty()) el.alt_text = std::string(*d);
          else el.alt_text = el.name;
        }
      }
      ParseTransform(FindChildLocal(c, "spPr"), el);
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
        el.table = ParseDrawingTable(tbl, rels, fonts_used);
        out.push_back(std::move(el));
      } else if (auto ch_node = FindDescendantLocal(c, "chart")) {
        el.kind = SlideElementKind::Chart;
        if (auto crid = AttrRelId(ch_node)) {
          if (auto it = rels.find(std::string(*crid)); it != rels.end() && !it->second.is_external) {
            el.chart = ParsePptChartPart(pkg, it->second.resolved_target);
          }
        }
        out.push_back(std::move(el));
      } else if (FindDescendantLocal(c, "relIds")) {
        el.kind = SlideElementKind::Diagram;
        out.push_back(std::move(el));
      }
    } else if (ln == "grpSp") {
      SlideElement grp;
      grp.kind = SlideElementKind::Group;
      if (auto nv = FindChildLocal(c, "nvGrpSpPr")) {
        if (auto cnv = FindChildLocal(nv, "cNvPr")) {
          if (auto id = AttrLocal(cnv, "id")) grp.id = std::string(*id);
          if (auto nm = AttrLocal(cnv, "name")) grp.name = std::string(*nm);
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
      ParseShapeTree(pkg, media, extract_media_bytes, fonts_used, c, rels, grp.children);
      if (!grp.children.empty()) out.push_back(std::move(grp));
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

  if (ctx->pkg->Store().FindEntry("ppt/slideMasters/slideMaster1.xml", ctx->pkg->Options().wps_compatibility_mode)) {
    if (auto mxml = ctx->pkg->ReadXmlPart("ppt/slideMasters/slideMaster1.xml"); mxml.Succeeded()) {
      if (auto csld = FindChildLocal(mxml.Value().document_element(), "cSld")) {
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
                  if (semi == std::string_view::npos) break;
                  pos = semi + 1;
                }
              }
            }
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
  if (auto csld = FindChildLocal(root, "cSld")) {
    if (auto bg = FindChildLocal(csld, "bg")) {
      if (auto bgpr = FindChildLocal(bg, "bgPr")) {
        if (auto sf = FindChildLocal(bgpr, "solidFill")) {
          if (auto srgb = FindChildLocal(sf, "srgbClr")) {
            if (auto v = AttrLocal(srgb, "val")) slide.background_rgb = std::string(*v);
          }
        }
      }
    }
    if (auto sp_tree = FindChildLocal(csld, "spTree")) {
      ParseShapeTree(*ctx.pkg, media, extract_media_bytes, fonts_used, sp_tree, srels, slide.elements);
    }
  }
  if (auto tr = FindChildLocal(root, "transition")) {
    for (pugi::xml_node ch : tr.children()) {
      if (ch.type() != pugi::node_element) continue;
      const std::string_view tname = NodeLocalName(ch);
      if (tname == "fade") slide.transition = SlideTransitionEffect::Fade;
      else if (tname == "push") slide.transition = SlideTransitionEffect::Push;
      else if (tname == "wipe") slide.transition = SlideTransitionEffect::Wipe;
      else if (tname == "zoom") slide.transition = SlideTransitionEffect::Zoom;
      else continue;
      break;
    }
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
    } else if (lt.ends_with("/slidelayout")) {
      if (auto lxml = ctx.pkg->ReadXmlPart(rel.resolved_target); lxml.Succeeded()) {
        if (auto lc = FindChildLocal(lxml.Value().document_element(), "cSld")) {
          if (auto nm = AttrLocal(lc, "name")) slide.layout_name = std::string(*nm);
        }
      }
    }
  }
  return OfficeResult<Slide>::Success(std::move(slide));
}

} // namespace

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
