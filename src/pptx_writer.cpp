#include "internal/format_writers.h"
#include "internal/format_parsers.h"
#include "internal/opc.h"

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <optional>
#include <set>
#include <unordered_map>
#include <unordered_set>
#include <utility>

namespace huxerui::office::internal {

namespace {

std::string CommentTimestamp() {
  using namespace std::chrono;
  const auto now = floor<seconds>(system_clock::now());
  const auto date = floor<days>(now);
  const year_month_day ymd(date);
  const hh_mm_ss time(now - date);
  char buffer[32];
  std::snprintf(buffer, sizeof(buffer), "%04d-%02u-%02uT%02d:%02d:%02dZ", int(ymd.year()), unsigned(ymd.month()),
                unsigned(ymd.day()), int(time.hours().count()), int(time.minutes().count()), int(time.seconds().count()));
  return buffer;
}

const char* PptPrstGeomForShape(SlideShapeKind kind) {
  switch (kind) {
    case SlideShapeKind::RoundedRect: return "roundRect";
    case SlideShapeKind::Ellipse: return "ellipse";
    case SlideShapeKind::ArrowRight: return "rightArrow";
    case SlideShapeKind::Badge: return "snipRoundRect";
    case SlideShapeKind::Line: return "line";
    case SlideShapeKind::DoubleArrow: return "leftRightArrow";
    case SlideShapeKind::Connector: return "straightConnector1";
    case SlideShapeKind::Rectangle:
    case SlideShapeKind::None:
    default: return "rect";
  }
}

pugi::xml_document BuildChartSpaceXml(const OfficeChart& ch) {
  pugi::xml_document chdoc;
  AddXmlDecl(chdoc);
  auto cs = chdoc.append_child("c:chartSpace");
  cs.append_attribute("xmlns:c") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  cs.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
  cs.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  if (ch.style_index) cs.append_child("c:style").append_attribute("val") = *ch.style_index;
  auto cnode = cs.append_child("c:chart");
  if (!ch.title.empty()) {
    auto title_p = cnode.append_child("c:title").append_child("c:tx").append_child("c:rich");
    title_p.append_child("a:bodyPr");
    title_p.append_child("a:lstStyle");
    title_p.append_child("a:p").append_child("a:r").append_child("a:t").text().set(ch.title.c_str());
  }
  auto plot = cnode.append_child("c:plotArea");
  plot.append_child("c:layout");
  pugi::xml_node chart_type_node;
  if (ch.kind == ChartKind::Pie) {
    chart_type_node = plot.append_child("c:pieChart");
    chart_type_node.append_child("c:varyColors").append_attribute("val") = "1";
  } else if (ch.kind == ChartKind::Line) {
    chart_type_node = plot.append_child("c:lineChart");
    chart_type_node.append_child("c:grouping").append_attribute("val") = "standard";
  } else {
    chart_type_node = plot.append_child("c:barChart");
    chart_type_node.append_child("c:barDir").append_attribute("val") = ch.horizontal_bars ? "bar" : "col";
    chart_type_node.append_child("c:grouping").append_attribute("val") =
        ch.stacked ? (ch.percent_stacked ? "percentStacked" : "stacked") : "clustered";
  }
  auto write_series = [&](std::size_t idx, const std::string& sname, const std::vector<double>& vals,
                          const std::string& rgb) {
    auto ser = chart_type_node.append_child("c:ser");
    ser.append_child("c:idx").append_attribute("val") = static_cast<unsigned long long>(idx);
    ser.append_child("c:order").append_attribute("val") = static_cast<unsigned long long>(idx);
    if (!sname.empty()) ser.append_child("c:tx").append_child("c:v").text().set(sname.c_str());
    if (rgb.size() == 6) {
      ser.append_child("c:spPr").append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") =
          rgb.c_str();
    }
    if (!ch.categories.empty()) {
      auto cache = ser.append_child("c:cat").append_child("c:strLit");
      cache.append_child("c:ptCount").append_attribute("val") = static_cast<unsigned long long>(ch.categories.size());
      for (std::size_t k = 0; k < ch.categories.size(); ++k) {
        auto pt = cache.append_child("c:pt");
        pt.append_attribute("idx") = static_cast<unsigned long long>(k);
        pt.append_child("c:v").text().set(ch.categories[k].c_str());
      }
    }
    auto val_cache = ser.append_child("c:val").append_child("c:numLit");
    val_cache.append_child("c:ptCount").append_attribute("val") = static_cast<unsigned long long>(vals.size());
    for (std::size_t k = 0; k < vals.size(); ++k) {
      auto pt = val_cache.append_child("c:pt");
      pt.append_attribute("idx") = static_cast<unsigned long long>(k);
      char vbuf[64];
      std::snprintf(vbuf, sizeof(vbuf), "%.12g", vals[k]);
      pt.append_child("c:v").text().set(vbuf);
    }
  };
  write_series(0, ch.series_name, ch.values, ch.accent_rgb);
  for (std::size_t es = 0; es < ch.extra_series.size(); ++es) {
    write_series(es + 1, ch.extra_series[es].name, ch.extra_series[es].values, ch.extra_series[es].color_rgb);
  }
  chart_type_node.append_child("c:dLbls").append_child("c:showVal").append_attribute("val") =
      ch.show_data_labels ? "1" : "0";
  if (ch.kind != ChartKind::Pie) {
    chart_type_node.append_child("c:axId").append_attribute("val") = "1";
    chart_type_node.append_child("c:axId").append_attribute("val") = "2";
    auto cax = plot.append_child("c:catAx");
    cax.append_child("c:axId").append_attribute("val") = "1";
    cax.append_child("c:scaling").append_child("c:orientation").append_attribute("val") = "minMax";
    cax.append_child("c:axPos").append_attribute("val") = "b";
    cax.append_child("c:crossAx").append_attribute("val") = "2";
    auto vax = plot.append_child("c:valAx");
    vax.append_child("c:axId").append_attribute("val") = "2";
    vax.append_child("c:scaling").append_child("c:orientation").append_attribute("val") = "minMax";
    vax.append_child("c:axPos").append_attribute("val") = "l";
    vax.append_child("c:crossAx").append_attribute("val") = "1";
  }
  if (ch.show_legend) {
    cnode.append_child("c:legend").append_child("c:legendPos").append_attribute("val") = "b";
  }
  return chdoc;
}

void EmitDrawingXfrm(pugi::xml_node parent, double x_pt, double y_pt, double w_pt, double h_pt,
                     double rotation_deg, bool use_p_prefix = false, const SlideElement* element = nullptr) {
  auto xfrm = parent.append_child(use_p_prefix ? "p:xfrm" : "a:xfrm");
  if (element && element->flip_horizontal) xfrm.append_attribute("flipH") = "1";
  if (element && element->flip_vertical) xfrm.append_attribute("flipV") = "1";
  if (std::fabs(rotation_deg) > 0.01) {
    xfrm.append_attribute("rot") = static_cast<long long>(std::llround(rotation_deg * 60000.0));
  }
  auto off = xfrm.append_child("a:off");
  off.append_attribute("x") = static_cast<long long>(std::llround(x_pt * 12700.0));
  off.append_attribute("y") = static_cast<long long>(std::llround(y_pt * 12700.0));
  auto ext = xfrm.append_child("a:ext");
  ext.append_attribute("cx") = static_cast<long long>(std::llround(std::max(0.0, w_pt) * 12700.0));
  ext.append_attribute("cy") = static_cast<long long>(std::llround(std::max(0.0, h_pt) * 12700.0));
}

void EmitDrawingParagraphs(pugi::xml_node tx_body, const SlideElement& el) {
  auto body = tx_body.append_child("a:bodyPr");
  if (el.text_frame) {
    const auto& frame = *el.text_frame;
    body.append_attribute("lIns") = std::llround(frame.insets.left * 12700);
    body.append_attribute("rIns") = std::llround(frame.insets.right * 12700);
    body.append_attribute("tIns") = std::llround(frame.insets.top * 12700);
    body.append_attribute("bIns") = std::llround(frame.insets.bottom * 12700);
    body.append_attribute("anchor") = frame.anchor == TableVerticalAlign::Center ? "ctr" :
                                      frame.anchor == TableVerticalAlign::Bottom ? "b" : "t";
    if (frame.rotation_deg) body.append_attribute("vert") = frame.rotation_deg > 0 ? "vert" : "vert270";
    if (!frame.wrap) body.append_attribute("wrap") = "none";
    if (frame.font_scale != 1) {
      body.append_child("a:normAutofit").append_attribute("fontScale") = std::llround(frame.font_scale * 100000);
    }
  }
  tx_body.append_child("a:lstStyle");
  const std::string el_text_rgb = NormalizeRgb6(el.text_rgb);
  if (el.paragraphs.empty()) {
    tx_body.append_child("a:p").append_child("a:endParaRPr").append_attribute("lang") = "en-US";
    return;
  }
  for (const auto& p : el.paragraphs) {
    auto ap = tx_body.append_child("a:p");
    const ParagraphAlign eff_align = (p.align != ParagraphAlign::Default) ? p.align : el.align;
    {
      auto ppr = ap.append_child("a:pPr");
      if (eff_align == ParagraphAlign::Left) ppr.append_attribute("algn") = "l";
      else if (eff_align == ParagraphAlign::Center) ppr.append_attribute("algn") = "ctr";
      else if (eff_align == ParagraphAlign::Right) ppr.append_attribute("algn") = "r";
      else if (eff_align == ParagraphAlign::Justify) ppr.append_attribute("algn") = "just";
      if (p.indent_left_pt) ppr.append_attribute("marL") = std::llround(p.indent_left_pt * 12700);
      if (p.indent_right_pt) ppr.append_attribute("marR") = std::llround(p.indent_right_pt * 12700);
      if (p.first_line_indent_pt) ppr.append_attribute("indent") = std::llround(p.first_line_indent_pt * 12700);
      auto emit_spacing = [&](const char* name, double points) {
        ppr.append_child(name).append_child("a:spcPts").append_attribute("val") = std::llround(points * 100);
      };
      if (p.line_height.rule == LineHeightRule::Exact) emit_spacing("a:lnSpc", p.line_height.points);
      else if (p.line_spacing != 1.0) {
        ppr.append_child("a:lnSpc").append_child("a:spcPct").append_attribute("val") = std::llround(p.line_spacing * 100000);
      }
      if (p.space_before_pt) emit_spacing("a:spcBef", p.space_before_pt);
      if (p.space_after_pt) emit_spacing("a:spcAft", p.space_after_pt);
      if (p.list.has_value()) {
        ppr.append_attribute("lvl") = p.list->level;
        if (p.list->is_ordered) ppr.append_child("a:buAutoNum").append_attribute("type") = "arabicPeriod";
        else ppr.append_child("a:buChar").append_attribute("char") = "\xE2\x80\xA2";
      }
    }
    if (p.runs.empty()) {
      ap.append_child("a:endParaRPr").append_attribute("lang") = "en-US";
      continue;
    }
    for (const auto& run : p.runs) {
      auto ar = ap.append_child("a:r");
      auto rpr = ar.append_child("a:rPr");
      rpr.append_attribute("lang") = "en-US";
      if (run.bold) rpr.append_attribute("b") = "1";
      if (run.italic) rpr.append_attribute("i") = "1";
      if (run.underline) rpr.append_attribute("u") = "sng";
      if (run.strikethrough) rpr.append_attribute("strike") = "sngStrike";
      const std::optional<double> sz = run.font_size_pt.has_value() ? run.font_size_pt : el.font_size_pt;
      if (sz.has_value() && *sz > 0.0) {
        rpr.append_attribute("sz") = static_cast<long long>(std::llround(*sz * 100.0));
      }
      const std::string rcol = !run.color_rgb.empty() ? NormalizeRgb6(run.color_rgb) : el_text_rgb;
      if (!rcol.empty()) {
        rpr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = rcol.c_str();
      }
      if (!run.font_family.empty()) {
        rpr.append_child("a:latin").append_attribute("typeface") = run.font_family.c_str();
      }
      ar.append_child("a:t").text().set(run.text.c_str());
    }
  }
}

} // namespace

OfficeResult<Bytes> SerializePptx(const OfficeDocument& doc, const WriteOptions& opts) {
  const Presentation* pres = doc.AsPresentation();
  if (!pres || pres->slides.empty()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document must contain at least one Slide", {}, std::nullopt});
  }

  std::vector<ZipWriteEntry> entries;
  pugi::xml_document ct;
  AddXmlDecl(ct);
  auto troot = ct.append_child("Types");
  troot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/content-types";
  std::unordered_map<std::string, bool> registered_exts;
  auto add_def = [&](const std::string& ext, const char* mime) {
    if (registered_exts.count(ext)) return;
    registered_exts[ext] = true;
    auto d = troot.append_child("Default");
    d.append_attribute("Extension") = ext.c_str();
    d.append_attribute("ContentType") = mime;
  };
  auto add_ovr = [&](const std::string& part, const char* mime) {
    auto o = troot.append_child("Override");
    o.append_attribute("PartName") = part.c_str();
    o.append_attribute("ContentType") = mime;
  };
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");

  const auto* source = PackageImpl::Source(doc);
  std::vector<std::string> masters;
  std::string notes_master;
  std::string handout_master;
  std::string theme_part;
  std::set<std::string> parts;
  std::string default_layout = "ppt/slideLayouts/slideLayout1.xml";
  if (source && std::any_of(pres->slides.begin(), pres->slides.end(), [](const Slide& s) {
        return !s.layout_part.empty();
      })) {
    for (const auto& [id, rel] : source->LoadRelationships(source->MainPartPath())) {
      if (rel.is_external) continue;
      const auto& part = rel.resolved_target;
      if (rel.type.ends_with("/slideMaster") && part.starts_with("ppt/slideMasters/")) masters.push_back(part);
      if (rel.type.ends_with("/notesMaster") && part.starts_with("ppt/notesMasters/")) notes_master = part;
      if (rel.type.ends_with("/handoutMaster") && part.starts_with("ppt/handoutMasters/")) handout_master = part;
      if (rel.type.ends_with("/theme") && part.starts_with("ppt/theme/")) theme_part = part;
    }
    std::sort(masters.begin(), masters.end());
  }
  std::unordered_set<const SlideElement*> retained_charts;
  const bool native = !masters.empty();
  if (native) {
    std::vector<std::string> pending = masters;
    for (const auto& part : {notes_master, handout_master, theme_part}) {
      if (!part.empty()) pending.push_back(part);
    }
    if (source->Store().FindEntry("ppt/tableStyles.xml")) pending.emplace_back("ppt/tableStyles.xml");
    for (const auto& slide : pres->slides) {
      auto collect = [&](auto&& self, const SlideElement& el) -> void {
        if (MatchesSourceChart(*source, slide, el)) {
          retained_charts.insert(&el);
          pending.push_back(el.source_chart_part);
        }
        for (const auto& child : el.children) self(self, child);
      };
      for (const auto& el : slide.elements) collect(collect, el);
    }
    for (std::size_t i = 0; i < pending.size(); ++i) {
      const std::string part = pending[i];
      if (!parts.insert(part).second) continue;
      const auto& store = source->Store();
      auto copy_part = [&](const ZipEntryMeta& entry) -> OfficeResult<void> {
        auto bytes = store.ReadEntry(entry, source->Options().max_part_bytes);
        if (!bytes.Succeeded()) return OfficeResult<void>::Failure(std::move(bytes.Error()));
        entries.push_back({entry.normalized_name, std::move(bytes.Value()), opts.compress});
        return OfficeResult<void>::Success();
      };
      auto entry = store.FindEntry(part);
      if (!entry) continue;
      auto copied = copy_part(*entry);
      if (!copied.Succeeded()) return OfficeResult<Bytes>::Failure(std::move(copied.Error()));
      add_ovr("/" + part, source->ContentTypeForPart(part).c_str());
      if (part.starts_with("ppt/media/") || part.starts_with("ppt/embeddings/")) continue;
      auto slash = part.rfind('/') + 1;
      auto rels = part.substr(0, slash) + "_rels/" + part.substr(slash) + ".rels";
      if (auto links = store.FindEntry(rels)) {
        auto result = copy_part(*links);
        if (!result.Succeeded()) return OfficeResult<Bytes>::Failure(std::move(result.Error()));
        for (const auto& [id, rel] : source->LoadRelationships(part)) {
          if (rel.is_external) continue;
          const auto& target = rel.resolved_target;
          if (target.starts_with("ppt/slideLayouts/") || target.starts_with("ppt/theme/") ||
              (target.starts_with("ppt/media/") && rel.type.ends_with("/image")) ||
              (part.starts_with("ppt/charts/") && target.starts_with("ppt/embeddings/") && rel.type.ends_with("/package")) ||
              (target.starts_with("ppt/charts/") && (rel.type.ends_with("/chartStyle") ||
                                                     rel.type.ends_with("/chartColorStyle")))) {
            pending.push_back(target);
          }
        }
      }
    }
    if (!parts.contains(default_layout)) {
      for (const auto& part : parts) {
        if (part.starts_with("ppt/slideLayouts/")) { default_layout = part; break; }
      }
    }
  } else {
    masters.emplace_back("ppt/slideMasters/slideMaster1.xml");
    add_ovr("/ppt/slideMasters/slideMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml");
    add_ovr("/ppt/slideLayouts/slideLayout1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml");
    add_ovr("/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
    const char* kThemeXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"HuxerUI\">"
        "<a:themeElements>"
        "<a:clrScheme name=\"Office\">"
        "<a:dk1><a:srgbClr val=\"1F2328\"/></a:dk1><a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1>"
        "<a:dk2><a:srgbClr val=\"2B579A\"/></a:dk2><a:lt2><a:srgbClr val=\"F3F4F6\"/></a:lt2>"
        "<a:accent1><a:srgbClr val=\"D24726\"/></a:accent1><a:accent2><a:srgbClr val=\"2B579A\"/></a:accent2>"
        "<a:accent3><a:srgbClr val=\"217346\"/></a:accent3><a:accent4><a:srgbClr val=\"F59E0B\"/></a:accent4>"
        "<a:accent5><a:srgbClr val=\"6366F1\"/></a:accent5><a:accent6><a:srgbClr val=\"14B8A6\"/></a:accent6>"
        "<a:hlink><a:srgbClr val=\"1A73E8\"/></a:hlink><a:folHlink><a:srgbClr val=\"7C3AED\"/></a:folHlink>"
        "</a:clrScheme>"
        "<a:fontScheme name=\"Office\">"
        "<a:majorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"Microsoft YaHei\"/><a:cs typeface=\"Calibri\"/></a:majorFont>"
        "<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"Microsoft YaHei\"/><a:cs typeface=\"Calibri\"/></a:minorFont>"
        "</a:fontScheme>"
        "<a:fmtScheme name=\"Office\">"
        "<a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>"
        "<a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>"
        "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
        "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst>"
        "</a:fmtScheme>"
        "</a:themeElements>"
        "</a:theme>";
    entries.push_back(ZipWriteEntry{
        .path = "ppt/theme/theme1.xml",
        .data = StrToBytes(kThemeXml),
        .compress = opts.compress,
    });

    pugi::xml_document mdoc;
    AddXmlDecl(mdoc);
    auto mroot = mdoc.append_child("p:sldMaster");
    mroot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
    mroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    mroot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
    auto mcsld = mroot.append_child("p:cSld");
    const std::string mbg = NormalizeRgb6(pres->master.background_rgb);
    auto mbgpr = mcsld.append_child("p:bg").append_child("p:bgPr");
    mbgpr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") =
        mbg.empty() ? "FFFFFF" : mbg.c_str();
    mbgpr.append_child("a:effectLst");
    auto mtree = mcsld.append_child("p:spTree");
    auto mnv = mtree.append_child("p:nvGrpSpPr");
    auto mcnv = mnv.append_child("p:cNvPr");
    mcnv.append_attribute("id") = "1";
    mcnv.append_attribute("name") = "SlideMaster";
    std::string mmeta = std::string("slideNum=") + (pres->master.show_slide_number ? "1" : "0") + ";";
    if (const std::string macc = NormalizeRgb6(pres->master.accent_rgb); !macc.empty()) mmeta += "accent=" + macc + ";";
    if (!pres->master.background_rgb.empty() && !mbg.empty()) mmeta += "bg=" + mbg + ";";
    if (!pres->master.font_family.empty()) mmeta += "font=" + pres->master.font_family + ";";
    if (!pres->master.logo_text.empty()) mmeta += "logo=" + pres->master.logo_text + ";";
    if (!pres->master.header_text.empty()) mmeta += "header=" + pres->master.header_text + ";";
    if (!pres->master.footer_text.empty()) mmeta += "footer=" + pres->master.footer_text + ";";
    mcnv.append_attribute("descr") = mmeta.c_str();
    mnv.append_child("p:cNvGrpSpPr");
    mnv.append_child("p:nvPr");
    mtree.append_child("p:grpSpPr");
    auto cmap = mroot.append_child("p:clrMap");
    cmap.append_attribute("bg1") = "lt1"; cmap.append_attribute("tx1") = "dk1";
    cmap.append_attribute("bg2") = "lt2"; cmap.append_attribute("tx2") = "dk2";
    cmap.append_attribute("accent1") = "accent1"; cmap.append_attribute("accent2") = "accent2";
    cmap.append_attribute("accent3") = "accent3"; cmap.append_attribute("accent4") = "accent4";
    cmap.append_attribute("accent5") = "accent5"; cmap.append_attribute("accent6") = "accent6";
    cmap.append_attribute("hlink") = "hlink"; cmap.append_attribute("folHlink") = "folHlink";
    auto lid = mroot.append_child("p:sldLayoutIdLst").append_child("p:sldLayoutId");
    lid.append_attribute("id") = "2147483649";
    lid.append_attribute("r:id") = "rId1";
    entries.push_back(MakeXmlEntry("ppt/slideMasters/slideMaster1.xml", mdoc, opts.compress));

    const char* kMasterRels =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>"
        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"../theme/theme1.xml\"/>"
        "</Relationships>";
    entries.push_back(ZipWriteEntry{
        .path = "ppt/slideMasters/_rels/slideMaster1.xml.rels",
        .data = StrToBytes(kMasterRels),
        .compress = opts.compress,
    });

    const char* kLayoutXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<p:sldLayout xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" type=\"blank\">"
        "<p:cSld name=\"Blank\"><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
        "<p:grpSpPr/></p:spTree></p:cSld>"
        "</p:sldLayout>";
    entries.push_back(ZipWriteEntry{
        .path = "ppt/slideLayouts/slideLayout1.xml",
        .data = StrToBytes(kLayoutXml),
        .compress = opts.compress,
    });

    const char* kLayoutRels =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/>"
        "</Relationships>";
    entries.push_back(ZipWriteEntry{
        .path = "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
        .data = StrToBytes(kLayoutRels),
        .compress = opts.compress,
    });
  }

  pugi::xml_document pdoc;
  AddXmlDecl(pdoc);
  auto proot = pdoc.append_child("p:presentation");
  proot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
  proot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
  proot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  auto sm_list = proot.append_child("p:sldMasterIdLst");
  if (parts.contains(notes_master)) {
    proot.append_child("p:notesMasterIdLst").append_child("p:notesMasterId").append_attribute("r:id") = "rNotesMaster";
  }
  if (parts.contains(handout_master)) {
    proot.append_child("p:handoutMasterIdLst").append_child("p:handoutMasterId").append_attribute("r:id") = "rHandoutMaster";
  }
  auto sld_list = proot.append_child("p:sldIdLst");

  pugi::xml_document prels;
  AddXmlDecl(prels);
  auto pr = prels.append_child("Relationships");
  pr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  for (std::size_t i = 0; i < masters.size(); ++i) {
    const std::string id = "rMaster" + std::to_string(i + 1);
    auto sm_id = sm_list.append_child("p:sldMasterId");
    sm_id.append_attribute("id") = 2147483648ULL + i;
    sm_id.append_attribute("r:id") = id.c_str();
    auto mr = pr.append_child("Relationship");
    mr.append_attribute("Id") = id.c_str();
    mr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
    mr.append_attribute("Target") = masters[i].substr(4).c_str();
  }

  auto link_part = [&](const char* id, const char* type, const std::string& target) {
    if (!parts.contains(target)) return;
    auto rel = pr.append_child("Relationship");
    rel.append_attribute("Id") = id;
    rel.append_attribute("Type") = (std::string("http://schemas.openxmlformats.org/officeDocument/2006/relationships/") + type).c_str();
    rel.append_attribute("Target") = target.substr(4).c_str();
  };
  link_part("rTableStyles", "tableStyles", "ppt/tableStyles.xml");
  link_part("rNotesMaster", "notesMaster", notes_master);
  link_part("rHandoutMaster", "handoutMaster", handout_master);
  link_part("rTheme", "theme", theme_part);

  // Track emitted media binaries to deduplicate across slides
  std::unordered_map<std::string, std::string> media_part_map;
  std::size_t next_media_idx = 1;
  auto ensure_ppt_media = [&](const std::string& media_id) -> OfficeResult<std::string> {
    if (auto it = media_part_map.find(media_id); it != media_part_map.end()) return OfficeResult<std::string>::Success(it->second);
    const MediaAsset* asset = doc.FindMedia(media_id);
    auto bytes = PackageImpl::ReadMedia(doc, media_id);
    if (!bytes.Succeeded()) return OfficeResult<std::string>::Failure(std::move(bytes.Error()));
    if (parts.contains(asset->part_path) && source) {
      const auto* entry = source->Store().FindEntry(asset->part_path);
      if (entry) {
        auto original = source->Store().ReadEntry(*entry, source->Options().max_part_bytes);
        if (original.Succeeded() && original.Value() == bytes.Value()) {
          media_part_map.emplace(media_id, asset->part_path);
          return OfficeResult<std::string>::Success(asset->part_path);
        }
      }
    }
    const std::string ext = MediaExtFromMimeOrPath(*asset);
    add_def(ext, MimeForImageExt(ext));
    std::string part;
    do {
      part = "ppt/media/image" + std::to_string(next_media_idx++) + "." + ext;
    } while (parts.contains(part));
    entries.push_back(ZipWriteEntry{
        .path = part,
        .data = std::move(bytes.Value()),
        .compress = false,
    });
    media_part_map.emplace(media_id, part);
    return OfficeResult<std::string>::Success(part);
  };

  const bool threaded = std::any_of(pres->slides.begin(), pres->slides.end(), [](const Slide& slide) {
    return std::any_of(slide.comments.begin(), slide.comments.end(), [](const OfficeComment& comment) {
      return comment.resolved || !comment.replies.empty();
    });
  });
  VideoParts videos{doc, entries, troot};
  CommentAuthors authors(true);
  bool any_comments = false;
  std::size_t next_ppt_chart = 1;

  for (std::size_t i = 0; i < pres->slides.size(); ++i) {
    const auto& slide = pres->slides[i];
    const std::string num = std::to_string(i + 1);
    const std::string rid = "rId" + num;
    const std::string spath = "ppt/slides/slide" + num + ".xml";
    add_ovr("/" + spath, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml");

    auto sid = sld_list.append_child("p:sldId");
    sid.append_attribute("id") = static_cast<unsigned long long>(256 + i);
    sid.append_attribute("r:id") = rid.c_str();

    auto r = pr.append_child("Relationship");
    r.append_attribute("Id") = rid.c_str();
    r.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
    r.append_attribute("Target") = ("slides/slide" + num + ".xml").c_str();

    pugi::xml_document srels;
    AddXmlDecl(srels);
    auto sr = srels.append_child("Relationships");
    sr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
    {
      auto lr = sr.append_child("Relationship");
      lr.append_attribute("Id") = "rLayout";
      lr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
      const auto& layout = parts.contains(slide.layout_part) ? slide.layout_part : default_layout;
      lr.append_attribute("Target") = ("../" + layout.substr(4)).c_str();
    }
    std::uint32_t next_srel = 1;

    pugi::xml_document sdoc;
    AddXmlDecl(sdoc);
    auto sroot = sdoc.append_child("p:sld");
    sroot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
    sroot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
    sroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    if (slide.hidden) sroot.append_attribute("show") = "0";

    auto csld = sroot.append_child("p:cSld");
    if (const std::string bg_rgb = NormalizeRgb6(slide.background_rgb); !bg_rgb.empty()) {
      auto bgpr = csld.append_child("p:bg").append_child("p:bgPr");
      bgpr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = bg_rgb.c_str();
      bgpr.append_child("a:effectLst");
    }

    auto tree = csld.append_child("p:spTree");
    auto nvgrp = tree.append_child("p:nvGrpSpPr");
    auto gcnv = nvgrp.append_child("p:cNvPr");
    gcnv.append_attribute("id") = "1";
    gcnv.append_attribute("name") = "";
    nvgrp.append_child("p:cNvGrpSpPr");
    nvgrp.append_child("p:nvPr");
    tree.append_child("p:grpSpPr");

    std::size_t shape_id = 2;
    bool has_title_el = false;
    for (const auto& el : slide.elements) {
      if (el.kind == SlideElementKind::Title) { has_title_el = true; break; }
    }
    if (!has_title_el && !slide.title.empty()) {
      auto sp = tree.append_child("p:sp");
      auto nv = sp.append_child("p:nvSpPr");
      auto cnv = nv.append_child("p:cNvPr");
      cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
      cnv.append_attribute("name") = "Title";
      nv.append_child("p:cNvSpPr");
      nv.append_child("p:nvPr").append_child("p:ph").append_attribute("type") = "title";
      auto sp_pr = sp.append_child("p:spPr");
      EmitDrawingXfrm(sp_pr, 56.0, 32.0, pres->slide_width_pt - 112.0, 64.0, 0.0);
      sp_pr.append_child("a:prstGeom").append_attribute("prst") = "rect";
      auto txb = sp.append_child("p:txBody");
      txb.append_child("a:bodyPr");
      txb.append_child("a:lstStyle");
      txb.append_child("a:p").append_child("a:r").append_child("a:t").text().set(slide.title.c_str());
    }

    auto emit_placeholder = [](pugi::xml_node nv, const SlideElement& el) {
      auto props = nv.append_child("p:nvPr");
      std::string type = el.placeholder_type;
      if (type.empty()) {
        if (el.kind == SlideElementKind::Title) type = "title";
        else if (el.kind == SlideElementKind::Subtitle) type = "subTitle";
        else if (el.kind == SlideElementKind::Body) type = "body";
      }
      if (type.empty()) return;
      auto ph = props.append_child("p:ph");
      ph.append_attribute("type") = type.c_str();
      if (el.placeholder_index) ph.append_attribute("idx") = *el.placeholder_index;
    };
    auto emit_element = [&](auto&& self, pugi::xml_node parent, const SlideElement& el) -> OfficeResult<void> {
      const double ex = el.x_pt;
      const double ey = el.y_pt;
      const bool positioned = el.width_pt > 0 || el.height_pt > 0;
      const double ew = positioned ? el.width_pt : 320.0;
      const double eh = positioned ? el.height_pt : 80.0;

      if (el.kind == SlideElementKind::Group) {
        auto group = parent.append_child("p:grpSp");
        auto nv = group.append_child("p:nvGrpSpPr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = el.name.empty() ? "Group" : el.name.c_str();
        nv.append_child("p:cNvGrpSpPr");
        emit_placeholder(nv, el);
        auto props = group.append_child("p:grpSpPr");
        EmitDrawingXfrm(props, ex, ey, ew, eh, el.rotation_deg, false, &el);
        auto xfrm = props.child("a:xfrm");
        auto origin = xfrm.append_child("a:chOff");
        origin.append_attribute("x") = std::llround(el.child_x_pt * 12700);
        origin.append_attribute("y") = std::llround(el.child_y_pt * 12700);
        auto extent = xfrm.append_child("a:chExt");
        extent.append_attribute("cx") = std::llround((el.child_width_pt > 0 ? el.child_width_pt : ew) * 12700);
        extent.append_attribute("cy") = std::llround((el.child_height_pt > 0 ? el.child_height_pt : eh) * 12700);
        for (const auto& child : el.children) {
          auto result = self(self, group, child);
          if (!result.Succeeded()) return result;
        }
      } else if (el.kind == SlideElementKind::Table && el.table.has_value()) {
        auto gf = parent.append_child("p:graphicFrame");
        auto nv = gf.append_child("p:nvGraphicFramePr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = el.name.empty() ? "Table" : el.name.c_str();
        nv.append_child("p:cNvGraphicFramePr");
        emit_placeholder(nv, el);
        EmitDrawingXfrm(gf, ex, ey, ew, eh, el.rotation_deg, true, &el);
        auto gd = gf.append_child("a:graphic").append_child("a:graphicData");
        gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/table";
        auto tbl = gd.append_child("a:tbl");
        const auto& table = *el.table;
        auto props = tbl.append_child("a:tblPr");
        if (!table.rows.empty() && table.rows.front().is_header_row) props.append_attribute("firstRow") = "1";
        if (table.banded_rows) props.append_attribute("bandRow") = "1";
        if (!table.style_id.empty()) props.append_child("a:tableStyleId").text().set(table.style_id.c_str());
        const std::size_t col_cnt = std::max<std::size_t>(1, table.ColCount());
        auto tgrid = tbl.append_child("a:tblGrid");
        for (std::size_t c = 0; c < col_cnt; ++c) {
          double w = c < table.col_widths_pt.size() ? table.col_widths_pt[c] : 0;
          if (w <= 0) w = ew / col_cnt;
          tgrid.append_child("a:gridCol").append_attribute("w") = std::llround(w * 12700);
        }
        for (const auto& row : table.rows) {
          auto tr = tbl.append_child("a:tr");
          double h = row.min_height_pt > 0 || native ? row.min_height_pt : eh / table.rows.size();
          tr.append_attribute("h") = std::llround(h * 12700);
          for (const auto& cell : row.cells) {
            auto tc = tr.append_child("a:tc");
            if (cell.col_span > 1) tc.append_attribute("gridSpan") = cell.col_span;
            if (cell.row_span > 1) tc.append_attribute("rowSpan") = cell.row_span;
            if (cell.is_merged_continuation) tc.append_attribute("hMerge") = "1";
            auto txb = tc.append_child("a:txBody");
            SlideElement contents;
            contents.paragraphs = cell.paragraphs;
            contents.align = cell.align;
            EmitDrawingParagraphs(txb, contents);
            auto tc_pr = tc.append_child("a:tcPr");
            tc_pr.append_attribute("anchor") = cell.vertical_align == TableVerticalAlign::Center ? "ctr" :
                                               cell.vertical_align == TableVerticalAlign::Bottom ? "b" : "t";
            if (cell.margins) {
              tc_pr.append_attribute("marL") = std::llround(cell.margins->left * 12700);
              tc_pr.append_attribute("marR") = std::llround(cell.margins->right * 12700);
              tc_pr.append_attribute("marT") = std::llround(cell.margins->top * 12700);
              tc_pr.append_attribute("marB") = std::llround(cell.margins->bottom * 12700);
            }
            if (const std::string crgb = NormalizeRgb6(cell.background_rgb); !crgb.empty()) {
              tc_pr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = crgb.c_str();
            }
          }
        }
      } else if (el.kind == SlideElementKind::Chart && el.chart.has_value()) {
        std::string cpath = el.source_chart_part;
        if (!retained_charts.contains(&el)) {
          do {
            cpath = "ppt/charts/chart" + std::to_string(next_ppt_chart++) + ".xml";
          } while (parts.contains(cpath));
          add_ovr("/" + cpath, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
          entries.push_back(MakeXmlEntry(cpath, BuildChartSpaceXml(*el.chart), opts.compress));
        }
        const std::string crid = "rChart" + std::to_string(next_srel++);
        auto cr = sr.append_child("Relationship");
        cr.append_attribute("Id") = crid.c_str();
        cr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
        cr.append_attribute("Target") = ("../" + cpath.substr(4)).c_str();

        auto gf = parent.append_child("p:graphicFrame");
        auto nv = gf.append_child("p:nvGraphicFramePr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = el.name.empty() ? "Chart" : el.name.c_str();
        if (!el.group_id.empty()) cnv.append_attribute("descr") = ("group=" + el.group_id).c_str();
        nv.append_child("p:cNvGraphicFramePr");
        emit_placeholder(nv, el);
        EmitDrawingXfrm(gf, ex, ey, ew, eh, el.rotation_deg, true, &el);
        auto gd = gf.append_child("a:graphic").append_child("a:graphicData");
        gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        auto chref = gd.append_child("c:chart");
        chref.append_attribute("xmlns:c") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        chref.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        chref.append_attribute("r:id") = crid.c_str();
      } else if (el.kind == SlideElementKind::Video && el.video) {
        const auto& video = *el.video;
        auto pic = parent.append_child("p:pic");
        auto nv = pic.append_child("p:nvPicPr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = video.title.empty() ? el.name.c_str() : video.title.c_str();
        auto action = cnv.append_child("a:hlinkClick");
        action.append_attribute("r:id") = "";
        action.append_attribute("action") = "ppaction://media";
        nv.append_child("p:cNvPicPr");
        auto props = nv.append_child("p:nvPr");
        auto target = video.source_path;
        if (!video.media_id.empty()) {
          auto part = videos.Add(video, "ppt");
          if (!part.Succeeded()) return OfficeResult<void>::Failure(std::move(part.Error()));
          target = "../" + part.Value();
        }
        auto link = [&](const char* type) {
          auto rel = sr.append_child("Relationship");
          auto id = "rVideo" + std::to_string(next_srel++);
          rel.append_attribute("Id") = id.c_str();
          rel.append_attribute("Type") = type;
          rel.append_attribute("Target") = target.c_str();
          if (video.media_id.empty()) rel.append_attribute("TargetMode") = "External";
          return id;
        };
        if (!target.empty()) props.append_child("a:videoFile").append_attribute("r:link") = link(kVideoRelationship).c_str();
        auto extensions = props.append_child("p:extLst");
        if (!video.media_id.empty()) {
          auto ext = extensions.append_child("p:ext");
          ext.append_attribute("uri") = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}";
          auto media = ext.append_child("p14:media");
          media.append_attribute("xmlns:p14") = "http://schemas.microsoft.com/office/powerpoint/2010/main";
          media.append_attribute("r:embed") = link("http://schemas.microsoft.com/office/2007/relationships/media").c_str();
        }
        auto ext = extensions.append_child("p:ext");
        ext.append_attribute("uri") = kVideoMetadata;
        auto meta = ext.append_child("hvo:video");
        meta.append_attribute("xmlns:hvo") = kVideoMetadata;
        meta.append_attribute("duration") = video.duration_text.c_str();
        meta.append_attribute("mime") = video.mime_type.c_str();
        auto fill = pic.append_child("p:blipFill");
        fill.append_child("a:blip");
        fill.append_child("a:stretch").append_child("a:fillRect");
        auto sp = pic.append_child("p:spPr");
        EmitDrawingXfrm(sp, ex, ey, ew, eh, el.rotation_deg, false, &el);
        sp.append_child("a:prstGeom").append_attribute("prst") = "rect";
      } else if (el.kind == SlideElementKind::Picture && !el.image_id.empty()) {
        auto media = ensure_ppt_media(el.image_id);
        if (!media.Succeeded()) return OfficeResult<void>::Failure(std::move(media.Error()));
        const auto& mpart = media.Value();
        if (!mpart.empty()) {
          const std::string img_rid = "rImg" + std::to_string(next_srel++);
          const std::string fname = mpart.substr(mpart.find_last_of('/') + 1);
          auto ir = sr.append_child("Relationship");
          ir.append_attribute("Id") = img_rid.c_str();
          ir.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
          ir.append_attribute("Target") = ("../media/" + fname).c_str();

          auto pic = parent.append_child("p:pic");
          auto nv = pic.append_child("p:nvPicPr");
          auto cnv = nv.append_child("p:cNvPr");
          cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
          cnv.append_attribute("name") = el.name.empty() ? "Picture" : el.name.c_str();
          if (!el.alt_text.empty()) cnv.append_attribute("descr") = el.alt_text.c_str();
          nv.append_child("p:cNvPicPr").append_child("a:picLocks").append_attribute("noChangeAspect") = "1";
          emit_placeholder(nv, el);

          auto bf = pic.append_child("p:blipFill");
          bf.append_child("a:blip").append_attribute("r:embed") = img_rid.c_str();
          if (el.crop != SlidePictureCrop{}) {
            auto crop = bf.append_child("a:srcRect");
            crop.append_attribute("l") = std::llround(el.crop.left * 100000);
            crop.append_attribute("r") = std::llround(el.crop.right * 100000);
            crop.append_attribute("t") = std::llround(el.crop.top * 100000);
            crop.append_attribute("b") = std::llround(el.crop.bottom * 100000);
          }
          bf.append_child("a:stretch").append_child("a:fillRect");

          auto sp_pr = pic.append_child("p:spPr");
          EmitDrawingXfrm(sp_pr, ex, ey, ew, eh, el.rotation_deg, false, &el);
          auto pg = sp_pr.append_child("a:prstGeom");
          pg.append_attribute("prst") = "rect";
          pg.append_child("a:avLst");
          if (!el.stroke_rgb.empty()) {
            auto line = sp_pr.append_child("a:ln");
            line.append_attribute("w") = "38100";
            line.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = el.stroke_rgb.c_str();
          }
          if (el.has_shadow) {
            auto shadow = sp_pr.append_child("a:effectLst").append_child("a:outerShdw");
            shadow.append_attribute("blurRad") = "50800";
            shadow.append_child("a:srgbClr").append_attribute("val") = "000000";
          }
        }
      } else if (!el.paragraphs.empty() || el.kind == SlideElementKind::Shape) {
        auto sp = parent.append_child("p:sp");
        auto nv = sp.append_child("p:nvSpPr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = el.name.empty() ? "Shape" : el.name.c_str();
        std::string meta_descr;
        if (!el.group_id.empty()) meta_descr += "group=" + el.group_id + ";";
        if (el.borderless) meta_descr += "borderless=1;";
        if (el.entrance_animation == EntranceAnimation::Appear) meta_descr += "anim=appear;";
        else if (el.entrance_animation == EntranceAnimation::Fade) meta_descr += "anim=fade;";
        else if (el.entrance_animation == EntranceAnimation::FlyIn) meta_descr += "anim=fly_in;";
        if (!meta_descr.empty()) cnv.append_attribute("descr") = meta_descr.c_str();
        auto cnv_sp = nv.append_child("p:cNvSpPr");
        if (el.kind == SlideElementKind::TextBox) cnv_sp.append_attribute("txBox") = "1";
        emit_placeholder(nv, el);

        auto sp_pr = sp.append_child("p:spPr");
        EmitDrawingXfrm(sp_pr, ex, ey, ew, eh, el.rotation_deg, false, &el);
        auto pg = sp_pr.append_child("a:prstGeom");
        pg.append_attribute("prst") = PptPrstGeomForShape(el.shape_kind);
        pg.append_child("a:avLst");
        const std::string frgb = NormalizeRgb6(el.fill_rgb);
        const std::string grgb = NormalizeRgb6(el.gradient_end_rgb);
        const int alpha_val = static_cast<int>(std::llround(std::clamp(el.opacity, 0.1, 1.0) * 100000.0));
        if (!frgb.empty() && !grgb.empty()) {
          auto gslst = sp_pr.append_child("a:gradFill").append_child("a:gsLst");
          auto gs0 = gslst.append_child("a:gs");
          gs0.append_attribute("pos") = "0";
          auto c0 = gs0.append_child("a:srgbClr");
          c0.append_attribute("val") = frgb.c_str();
          if (alpha_val < 99500) c0.append_child("a:alpha").append_attribute("val") = alpha_val;
          auto gs1 = gslst.append_child("a:gs");
          gs1.append_attribute("pos") = "100000";
          auto c1 = gs1.append_child("a:srgbClr");
          c1.append_attribute("val") = grgb.c_str();
          if (alpha_val < 99500) c1.append_child("a:alpha").append_attribute("val") = alpha_val;
        } else if (!frgb.empty()) {
          auto c0 = sp_pr.append_child("a:solidFill").append_child("a:srgbClr");
          c0.append_attribute("val") = frgb.c_str();
          if (alpha_val < 99500) c0.append_child("a:alpha").append_attribute("val") = alpha_val;
        } else {
          sp_pr.append_child("a:noFill");
        }
        if (const std::string srgb = NormalizeRgb6(el.stroke_rgb); !srgb.empty()) {
          auto ln = sp_pr.append_child("a:ln");
          ln.append_attribute("w") = "12700";
          ln.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = srgb.c_str();
          if (el.dashed_stroke) ln.append_child("a:prstDash").append_attribute("val") = "dash";
        }
        if (el.has_shadow) {
          auto sh = sp_pr.append_child("a:effectLst").append_child("a:outerShdw");
          sh.append_attribute("blurRad") = "50800";
          sh.append_attribute("dist") = "38100";
          sh.append_attribute("dir") = "2700000";
        }
        auto txb = sp.append_child("p:txBody");
        EmitDrawingParagraphs(txb, el);
      }
      return OfficeResult<void>::Success();
    };
    for (const auto& element : slide.elements) {
      auto result = emit_element(emit_element, tree, element);
      if (!result.Succeeded()) return OfficeResult<Bytes>::Failure(std::move(result.Error()));
    }

    // Slide transition
    if (slide.transition != SlideTransitionEffect::None) {
      auto tr = sroot.append_child("p:transition");
      tr.append_attribute("spd") = "med";
      if (slide.transition == SlideTransitionEffect::Fade) tr.append_child("p:fade");
      else if (slide.transition == SlideTransitionEffect::Push) tr.append_child("p:push").append_attribute("dir") = "l";
      else if (slide.transition == SlideTransitionEffect::Wipe) tr.append_child("p:wipe").append_attribute("dir") = "l";
      else if (slide.transition == SlideTransitionEffect::Zoom) tr.append_child("p:zoom").append_attribute("dir") = "in";
    }

    if (threaded && !slide.comments.empty()) {
      auto ext = sroot.append_child("p:extLst").append_child("p:ext");
      ext.append_attribute("uri") = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}";
      auto ref = ext.append_child("p188:commentRel");
      ref.append_attribute("xmlns:p188") = kSlideCommentsNs;
      ref.append_attribute("r:id") = "rComments";
    }
    entries.push_back(MakeXmlEntry(spath, sdoc, opts.compress));

    if (!slide.notes.empty()) {
      const std::string npath = "ppt/notesSlides/notesSlide" + num + ".xml";
      add_ovr("/" + npath, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml");
      auto nr = sr.append_child("Relationship");
      nr.append_attribute("Id") = "rNotes";
      nr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
      nr.append_attribute("Target") = ("../notesSlides/notesSlide" + num + ".xml").c_str();

      pugi::xml_document ndoc;
      AddXmlDecl(ndoc);
      auto nroot = ndoc.append_child("p:notes");
      nroot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
      nroot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
      auto sp = nroot.append_child("p:cSld").append_child("p:spTree").append_child("p:sp");
      auto nv = sp.append_child("p:nvSpPr");
      auto cnv = nv.append_child("p:cNvPr");
      cnv.append_attribute("id") = "2";
      cnv.append_attribute("name") = "Notes";
      nv.append_child("p:cNvSpPr");
      nv.append_child("p:nvPr").append_child("p:ph").append_attribute("type") = "body";
      auto txb = sp.append_child("p:txBody");
      txb.append_child("a:bodyPr");
      txb.append_child("a:lstStyle");
      for (const auto& p : slide.notes) {
        txb.append_child("a:p").append_child("a:r").append_child("a:t").text().set(p.PlainText().c_str());
      }
      entries.push_back(MakeXmlEntry(npath, ndoc, opts.compress));
      pugi::xml_document notes_rels;
      auto links = notes_rels.append_child("Relationships");
      links.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
      auto slide_link = links.append_child("Relationship");
      slide_link.append_attribute("Id") = "rSlide";
      slide_link.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
      slide_link.append_attribute("Target") = ("../slides/slide" + num + ".xml").c_str();
      if (parts.contains(notes_master)) {
        auto master_link = links.append_child("Relationship");
        master_link.append_attribute("Id") = "rNotesMaster";
        master_link.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster";
        master_link.append_attribute("Target") = ("../" + notes_master.substr(4)).c_str();
      }
      entries.push_back(MakeXmlEntry("ppt/notesSlides/_rels/notesSlide" + num + ".xml.rels", notes_rels, opts.compress));
    }

    if (threaded && !slide.comments.empty()) {
      const auto part = "comments/modernComment" + num + ".xml";
      add_ovr("/ppt/" + part, "application/vnd.ms-powerpoint.comments+xml");
      auto rel = sr.append_child("Relationship");
      rel.append_attribute("Id") = "rComments";
      rel.append_attribute("Type") = "http://schemas.microsoft.com/office/2018/10/relationships/comments";
      rel.append_attribute("Target") = ("../" + part).c_str();
      pugi::xml_document cdoc;
      AddXmlDecl(cdoc);
      auto root = cdoc.append_child("cmLst");
      root.append_attribute("xmlns") = kSlideCommentsNs;
      root.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
      for (const auto& comment : slide.comments) {
        const auto& author = authors.Id(comment.author);
        const auto date = comment.date.empty() ? CommentTimestamp() : comment.date;
        auto write = [&](pugi::xml_node node, const std::string& text) {
          node.append_attribute("id") = CommentGuid().c_str();
          node.append_attribute("authorId") = author.c_str();
          node.append_attribute("created") = date.c_str();
          auto body = node.append_child("txBody");
          body.append_child("a:bodyPr");
          body.append_child("a:p").append_child("a:r").append_child("a:t").text().set(text.c_str());
        };
        auto cm = root.append_child("cm");
        cm.append_attribute("status") = comment.resolved ? "resolved" : "active";
        cm.append_child("unknownAnchor");
        if (!comment.replies.empty()) {
          auto replies = cm.append_child("replyLst");
          for (const auto& reply : comment.replies) write(replies.append_child("reply"), reply);
        }
        write(cm, comment.text);
      }
      entries.push_back(MakeXmlEntry("ppt/" + part, cdoc, opts.compress));
    } else if (!slide.comments.empty()) {
      any_comments = true;
      const std::string cpath = "ppt/comments/comment" + num + ".xml";
      add_ovr("/" + cpath, "application/vnd.openxmlformats-officedocument.presentationml.comments+xml");
      auto cr = sr.append_child("Relationship");
      cr.append_attribute("Id") = "rComments";
      cr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
      cr.append_attribute("Target") = ("../comments/comment" + num + ".xml").c_str();

      pugi::xml_document cdoc;
      AddXmlDecl(cdoc);
      auto croot = cdoc.append_child("p:cmLst");
      croot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
      for (std::size_t ci = 0; ci < slide.comments.size(); ++ci) {
        auto cm = croot.append_child("p:cm");
        cm.append_attribute("authorId") = "0";
        cm.append_attribute("idx") = static_cast<unsigned long long>(ci + 1);
        if (!slide.comments[ci].date.empty()) cm.append_attribute("dt") = slide.comments[ci].date.c_str();
        cm.append_child("p:text").text().set(slide.comments[ci].text.c_str());
      }
      entries.push_back(MakeXmlEntry(cpath, cdoc, opts.compress));
    }

    entries.push_back(MakeXmlEntry("ppt/slides/_rels/slide" + num + ".xml.rels", srels, opts.compress));
  }

  if (!authors.ids.empty()) {
    add_ovr("/ppt/authors.xml", "application/vnd.ms-powerpoint.authors+xml");
    auto rel = pr.append_child("Relationship");
    rel.append_attribute("Id") = "rAuthors";
    rel.append_attribute("Type") = "http://schemas.microsoft.com/office/2018/10/relationships/authors";
    rel.append_attribute("Target") = "authors.xml";
    entries.push_back(MakeXmlEntry("ppt/authors.xml", authors.xml, opts.compress));
  }
  if (any_comments) {
    add_ovr("/ppt/commentAuthors.xml", "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml");
    const char* kAuthorsXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<p:cmAuthorLst xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">"
        "<p:cmAuthor id=\"0\" name=\"Reviewer\" initials=\"RV\" lastIdx=\"1\" clrIdx=\"0\"/>"
        "</p:cmAuthorLst>";
    entries.push_back(ZipWriteEntry{
        .path = "ppt/commentAuthors.xml",
        .data = StrToBytes(kAuthorsXml),
        .compress = opts.compress,
    });
  }

  auto sld_sz = proot.append_child("p:sldSz");
  sld_sz.append_attribute("cx") = static_cast<long long>(std::llround(pres->slide_width_pt * 12700.0));
  sld_sz.append_attribute("cy") = static_cast<long long>(std::llround(pres->slide_height_pt * 12700.0));
  auto notes_sz = proot.append_child("p:notesSz");
  notes_sz.append_attribute("cx") = "6858000";
  notes_sz.append_attribute("cy") = "9144000";

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", BuildRootRels("ppt/presentation.xml"), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("ppt/presentation.xml", pdoc, opts.compress));
  entries.push_back(MakeXmlEntry("ppt/_rels/presentation.xml.rels", prels, opts.compress));
  return BuildZipArchive(entries);
}

} // namespace huxerui::office::internal
