#include "ooxml/format_writers.h"
#include "ooxml/format_parsers.h"
#include "core/slide_ids.h"
#include "ooxml/opc.h"
#include "ooxml/xml_util.h"

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <iterator>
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
    case SlideShapeKind::ArrowLeft: return "leftArrow";
    case SlideShapeKind::ArrowUp: return "upArrow";
    case SlideShapeKind::ArrowDown: return "downArrow";
    case SlideShapeKind::Triangle: return "triangle";
    case SlideShapeKind::Diamond: return "diamond";
    case SlideShapeKind::Pentagon: return "pentagon";
    case SlideShapeKind::Hexagon: return "hexagon";
    case SlideShapeKind::Star5: return "star5";
    case SlideShapeKind::CalloutRect: return "wedgeRectCallout";
    case SlideShapeKind::Cloud: return "cloud";
    case SlideShapeKind::Badge: return "snipRoundRect";
    case SlideShapeKind::Line: return "line";
    case SlideShapeKind::DoubleArrow: return "leftRightArrow";
    case SlideShapeKind::Connector: return "straightConnector1";
    case SlideShapeKind::Rectangle:
    case SlideShapeKind::None:
    default: return "rect";
  }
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

void EmitDrawingParagraphs(pugi::xml_node tx_body, const std::vector<OfficeParagraph>& paragraphs,
                           const SlideElement& el, pugi::xml_node relationships, std::uint32_t& next_id) {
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
  if (paragraphs.empty()) {
    tx_body.append_child("a:p").append_child("a:endParaRPr").append_attribute("lang") = "en-US";
    return;
  }
  for (const auto& p : paragraphs) {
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
      if (!run.east_asia_font.empty()) {
        rpr.append_child("a:ea").append_attribute("typeface") = run.east_asia_font.c_str();
      }
      if (!run.hyperlink.empty()) {
        const std::string id = "rHl" + std::to_string(next_id++);
        auto link = relationships.append_child("Relationship");
        link.append_attribute("Id") = id.c_str();
        link.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
        link.append_attribute("Target") = run.hyperlink.c_str();
        link.append_attribute("TargetMode") = "External";
        rpr.append_child("a:hlinkClick").append_attribute("r:id") = id.c_str();
      }
      if (run.text.find('\n') == std::string::npos) {
        ar.append_child("a:t").text().set(run.text.c_str());
      } else {
        std::size_t pos = 0;
        bool first_seg = true;
        while (pos <= run.text.size()) {
          const std::size_t nl = run.text.find('\n', pos);
          const std::string seg = (nl == std::string::npos) ? run.text.substr(pos) : run.text.substr(pos, nl - pos);
          if (first_seg) {
            ar.append_child("a:t").text().set(seg.c_str());
            first_seg = false;
          } else {
            ap.append_child("a:br");
            if (!seg.empty()) {
              auto ar2 = ap.append_child("a:r");
              ar2.append_copy(rpr);
              ar2.append_child("a:t").text().set(seg.c_str());
            }
          }
          if (nl == std::string::npos) break;
          pos = nl + 1;
        }
      }
    }
  }
}

ZipWriteEntry ThemeEntry(std::string path, Bytes data, bool compress) {
  // PowerPoint rejects a style matrix with fewer than three entries per list.
  // Older exports and the built-in template provide one default of each kind.
  pugi::xml_document xml;
  if (xml.load_buffer(data.data(), data.size(), pugi::parse_default | pugi::parse_declaration)) {
    const auto theme = FindChildLocal(xml.document_element(), "themeElements");
    const auto scheme = FindChildLocal(theme, "fmtScheme");
    bool changed = false;
    for (const auto* name : {"fillStyleLst", "lnStyleLst", "effectStyleLst", "bgFillStyleLst"}) {
      auto list = FindChildLocal(scheme, name);
      const auto first = list.first_child();
      if (!first) continue;
      for (auto n = std::distance(list.begin(), list.end()); n < 3; ++n) {
        list.append_copy(first);
        changed = true;
      }
    }
    if (changed) return MakeXmlEntry(std::move(path), xml, compress);
  }
  return {std::move(path), std::move(data), compress};
}

// Preserve native effects (including curved motion paths) while their targets and timing are unchanged.
class SourceTimings {
public:
  explicit SourceTimings(const PackageImpl* source) : source_(source) {}

  bool CopyTo(pugi::xml_node root, const Slide& slide, const std::vector<unsigned long long>& ids) {
    if (!source_) return false;
    if (!loaded_) LoadParts();
    const auto part = parts_.find(slide.slide_id);
    if (part == parts_.end()) return false;
    auto xml = source_->ReadXmlPart(part->second);
    if (!xml.Succeeded()) return false;
    const auto original = xml->document_element();
    const auto timing = FindChildLocal(original, "timing");
    if (!timing) return false;

    Slide parsed;
    std::unordered_map<std::string, unsigned long long> targets;
    for (std::size_t i = 0; i < slide.elements.size(); ++i) {
      const auto& el = slide.elements[i];
      if (!el.children.empty() || (!el.id.empty() && !targets.emplace(el.id, ids[i]).second)) return false;
      parsed.elements.emplace_back().id = el.id;
    }
    ReadSlideTiming(original, parsed);
    for (std::size_t i = 0; i < slide.elements.size(); ++i) {
      const auto& a = parsed.elements[i];
      const auto& b = slide.elements[i];
      if (a.entrance_animation != b.entrance_animation) return false;
      if (a.entrance_animation == EntranceAnimation::None) continue;
      if (a.animation_trigger != b.animation_trigger || a.animation_duration_ms != b.animation_duration_ms ||
          a.animation_order != b.animation_order || a.animation_delay_ms != b.animation_delay_ms ||
          b.motion_dx_pt != 0 || b.motion_dy_pt != 0) return false;
    }

    std::vector<pugi::xml_node> pending{timing};
    while (!pending.empty()) {
      const auto node = pending.back();
      pending.pop_back();
      for (auto attr : node.attributes()) {
        if (XmlPrefix(attr.name()) == "r") return false;
        if (XmlLocalName(attr.name()) != "spid") continue;
        const auto it = targets.find(attr.value());
        if (it == targets.end() || !it->second) return false;
        attr.set_value(it->second);
      }
      for (auto child : node.children()) pending.push_back(child);
    }
    auto copy = root.append_copy(timing);
    for (auto attr : original.attributes()) {
      if (std::string_view(attr.name()).starts_with("xmlns") && !root.attribute(attr.name()) &&
          !copy.attribute(attr.name())) copy.append_copy(attr);
    }
    return true;
  }

private:
  void LoadParts() {
    loaded_ = true;
    auto xml = source_->ReadXmlPart(source_->MainPartPath());
    if (!xml.Succeeded()) return;
    const auto rels = source_->LoadRelationships(source_->MainPartPath());
    for (auto node : FindChildLocal(xml->document_element(), "sldIdLst").children()) {
      const auto id = node.attribute("id").value();
      const auto rel = rels.find(std::string(AttrRelId(node).value_or("")));
      if (*id && rel != rels.end() && !rel->second.is_external) parts_.emplace(id, rel->second.resolved_target);
    }
  }

  const PackageImpl* source_;
  bool loaded_ = false;
  std::unordered_map<std::string, std::string> parts_;
};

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
  const auto* source = PackageImpl::Source(doc);
  const bool has_vba = source && source->Store().FindEntry("ppt/vbaProject.bin", true) != nullptr;
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/ppt/presentation.xml",
          has_vba ? "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
                  : "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");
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
        if (entry.normalized_name.starts_with("ppt/theme/") && entry.normalized_name.ends_with(".xml")) {
          entries.push_back(ThemeEntry(entry.normalized_name, std::move(bytes.Value()), opts.compress));
        } else {
          entries.push_back({entry.normalized_name, std::move(bytes.Value()), opts.compress});
        }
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
    add_ovr("/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
    const char* theme_accent1 = "D24726";
    const char* theme_dk1 = "1F2328";
    const char* theme_lt1 = "FFFFFF";
    switch (pres->theme) {
      case SlideTheme::OfficeBlue: theme_accent1 = "2B579A"; break;
      case SlideTheme::Emerald: theme_accent1 = "217346"; break;
      case SlideTheme::Midnight: theme_accent1 = "38BDF8"; theme_dk1 = "F8FAFC"; theme_lt1 = "121929"; break;
      case SlideTheme::Royal: theme_accent1 = "7C3AED"; break;
      case SlideTheme::Minimal: theme_accent1 = "475569"; break;
      case SlideTheme::WpsCoral:
      default: break;
    }
    const std::string theme_xml =
        std::string("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"HuxerUI\">"
        "<a:themeElements>"
        "<a:clrScheme name=\"Office\">"
        "<a:dk1><a:srgbClr val=\"") + theme_dk1 + "\"/></a:dk1><a:lt1><a:srgbClr val=\"" + theme_lt1 + "\"/></a:lt1>"
        "<a:dk2><a:srgbClr val=\"2B579A\"/></a:dk2><a:lt2><a:srgbClr val=\"F3F4F6\"/></a:lt2>"
        "<a:accent1><a:srgbClr val=\"" + theme_accent1 + "\"/></a:accent1><a:accent2><a:srgbClr val=\"2B579A\"/></a:accent2>"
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
    entries.push_back(ThemeEntry("ppt/theme/theme1.xml", StrToBytes(theme_xml), opts.compress));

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
    std::string mmeta = std::string("slideNum=") + (pres->master.show_slide_number ? "1" : "0") + ";" +
                        "theme=" + std::to_string(static_cast<int>(pres->theme)) + ";";
    if (const std::string macc = NormalizeRgb6(pres->master.accent_rgb); !macc.empty()) mmeta += "accent=" + macc + ";";
    if (!pres->master.background_rgb.empty() && !mbg.empty()) mmeta += "bg=" + mbg + ";";
    if (!pres->master.font_family.empty()) mmeta += "font=" + pres->master.font_family + ";";
    if (!pres->master.logo_text.empty()) mmeta += "logo=" + pres->master.logo_text + ";";
    if (!pres->master.header_text.empty()) mmeta += "header=" + pres->master.header_text + ";";
    if (!pres->master.footer_text.empty()) mmeta += "footer=" + pres->master.footer_text + ";";
    if (pres->master.title_font_size_pt.has_value()) {
      char sbuf[32];
      std::snprintf(sbuf, sizeof(sbuf), "%.4g", *pres->master.title_font_size_pt);
      mmeta += std::string("titleSz=") + sbuf + ";";
    }
    if (pres->master.body_font_size_pt.has_value()) {
      char sbuf[32];
      std::snprintf(sbuf, sizeof(sbuf), "%.4g", *pres->master.body_font_size_pt);
      mmeta += std::string("bodySz=") + sbuf + ";";
    }
    if (const std::string trgb = NormalizeRgb6(pres->master.title_color_rgb); !trgb.empty()) mmeta += "titleRgb=" + trgb + ";";
    if (const std::string brgb = NormalizeRgb6(pres->master.body_color_rgb); !brgb.empty()) mmeta += "bodyRgb=" + brgb + ";";
    mcnv.append_attribute("descr") = mmeta.c_str();
    mnv.append_child("p:cNvGrpSpPr");
    mnv.append_child("p:nvPr");
    mtree.append_child("p:grpSpPr");
    std::uint32_t m_shape_id = 100;
    for (const auto& mel : pres->master.elements) {
      auto sp = mtree.append_child("p:sp");
      auto nv = sp.append_child("p:nvSpPr");
      auto cnv = nv.append_child("p:cNvPr");
      cnv.append_attribute("id") = m_shape_id++;
      cnv.append_attribute("name") = mel.name.empty() ? "MasterElement" : mel.name.c_str();
      nv.append_child("p:cNvSpPr");
      nv.append_child("p:nvPr");
      auto sp_pr = sp.append_child("p:spPr");
      EmitDrawingXfrm(sp_pr, mel.x_pt, mel.y_pt, mel.width_pt > 1.0 ? mel.width_pt : 120.0,
                      mel.height_pt > 1.0 ? mel.height_pt : 32.0, mel.rotation_deg, false, &mel);
      sp_pr.append_child("a:prstGeom").append_attribute("prst") = PptPrstGeomForShape(mel.shape_kind);
      if (const std::string frgb = NormalizeRgb6(mel.fill_rgb); !frgb.empty()) {
        sp_pr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = frgb.c_str();
      }
      if (const std::string srgb = NormalizeRgb6(mel.stroke_rgb); !srgb.empty()) {
        sp_pr.append_child("a:ln").append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = srgb.c_str();
      }
      auto txb = sp.append_child("p:txBody");
      txb.append_child("a:bodyPr");
      txb.append_child("a:lstStyle");
      if (mel.paragraphs.empty()) txb.append_child("a:p");
      else for (const auto& mp : mel.paragraphs) {
        auto ap = txb.append_child("a:p");
        for (const auto& mr : mp.runs) {
          auto ar = ap.append_child("a:r");
          auto rpr = ar.append_child("a:rPr");
          if (mr.bold) rpr.append_attribute("b") = "1";
          if (const std::string tc = NormalizeRgb6(mr.color_rgb); !tc.empty()) {
            rpr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = tc.c_str();
          }
          ar.append_child("a:t").text().set(mr.text.c_str());
        }
      }
    }
    // Emit master placeholder templates (from SlideMaster::placeholders or standard title/body defaults)
    auto emit_master_ph = [&](const char* ph_type, std::uint32_t ph_idx, const char* name, double x, double y,
                              double w, double h, const std::string& sample_text) {
      auto sp = mtree.append_child("p:sp");
      auto nv = sp.append_child("p:nvSpPr");
      auto cnv = nv.append_child("p:cNvPr");
      cnv.append_attribute("id") = m_shape_id++;
      cnv.append_attribute("name") = name;
      nv.append_child("p:cNvSpPr").append_child("a:spLocks").append_attribute("noGrp") = "1";
      auto ph = nv.append_child("p:nvPr").append_child("p:ph");
      ph.append_attribute("type") = ph_type;
      if (ph_idx > 0) ph.append_attribute("idx") = ph_idx;
      auto sp_pr = sp.append_child("p:spPr");
      EmitDrawingXfrm(sp_pr, x, y, w, h, 0.0, false, nullptr);
      sp_pr.append_child("a:prstGeom").append_attribute("prst") = "rect";
      auto txb = sp.append_child("p:txBody");
      txb.append_child("a:bodyPr");
      txb.append_child("a:lstStyle");
      auto ap = txb.append_child("a:p");
      if (!sample_text.empty()) ap.append_child("a:r").append_child("a:t").text().set(sample_text.c_str());
    };
    if (!pres->master.placeholders.empty()) {
      for (const auto& mph : pres->master.placeholders) {
        if (mph.placeholder_type == "sldNum" && !pres->master.show_slide_number) continue;
        const std::string text = (mph.placeholder_type == "ftr" && !pres->master.footer_text.empty())
                                     ? pres->master.footer_text
                                     : mph.PlainText();
        emit_master_ph(mph.placeholder_type.empty() ? "body" : mph.placeholder_type.c_str(),
                       mph.placeholder_index.value_or(0),
                       mph.name.empty() ? "MasterPlaceholder" : mph.name.c_str(),
                       mph.x_pt, mph.y_pt,
                       mph.width_pt > 1.0 ? mph.width_pt : 600.0,
                       mph.height_pt > 1.0 ? mph.height_pt : 80.0,
                       text);
      }
    } else {
      const double sw = std::max(320.0, pres->slide_width_pt);
      const double sh = std::max(240.0, pres->slide_height_pt);
      emit_master_ph("title", 0, "Master Title Placeholder", 56.0, 34.0, sw - 112.0, 66.0, {});
      emit_master_ph("body", 1, "Master Body Placeholder", 56.0, 122.0, sw - 112.0, std::max(140.0, sh - 180.0), {});
      if (!pres->master.footer_text.empty()) {
        emit_master_ph("ftr", 10, "Master Footer Placeholder", 24.0, sh - 28.0, sw * 0.65, 20.0, pres->master.footer_text);
      }
      if (pres->master.show_slide_number) {
        emit_master_ph("sldNum", 11, "Master Slide Number Placeholder", sw - 96.0, sh - 28.0, 72.0, 20.0, {});
      }
    }
    auto cmap = mroot.append_child("p:clrMap");
    cmap.append_attribute("bg1") = "lt1"; cmap.append_attribute("tx1") = "dk1";
    cmap.append_attribute("bg2") = "lt2"; cmap.append_attribute("tx2") = "dk2";
    cmap.append_attribute("accent1") = "accent1"; cmap.append_attribute("accent2") = "accent2";
    cmap.append_attribute("accent3") = "accent3"; cmap.append_attribute("accent4") = "accent4";
    cmap.append_attribute("accent5") = "accent5"; cmap.append_attribute("accent6") = "accent6";
    cmap.append_attribute("hlink") = "hlink"; cmap.append_attribute("folHlink") = "folHlink";
    auto lid_lst = mroot.append_child("p:sldLayoutIdLst");
    const std::size_t layout_count = std::max<std::size_t>(1, pres->master.layouts.size());
    for (std::size_t li = 0; li < layout_count; ++li) {
      auto lid = lid_lst.append_child("p:sldLayoutId");
      lid.append_attribute("id") = static_cast<unsigned long long>(2147483649ULL + li);
      lid.append_attribute("r:id") = ("rId" + std::to_string(li + 1)).c_str();
    }
    auto txstyles = mroot.append_child("p:txStyles");
    auto emit_txstyle = [&](const char* tag, double def_sz, const std::string& def_rgb, bool bold_def) {
      auto st = txstyles.append_child(tag);
      auto lvl1 = st.append_child("a:lvl1pPr");
      auto rpr = lvl1.append_child("a:defRPr");
      rpr.append_attribute("sz") = static_cast<int>(std::llround(std::clamp(def_sz, 6.0, 144.0) * 100.0));
      if (bold_def) rpr.append_attribute("b") = "1";
      if (const std::string rgb = NormalizeRgb6(def_rgb); !rgb.empty()) {
        rpr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = rgb.c_str();
      }
      if (!pres->master.font_family.empty()) {
        rpr.append_child("a:latin").append_attribute("typeface") = pres->master.font_family.c_str();
      }
    };
    emit_txstyle("p:titleStyle", pres->master.title_font_size_pt.value_or(28.0), pres->master.title_color_rgb, true);
    emit_txstyle("p:bodyStyle", pres->master.body_font_size_pt.value_or(16.0), pres->master.body_color_rgb, false);
    emit_txstyle("p:otherStyle", pres->master.body_font_size_pt.value_or(14.0), pres->master.body_color_rgb, false);
    entries.push_back(MakeXmlEntry("ppt/slideMasters/slideMaster1.xml", mdoc, opts.compress));

    pugi::xml_document mrels_doc;
    AddXmlDecl(mrels_doc);
    auto mr_root = mrels_doc.append_child("Relationships");
    mr_root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
    for (std::size_t li = 0; li < layout_count; ++li) {
      auto lr = mr_root.append_child("Relationship");
      lr.append_attribute("Id") = ("rId" + std::to_string(li + 1)).c_str();
      lr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
      lr.append_attribute("Target") = ("../slideLayouts/slideLayout" + std::to_string(li + 1) + ".xml").c_str();
    }
    auto tr = mr_root.append_child("Relationship");
    tr.append_attribute("Id") = ("rId" + std::to_string(layout_count + 1)).c_str();
    tr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
    tr.append_attribute("Target") = "../theme/theme1.xml";
    entries.push_back(MakeXmlEntry("ppt/slideMasters/_rels/slideMaster1.xml.rels", mrels_doc, opts.compress));

    auto layout_type_attr = [](SlideLayout k) -> const char* {
      switch (k) {
        case SlideLayout::TitleSlide: return "title";
        case SlideLayout::TitleAndContent: return "obj";
        case SlideLayout::TwoColumn: return "twoObj";
        case SlideLayout::SectionHeader: return "secHead";
        case SlideLayout::PictureAndCaption: return "picTx";
        case SlideLayout::Blank:
        default: return "blank";
      }
    };
    const char* kLayoutRels =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/>"
        "</Relationships>";
    for (std::size_t li = 0; li < layout_count; ++li) {
      const std::string lpath = "ppt/slideLayouts/slideLayout" + std::to_string(li + 1) + ".xml";
      const std::string lrels_path = "ppt/slideLayouts/_rels/slideLayout" + std::to_string(li + 1) + ".xml.rels";
      add_ovr("/" + lpath, "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml");
      parts.insert(lpath);
      pugi::xml_document ldoc;
      AddXmlDecl(ldoc);
      auto lroot = ldoc.append_child("p:sldLayout");
      lroot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
      lroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
      lroot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
      const SlideLayoutTemplate* tpl = (li < pres->master.layouts.size()) ? &pres->master.layouts[li] : nullptr;
      lroot.append_attribute("type") = tpl ? layout_type_attr(tpl->kind) : "obj";
      auto lcsld = lroot.append_child("p:cSld");
      lcsld.append_attribute("name") = (tpl && !tpl->name.empty()) ? tpl->name.c_str() : "Title and Content";
      if (tpl) {
        if (const std::string lbg = NormalizeRgb6(tpl->background_rgb); !lbg.empty()) {
          auto lbgpr = lcsld.append_child("p:bg").append_child("p:bgPr");
          lbgpr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = lbg.c_str();
          lbgpr.append_child("a:effectLst");
        }
      }
      auto ltree = lcsld.append_child("p:spTree");
      auto lnvg = ltree.append_child("p:nvGrpSpPr");
      auto lgc = lnvg.append_child("p:cNvPr");
      lgc.append_attribute("id") = "1";
      lgc.append_attribute("name") = "";
      lnvg.append_child("p:cNvGrpSpPr");
      lnvg.append_child("p:nvPr");
      ltree.append_child("p:grpSpPr");
      if (tpl) {
        std::size_t lid_seq = 2;
        for (const auto& lel : tpl->elements) {
          auto lsp = ltree.append_child("p:sp");
          auto lnv = lsp.append_child("p:nvSpPr");
          auto lcnv = lnv.append_child("p:cNvPr");
          lcnv.append_attribute("id") = static_cast<unsigned long long>(lid_seq++);
          lcnv.append_attribute("name") = lel.name.empty() ? "LayoutShape" : lel.name.c_str();
          lnv.append_child("p:cNvSpPr");
          auto lnvpr = lnv.append_child("p:nvPr");
          if (!lel.placeholder_type.empty()) {
            lnvpr.append_child("p:ph").append_attribute("type") = lel.placeholder_type.c_str();
          }
          auto lsp_pr = lsp.append_child("p:spPr");
          EmitDrawingXfrm(lsp_pr, lel.x_pt, lel.y_pt, std::max(12.0, lel.width_pt), std::max(12.0, lel.height_pt),
                          lel.rotation_deg, false, &lel);
          auto lpg = lsp_pr.append_child("a:prstGeom");
          lpg.append_attribute("prst") = PptPrstGeomForShape(lel.shape_kind);
          lpg.append_child("a:avLst");
          if (const std::string lfrgb = NormalizeRgb6(lel.fill_rgb); !lfrgb.empty()) {
            lsp_pr.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = lfrgb.c_str();
          }
          auto ltx = lsp.append_child("p:txBody");
          ltx.append_child("a:bodyPr");
          ltx.append_child("a:lstStyle");
          const std::string ltxt = lel.PlainText();
          if (!ltxt.empty()) {
            ltx.append_child("a:p").append_child("a:r").append_child("a:t").text().set(ltxt.c_str());
          } else {
            ltx.append_child("a:p");
          }
        }
      }
      entries.push_back(MakeXmlEntry(lpath, ldoc, opts.compress));
      entries.push_back(ZipWriteEntry{
          .path = lrels_path,
          .data = StrToBytes(kLayoutRels),
          .compress = opts.compress,
      });
    }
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
  auto ensure_ppt_audio = [&](const std::string& media_id, const std::string& mime_hint) -> OfficeResult<std::string> {
    if (auto it = media_part_map.find(media_id); it != media_part_map.end()) return OfficeResult<std::string>::Success(it->second);
    const MediaAsset* asset = doc.FindMedia(media_id);
    if (!asset) return OfficeResult<std::string>::Success({});
    auto bytes = PackageImpl::ReadMedia(doc, media_id);
    if (!bytes.Succeeded() || bytes.Value().empty()) return OfficeResult<std::string>::Success({});
    std::string ext = "mp3";
    std::string mime = !asset->content_type.empty() ? asset->content_type : mime_hint;
    if (const std::size_t dot = asset->part_path.find_last_of('.'); dot != std::string::npos && dot + 1 < asset->part_path.size()) {
      ext = asset->part_path.substr(dot + 1);
      for (char& ch : ext) if (ch >= 'A' && ch <= 'Z') ch = static_cast<char>(ch - 'A' + 'a');
    } else if (mime == "audio/wav" || mime == "audio/x-wav") {
      ext = "wav";
    } else if (mime == "audio/ogg") {
      ext = "ogg";
    } else if (mime == "audio/mp4" || mime == "audio/m4a") {
      ext = "m4a";
    }
    if (mime.empty()) mime = "audio/mpeg";
    add_def(ext, mime.c_str());
    std::string part;
    do {
      part = "ppt/media/audio" + std::to_string(next_media_idx++) + "." + ext;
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
  std::unordered_map<std::string, unsigned> legacy_author_ids;
  std::vector<std::string> legacy_author_order;
  auto ensure_legacy_author = [&](const std::string& name) -> unsigned {
    const std::string key = name.empty() ? "Reviewer" : name;
    auto [it, added] = legacy_author_ids.emplace(key, static_cast<unsigned>(legacy_author_order.size()));
    if (added) legacy_author_order.push_back(key);
    return it->second;
  };
  std::size_t next_ppt_chart = 1;

  SlideIds slide_ids(*pres);
  SourceTimings source_timings(source);
  for (std::size_t i = 0; i < pres->slides.size(); ++i) {
    const auto& slide = pres->slides[i];
    const std::string num = std::to_string(i + 1);
    const std::string rid = "rId" + num;
    const std::string spath = "ppt/slides/slide" + num + ".xml";
    add_ovr("/" + spath, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml");

    auto sid = sld_list.append_child("p:sldId");
    sid.append_attribute("id") = slide_ids.At(i);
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
      std::string layout = default_layout;
      if (parts.contains(slide.layout_part)) {
        layout = slide.layout_part;
      } else if (!native && !pres->master.layouts.empty()) {
        std::optional<std::size_t> matched;
        if (!slide.layout_name.empty()) {
          for (std::size_t li = 0; li < pres->master.layouts.size(); ++li) {
            if (pres->master.layouts[li].name == slide.layout_name) { matched = li; break; }
          }
        }
        if (!matched && i > 0) {
          for (std::size_t li = 0; li < pres->master.layouts.size(); ++li) {
            if (pres->master.layouts[li].kind == SlideLayout::TitleAndContent ||
                pres->master.layouts[li].kind == SlideLayout::Blank) {
              matched = li;
              break;
            }
          }
        }
        if (matched) {
          const std::string cand = "ppt/slideLayouts/slideLayout" + std::to_string(*matched + 1) + ".xml";
          if (parts.contains(cand)) layout = cand;
        }
      }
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
    struct AnimatedShapeInfo {
      unsigned long long spid = 0;
      EntranceAnimation anim = EntranceAnimation::None;
      AnimationTrigger trigger = AnimationTrigger::OnClick;
      std::uint32_t duration_ms = 500;
      std::uint32_t delay_ms = 0;
      std::uint32_t order = 0;
      std::size_t seq = 0;
    };
    std::vector<AnimatedShapeInfo> animated_shapes;
    std::vector<unsigned long long> top_elem_sp_ids(slide.elements.size(), 0);
    struct PendingCxnLink {
      pugi::xml_node cxn_pr;
      std::optional<std::size_t> st_idx;
      std::uint8_t st_site = 1;
      std::optional<std::size_t> end_idx;
      std::uint8_t end_site = 3;
    };
    std::vector<PendingCxnLink> pending_cxns;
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
    auto emit_el_hyperlink = [&](pugi::xml_node cnv, const SlideElement& el) {
      if (el.hyperlink.empty()) return;
      const std::string hid = "rHl" + std::to_string(next_srel++);
      auto hr = sr.append_child("Relationship");
      hr.append_attribute("Id") = hid.c_str();
      hr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
      hr.append_attribute("Target") = el.hyperlink.c_str();
      hr.append_attribute("TargetMode") = "External";
      cnv.append_child("a:hlinkClick").append_attribute("r:id") = hid.c_str();
    };
    auto emit_element = [&](auto&& self, pugi::xml_node parent, const SlideElement& el) -> OfficeResult<void> {
      const unsigned long long start_sp_id = static_cast<unsigned long long>(shape_id);
      const double ex = el.x_pt;
      const double ey = el.y_pt;
      const bool positioned = el.width_pt > 0 || el.height_pt > 0;
      const bool is_ph_el = !el.placeholder_type.empty() || el.kind == SlideElementKind::Title ||
                            el.kind == SlideElementKind::Subtitle || el.kind == SlideElementKind::Body;
      const double ew = positioned ? el.width_pt : 320.0;
      const double eh = positioned ? el.height_pt : 80.0;

      if (el.kind == SlideElementKind::Group ||
          (el.kind == SlideElementKind::Diagram && !el.children.empty())) {
        auto group = parent.append_child("p:grpSp");
        auto nv = group.append_child("p:nvGrpSpPr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = el.name.empty() ? "Group" : el.name.c_str();
        if (el.kind == SlideElementKind::Diagram && el.smart_art.has_value()) {
          const char* lname = "process";
          switch (el.smart_art->layout) {
            case SmartArtLayout::Process: lname = "process"; break;
            case SmartArtLayout::List: lname = "list"; break;
            case SmartArtLayout::Cycle: lname = "cycle"; break;
            case SmartArtLayout::Hierarchy: lname = "hierarchy"; break;
            case SmartArtLayout::Pyramid: lname = "pyramid"; break;
          }
          const std::string sa_descr = std::string("smartart=") + lname + ";";
          cnv.append_attribute("descr") = sa_descr.c_str();
        }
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
        std::vector<std::vector<bool>> vmerge_covered(table.rows.size(), std::vector<bool>(col_cnt, false));
        std::vector<std::vector<bool>> hmerge_covered(table.rows.size(), std::vector<bool>(col_cnt, false));
        for (std::size_t ri = 0; ri < table.rows.size(); ++ri) {
          for (std::size_t ci = 0; ci < table.rows[ri].cells.size() && ci < col_cnt; ++ci) {
            const auto& cell = table.rows[ri].cells[ci];
            if (cell.is_merged_continuation) continue;
            const std::size_t rs = std::max<std::uint32_t>(1, cell.row_span);
            const std::size_t cs = std::max<std::uint32_t>(1, cell.col_span);
            for (std::size_t r2 = ri; r2 < std::min(table.rows.size(), ri + rs); ++r2) {
              for (std::size_t c2 = ci; c2 < std::min(col_cnt, ci + cs); ++c2) {
                if (r2 == ri && c2 == ci) continue;
                if (r2 > ri) vmerge_covered[r2][c2] = true;
                if (c2 > ci) hmerge_covered[r2][c2] = true;
              }
            }
          }
        }
        for (std::size_t ri = 0; ri < table.rows.size(); ++ri) {
          const auto& row = table.rows[ri];
          auto tr = tbl.append_child("a:tr");
          double h = row.min_height_pt > 0 || native ? row.min_height_pt : eh / table.rows.size();
          tr.append_attribute("h") = std::llround(h * 12700);
          for (std::size_t ci = 0; ci < row.cells.size(); ++ci) {
            const auto& cell = row.cells[ci];
            auto tc = tr.append_child("a:tc");
            if (cell.col_span > 1) tc.append_attribute("gridSpan") = cell.col_span;
            if (cell.row_span > 1) tc.append_attribute("rowSpan") = cell.row_span;
            if (cell.is_merged_continuation) {
              const bool is_vm = ci < col_cnt && vmerge_covered[ri][ci];
              const bool is_hm = ci < col_cnt && hmerge_covered[ri][ci];
              if (is_vm) tc.append_attribute("vMerge") = "1";
              if (is_hm || !is_vm) tc.append_attribute("hMerge") = "1";
            }
            auto txb = tc.append_child("a:txBody");
            SlideElement contents;
            contents.align = cell.align;
            EmitDrawingParagraphs(txb, cell.paragraphs, contents, sr, next_srel);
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
          emit_el_hyperlink(cnv, el);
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
          if (const std::string srgb = NormalizeRgb6(el.stroke_rgb); !srgb.empty()) {
            auto line = sp_pr.append_child("a:ln");
            line.append_attribute("w") = "38100";
            line.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = srgb.c_str();
          }
          if (el.has_shadow) {
            auto shadow = sp_pr.append_child("a:effectLst").append_child("a:outerShdw");
            shadow.append_attribute("blurRad") = "50800";
            shadow.append_child("a:srgbClr").append_attribute("val") = "000000";
          }
        }
      } else if (el.kind == SlideElementKind::Shape && el.shape_kind == SlideShapeKind::Connector &&
                 (el.connect_start_element || el.connect_end_element)) {
        auto cxn = parent.append_child("p:cxnSp");
        auto nv = cxn.append_child("p:nvCxnSpPr");
        auto cnv = nv.append_child("p:cNvPr");
        const unsigned long long this_sp_id = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("id") = this_sp_id;
        cnv.append_attribute("name") = el.name.empty() ? "Connector" : el.name.c_str();
        if (!el.group_id.empty()) cnv.append_attribute("descr") = ("group=" + el.group_id + ";").c_str();
        emit_el_hyperlink(cnv, el);
        auto cnv_cxn = nv.append_child("p:cNvCxnSpPr");
        pending_cxns.push_back(PendingCxnLink{
            .cxn_pr = cnv_cxn,
            .st_idx = el.connect_start_element,
            .st_site = el.connect_start_site,
            .end_idx = el.connect_end_element,
            .end_site = el.connect_end_site,
        });
        nv.append_child("p:nvPr");
        auto sp_pr = cxn.append_child("p:spPr");
        EmitDrawingXfrm(sp_pr, ex, ey, ew, eh, el.rotation_deg, false, &el);
        auto pg = sp_pr.append_child("a:prstGeom");
        pg.append_attribute("prst") = "bentConnector3";
        pg.append_child("a:avLst");
        auto ln = sp_pr.append_child("a:ln");
        ln.append_attribute("w") = "19050";
        const std::string srgb = NormalizeRgb6(el.stroke_rgb);
        ln.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") =
            srgb.empty() ? "D24726" : srgb.c_str();
        if (el.dashed_stroke) ln.append_child("a:prstDash").append_attribute("val") = "dash";
        ln.append_child("a:tailEnd").append_attribute("type") = "triangle";
      } else if (!el.paragraphs.empty() || el.kind == SlideElementKind::Shape || el.kind == SlideElementKind::Audio) {
        auto sp = parent.append_child("p:sp");
        auto nv = sp.append_child("p:nvSpPr");
        auto cnv = nv.append_child("p:cNvPr");
        const unsigned long long this_sp_id = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("id") = this_sp_id;
        cnv.append_attribute("name") = el.name.empty() ? "Shape" : el.name.c_str();
        std::string meta_descr;
        if (!el.group_id.empty()) meta_descr += "group=" + el.group_id + ";";
        if (el.borderless) meta_descr += "borderless=1;";
        if (el.kind == SlideElementKind::Audio && el.audio) {
          meta_descr += "audio=1;";
          if (!el.audio->title.empty()) meta_descr += "atitle=" + el.audio->title + ";";
          if (!el.audio->source_path.empty()) meta_descr += "asrc=" + el.audio->source_path + ";";
          if (!el.audio->duration_text.empty()) meta_descr += "adur=" + el.audio->duration_text + ";";
          if (!el.audio->mime_type.empty()) meta_descr += "amime=" + el.audio->mime_type + ";";
          if (!el.audio->media_id.empty()) {
            auto audio_part = ensure_ppt_audio(el.audio->media_id, el.audio->mime_type);
            if (audio_part.Succeeded() && !audio_part.Value().empty()) {
              meta_descr += "amedia=" + audio_part.Value() + ";";
            }
          }
          if (el.audio->loop) meta_descr += "aloop=1;";
          if (el.audio->play_across_slides) meta_descr += "aacross=1;";
          if (el.audio->auto_play) meta_descr += "aauto=1;";
        }
        if (el.entrance_animation == EntranceAnimation::Appear) meta_descr += "anim=appear;";
        else if (el.entrance_animation == EntranceAnimation::Fade) meta_descr += "anim=fade;";
        else if (el.entrance_animation == EntranceAnimation::FlyIn) meta_descr += "anim=fly_in;";
        else if (el.entrance_animation == EntranceAnimation::Pulse) meta_descr += "anim=pulse;";
        else if (el.entrance_animation == EntranceAnimation::FadeOut) meta_descr += "anim=fade_out;";
        else if (el.entrance_animation == EntranceAnimation::MotionPath) {
          meta_descr += "anim=motion_path;mdx=" + std::to_string(el.motion_dx_pt) +
                        ";mdy=" + std::to_string(el.motion_dy_pt) + ";";
        }
        if (el.entrance_animation != EntranceAnimation::None) {
          if (el.animation_trigger == AnimationTrigger::WithPrevious) meta_descr += "trig=with;";
          else if (el.animation_trigger == AnimationTrigger::AfterPrevious) meta_descr += "trig=after;";
          if (el.animation_duration_ms != 500) meta_descr += "dur=" + std::to_string(el.animation_duration_ms) + ";";
          if (el.animation_delay_ms > 0) meta_descr += "delay=" + std::to_string(el.animation_delay_ms) + ";";
          if (el.animation_order > 0) meta_descr += "ord=" + std::to_string(el.animation_order) + ";";
        }
        if (!meta_descr.empty()) cnv.append_attribute("descr") = meta_descr.c_str();
        emit_el_hyperlink(cnv, el);
        auto cnv_sp = nv.append_child("p:cNvSpPr");
        if (el.kind == SlideElementKind::TextBox) cnv_sp.append_attribute("txBox") = "1";
        emit_placeholder(nv, el);

        auto sp_pr = sp.append_child("p:spPr");
        if (positioned || !is_ph_el) {
          EmitDrawingXfrm(sp_pr, ex, ey, ew, eh, el.rotation_deg, false, &el);
        }
        if (!el.custom_paths.empty()) {
          auto cg = sp_pr.append_child("a:custGeom");
          cg.append_child("a:avLst");
          cg.append_child("a:gdLst");
          cg.append_child("a:ahLst");
          cg.append_child("a:cxnLst");
          auto rect = cg.append_child("a:rect");
          rect.append_attribute("l") = "l";
          rect.append_attribute("t") = "t";
          rect.append_attribute("r") = "r";
          rect.append_attribute("b") = "b";
          auto plst = cg.append_child("a:pathLst");
          for (const auto& gp : el.custom_paths) {
            auto pn = plst.append_child("a:path");
            pn.append_attribute("w") = std::llround(std::max(1.0, gp.width));
            pn.append_attribute("h") = std::llround(std::max(1.0, gp.height));
            if (!gp.fill) pn.append_attribute("fill") = "none";
            if (!gp.stroke) pn.append_attribute("stroke") = "0";
            for (const auto& cmd : gp.commands) {
              if (cmd.op == CustomPathOp::MoveTo) {
                auto pt = pn.append_child("a:moveTo").append_child("a:pt");
                pt.append_attribute("x") = std::llround(cmd.x);
                pt.append_attribute("y") = std::llround(cmd.y);
              } else if (cmd.op == CustomPathOp::LineTo) {
                auto pt = pn.append_child("a:lnTo").append_child("a:pt");
                pt.append_attribute("x") = std::llround(cmd.x);
                pt.append_attribute("y") = std::llround(cmd.y);
              } else if (cmd.op == CustomPathOp::CubicTo) {
                auto cb = pn.append_child("a:cubicBezTo");
                auto p1 = cb.append_child("a:pt");
                p1.append_attribute("x") = std::llround(cmd.x1); p1.append_attribute("y") = std::llround(cmd.y1);
                auto p2 = cb.append_child("a:pt");
                p2.append_attribute("x") = std::llround(cmd.x2); p2.append_attribute("y") = std::llround(cmd.y2);
                auto p3 = cb.append_child("a:pt");
                p3.append_attribute("x") = std::llround(cmd.x); p3.append_attribute("y") = std::llround(cmd.y);
              } else if (cmd.op == CustomPathOp::QuadTo) {
                auto qb = pn.append_child("a:quadBezTo");
                auto p1 = qb.append_child("a:pt");
                p1.append_attribute("x") = std::llround(cmd.x1); p1.append_attribute("y") = std::llround(cmd.y1);
                auto p2 = qb.append_child("a:pt");
                p2.append_attribute("x") = std::llround(cmd.x); p2.append_attribute("y") = std::llround(cmd.y);
              } else if (cmd.op == CustomPathOp::ArcTo) {
                auto ac = pn.append_child("a:arcTo");
                ac.append_attribute("wR") = std::llround(cmd.x);
                ac.append_attribute("hR") = std::llround(cmd.y);
                ac.append_attribute("stAng") = std::llround(cmd.x1 * 60000.0);
                ac.append_attribute("swAng") = std::llround(cmd.y1 * 60000.0);
              } else if (cmd.op == CustomPathOp::Close) {
                pn.append_child("a:close");
              }
            }
          }
        } else {
          auto pg = sp_pr.append_child("a:prstGeom");
          pg.append_attribute("prst") = PptPrstGeomForShape(el.shape_kind);
          pg.append_child("a:avLst");
        }
        const std::string frgb = NormalizeRgb6(el.fill_rgb);
        const std::string grgb = NormalizeRgb6(el.gradient_end_rgb);
        const int alpha_val = static_cast<int>(std::llround(std::clamp(el.opacity, 0.1, 1.0) * 100000.0));
        if (!frgb.empty() && !grgb.empty()) {
          auto gf = sp_pr.append_child("a:gradFill");
          auto gslst = gf.append_child("a:gsLst");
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
          auto lin = gf.append_child("a:lin");
          double norm_ang = std::fmod(el.gradient_angle_deg, 360.0);
          if (norm_ang < 0.0) norm_ang += 360.0;
          lin.append_attribute("ang") = static_cast<long long>(std::llround(norm_ang * 60000.0));
          lin.append_attribute("scaled") = "1";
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
          sh.append_child("a:srgbClr").append_attribute("val") = "000000";
          sh.child("a:srgbClr").append_child("a:alpha").append_attribute("val") = "25000";
        }
        auto txb = sp.append_child("p:txBody");
        EmitDrawingParagraphs(txb, el.paragraphs, el, sr, next_srel);
      }
      if (shape_id > start_sp_id && el.entrance_animation != EntranceAnimation::None) {
        animated_shapes.push_back(AnimatedShapeInfo{
            .spid = start_sp_id,
            .anim = el.entrance_animation,
            .trigger = el.animation_trigger,
            .duration_ms = el.animation_duration_ms,
            .delay_ms = el.animation_delay_ms,
            .order = el.animation_order,
            .seq = animated_shapes.size(),
        });
      }
      return OfficeResult<void>::Success();
    };
    for (std::size_t ei = 0; ei < slide.elements.size(); ++ei) {
      const unsigned long long before_id = static_cast<unsigned long long>(shape_id);
      auto result = emit_element(emit_element, tree, slide.elements[ei]);
      if (!result.Succeeded()) return OfficeResult<Bytes>::Failure(std::move(result.Error()));
      if (shape_id > before_id) top_elem_sp_ids[ei] = before_id;
    }
    for (auto& pc : pending_cxns) {
      if (pc.st_idx && *pc.st_idx < top_elem_sp_ids.size() && top_elem_sp_ids[*pc.st_idx] > 0) {
        auto st = pc.cxn_pr.append_child("a:stCxn");
        st.append_attribute("id") = top_elem_sp_ids[*pc.st_idx];
        st.append_attribute("idx") = static_cast<unsigned int>(pc.st_site % 4);
      }
      if (pc.end_idx && *pc.end_idx < top_elem_sp_ids.size() && top_elem_sp_ids[*pc.end_idx] > 0) {
        auto en = pc.cxn_pr.append_child("a:endCxn");
        en.append_attribute("id") = top_elem_sp_ids[*pc.end_idx];
        en.append_attribute("idx") = static_cast<unsigned int>(pc.end_site % 4);
      }
    }

    // Slide transition
    if (slide.transition != SlideTransitionEffect::None) {
      if (slide.transition == SlideTransitionEffect::Morph) {
        auto ac = sroot.append_child("mc:AlternateContent");
        ac.append_attribute("xmlns:mc") = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        auto choice = ac.append_child("mc:Choice");
        choice.append_attribute("xmlns:p159") = "http://schemas.microsoft.com/office/powerpoint/2015/09/main";
        choice.append_attribute("Requires") = "p159";
        auto tr = choice.append_child("p:transition");
        tr.append_attribute("spd") = "med";
        tr.append_child("p159:morph").append_attribute("option") = "byObject";
        auto fb = ac.append_child("mc:Fallback");
        auto ftr = fb.append_child("p:transition");
        ftr.append_attribute("spd") = "med";
        ftr.append_child("p:fade");
      } else {
        auto tr = sroot.append_child("p:transition");
        tr.append_attribute("spd") = "med";
        if (slide.transition == SlideTransitionEffect::Fade) tr.append_child("p:fade");
        else if (slide.transition == SlideTransitionEffect::Push) tr.append_child("p:push").append_attribute("dir") = "l";
        else if (slide.transition == SlideTransitionEffect::Wipe) tr.append_child("p:wipe").append_attribute("dir") = "l";
        else if (slide.transition == SlideTransitionEffect::Zoom) tr.append_child("p:zoom").append_attribute("dir") = "in";
      }
    }

    // Native PresentationML <p:timing> click-step animation sequence
    if (!animated_shapes.empty() && !source_timings.CopyTo(sroot, slide, top_elem_sp_ids)) {
      std::stable_sort(animated_shapes.begin(), animated_shapes.end(),
                       [](const AnimatedShapeInfo& a, const AnimatedShapeInfo& b) {
                         const std::uint32_t oa = a.order ? a.order : 1000000u + static_cast<std::uint32_t>(a.seq);
                         const std::uint32_t ob = b.order ? b.order : 1000000u + static_cast<std::uint32_t>(b.seq);
                         return oa < ob;
                       });
      auto t_root = sroot.append_child("p:timing").append_child("p:tnLst").append_child("p:par");
      auto root_ctn = t_root.append_child("p:cTn");
      root_ctn.append_attribute("id") = "1";
      root_ctn.append_attribute("dur") = "indefinite";
      root_ctn.append_attribute("restart") = "never";
      root_ctn.append_attribute("nodeType") = "tmRoot";
      auto seq = root_ctn.append_child("p:childTnLst").append_child("p:seq");
      seq.append_attribute("concurrent") = "1";
      seq.append_attribute("nextAc") = "seek";
      auto seq_ctn = seq.append_child("p:cTn");
      seq_ctn.append_attribute("id") = "2";
      seq_ctn.append_attribute("dur") = "indefinite";
      seq_ctn.append_attribute("nodeType") = "mainSeq";
      auto main_lst = seq_ctn.append_child("p:childTnLst");
      unsigned long long tid = 3;
      for (const auto& info : animated_shapes) {
        auto click_par = main_lst.append_child("p:par");
        auto click_ctn = click_par.append_child("p:cTn");
        click_ctn.append_attribute("id") = tid++;
        click_ctn.append_attribute("fill") = "hold";
        auto eff_par = click_ctn.append_child("p:childTnLst").append_child("p:par");
        auto eff_ctn = eff_par.append_child("p:cTn");
        eff_ctn.append_attribute("id") = tid++;
        eff_ctn.append_attribute("presetID") =
            (info.anim == EntranceAnimation::FlyIn) ? "2"
            : (info.anim == EntranceAnimation::Fade || info.anim == EntranceAnimation::FadeOut) ? "10"
            : (info.anim == EntranceAnimation::Pulse) ? "26" : "1";
        eff_ctn.append_attribute("presetClass") =
            (info.anim == EntranceAnimation::FadeOut) ? "exit"
            : (info.anim == EntranceAnimation::Pulse) ? "emph"
            : (info.anim == EntranceAnimation::MotionPath) ? "path" : "entr";
        eff_ctn.append_attribute("nodeType") =
            (info.trigger == AnimationTrigger::WithPrevious) ? "withEffect"
            : (info.trigger == AnimationTrigger::AfterPrevious) ? "afterEffect" : "clickEffect";
        eff_ctn.append_attribute("dur") = std::to_string(info.duration_ms).c_str();
        eff_ctn.append_attribute("fill") = "hold";
        auto st_cond = eff_ctn.append_child("p:stCondLst").append_child("p:cond");
        st_cond.append_attribute("delay") = std::to_string(info.delay_ms).c_str();
        auto set_node = eff_ctn.append_child("p:childTnLst").append_child("p:set");
        auto bhvr = set_node.append_child("p:cBhvr");
        auto bctn = bhvr.append_child("p:cTn");
        bctn.append_attribute("id") = tid++;
        bctn.append_attribute("dur") = "1";
        bctn.append_attribute("fill") = "hold";
        bhvr.append_child("p:tgtEl").append_child("p:spTgt").append_attribute("spid") = info.spid;
        bhvr.append_child("p:attrNameLst").append_child("p:attrName").text().set("style.visibility");
        set_node.append_child("p:to").append_child("p:strVal").append_attribute("val") =
            (info.anim == EntranceAnimation::FadeOut) ? "hidden" : "visible";
      }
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
      nroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
      auto ntree = nroot.append_child("p:cSld").append_child("p:spTree");
      auto nnvg = ntree.append_child("p:nvGrpSpPr");
      auto ngcnv = nnvg.append_child("p:cNvPr");
      ngcnv.append_attribute("id") = "1";
      ngcnv.append_attribute("name") = "";
      nnvg.append_child("p:cNvGrpSpPr");
      nnvg.append_child("p:nvPr");
      ntree.append_child("p:grpSpPr");
      auto sp = ntree.append_child("p:sp");
      auto nv = sp.append_child("p:nvSpPr");
      auto cnv = nv.append_child("p:cNvPr");
      cnv.append_attribute("id") = "2";
      cnv.append_attribute("name") = "Notes";
      nv.append_child("p:cNvSpPr");
      nv.append_child("p:nvPr").append_child("p:ph").append_attribute("type") = "body";
      sp.append_child("p:spPr");
      auto txb = sp.append_child("p:txBody");
      pugi::xml_document notes_rels;
      auto links = notes_rels.append_child("Relationships");
      links.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
      std::uint32_t next_note_id = 1;
      EmitDrawingParagraphs(txb, slide.notes, {}, links, next_note_id);
      entries.push_back(MakeXmlEntry(npath, ndoc, opts.compress));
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
        const auto date = comment.date.empty() ? CommentTimestamp() : comment.date;
        auto write = [&](pugi::xml_node node, const std::string& author_name, const std::string& text) {
          node.append_attribute("id") = CommentGuid().c_str();
          node.append_attribute("authorId") = authors.Id(author_name).c_str();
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
          for (const auto& reply : comment.replies) {
            std::string reply_author = comment.author;
            std::string reply_text = reply;
            const auto sep = reply.find(": ");
            if (sep != std::string::npos && sep > 0 && reply.substr(0, sep) != comment.author) {
              reply_author = reply.substr(0, sep);
              reply_text = reply.substr(sep + 2);
            }
            write(replies.append_child("reply"), reply_author, reply_text);
          }
        }
        write(cm, comment.author, comment.text);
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
        cm.append_attribute("authorId") = ensure_legacy_author(slide.comments[ci].author);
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
    auto rel = pr.append_child("Relationship");
    rel.append_attribute("Id") = "rCommentAuthors";
    rel.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors";
    rel.append_attribute("Target") = "commentAuthors.xml";
    pugi::xml_document ca_doc;
    AddXmlDecl(ca_doc);
    auto ca_root = ca_doc.append_child("p:cmAuthorLst");
    ca_root.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
    for (std::size_t ai = 0; ai < legacy_author_order.size(); ++ai) {
      const std::string& aname = legacy_author_order[ai];
      auto a = ca_root.append_child("p:cmAuthor");
      a.append_attribute("id") = static_cast<unsigned long long>(ai);
      a.append_attribute("name") = aname.c_str();
      auto utf8_prefix_chars = [](std::string_view s, std::size_t max_cp) {
        std::size_t i = 0, cp = 0;
        while (i < s.size() && cp < max_cp) {
          const unsigned char c = static_cast<unsigned char>(s[i]);
          std::size_t len = (c < 0x80) ? 1 : (c < 0xE0) ? 2 : (c < 0xF0) ? 3 : 4;
          if (i + len > s.size()) break;
          i += len;
          ++cp;
        }
        return std::string(s.substr(0, i));
      };
      a.append_attribute("initials") = utf8_prefix_chars(aname, 2).c_str();
      a.append_attribute("lastIdx") = "1";
      a.append_attribute("clrIdx") = static_cast<unsigned long long>(ai % 8);
    }
    entries.push_back(MakeXmlEntry("ppt/commentAuthors.xml", ca_doc, opts.compress));
  }

  if (has_vba) {
    add_def("bin", "application/vnd.ms-office.vbaProject");
    auto rel = pr.append_child("Relationship");
    rel.append_attribute("Id") = "rVbaProject";
    rel.append_attribute("Type") = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
    rel.append_attribute("Target") = "vbaProject.bin";
    auto copy_vba_part = [&](const char* part_path) {
      if (const ZipEntryMeta* ent = source->Store().FindEntry(part_path, true)) {
        if (auto raw = source->Store().ReadEntry(*ent, source->Options().max_part_bytes); raw.Succeeded()) {
          entries.push_back(ZipWriteEntry{.path = part_path, .data = std::move(raw.Value()), .compress = opts.compress});
        }
      }
    };
    copy_vba_part("ppt/vbaProject.bin");
    copy_vba_part("ppt/_rels/vbaProject.bin.rels");
  }

  auto sld_sz = proot.append_child("p:sldSz");
  sld_sz.append_attribute("cx") = static_cast<long long>(std::llround(pres->slide_width_pt * 12700.0));
  sld_sz.append_attribute("cy") = static_cast<long long>(std::llround(pres->slide_height_pt * 12700.0));
  auto notes_sz = proot.append_child("p:notesSz");
  notes_sz.append_attribute("cx") = "6858000";
  notes_sz.append_attribute("cy") = "9144000";

  pugi::xml_document root_rels = BuildRootRels("ppt/presentation.xml");
  PreserveUnknownSourceParts(source, DocumentFormat::Pptx, "ppt/presentation.xml",
                             entries, ct, root_rels, prels, opts.compress);

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", root_rels, opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("ppt/presentation.xml", pdoc, opts.compress));
  entries.push_back(MakeXmlEntry("ppt/_rels/presentation.xml.rels", prels, opts.compress));
  return BuildZipArchive(entries);
}

} // namespace huxerui::office::internal
