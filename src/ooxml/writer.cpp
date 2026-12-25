#include "ooxml/format_writers.h"
#include "ooxml/opc.h"
#include "ooxml/ooxml_crypto.h"
#include "core/text_util.h"
#include "core/video.h"

#include <algorithm>
#include <cstdio>
#include <cstring>
#include <random>
#include <sstream>
#include <unordered_set>
#include <utility>

namespace huxerui::office::internal {

namespace {

std::string SerializeXml(const pugi::xml_document& doc) {
  std::ostringstream oss;
  doc.save(oss, "", pugi::format_raw, pugi::encoding_utf8);
  return oss.str();
}

} // namespace

std::vector<std::byte> StrToBytes(std::string_view s) {
  std::vector<std::byte> out(s.size());
  if (!s.empty()) std::memcpy(out.data(), s.data(), s.size());
  return out;
}

ZipWriteEntry MakeXmlEntry(std::string path, const pugi::xml_document& xml, bool compress) {
  return ZipWriteEntry{std::move(path), StrToBytes(SerializeXml(xml)), compress};
}

void AddXmlDecl(pugi::xml_document& doc) {
  auto decl = doc.prepend_child(pugi::node_declaration);
  decl.append_attribute("version") = "1.0";
  decl.append_attribute("encoding") = "UTF-8";
  decl.append_attribute("standalone") = "yes";
}

std::string CommentGuid() {
  static thread_local std::mt19937 generator(std::random_device{}());
  std::string guid = "{00000000-0000-4000-8000-000000000000}";
  for (char& c : guid) {
    if (c == '0') c = "0123456789ABCDEF"[generator() & 15];
  }
  guid[20] = "89AB"[generator() & 3];
  return guid;
}

CommentAuthors::CommentAuthors(bool presentation) : slides(presentation) {
  AddXmlDecl(xml);
  auto root = xml.append_child(slides ? "authorLst" : "personList");
  root.append_attribute("xmlns") = slides ? kSlideCommentsNs : kThreadedCommentsNs;
}

const std::string& CommentAuthors::Id(const std::string& name) {
  auto [it, added] = ids.try_emplace(name.empty() ? "Reviewer" : name);
  if (added) {
    it->second = CommentGuid();
    auto person = xml.document_element().append_child(slides ? "author" : "person");
    person.append_attribute("id") = it->second.c_str();
    person.append_attribute(slides ? "name" : "displayName") = it->first.c_str();
    person.append_attribute("userId") = it->first.c_str();
    person.append_attribute("providerId") = "None";
  }
  return it->second;
}

pugi::xml_document BuildCoreXml(const DocumentMetadata& m) {
  pugi::xml_document doc;
  AddXmlDecl(doc);
  auto root = doc.append_child("cp:coreProperties");
  root.append_attribute("xmlns:cp") = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
  root.append_attribute("xmlns:dc") = "http://purl.org/dc/elements/1.1/";
  root.append_attribute("xmlns:dcterms") = "http://purl.org/dc/terms/";
  root.append_attribute("xmlns:xsi") = "http://www.w3.org/2001/XMLSchema-instance";

  auto add_text = [&](const char* tag, const std::string& val) {
    if (!val.empty()) root.append_child(tag).text().set(val.c_str());
  };
  add_text("dc:title", m.title);
  add_text("dc:subject", m.subject);
  add_text("dc:creator", m.creator);
  add_text("dc:description", m.description);
  add_text("cp:keywords", m.keywords);
  add_text("cp:category", m.category);
  add_text("dc:language", m.language);
  add_text("cp:lastModifiedBy", m.last_modified_by);
  add_text("cp:revision", m.revision);
  if (!m.created.empty()) {
    auto n = root.append_child("dcterms:created");
    n.append_attribute("xsi:type") = "dcterms:W3CDTF";
    n.text().set(m.created.c_str());
  }
  if (!m.modified.empty()) {
    auto n = root.append_child("dcterms:modified");
    n.append_attribute("xsi:type") = "dcterms:W3CDTF";
    n.text().set(m.modified.c_str());
  }
  return doc;
}

pugi::xml_document BuildAppXml(const DocumentMetadata& m, const WriteOptions& opts) {
  pugi::xml_document doc;
  AddXmlDecl(doc);
  auto root = doc.append_child("Properties");
  root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
  const std::string app = (!m.application.empty() || !opts.set_default_producer)
                              ? m.application
                              : std::string("HuxerUI Lib-Office");
  const std::string ver = (!m.app_version.empty() || !opts.set_default_producer)
                              ? m.app_version
                              : std::string("0.3.0");
  if (!app.empty()) root.append_child("Application").text().set(app.c_str());
  if (!ver.empty()) root.append_child("AppVersion").text().set(ver.c_str());
  if (!m.company.empty()) root.append_child("Company").text().set(m.company.c_str());
  return doc;
}

pugi::xml_document BuildRootRels(const char* main_target) {
  pugi::xml_document doc;
  AddXmlDecl(doc);
  auto root = doc.append_child("Relationships");
  root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  auto add_rel = [&](const char* id, const char* type, const char* target) {
    auto r = root.append_child("Relationship");
    r.append_attribute("Id") = id;
    r.append_attribute("Type") = type;
    r.append_attribute("Target") = target;
  };
  add_rel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", main_target);
  add_rel("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml");
  add_rel("rId3", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties", "docProps/app.xml");
  return doc;
}

pugi::xml_document BuildChartSpaceXml(const OfficeChart& ch, bool include_sheet_refs) {
  pugi::xml_document chdoc;
  AddXmlDecl(chdoc);
  auto cs = chdoc.append_child("c:chartSpace");
  cs.append_attribute("xmlns:c") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  cs.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
  cs.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  if (ch.style_index) cs.append_child("c:style").append_attribute("val") = *ch.style_index;
  auto cnode = cs.append_child("c:chart");
  auto append_rich_title = [](pugi::xml_node parent, const std::string& text) {
    if (text.empty()) return;
    auto title_p = parent.append_child("c:title").append_child("c:tx").append_child("c:rich");
    title_p.append_child("a:bodyPr");
    title_p.append_child("a:lstStyle");
    title_p.append_child("a:p").append_child("a:r").append_child("a:t").text().set(text.c_str());
  };
  append_rich_title(cnode, ch.title);
  auto plot = cnode.append_child("c:plotArea");
  plot.append_child("c:layout");

  struct SeriesRef {
    std::size_t idx = 0;
    ChartKind kind = ChartKind::Bar;
    bool secondary = false;
    const std::string* name = nullptr;
    const std::vector<double>* vals = nullptr;
    const std::string* rgb = nullptr;
    bool write_source_ref = false;
  };
  std::vector<SeriesRef> all_series;
  all_series.push_back(SeriesRef{
      .idx = 0,
      .kind = ch.EffectivePrimaryKind(),
      .secondary = false,
      .name = &ch.series_name,
      .vals = &ch.values,
      .rgb = &ch.accent_rgb,
      .write_source_ref = include_sheet_refs,
  });
  for (std::size_t es = 0; es < ch.extra_series.size(); ++es) {
    all_series.push_back(SeriesRef{
        .idx = es + 1,
        .kind = ch.EffectiveExtraSeriesKind(es),
        .secondary = ch.extra_series[es].secondary_axis,
        .name = &ch.extra_series[es].name,
        .vals = &ch.extra_series[es].values,
        .rgb = &ch.extra_series[es].color_rgb,
        .write_source_ref = false,
    });
  }

  // Group series into ECMA-376 plotArea chart-type elements by (kind, secondary_axis)
  struct PlotGroup {
    ChartKind kind = ChartKind::Bar;
    bool secondary = false;
    std::vector<const SeriesRef*> items;
  };
  std::vector<PlotGroup> groups;
  const bool is_pie_only = ((ch.kind == ChartKind::Pie || ch.kind == ChartKind::Doughnut) && !ch.IsComboOrDualAxis());
  if (is_pie_only) {
    PlotGroup g{.kind = ch.kind, .secondary = false};
    for (const auto& s : all_series) g.items.push_back(&s);
    groups.push_back(std::move(g));
  } else if (ch.kind == ChartKind::Radar && !ch.IsComboOrDualAxis()) {
    PlotGroup g{.kind = ChartKind::Radar, .secondary = false};
    for (const auto& s : all_series) g.items.push_back(&s);
    groups.push_back(std::move(g));
  } else {
    for (const auto& s : all_series) {
      ChartKind gk = (s.kind == ChartKind::Pie || s.kind == ChartKind::Doughnut ||
                      s.kind == ChartKind::Radar || s.kind == ChartKind::Combo)
                         ? ChartKind::Bar
                         : s.kind;
      auto it = std::find_if(groups.begin(), groups.end(), [&](const PlotGroup& g) {
        return g.kind == gk && g.secondary == s.secondary;
      });
      if (it == groups.end()) {
        groups.push_back(PlotGroup{.kind = gk, .secondary = s.secondary, .items = {&s}});
      } else {
        it->items.push_back(&s);
      }
    }
  }

  bool any_secondary = false;
  for (const auto& g : groups) {
    if (g.secondary) any_secondary = true;
    pugi::xml_node chart_type_node;
    if (g.kind == ChartKind::Doughnut) {
      chart_type_node = plot.append_child("c:doughnutChart");
      chart_type_node.append_child("c:varyColors").append_attribute("val") = "1";
    } else if (g.kind == ChartKind::Pie) {
      chart_type_node = plot.append_child("c:pieChart");
      chart_type_node.append_child("c:varyColors").append_attribute("val") = "1";
    } else if (g.kind == ChartKind::Radar) {
      chart_type_node = plot.append_child("c:radarChart");
      chart_type_node.append_child("c:radarStyle").append_attribute("val") = "marker";
    } else if (g.kind == ChartKind::Line) {
      chart_type_node = plot.append_child("c:lineChart");
      chart_type_node.append_child("c:grouping").append_attribute("val") =
          ch.stacked ? (ch.percent_stacked ? "percentStacked" : "stacked") : "standard";
    } else if (g.kind == ChartKind::Area) {
      chart_type_node = plot.append_child("c:areaChart");
      chart_type_node.append_child("c:grouping").append_attribute("val") =
          ch.stacked ? (ch.percent_stacked ? "percentStacked" : "stacked") : "standard";
    } else if (g.kind == ChartKind::Scatter) {
      chart_type_node = plot.append_child("c:scatterChart");
      chart_type_node.append_child("c:scatterStyle").append_attribute("val") = "marker";
    } else {
      chart_type_node = plot.append_child("c:barChart");
      chart_type_node.append_child("c:barDir").append_attribute("val") = ch.horizontal_bars ? "bar" : "col";
      chart_type_node.append_child("c:grouping").append_attribute("val") =
          ch.stacked ? (ch.percent_stacked ? "percentStacked" : "stacked") : "clustered";
    }

    for (const SeriesRef* sr : g.items) {
      auto ser = chart_type_node.append_child("c:ser");
      ser.append_child("c:idx").append_attribute("val") = static_cast<unsigned long long>(sr->idx);
      ser.append_child("c:order").append_attribute("val") = static_cast<unsigned long long>(sr->idx);
      if (sr->name && !sr->name->empty()) ser.append_child("c:tx").append_child("c:v").text().set(sr->name->c_str());
      const std::string norm_rgb = sr->rgb ? NormalizeRgb6(*sr->rgb) : std::string{};
      if (norm_rgb.size() == 6) {
        auto sp = ser.append_child("c:spPr");
        if (g.kind == ChartKind::Line || g.kind == ChartKind::Radar || g.kind == ChartKind::Scatter) {
          sp.append_child("a:ln").append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") =
              norm_rgb.c_str();
        } else {
          sp.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = norm_rgb.c_str();
        }
      }
      const bool is_scatter = (g.kind == ChartKind::Scatter);
      const auto& vals = *sr->vals;
      if (is_scatter) {
        auto xval = ser.append_child("c:xVal");
        bool all_num = !ch.categories.empty();
        std::vector<double> xnums;
        if (all_num) {
          xnums.reserve(ch.categories.size());
          for (const auto& cat_s : ch.categories) {
            char* endp = nullptr;
            const double dv = std::strtod(cat_s.c_str(), &endp);
            if (endp == cat_s.c_str() || (endp && *endp != '\0')) {
              all_num = false;
              break;
            }
            xnums.push_back(dv);
          }
        }
        const std::size_t xcnt = all_num ? xnums.size() : vals.size();
        pugi::xml_node xcache;
        if (sr->write_source_ref && !ch.source_range.empty()) {
          auto xref = xval.append_child("c:numRef");
          xref.append_child("c:f").text().set(ch.source_range.c_str());
          xcache = xref.append_child("c:numCache");
        } else {
          xcache = xval.append_child("c:numLit");
        }
        xcache.append_child("c:ptCount").append_attribute("val") = static_cast<unsigned long long>(xcnt);
        for (std::size_t k = 0; k < xcnt; ++k) {
          auto pt = xcache.append_child("c:pt");
          pt.append_attribute("idx") = static_cast<unsigned long long>(k);
          char xbuf[64];
          std::snprintf(xbuf, sizeof(xbuf), "%.12g", all_num ? xnums[k] : static_cast<double>(k + 1));
          pt.append_child("c:v").text().set(xbuf);
        }
      } else if (!ch.categories.empty()) {
        auto cat = ser.append_child("c:cat");
        pugi::xml_node cache;
        if (sr->write_source_ref && !ch.source_range.empty()) {
          auto sr_node = cat.append_child("c:strRef");
          sr_node.append_child("c:f").text().set(ch.source_range.c_str());
          cache = sr_node.append_child("c:strCache");
        } else {
          cache = cat.append_child("c:strLit");
        }
        cache.append_child("c:ptCount").append_attribute("val") = static_cast<unsigned long long>(ch.categories.size());
        for (std::size_t k = 0; k < ch.categories.size(); ++k) {
          auto pt = cache.append_child("c:pt");
          pt.append_attribute("idx") = static_cast<unsigned long long>(k);
          pt.append_child("c:v").text().set(ch.categories[k].c_str());
        }
      }
      auto val = ser.append_child(is_scatter ? "c:yVal" : "c:val");
      pugi::xml_node val_cache;
      if (include_sheet_refs && sr->idx < ch.series_ranges.size() && !ch.series_ranges[sr->idx].empty()) {
        auto ref = val.append_child("c:numRef");
        ref.append_child("c:f").text().set(ch.series_ranges[sr->idx].c_str());
        val_cache = ref.append_child("c:numCache");
      } else {
        val_cache = val.append_child("c:numLit");
      }
      val_cache.append_child("c:ptCount").append_attribute("val") = static_cast<unsigned long long>(vals.size());
      for (std::size_t k = 0; k < vals.size(); ++k) {
        auto pt = val_cache.append_child("c:pt");
        pt.append_attribute("idx") = static_cast<unsigned long long>(k);
        char vbuf[64];
        std::snprintf(vbuf, sizeof(vbuf), "%.12g", vals[k]);
        pt.append_child("c:v").text().set(vbuf);
      }
      if (ch.show_trendline && sr->idx == 0 && !is_pie_only && g.kind != ChartKind::Radar) {
        ser.append_child("c:trendline").append_child("c:trendlineType").append_attribute("val") = "linear";
      }
    }

    chart_type_node.append_child("c:dLbls").append_child("c:showVal").append_attribute("val") =
        ch.show_data_labels ? "1" : "0";
    if (g.kind == ChartKind::Doughnut) {
      chart_type_node.append_child("c:holeSize").append_attribute("val") = "50";
    }
    if (!is_pie_only) {
      if (g.secondary) {
        chart_type_node.append_child("c:axId").append_attribute("val") = "3";
        chart_type_node.append_child("c:axId").append_attribute("val") = "4";
      } else {
        chart_type_node.append_child("c:axId").append_attribute("val") = "1";
        chart_type_node.append_child("c:axId").append_attribute("val") = "2";
      }
    }
  }

  if (!is_pie_only) {
    const bool primary_is_scatter = !groups.empty() && groups.front().kind == ChartKind::Scatter;
    auto cax = plot.append_child(primary_is_scatter ? "c:valAx" : "c:catAx");
    cax.append_child("c:axId").append_attribute("val") = "1";
    cax.append_child("c:scaling").append_child("c:orientation").append_attribute("val") = "minMax";
    cax.append_child("c:delete").append_attribute("val") = "0";
    cax.append_child("c:axPos").append_attribute("val") = "b";
    cax.append_child("c:crossAx").append_attribute("val") = "2";

    auto vax = plot.append_child("c:valAx");
    vax.append_child("c:axId").append_attribute("val") = "2";
    vax.append_child("c:scaling").append_child("c:orientation").append_attribute("val") = "minMax";
    vax.append_child("c:delete").append_attribute("val") = "0";
    vax.append_child("c:axPos").append_attribute("val") = "l";
    append_rich_title(vax, ch.primary_axis_title);
    vax.append_child("c:crossAx").append_attribute("val") = "1";

    if (any_secondary) {
      auto cax2 = plot.append_child("c:catAx");
      cax2.append_child("c:axId").append_attribute("val") = "3";
      cax2.append_child("c:scaling").append_child("c:orientation").append_attribute("val") = "minMax";
      cax2.append_child("c:delete").append_attribute("val") = "1";
      cax2.append_child("c:axPos").append_attribute("val") = "t";
      cax2.append_child("c:crossAx").append_attribute("val") = "4";

      auto vax2 = plot.append_child("c:valAx");
      vax2.append_child("c:axId").append_attribute("val") = "4";
      vax2.append_child("c:scaling").append_child("c:orientation").append_attribute("val") = "minMax";
      vax2.append_child("c:delete").append_attribute("val") = "0";
      vax2.append_child("c:axPos").append_attribute("val") = "r";
      append_rich_title(vax2, ch.secondary_axis_title);
      vax2.append_child("c:crossAx").append_attribute("val") = "3";
      vax2.append_child("c:crosses").append_attribute("val") = "max";
    }
  }
  if (ch.show_legend) {
    cnode.append_child("c:legend").append_child("c:legendPos").append_attribute("val") = "b";
  }
  return chdoc;
}

std::string NormalizeRgb6(std::string_view hex) {
  if (!hex.empty() && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() == 8) hex.remove_prefix(2);
  if (hex.size() != 6) return {};
  std::string out(hex);
  for (char& ch : out) {
    if (ch >= 'a' && ch <= 'f') {
      ch = static_cast<char>(ch - 'a' + 'A');
    } else if (!((ch >= '0' && ch <= '9') || (ch >= 'A' && ch <= 'F'))) {
      return {};
    }
  }
  return out;
}

std::string MediaExtFromMimeOrPath(const MediaAsset& asset) {
  if (asset.content_type == "image/jpeg" || asset.content_type == "image/jpg") return "jpeg";
  if (asset.content_type == "image/gif") return "gif";
  if (asset.content_type == "image/webp") return "webp";
  if (asset.content_type == "image/bmp") return "bmp";
  if (const std::size_t dot = asset.part_path.find_last_of('.'); dot != std::string::npos) {
    std::string ext = asset.part_path.substr(dot + 1);
    for (char& ch : ext) {
      if (ch >= 'A' && ch <= 'Z') ch = static_cast<char>(ch - 'A' + 'a');
    }
    if (!ext.empty() && ext.size() <= 5) return ext;
  }
  return "png";
}

const char* MimeForImageExt(std::string_view ext) {
  if (ext == "jpg" || ext == "jpeg") return "image/jpeg";
  if (ext == "gif") return "image/gif";
  if (ext == "webp") return "image/webp";
  if (ext == "bmp") return "image/bmp";
  if (ext == "svg") return "image/svg+xml";
  if (ext == "emf") return "image/x-emf";
  if (ext == "wmf") return "image/x-wmf";
  if (ext == "tif" || ext == "tiff") return "image/tiff";
  return "image/png";
}

OfficeResult<std::string> VideoParts::Add(const OfficeVideo& video, const std::string& directory) {
  using Result = OfficeResult<std::string>;
  if (auto it = names.find(video.media_id); it != names.end()) return Result::Success(it->second);
  auto data = VideoAccess::Read(doc, video);
  if (!data.Succeeded()) return Result::Failure(std::move(data.Error()));
  const auto mime = VideoAccess::Mime(doc, video);
  if (!mime.starts_with("video/") || data->empty()) {
    return Result::Failure({OfficeErrorCode::InvalidArgument, "Invalid embedded video", video.media_id});
  }
  auto suffix = VideoAccess::Extension(mime);
  if (suffix.empty()) suffix = ".bin";
  const auto name = "media/video" + std::to_string(names.size() + 1) + std::string(suffix);
  const auto part = directory + "/" + name;
  auto type = types.append_child("Override");
  type.append_attribute("PartName") = ("/" + part).c_str();
  type.append_attribute("ContentType") = mime.c_str();
  entries.push_back({part, std::move(data.Value()), false});
  names.emplace(video.media_id, name);
  return Result::Success(name);
}

namespace {

bool IsWriterOwnedPart(std::string_view lower_path, DocumentFormat format) {
  if (lower_path == "[content_types].xml" || lower_path == "_rels/.rels" ||
      lower_path == "docprops/core.xml" || lower_path == "docprops/app.xml") {
    return true;
  }
  if (format == DocumentFormat::Docx) {
    if (lower_path == "word/document.xml" || lower_path == "word/_rels/document.xml.rels" ||
        lower_path == "word/styles.xml" || lower_path == "word/numbering.xml" ||
        lower_path == "word/comments.xml" || lower_path == "word/commentsextended.xml" ||
        lower_path == "word/footnotes.xml" || lower_path == "word/endnotes.xml" ||
        lower_path == "word/_rels/comments.xml.rels" || lower_path == "word/_rels/footnotes.xml.rels" ||
        lower_path == "word/_rels/endnotes.xml.rels") {
      return true;
    }
    return lower_path.starts_with("word/header") || lower_path.starts_with("word/footer") ||
           lower_path.starts_with("word/_rels/header") || lower_path.starts_with("word/_rels/footer") ||
           lower_path.starts_with("word/media/") || lower_path.starts_with("word/charts/");
  }
  if (format == DocumentFormat::Xlsx) {
    if (lower_path == "xl/workbook.xml" || lower_path == "xl/_rels/workbook.xml.rels" ||
        lower_path == "xl/styles.xml" || lower_path == "xl/sharedstrings.xml" ||
        lower_path == "xl/calcchain.xml") {
      return true;
    }
    return lower_path.starts_with("xl/worksheets/") || lower_path.starts_with("xl/chartsheets/") ||
           lower_path.starts_with("xl/drawings/") ||
           lower_path.starts_with("xl/charts/") || lower_path.starts_with("xl/tables/") ||
           lower_path.starts_with("xl/comments") || lower_path.starts_with("xl/threadedcomments/") ||
           lower_path.starts_with("xl/persons/") || lower_path.starts_with("xl/media/");
  }
  if (format == DocumentFormat::Pptx) {
    if (lower_path == "ppt/presentation.xml" || lower_path == "ppt/_rels/presentation.xml.rels" ||
        lower_path == "ppt/commentauthors.xml" || lower_path == "ppt/authors.xml") {
      return true;
    }
    return lower_path.starts_with("ppt/slides/") || lower_path.starts_with("ppt/notesslides/") ||
           lower_path.starts_with("ppt/comments/") || lower_path.starts_with("ppt/slidemasters/") ||
           lower_path.starts_with("ppt/slidelayouts/") || lower_path.starts_with("ppt/charts/") ||
           lower_path.starts_with("ppt/media/");
  }
  return false;
}

std::optional<std::string> RelsOwnerPathLower(std::string_view lower_path) {
  if (!lower_path.ends_with(".rels")) return std::nullopt;
  const std::size_t pos = lower_path.rfind("/_rels/");
  if (pos != std::string_view::npos) {
    const std::string_view dir = lower_path.substr(0, pos);
    const std::string_view fname = lower_path.substr(pos + 7, lower_path.size() - (pos + 7) - 5);
    if (fname.empty()) return std::string{};
    return std::string(dir) + "/" + std::string(fname);
  }
  if (lower_path.starts_with("_rels/")) {
    const std::string_view fname = lower_path.substr(6, lower_path.size() - 6 - 5);
    return std::string(fname);
  }
  return std::nullopt;
}

std::string ExtensionLowerOf(std::string_view path) {
  const std::size_t dot = path.rfind('.');
  const std::size_t slash = path.rfind('/');
  if (dot == std::string_view::npos || (slash != std::string_view::npos && dot < slash)) return {};
  return ToLowerAscii(path.substr(dot + 1));
}

std::string RelativeTargetFromPart(std::string_view owner_part, std::string_view target_part) {
  auto split_dirs = [](std::string_view p) {
    std::vector<std::string_view> segs;
    std::size_t pos = 0;
    while (pos < p.size()) {
      const std::size_t slash = p.find('/', pos);
      if (slash == std::string_view::npos) {
        segs.push_back(p.substr(pos));
        break;
      }
      if (slash > pos) segs.push_back(p.substr(pos, slash - pos));
      pos = slash + 1;
    }
    return segs;
  };
  std::vector<std::string_view> src_dirs = split_dirs(owner_part);
  if (!src_dirs.empty()) src_dirs.pop_back(); // drop filename
  const std::vector<std::string_view> dst_segs = split_dirs(target_part);
  std::size_t common = 0;
  while (common < src_dirs.size() && common < dst_segs.size() &&
         ToLowerAscii(src_dirs[common]) == ToLowerAscii(dst_segs[common])) {
    ++common;
  }
  std::string out;
  for (std::size_t i = common; i < src_dirs.size(); ++i) {
    if (!out.empty()) out.push_back('/');
    out.append("..");
  }
  for (std::size_t i = common; i < dst_segs.size(); ++i) {
    if (!out.empty()) out.push_back('/');
    out.append(dst_segs[i]);
  }
  return out;
}

} // namespace

void PreserveUnknownSourceParts(const PackageImpl* source,
                                DocumentFormat format,
                                std::string_view main_part_path,
                                std::vector<ZipWriteEntry>& entries,
                                pugi::xml_document& content_types,
                                pugi::xml_document& root_rels,
                                pugi::xml_document& main_rels,
                                bool compress) {
  if (!source || source->Format() != format) return;

  std::unordered_set<std::string> emitted_lower;
  emitted_lower.reserve(entries.size() + 16);
  for (const auto& e : entries) {
    emitted_lower.insert(ToLowerAscii(ZipStore::NormalizePath(e.path)));
  }
  emitted_lower.insert("[content_types].xml");
  emitted_lower.insert("_rels/.rels");
  emitted_lower.insert("docprops/core.xml");
  emitted_lower.insert("docprops/app.xml");
  emitted_lower.insert(ToLowerAscii(ZipStore::NormalizePath(main_part_path)));

  std::vector<std::string> preserved_paths;
  std::unordered_set<std::string> preserved_lower;

  for (const auto& ent : source->Store().Entries()) {
    if (ent.is_directory) continue;
    const std::string& norm = ent.normalized_name;
    if (norm.empty() || norm.front() == '/' || norm.find("..") != std::string::npos) continue;
    const std::string lp = ToLowerAscii(norm);
    if (emitted_lower.contains(lp)) continue;
    if (IsWriterOwnedPart(lp, format)) continue;
    if (auto owner = RelsOwnerPathLower(lp); owner.has_value()) {
      if (owner->empty() || IsWriterOwnedPart(*owner, format)) continue;
    }
    auto raw = source->Store().ReadEntry(ent, source->Options().max_part_bytes);
    if (!raw.Succeeded()) continue;
    entries.push_back(ZipWriteEntry{
        .path = norm,
        .data = std::move(raw.Value()),
        .compress = compress,
    });
    emitted_lower.insert(lp);
    preserved_lower.insert(lp);
    preserved_paths.push_back(norm);
  }

  // Merge Content-Types cleanly (deduplicating any pre-existing Default entries too).
  if (pugi::xml_node troot = content_types.document_element()) {
    std::unordered_set<std::string> existing_def;
    std::unordered_set<std::string> existing_ovr;
    std::vector<pugi::xml_node> dup_nodes;
    for (pugi::xml_node ch : troot.children()) {
      if (ch.type() != pugi::node_element) continue;
      const std::string_view n = NodeLocalName(ch);
      if (n == "Default") {
        const std::string ext = ToLowerAscii(ch.attribute("Extension").as_string());
        if (!ext.empty() && !existing_def.insert(ext).second) dup_nodes.push_back(ch);
      } else if (n == "Override") {
        const std::string pn = ToLowerAscii(ZipStore::NormalizePath(ch.attribute("PartName").as_string()));
        if (!pn.empty() && !existing_ovr.insert(pn).second) dup_nodes.push_back(ch);
      }
    }
    for (pugi::xml_node d : dup_nodes) troot.remove_child(d);

    const auto& src_ovr = source->OverrideContentTypes();
    const auto& src_def = source->DefaultContentTypes();
    // Preserve macro-enabled main-part ContentType if a VBA project binary was carried over.
    const bool kept_vba = std::any_of(preserved_lower.begin(), preserved_lower.end(), [](const std::string& p) {
      return p.ends_with("vbaproject.bin");
    });
    if (kept_vba) {
      const std::string main_lp = ToLowerAscii(ZipStore::NormalizePath(main_part_path));
      if (auto oit = src_ovr.find(main_lp);
          oit != src_ovr.end() && ToLowerAscii(oit->second).find("macroenabled") != std::string::npos) {
        for (pugi::xml_node ch : troot.children()) {
          if (ch.type() == pugi::node_element && NodeLocalName(ch) == "Override" &&
              ToLowerAscii(ZipStore::NormalizePath(ch.attribute("PartName").as_string())) == main_lp) {
            ch.attribute("ContentType").set_value(oit->second.c_str());
            break;
          }
        }
      }
    }
    for (const std::string& p : preserved_paths) {
      const std::string lp = ToLowerAscii(p);
      if (auto oit = src_ovr.find(lp); oit != src_ovr.end()) {
        if (existing_ovr.insert(lp).second) {
          auto o = troot.append_child("Override");
          o.append_attribute("PartName") = ("/" + p).c_str();
          o.append_attribute("ContentType") = oit->second.c_str();
        }
      } else if (const std::string ext = ExtensionLowerOf(p); !ext.empty()) {
        if (auto dit = src_def.find(ext); dit != src_def.end() && existing_def.insert(ext).second) {
          auto d = troot.append_child("Default");
          d.append_attribute("Extension") = ext.c_str();
          d.append_attribute("ContentType") = dit->second.c_str();
        }
      }
    }
  }

  // Merge relationships pointing to preserved parts for both _rels/.rels and the main part .rels.
  auto merge_rels = [&](std::string_view src_owner, pugi::xml_document& dst_doc, std::string_view dst_owner) {
    pugi::xml_node rroot = dst_doc.document_element();
    if (!rroot) return;
    std::unordered_set<std::string> used_ids;
    std::unordered_set<std::string> used_keys;
    for (pugi::xml_node ch : rroot.children()) {
      if (ch.type() != pugi::node_element || NodeLocalName(ch) != "Relationship") continue;
      used_ids.insert(ch.attribute("Id").as_string());
      const std::string tp = ToLowerAscii(ch.attribute("Type").as_string());
      const std::string tgt = ToLowerAscii(PackageImpl::ResolveTarget(dst_owner, ch.attribute("Target").as_string()));
      used_keys.insert(tp + "\n" + tgt);
    }

    const RelationshipMap src_rels = source->LoadRelationships(src_owner);
    std::vector<const OpcRelationship*> sorted;
    sorted.reserve(src_rels.size());
    for (const auto& [id, rel] : src_rels) sorted.push_back(&rel);
    std::sort(sorted.begin(), sorted.end(),
              [](const OpcRelationship* a, const OpcRelationship* b) { return a->id < b->id; });

    std::size_t next_gen = 1;
    for (const OpcRelationship* rel : sorted) {
      if (rel->is_external || rel->resolved_target.empty()) continue;
      const std::string resolved_lower = ToLowerAscii(rel->resolved_target);
      if (!preserved_lower.contains(resolved_lower)) continue;
      const std::string key = ToLowerAscii(rel->type) + "\n" + resolved_lower;
      if (!used_keys.insert(key).second) continue;

      std::string rid = rel->id;
      if (rid.empty() || !used_ids.insert(rid).second) {
        do {
          rid = "rPreserved" + std::to_string(next_gen++);
        } while (!used_ids.insert(rid).second);
      }
      const std::string rel_target = RelativeTargetFromPart(dst_owner, rel->resolved_target);
      auto node = rroot.append_child("Relationship");
      node.append_attribute("Id") = rid.c_str();
      node.append_attribute("Type") = rel->type.c_str();
      node.append_attribute("Target") = rel_target.c_str();
    }
  };

  merge_rels("", root_rels, "");
  merge_rels(source->MainPartPath(), main_rels, main_part_path);
}

} // namespace huxerui::office::internal

namespace huxerui::office {

OfficeResult<Bytes> OfficeDocument::SaveToBytes(WriteOptions options) const {
  if (media_source_ && media_source_->Truncated()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::LimitExceeded, "Cannot save a document truncated by the cell limit", {}, std::nullopt});
  }
  OfficeResult<Bytes> zip = OfficeResult<Bytes>::Failure(
      {OfficeErrorCode::UnsupportedFormat, "Unsupported format", {}, std::nullopt});
  switch (Format()) {
    case DocumentFormat::Docx: zip = internal::SerializeDocx(*this, options); break;
    case DocumentFormat::Xlsx: zip = internal::SerializeXlsx(*this, options); break;
    case DocumentFormat::Pptx: zip = internal::SerializePptx(*this, options); break;
    case DocumentFormat::Unknown:
      return OfficeResult<Bytes>::Failure(
          {OfficeErrorCode::UnsupportedFormat, "Cannot save document with Unknown format", {}, std::nullopt});
  }
  if (!zip.Succeeded() || options.password.empty()) return zip;
  return internal::EncryptOoxmlPackage(zip.Value(), options.password);
}

} // namespace huxerui::office
