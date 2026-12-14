#include "internal/format_writers.h"
#include "internal/ooxml_crypto.h"
#include "internal/video.h"

#include <cstdio>
#include <cstring>
#include <random>
#include <sstream>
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
                              : std::string("0.2.0");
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
  } else if (ch.kind == ChartKind::Area) {
    chart_type_node = plot.append_child("c:areaChart");
    chart_type_node.append_child("c:grouping").append_attribute("val") =
        ch.stacked ? (ch.percent_stacked ? "percentStacked" : "stacked") : "standard";
  } else if (ch.kind == ChartKind::Scatter) {
    chart_type_node = plot.append_child("c:scatterChart");
    chart_type_node.append_child("c:scatterStyle").append_attribute("val") = "marker";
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
    const std::string norm_rgb = NormalizeRgb6(rgb);
    if (norm_rgb.size() == 6) {
      ser.append_child("c:spPr").append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") =
          norm_rgb.c_str();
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

std::string NormalizeRgb6(std::string_view hex) {
  if (!hex.empty() && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() == 8) hex.remove_prefix(2);
  if (hex.size() != 6) return {};
  std::string out(hex);
  for (char& ch : out) {
    if (ch >= 'a' && ch <= 'f') ch = static_cast<char>(ch - 'a' + 'A');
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
  return "image/png";
}

OfficeResult<std::string> VideoParts::Add(const OfficeVideo& video, const std::string& directory) {
  using Result = OfficeResult<std::string>;
  if (auto it = names.find(video.media_id); it != names.end()) return Result::Success(it->second);
  auto data = VideoAccess::Read(doc, video);
  if (!data.Succeeded()) return Result::Failure(std::move(data.Error()));
  const auto mime = VideoAccess::Mime(doc, video);
  if (!mime.starts_with("video/") || data.Value().empty()) {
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

} // namespace huxerui::office::internal

namespace huxerui::office {

OfficeResult<Bytes> OfficeDocument::SaveToBytes(WriteOptions options) const {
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
