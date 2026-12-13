#include <huxerui/office/document.h>

#include "internal/drawing_theme.h"
#include "internal/format_parsers.h"
#include "internal/worksheet_geometry.h"
#include "internal/comments.h"
#include "internal/opc.h"
#include "internal/word_fields.h"
#include "internal/print_area.h"
#include "internal/zip.h"
#include "internal/video.h"

#include <pugixml.hpp>

#include <algorithm>
#include <chrono>
#include <cmath>
#include <map>
#include <random>
#include <set>
#include <cstdio>
#include <cstring>
#include <sstream>
#include <unordered_map>
#include <unordered_set>

namespace huxerui::office {

namespace {

std::string SerializeXml(const pugi::xml_document& doc) {
  std::ostringstream oss;
  doc.save(oss, "", pugi::format_raw, pugi::encoding_utf8);
  return oss.str();
}

std::vector<std::byte> StrToBytes(std::string_view s) {
  std::vector<std::byte> out(s.size());
  if (!s.empty()) std::memcpy(out.data(), s.data(), s.size());
  return out;
}

internal::ZipWriteEntry MakeXmlEntry(std::string path, const pugi::xml_document& xml, bool compress) {
  return internal::ZipWriteEntry{std::move(path), StrToBytes(SerializeXml(xml)), compress};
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

constexpr auto kThreadedCommentsNs = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
constexpr auto kSlideCommentsNs = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";

struct CommentAuthors {
  pugi::xml_document xml;
  std::unordered_map<std::string, std::string> ids;
  bool slides;

  explicit CommentAuthors(bool presentation) : slides(presentation) {
    AddXmlDecl(xml);
    auto root = xml.append_child(slides ? "authorLst" : "personList");
    root.append_attribute("xmlns") = slides ? kSlideCommentsNs : kThreadedCommentsNs;
  }

  const std::string& Id(const std::string& name) {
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
};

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
  add_text("cp:lastModifiedBy", m.last_modified_by);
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

std::string ToArgb8(std::string_view rgb6) {
  const std::string n = NormalizeRgb6(rgb6);
  return n.empty() ? std::string{} : ("FF" + n);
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

pugi::xml_node AppendDocxParagraph(pugi::xml_node parent,
                         const OfficeParagraph& p,
                         std::vector<std::pair<std::string, std::string>>& ext_links,
                         PageNumberFormat format = PageNumberFormat::SimpleNumber) {
  const auto height = p.line_height;
  auto pnode = parent.append_child("w:p");
  const bool has_spacing = (p.space_before_pt > 0.01 || p.space_after_pt > 0.01 ||
                            std::fabs(p.line_spacing - 1.15) > 0.001 || height.rule != LineHeightRule::Multiple);
  const bool has_ind = (p.indent_left_pt > 0.01 || p.indent_right_pt > 0.01 || std::fabs(p.first_line_indent_pt) > 0.01);
  const std::string shd_rgb = NormalizeRgb6(p.shading_rgb);
  if (p.heading_level > 0 || !p.style_id.empty() || p.align != ParagraphAlign::Default ||
      p.list.has_value() || has_spacing || has_ind || !shd_rgb.empty() ||
      p.page_break_before || p.keep_with_next || p.keep_lines_together || !p.widow_control ||
      !p.tab_stops.empty()) {
    auto ppr = pnode.append_child("w:pPr");
    if (p.heading_level >= 1 && p.heading_level <= 6) {
      ppr.append_child("w:pStyle").append_attribute("w:val") =
          ("Heading" + std::to_string(p.heading_level)).c_str();
      ppr.append_child("w:outlineLvl").append_attribute("w:val") =
          static_cast<unsigned>(p.heading_level - 1);
    } else if (!p.style_id.empty()) {
      ppr.append_child("w:pStyle").append_attribute("w:val") = p.style_id.c_str();
    }
    if (p.keep_with_next) ppr.append_child("w:keepNext");
    if (p.keep_lines_together) ppr.append_child("w:keepLines");
    if (p.page_break_before) ppr.append_child("w:pageBreakBefore");
    if (!p.widow_control) ppr.append_child("w:widowControl").append_attribute("w:val") = "0";
    if (p.list.has_value()) {
      auto np = ppr.append_child("w:numPr");
      np.append_child("w:ilvl").append_attribute("w:val") = p.list->level;
      np.append_child("w:numId").append_attribute("w:val") = p.list->is_ordered ? "2" : "1";
    }
    if (!shd_rgb.empty()) {
      auto shd = ppr.append_child("w:shd");
      shd.append_attribute("w:val") = "clear";
      shd.append_attribute("w:color") = "auto";
      shd.append_attribute("w:fill") = shd_rgb.c_str();
    }
    if (!p.tab_stops.empty()) {
      auto tabs = ppr.append_child("w:tabs");
      for (const auto& ts : p.tab_stops) {
        auto t = tabs.append_child("w:tab");
        const char* v = "left";
        if (ts.align == TabAlign::Center) v = "center";
        else if (ts.align == TabAlign::Right) v = "right";
        else if (ts.align == TabAlign::Decimal) v = "decimal";
        t.append_attribute("w:val") = v;
        t.append_attribute("w:pos") = static_cast<int>(std::llround(ts.position_pt * 20.0));
      }
    }
    if (has_spacing) {
      auto sp = ppr.append_child("w:spacing");
      if (p.space_before_pt > 0.01) sp.append_attribute("w:before") = static_cast<int>(std::llround(p.space_before_pt * 20.0));
      if (p.space_after_pt > 0.01) sp.append_attribute("w:after") = static_cast<int>(std::llround(p.space_after_pt * 20.0));
      if (height.rule != LineHeightRule::Multiple) {
        sp.append_attribute("w:line") = static_cast<int>(std::llround(height.points * 20));
        sp.append_attribute("w:lineRule") = height.rule == LineHeightRule::Exact ? "exact" : "atLeast";
      } else if (p.line_spacing > 0.1) {
        sp.append_attribute("w:line") = static_cast<int>(std::llround(p.line_spacing * 240.0));
        sp.append_attribute("w:lineRule") = "auto";
      }
    }
    if (has_ind) {
      auto ind = ppr.append_child("w:ind");
      if (p.indent_left_pt > 0.01) ind.append_attribute("w:left") = static_cast<int>(std::llround(p.indent_left_pt * 20.0));
      if (p.indent_right_pt > 0.01) ind.append_attribute("w:right") = static_cast<int>(std::llround(p.indent_right_pt * 20.0));
      if (p.first_line_indent_pt > 0.01) {
        ind.append_attribute("w:firstLine") = static_cast<int>(std::llround(p.first_line_indent_pt * 20.0));
      } else if (p.first_line_indent_pt < -0.01) {
        ind.append_attribute("w:hanging") = static_cast<int>(std::llround(-p.first_line_indent_pt * 20.0));
      }
    }
    if (p.align != ParagraphAlign::Default) {
      const char* jc = "left";
      if (p.align == ParagraphAlign::Center) jc = "center";
      else if (p.align == ParagraphAlign::Right) jc = "right";
      else if (p.align == ParagraphAlign::Justify) jc = "both";
      ppr.append_child("w:jc").append_attribute("w:val") = jc;
    }
  }

  for (const auto& run : p.runs) {
    pugi::xml_node container = pnode;
    if (!run.hyperlink.empty()) {
      const std::string rid = "rLink" + std::to_string(ext_links.size() + 1);
      ext_links.emplace_back(rid, run.hyperlink);
      container = pnode.append_child("w:hyperlink");
      container.append_attribute("r:id") = rid.c_str();
    }
    if (run.is_insertion) {
      auto ins = container.append_child("w:ins");
      ins.append_attribute("w:id") = "1";
      ins.append_attribute("w:author") = run.revision_author.c_str();
      ins.append_attribute("w:date") = run.revision_date.c_str();
      container = ins;
    } else if (run.is_deletion) {
      auto del = container.append_child("w:del");
      del.append_attribute("w:id") = "2";
      del.append_attribute("w:author") = run.revision_author.c_str();
      del.append_attribute("w:date") = run.revision_date.c_str();
      container = del;
    }

    if (run.page_field) {
      container = container.append_child("w:fldSimple");
      container.append_attribute("w:instr") = *run.page_field == PageField::Total ? "NUMPAGES" :
          format == PageNumberFormat::RomanLower ? "PAGE \\* roman" : "PAGE";
      container.append_attribute("w:dirty") = "true";
    }
    auto rnode = container.append_child("w:r");
    if (run.bold || run.italic || run.underline || run.strikethrough || run.hidden ||
        run.superscript || run.subscript || !run.highlight.empty() ||
        run.font_size_pt.has_value() || !run.color_rgb.empty() || !run.font_family.empty() ||
        !run.east_asia_font.empty() || std::fabs(run.char_spacing_pt) > 0.01 || run.char_scale_percent != 100) {
      auto rpr = rnode.append_child("w:rPr");
      if (!run.font_family.empty() || !run.east_asia_font.empty()) {
        auto rf = rpr.append_child("w:rFonts");
        if (!run.font_family.empty()) {
          rf.append_attribute("w:ascii") = run.font_family.c_str();
          rf.append_attribute("w:hAnsi") = run.font_family.c_str();
        }
        if (!run.east_asia_font.empty()) {
          rf.append_attribute("w:eastAsia") = run.east_asia_font.c_str();
        }
      }
      if (run.bold) rpr.append_child("w:b");
      if (run.italic) rpr.append_child("w:i");
      if (run.strikethrough) rpr.append_child("w:strike");
      if (run.hidden) rpr.append_child("w:vanish");
      if (!run.color_rgb.empty()) {
        const std::string cnorm = NormalizeRgb6(run.color_rgb);
        if (!cnorm.empty()) rpr.append_child("w:color").append_attribute("w:val") = cnorm.c_str();
      }
      if (run.font_size_pt) {
        rpr.append_child("w:sz").append_attribute("w:val") =
            static_cast<int>(std::llround(*run.font_size_pt * 2.0));
      }
      if (std::fabs(run.char_spacing_pt) > 0.01) {
        rpr.append_child("w:spacing").append_attribute("w:val") =
            static_cast<int>(std::llround(run.char_spacing_pt * 20.0));
      }
      if (run.char_scale_percent != 100) {
        rpr.append_child("w:w").append_attribute("w:val") = std::clamp(run.char_scale_percent, 50, 200);
      }
      if (!run.highlight.empty()) {
        const std::string hnorm = NormalizeRgb6(run.highlight);
        if (!hnorm.empty()) {
          auto shd = rpr.append_child("w:shd");
          shd.append_attribute("w:val") = "clear";
          shd.append_attribute("w:color") = "auto";
          shd.append_attribute("w:fill") = hnorm.c_str();
        } else {
          rpr.append_child("w:highlight").append_attribute("w:val") = run.highlight.c_str();
        }
      }
      if (run.underline) rpr.append_child("w:u").append_attribute("w:val") = "single";
      if (run.superscript) rpr.append_child("w:vertAlign").append_attribute("w:val") = "superscript";
      else if (run.subscript) rpr.append_child("w:vertAlign").append_attribute("w:val") = "subscript";
    }
    std::size_t start = 0;
    while (start < run.text.size()) {
      const auto end = run.text.find_first_of("\t\n", start);
      if (end != start) {
        auto tnode = rnode.append_child(run.is_deletion ? "w:delText" : "w:t");
        tnode.append_attribute("xml:space") = "preserve";
        tnode.text().set(run.text.substr(start, end - start).c_str());
      }
      if (end == std::string::npos) break;
      rnode.append_child(run.text[end] == '\t' ? "w:tab" : "w:br");
      start = end + 1;
    }
  }
  return pnode;
}

constexpr auto kVideoRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video";
constexpr auto kVideoMetadata = "urn:huxerui:office:video";

struct VideoParts {
  const OfficeDocument& doc;
  std::vector<internal::ZipWriteEntry>& entries;
  pugi::xml_node types;
  std::unordered_map<std::string, std::string> names;

  OfficeResult<std::string> Add(const OfficeVideo& video, const std::string& directory) {
    using Result = OfficeResult<std::string>;
    if (auto it = names.find(video.media_id); it != names.end()) return Result::Success(it->second);
    auto data = internal::VideoAccess::Read(doc, video);
    if (!data.Succeeded()) return Result::Failure(std::move(data.Error()));
    const auto mime = internal::VideoAccess::Mime(doc, video);
    if (!mime.starts_with("video/") || data.Value().empty()) {
      return Result::Failure({OfficeErrorCode::InvalidArgument, "Invalid embedded video", video.media_id});
    }
    auto suffix = internal::VideoAccess::Extension(mime);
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
};

OfficeResult<Bytes> SerializeDocx(const OfficeDocument& doc, const WriteOptions& opts) {
  const WordDocument* w = doc.AsWord();
  if (!w) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document does not contain Word content", {}, std::nullopt});
  }

  std::vector<internal::ZipWriteEntry> entries;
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
  add_ovr("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
  add_ovr("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
  add_ovr("/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");

  pugi::xml_document drels;
  AddXmlDecl(drels);
  auto dr = drels.append_child("Relationships");
  dr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  auto add_drel = [&](const std::string& id, const char* type, const std::string& target, bool ext = false) {
    auto r = dr.append_child("Relationship");
    r.append_attribute("Id") = id.c_str();
    r.append_attribute("Type") = type;
    r.append_attribute("Target") = target.c_str();
    if (ext) r.append_attribute("TargetMode") = "External";
  };
  add_drel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
  add_drel("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", "numbering.xml");

  std::unordered_map<std::string, std::string> img_rid_map;
  std::size_t next_img_idx = 1;
  auto ensure_word_image = [&](const std::string& media_id) -> OfficeResult<std::string> {
    if (auto it = img_rid_map.find(media_id); it != img_rid_map.end()) return OfficeResult<std::string>::Success(it->second);
    const MediaAsset* asset = doc.FindMedia(media_id);
    auto data = internal::PackageImpl::ReadMedia(doc, media_id);
    if (!data.Succeeded()) return OfficeResult<std::string>::Failure(std::move(data.Error()));
    const std::string ext = MediaExtFromMimeOrPath(*asset);
    add_def(ext, MimeForImageExt(ext));
    const std::string idx_s = std::to_string(next_img_idx++);
    const std::string fname = "image" + idx_s + "." + ext;
    const std::string rid = "rImg" + idx_s;
    entries.push_back(internal::ZipWriteEntry{
        .path = "word/media/" + fname,
        .data = std::move(data.Value()),
        .compress = false,
    });
    add_drel(rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "media/" + fname);
    img_rid_map.emplace(media_id, rid);
    return OfficeResult<std::string>::Success(rid);
  };

  std::vector<std::pair<std::string, std::string>> ext_links;
  pugi::xml_document body_doc;
  AddXmlDecl(body_doc);
  auto root = body_doc.append_child("w:document");
  root.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  root.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  root.append_attribute("xmlns:wp") = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  root.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
  root.append_attribute("xmlns:pic") = "http://schemas.openxmlformats.org/drawingml/2006/picture";

  if (const std::string bg_rgb = NormalizeRgb6(w->page_color_rgb); !bg_rgb.empty()) {
    root.append_child("w:background").append_attribute("w:color") = bg_rgb.c_str();
  }

  VideoParts videos{doc, entries, troot};
  auto body = root.append_child("w:body");
  std::uint32_t doc_pr_id = 1;

  std::vector<std::string> comment_ids;
  std::unordered_set<std::string> used_ids;
  std::unordered_map<std::size_t, std::vector<std::size_t>> block_comments;
  std::size_t next_id = 1;
  for (const auto& comment : w->comments) {
    auto id = comment.id;
    while (id.empty() || !used_ids.insert(id).second) id = std::to_string(next_id++);
    if (auto block = internal::WordCommentBlock(comment.anchor)) {
      block_comments[*block].push_back(comment_ids.size());
    }
    comment_ids.push_back(std::move(id));
  }

  std::size_t section_index = 0;
  for (std::size_t i = 0; i < w->blocks.size(); ++i) {
    const auto& blk = w->blocks[i];
    if (blk.kind == BlockKind::SectionBreak) section_index = blk.section_index;
    const auto previous = body.last_child();
    if (blk.kind == BlockKind::Paragraph) {
      AppendDocxParagraph(body, blk.paragraph, ext_links);
    } else if (blk.kind == BlockKind::Table) {
      auto tbl = body.append_child("w:tbl");
      auto tblpr = tbl.append_child("w:tblPr");
      if (blk.table.width_pt) {
        auto tw = tblpr.append_child("w:tblW");
        tw.append_attribute("w:w") = static_cast<int>(std::llround(*blk.table.width_pt * 20.0));
        tw.append_attribute("w:type") = "dxa";
      } else if (blk.table.width_percent < 99.5) {
        auto tw = tblpr.append_child("w:tblW");
        tw.append_attribute("w:w") = static_cast<int>(std::llround(std::clamp(blk.table.width_percent, 10.0, 100.0) * 50.0));
        tw.append_attribute("w:type") = "pct";
      }
      if (blk.table.table_align == ParagraphAlign::Center || blk.table.table_align == ParagraphAlign::Right) {
        tblpr.append_child("w:jc").append_attribute("w:val") =
            (blk.table.table_align == ParagraphAlign::Center) ? "center" : "right";
      }
      if (!blk.table.caption.empty()) {
        tblpr.append_child("w:tblCaption").append_attribute("w:val") = blk.table.caption.c_str();
      }
      auto tborders = tblpr.append_child("w:tblBorders");
      const std::string bcol = NormalizeRgb6(blk.table.border_color_rgb).empty()
                                   ? std::string("CBD5E1")
                                   : NormalizeRgb6(blk.table.border_color_rgb);
      const TableBorderSides sides = blk.table.EffectiveBorders();
      const int bsz = std::clamp(static_cast<int>(std::llround(blk.table.border_width_pt * 8.0)), 2, 96);
      auto emit_tb = [&](const char* side, bool on) {
        auto n = tborders.append_child(side);
        n.append_attribute("w:val") = on ? "single" : "none";
        if (on) {
          n.append_attribute("w:sz") = bsz;
          n.append_attribute("w:space") = "0";
          n.append_attribute("w:color") = bcol.c_str();
        }
      };
      emit_tb("w:top", sides.top);
      emit_tb("w:left", sides.left);
      emit_tb("w:bottom", sides.bottom);
      emit_tb("w:right", sides.right);
      emit_tb("w:insideH", sides.inside_h);
      emit_tb("w:insideV", sides.inside_v);
      auto write_margins = [](pugi::xml_node mar, const TableCellMargins& margins) {
        auto emit = [&](const char* side, double points) {
          auto m = mar.append_child(side);
          m.append_attribute("w:w") = static_cast<int>(std::llround(std::max(0.0, points) * 20.0));
          m.append_attribute("w:type") = "dxa";
        };
        emit("w:top", margins.top);
        emit("w:left", margins.left);
        emit("w:bottom", margins.bottom);
        emit("w:right", margins.right);
      };
      if (blk.table.cell_margins || std::fabs(blk.table.cell_padding_pt - 5.4) > 0.05) {
        const double pad = blk.table.cell_padding_pt;
        write_margins(tblpr.append_child("w:tblCellMar"), blk.table.cell_margins.value_or(TableCellMargins{pad, pad}));
      }

      if (!blk.table.col_widths_pt.empty()) {
        auto grid = tbl.append_child("w:tblGrid");
        for (double w_pt : blk.table.col_widths_pt) {
          grid.append_child("w:gridCol").append_attribute("w:w") = static_cast<int>(std::round(w_pt * 20.0));
        }
      }
      for (const auto& row : blk.table.rows) {
        auto tr = tbl.append_child("w:tr");
        if (row.is_header_row || row.min_height_pt > 0.0 || row.cant_split) {
          auto trpr = tr.append_child("w:trPr");
          if (row.cant_split) trpr.append_child("w:cantSplit");
          if (row.is_header_row) trpr.append_child("w:tblHeader");
          if (row.min_height_pt > 0.0) {
            auto height = trpr.append_child("w:trHeight");
            height.append_attribute("w:val") = static_cast<int>(std::round(row.min_height_pt * 20.0));
            if (row.exact_height) height.append_attribute("w:hRule") = "exact";
          }
        }
        std::uint32_t skip_horiz = 0;
        for (const auto& cell : row.cells) {
          if (skip_horiz > 0) {
            --skip_horiz;
            continue;
          }
          if (cell.col_span > 1) skip_horiz = cell.col_span - 1;
          auto tc = tr.append_child("w:tc");
          auto tcpr = tc.append_child("w:tcPr");
          if (cell.col_span > 1) tcpr.append_child("w:gridSpan").append_attribute("w:val") = cell.col_span;
          if (cell.row_span > 1) tcpr.append_child("w:vMerge").append_attribute("w:val") = "restart";
          else if (cell.is_merged_continuation) tcpr.append_child("w:vMerge");
          if (const std::string cshd = NormalizeRgb6(cell.background_rgb); !cshd.empty()) {
            auto shd = tcpr.append_child("w:shd");
            shd.append_attribute("w:val") = "clear";
            shd.append_attribute("w:color") = "auto";
            shd.append_attribute("w:fill") = cshd.c_str();
          }
          if (cell.margins) write_margins(tcpr.append_child("w:tcMar"), *cell.margins);
          if (cell.vertical_align == TableVerticalAlign::Center) {
            tcpr.append_child("w:vAlign").append_attribute("w:val") = "center";
          } else if (cell.vertical_align == TableVerticalAlign::Bottom) {
            tcpr.append_child("w:vAlign").append_attribute("w:val") = "bottom";
          }
          if (cell.paragraphs.empty()) tc.append_child("w:p");
          else for (const auto& p : cell.paragraphs) AppendDocxParagraph(tc, p, ext_links);
        }
      }
    } else if (blk.kind == BlockKind::Video) {
      const auto& video = blk.video;
      // Word readers without the Lib-Office extension still display the title as ordinary text.
      auto p = body.append_child("w:p");
      p.append_attribute("xmlns:mc") = "http://schemas.openxmlformats.org/markup-compatibility/2006";
      p.append_attribute("xmlns:hvo") = kVideoMetadata;
      p.append_attribute("mc:Ignorable") = "hvo";
      p.append_attribute("hvo:videoTitle") = video.title.c_str();
      p.append_attribute("hvo:duration") = video.duration_text.c_str();
      p.append_attribute("hvo:width") = video.width_pt;
      p.append_attribute("hvo:height") = video.height_pt;
      p.append_attribute("hvo:mime") = video.mime_type.c_str();
      p.append_child("w:r").append_child("w:t").text().set(video.title.empty() ? "Video" : video.title.c_str());
      if (!video.media_id.empty() || !video.source_path.empty()) {
        auto target = video.source_path;
        if (!video.media_id.empty()) {
          auto part = videos.Add(video, "word");
          if (!part.Succeeded()) return OfficeResult<Bytes>::Failure(std::move(part.Error()));
          target = std::move(part.Value());
        }
        const auto rid = "rVideo" + std::to_string(i + 1);
        add_drel(rid, kVideoRelationship, target, video.media_id.empty());
        p.append_attribute("hvo:videoRel") = rid.c_str();
      }
    } else if (blk.kind == BlockKind::Image && !blk.image_id.empty()) {
      const auto relation = ensure_word_image(blk.image_id);
      if (!relation.Succeeded()) return OfficeResult<Bytes>::Failure(relation.Error());
      const auto& img_rid = relation.Value();
      const auto* asset = doc.FindMedia(blk.image_id);
      const PageSetup setup = section_index < w->sections.size() ? w->sections[section_index] : PageSetup{};
      const double printable = std::max(1.0, setup.width_pt - setup.margin_left_pt - setup.margin_right_pt);
      const double w_pt = printable * std::clamp(blk.image_width_percent, 0.01, 100.0) / 100.0;
      const double h_pt = asset && asset->height_pt.value_or(0) > 0 && asset->width_pt.value_or(0) > 0
                            ? w_pt * *asset->height_pt / *asset->width_pt : w_pt * 0.5625;
      const long long cx = static_cast<long long>(std::llround(w_pt * 12700.0));
      const long long cy = static_cast<long long>(std::llround(h_pt * 12700.0));

      auto p = AppendDocxParagraph(body, blk.paragraph, ext_links);
      auto drw = p.append_child("w:r").append_child("w:drawing");
      const bool floating = blk.image_wrap != ImageWrapMode::Inline;
      auto inl = drw.append_child(floating ? "wp:anchor" : "wp:inline");
      if (floating) {
        inl.append_attribute("simplePos") = "0";
        inl.append_attribute("relativeHeight") = doc_pr_id;
        inl.append_attribute("behindDoc") = blk.image_wrap == ImageWrapMode::BehindText ? "1" : "0";
        inl.append_attribute("locked") = "0";
        inl.append_attribute("layoutInCell") = "1";
        inl.append_attribute("allowOverlap") = "1";
        auto pos = inl.append_child("wp:simplePos");
        pos.append_attribute("x") = "0";
        pos.append_attribute("y") = "0";
        auto ph = inl.append_child("wp:positionH");
        ph.append_attribute("relativeFrom") = "column";
        ph.append_child("wp:align").text().set(blk.image_wrap == ImageWrapMode::SquareLeft ? "left" :
                                                blk.image_wrap == ImageWrapMode::SquareRight ? "right" : "center");
        auto pv = inl.append_child("wp:positionV");
        pv.append_attribute("relativeFrom") = "paragraph";
        pv.append_child("wp:posOffset").text().set("0");
      }
      auto ext = inl.append_child("wp:extent");
      ext.append_attribute("cx") = cx;
      ext.append_attribute("cy") = cy;
      if (floating) {
        if (blk.image_wrap == ImageWrapMode::SquareLeft || blk.image_wrap == ImageWrapMode::SquareRight) {
          inl.append_child("wp:wrapSquare").append_attribute("wrapText") = "bothSides";
        } else {
          inl.append_child("wp:wrapNone");
        }
      }
      auto dpr = inl.append_child("wp:docPr");
      dpr.append_attribute("id") = doc_pr_id++;
      dpr.append_attribute("name") = "Picture";
      if (!blk.image_caption.empty()) dpr.append_attribute("descr") = blk.image_caption.c_str();
      auto gd = inl.append_child("a:graphic").append_child("a:graphicData");
      gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/picture";
      auto pic = gd.append_child("pic:pic");
      auto nv = pic.append_child("pic:nvPicPr");
      auto cnv = nv.append_child("pic:cNvPr");
      cnv.append_attribute("id") = doc_pr_id++;
      cnv.append_attribute("name") = "Picture";
      if (!blk.image_caption.empty()) cnv.append_attribute("descr") = blk.image_caption.c_str();
      nv.append_child("pic:cNvPicPr");
      auto bf = pic.append_child("pic:blipFill");
      bf.append_child("a:blip").append_attribute("r:embed") = img_rid.c_str();
      bf.append_child("a:stretch").append_child("a:fillRect");
      auto sppr = pic.append_child("pic:spPr");
      auto xfrm = sppr.append_child("a:xfrm");
      auto off = xfrm.append_child("a:off");
      off.append_attribute("x") = "0";
      off.append_attribute("y") = "0";
      auto xext = xfrm.append_child("a:ext");
      xext.append_attribute("cx") = cx;
      xext.append_attribute("cy") = cy;
      sppr.append_child("a:prstGeom").append_attribute("prst") = "rect";
    } else if (blk.kind == BlockKind::PageBreak) {
      body.append_child("w:p").append_child("w:r").append_child("w:br").append_attribute("w:type") = "page";
    } else if (blk.kind == BlockKind::SectionBreak) {
      const PageSetup sps = (blk.section_index > 0 && blk.section_index - 1 < w->sections.size())
                                ? w->sections[blk.section_index - 1]
                                : (!w->sections.empty() ? w->sections.front() : PageSetup{});
      auto sp_p = body.append_child("w:p");
      auto sp_sect = sp_p.append_child("w:pPr").append_child("w:sectPr");
      sp_sect.append_child("w:type").append_attribute("w:val") = blk.section_continuous ? "continuous" : "nextPage";
      auto pgsz = sp_sect.append_child("w:pgSz");
      pgsz.append_attribute("w:w") = static_cast<int>(std::llround(sps.width_pt * 20.0));
      pgsz.append_attribute("w:h") = static_cast<int>(std::llround(sps.height_pt * 20.0));
      if (sps.landscape) pgsz.append_attribute("w:orient") = "landscape";
      if (sps.columns > 1) sp_sect.append_child("w:cols").append_attribute("w:num") = sps.columns;
    } else if (blk.kind == BlockKind::HorizontalRule) {
      auto ppr = body.append_child("w:p").append_child("w:pPr");
      auto btm = ppr.append_child("w:pBdr").append_child("w:bottom");
      btm.append_attribute("w:val") = "single";
      btm.append_attribute("w:sz") = "6";
      btm.append_attribute("w:color") = "CBD5E1";
    } else if (blk.kind == BlockKind::TextBox) {
      for (const auto& p : blk.textbox_paragraphs) AppendDocxParagraph(body, p, ext_links);
    } else if (blk.kind == BlockKind::Toc) {
      auto sdt = body.append_child("w:sdt");
      auto spr = sdt.append_child("w:sdtPr");
      auto dpo = spr.append_child("w:docPartObj");
      dpo.append_child("w:docPartGallery").append_attribute("w:val") = "Table of Contents";
      dpo.append_child("w:docPartUnique");
      auto sc = sdt.append_child("w:sdtContent");
      {
        auto hp = sc.append_child("w:p");
        hp.append_child("w:pPr").append_child("w:pStyle").append_attribute("w:val") = "TOCHeading";
        auto hr = hp.append_child("w:r");
        hr.append_child("w:rPr").append_child("w:b");
        hr.append_child("w:t").text().set(blk.toc.title.empty() ? "Table of Contents" : blk.toc.title.c_str());
      }
      {
        auto fp = sc.append_child("w:p");
        const std::string instr = "TOC \\o \"1-" + std::to_string(std::clamp<std::uint32_t>(blk.toc.max_level, 1, 6)) +
                                  "\" \\h \\z \\u" + (blk.toc.show_page_numbers ? "" : " \\n");
        fp.append_child("w:fldSimple").append_attribute("w:instr") = instr.c_str();
      }
      for (const auto& entry : blk.toc.entries) {
        auto ep = sc.append_child("w:p");
        ep.append_child("w:pPr").append_child("w:pStyle").append_attribute("w:val") =
            ("TOC" + std::to_string(std::clamp<std::uint32_t>(entry.level, 1, 6))).c_str();
        ep.append_child("w:r").append_child("w:t").text().set(entry.title.c_str());
        if (blk.toc.show_page_numbers) {
          ep.append_child("w:r").append_child("w:tab");
          ep.append_child("w:r").append_child("w:t").text().set(std::to_string(entry.page_number).c_str());
        }
      }
    }
    if (auto it = block_comments.find(i); it != block_comments.end()) {
      auto p = previous ? previous.next_sibling() : body.first_child();
      if (p && std::string_view(p.name()) != "w:p") {
        p = p.find_node([](pugi::xml_node node) { return std::string_view(node.name()) == "w:p"; });
      }
      if (p) {
        for (auto index : it->second) {
          auto ref = p.append_child("w:r").append_child("w:commentReference");
          ref.append_attribute("w:id") = comment_ids[index].c_str();
        }
      }
    }
  }

  const PageSetup ps = !w->sections.empty() ? w->sections.front() : PageSetup{};
  auto sect = body.append_child("w:sectPr");
  for (bool footer : {false, true}) {
    for (auto kind : {HeaderFooterVariant::Default, HeaderFooterVariant::First, HeaderFooterVariant::Even}) {
      if (kind == HeaderFooterVariant::First && !w->different_first_page) continue;
      if (kind == HeaderFooterVariant::Even && !w->different_odd_even) continue;
      const auto paragraphs = internal::RunningParagraphs(*w, footer, kind);
      if (paragraphs.empty()) continue;
      const std::string name = footer ? "footer" : "header";
      const std::string suffix = std::to_string(static_cast<unsigned>(kind) + 1);
      const std::string file = name + suffix + ".xml";
      const std::string rid = (footer ? "rFtr" : "rHdr") + suffix;
      add_ovr("/word/" + file, ("application/vnd.openxmlformats-officedocument.wordprocessingml." + name + "+xml").c_str());
      add_drel(rid, ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + name).c_str(), file);
      pugi::xml_document part;
      AddXmlDecl(part);
      auto part_root = part.append_child(footer ? "w:ftr" : "w:hdr");
      part_root.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
      part_root.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
      for (const auto& p : paragraphs) AppendDocxParagraph(part_root, p, ext_links, w->page_number_format);
      entries.push_back(MakeXmlEntry("word/" + file, part, opts.compress));
      auto ref = sect.append_child(footer ? "w:footerReference" : "w:headerReference");
      ref.append_attribute("w:type") = kind == HeaderFooterVariant::First ? "first" :
                                       kind == HeaderFooterVariant::Even ? "even" : "default";
      ref.append_attribute("r:id") = rid.c_str();
    }
  }
  if (w->different_odd_even) {
    add_ovr("/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml");
    add_drel("rSettings", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings", "settings.xml");
    pugi::xml_document settings;
    AddXmlDecl(settings);
    auto part_root = settings.append_child("w:settings");
    part_root.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    part_root.append_child("w:evenAndOddHeaders");
    entries.push_back(MakeXmlEntry("word/settings.xml", settings, opts.compress));
  }
  if (w->different_first_page) sect.append_child("w:titlePg");
  auto pgsz = sect.append_child("w:pgSz");
  pgsz.append_attribute("w:w") = static_cast<int>(std::llround(ps.width_pt * 20.0));
  pgsz.append_attribute("w:h") = static_cast<int>(std::llround(ps.height_pt * 20.0));
  if (ps.landscape) pgsz.append_attribute("w:orient") = "landscape";
  auto pgmar = sect.append_child("w:pgMar");
  pgmar.append_attribute("w:header") = static_cast<int>(std::llround(ps.header_distance_pt * 20.0));
  pgmar.append_attribute("w:footer") = static_cast<int>(std::llround(ps.footer_distance_pt * 20.0));
  pgmar.append_attribute("w:top") = static_cast<int>(std::llround(ps.margin_top_pt * 20.0));
  pgmar.append_attribute("w:right") = static_cast<int>(std::llround(ps.margin_right_pt * 20.0));
  pgmar.append_attribute("w:bottom") = static_cast<int>(std::llround(ps.margin_bottom_pt * 20.0));
  pgmar.append_attribute("w:left") = static_cast<int>(std::llround(ps.margin_left_pt * 20.0));
  if (w->columns > 1) {
    sect.append_child("w:cols").append_attribute("w:num") = w->columns;
  }

  pugi::xml_document styles_doc;
  AddXmlDecl(styles_doc);
  auto sroot = styles_doc.append_child("w:styles");
  sroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  for (int h = 1; h <= 6; ++h) {
    auto st = sroot.append_child("w:style");
    st.append_attribute("w:type") = "paragraph";
    st.append_attribute("w:styleId") = ("Heading" + std::to_string(h)).c_str();
    st.append_child("w:name").append_attribute("w:val") = ("heading " + std::to_string(h)).c_str();
    st.append_child("w:pPr").append_child("w:outlineLvl").append_attribute("w:val") = h - 1;
  }

  pugi::xml_document num_doc;
  AddXmlDecl(num_doc);
  auto nroot = num_doc.append_child("w:numbering");
  nroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  auto add_abs = [&](const char* id, const char* fmt, const char* txt) {
    auto a = nroot.append_child("w:abstractNum");
    a.append_attribute("w:abstractNumId") = id;
    auto lv = a.append_child("w:lvl");
    lv.append_attribute("w:ilvl") = "0";
    lv.append_child("w:numFmt").append_attribute("w:val") = fmt;
    lv.append_child("w:lvlText").append_attribute("w:val") = txt;
  };
  add_abs("1", "bullet", "\xE2\x80\xA2");
  add_abs("2", "decimal", "%1.");
  auto n1 = nroot.append_child("w:num");
  n1.append_attribute("w:numId") = "1";
  n1.append_child("w:abstractNumId").append_attribute("w:val") = "1";
  auto n2 = nroot.append_child("w:num");
  n2.append_attribute("w:numId") = "2";
  n2.append_child("w:abstractNumId").append_attribute("w:val") = "2";

  if (!w->comments.empty()) {
    add_drel("rId3", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments", "comments.xml");
    add_ovr("/word/comments.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml");
    pugi::xml_document cdoc;
    AddXmlDecl(cdoc);
    auto croot = cdoc.append_child("w:comments");
    croot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const bool threaded = std::any_of(w->comments.begin(), w->comments.end(), [](const OfficeComment& c) {
      return c.resolved || !c.replies.empty();
    });
    pugi::xml_document extended;
    pugi::xml_node extensions;
    if (threaded) {
      add_drel("rCommentsEx", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
               "commentsExtended.xml");
      add_ovr("/word/commentsExtended.xml", "application/vnd.ms-word.commentsExtended+xml");
      croot.append_attribute("xmlns:mc") = "http://schemas.openxmlformats.org/markup-compatibility/2006";
      croot.append_attribute("xmlns:w14") = "http://schemas.microsoft.com/office/word/2010/wordml";
      croot.append_attribute("mc:Ignorable") = "w14";
      AddXmlDecl(extended);
      extensions = extended.append_child("w15:commentsEx");
      extensions.append_attribute("xmlns:w15") = "http://schemas.microsoft.com/office/word/2012/wordml";
    }
    unsigned int paragraph_id = 0;
    auto write_message = [&](const OfficeComment& c, const std::string& id, const std::string& parent) {
      auto cn = croot.append_child("w:comment");
      cn.append_attribute("w:id") = id.c_str();
      cn.append_attribute("w:author") = c.author.c_str();
      if (!c.date.empty()) cn.append_attribute("w:date") = c.date.c_str();
      if (!c.initials.empty()) cn.append_attribute("w:initials") = c.initials.c_str();
      auto p = cn.append_child("w:p");
      auto text = p.append_child("w:r").append_child("w:t");
      text.append_attribute("xml:space") = "preserve";
      text.text().set(c.text.c_str());
      if (!threaded) return std::string{};
      char key[9];
      std::snprintf(key, sizeof(key), "%08X", ++paragraph_id);
      p.append_attribute("w14:paraId") = key;
      auto ex = extensions.append_child("w15:commentEx");
      ex.append_attribute("w15:paraId") = key;
      if (!parent.empty()) ex.append_attribute("w15:paraIdParent") = parent.c_str();
      ex.append_attribute("w15:done") = c.resolved ? "1" : "0";
      return std::string(key);
    };
    for (std::size_t i = 0; i < w->comments.size(); ++i) {
      const auto& c = w->comments[i];
      const auto parent = write_message(c, comment_ids[i], {});
      for (const auto& reply : c.replies) {
        std::string id;
        do { id = std::to_string(next_id++); } while (!used_ids.insert(id).second);
        OfficeComment message{.author = c.author, .text = reply};
        const auto sep = reply.find(": ");
        if (sep != std::string::npos && sep && reply.substr(0, sep) != c.author) {
          message.author = reply.substr(0, sep);
          message.text = reply.substr(sep + 2);
        }
        write_message(message, id, parent);
      }
    }
    if (threaded) entries.push_back(MakeXmlEntry("word/commentsExtended.xml", extended, opts.compress));
    entries.push_back(MakeXmlEntry("word/comments.xml", cdoc, opts.compress));
  }

  if (!w->footnotes.empty()) {
    add_drel("rFootnotes", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes", "footnotes.xml");
    add_ovr("/word/footnotes.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml");
    pugi::xml_document fndoc;
    AddXmlDecl(fndoc);
    auto fnroot = fndoc.append_child("w:footnotes");
    fnroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    for (std::size_t i = 0; i < w->footnotes.size(); ++i) {
      const auto& fn = w->footnotes[i];
      auto node = fnroot.append_child("w:footnote");
      node.append_attribute("w:id") = fn.id.empty() ? std::to_string(i + 1).c_str() : fn.id.c_str();
      for (const auto& p : fn.paragraphs) AppendDocxParagraph(node, p, ext_links);
    }
    entries.push_back(MakeXmlEntry("word/footnotes.xml", fndoc, opts.compress));
  }

  if (!w->endnotes.empty()) {
    add_drel("rEndnotes", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes", "endnotes.xml");
    add_ovr("/word/endnotes.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml");
    pugi::xml_document enddoc;
    AddXmlDecl(enddoc);
    auto enroot = enddoc.append_child("w:endnotes");
    enroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    for (std::size_t i = 0; i < w->endnotes.size(); ++i) {
      const auto& en = w->endnotes[i];
      auto node = enroot.append_child("w:endnote");
      node.append_attribute("w:id") = en.id.empty() ? std::to_string(i + 1).c_str() : en.id.c_str();
      for (const auto& p : en.paragraphs) AppendDocxParagraph(node, p, ext_links);
    }
    entries.push_back(MakeXmlEntry("word/endnotes.xml", enddoc, opts.compress));
  }

  for (const auto& [rid, url] : ext_links) {
    add_drel(rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", url, true);
  }

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", BuildRootRels("word/document.xml"), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("word/document.xml", body_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/styles.xml", styles_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/numbering.xml", num_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/_rels/document.xml.rels", drels, opts.compress));
  return internal::BuildZipArchive(entries);
}

OfficeResult<Bytes> SerializeXlsx(const OfficeDocument& doc, const WriteOptions& opts) {
  const Workbook* wb = doc.AsWorkbook();
  if (!wb || wb->sheets.empty()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document must contain at least one Worksheet", {}, std::nullopt});
  }

  std::vector<std::string> sst;
  std::unordered_map<std::string, std::size_t> sst_map;
  auto intern = [&](const std::string& s) -> std::size_t {
    if (auto it = sst_map.find(s); it != sst_map.end()) return it->second;
    const std::size_t id = sst.size();
    sst.push_back(s);
    sst_map.emplace(s, id);
    return id;
  };

  struct FontDef {
    bool bold = false;
    bool italic = false;
    bool underline = false;
    std::string family = "Calibri";
    double size_pt = 11.0;
    std::string color_rgb;
    bool operator==(const FontDef&) const = default;
  };
  struct BorderDef {
    bool top = false;
    bool bottom = false;
    bool left = false;
    bool right = false;
    std::string color_rgb;
    bool operator==(const BorderDef&) const = default;
  };
  struct XfDef {
    std::uint32_t num_fmt_id = 0;
    std::uint32_t font_id = 0;
    std::uint32_t fill_id = 0;
    std::uint32_t border_id = 0;
    ParagraphAlign align = ParagraphAlign::Default;
    TableVerticalAlign valign = TableVerticalAlign::Center;
    bool wrap_text = false;
    bool operator==(const XfDef&) const = default;
  };
  struct DxfDef {
    std::string fill_rgb;
    std::string text_rgb;
    bool bold = false;
    bool operator==(const DxfDef&) const = default;
  };

  std::vector<std::pair<std::uint32_t, std::string>> custom_num_fmts;
  std::unordered_map<std::string, std::uint32_t> num_fmt_map;
  auto intern_num_fmt = [&](const std::string& fmt) -> std::uint32_t {
    if (fmt.empty() || fmt == "General") return 0;
    if (auto it = num_fmt_map.find(fmt); it != num_fmt_map.end()) return it->second;
    const std::uint32_t id = 164U + static_cast<std::uint32_t>(custom_num_fmts.size());
    custom_num_fmts.emplace_back(id, fmt);
    num_fmt_map.emplace(fmt, id);
    return id;
  };

  std::vector<FontDef> fonts;
  fonts.push_back(FontDef{.family = wb->sheets.front().normal_font_family, .size_pt = wb->sheets.front().normal_font_size_pt});
  auto intern_font = [&](const FontDef& f) -> std::uint32_t {
    for (std::size_t i = 0; i < fonts.size(); ++i) {
      if (fonts[i] == f) return static_cast<std::uint32_t>(i);
    }
    fonts.push_back(f);
    return static_cast<std::uint32_t>(fonts.size() - 1);
  };

  // Excel reserves fillId 0 (none) and fillId 1 (gray125); custom solid fills start at index 2.
  std::vector<std::string> solid_fills;
  auto intern_fill = [&](const std::string& rgb) -> std::uint32_t {
    const std::string norm = NormalizeRgb6(rgb);
    if (norm.empty()) return 0;
    for (std::size_t i = 0; i < solid_fills.size(); ++i) {
      if (solid_fills[i] == norm) return static_cast<std::uint32_t>(i + 2);
    }
    solid_fills.push_back(norm);
    return static_cast<std::uint32_t>(solid_fills.size() + 1);
  };

  std::vector<BorderDef> borders;
  borders.push_back(BorderDef{});
  auto intern_border = [&](const BorderDef& b) -> std::uint32_t {
    for (std::size_t i = 0; i < borders.size(); ++i) {
      if (borders[i] == b) return static_cast<std::uint32_t>(i);
    }
    borders.push_back(b);
    return static_cast<std::uint32_t>(borders.size() - 1);
  };

  std::vector<XfDef> xfs;
  xfs.push_back(XfDef{});
  auto intern_xf = [&](const OfficeCell& c) -> std::uint32_t {
    FontDef fd;
    fd.bold = c.bold;
    fd.italic = c.italic;
    fd.underline = c.underline;
    fd.family = c.font_family.empty() ? fonts.front().family : c.font_family;
    fd.size_pt = c.font_size_pt.value_or(fonts.front().size_pt);
    fd.color_rgb = NormalizeRgb6(c.text_rgb);

    BorderDef bd;
    bd.top = c.border_top;
    bd.bottom = c.border_bottom;
    bd.left = c.border_left;
    bd.right = c.border_right;
    if (bd.top || bd.bottom || bd.left || bd.right) {
      bd.color_rgb = NormalizeRgb6(c.border_rgb);
      if (bd.color_rgb.empty()) bd.color_rgb = "374151";
    }

    XfDef xf;
    xf.num_fmt_id = intern_num_fmt(c.number_format);
    xf.font_id = intern_font(fd);
    xf.fill_id = intern_fill(c.fill_rgb);
    xf.border_id = intern_border(bd);
    xf.align = c.align;
    xf.valign = c.vertical_align;
    xf.wrap_text = c.wrap_text;

    for (std::size_t i = 0; i < xfs.size(); ++i) {
      if (xfs[i] == xf) return static_cast<std::uint32_t>(i);
    }
    xfs.push_back(xf);
    return static_cast<std::uint32_t>(xfs.size() - 1);
  };

  const auto* source = internal::PackageImpl::Source(doc);
  internal::SpreadsheetPalette palette;
  pugi::xml_document theme;
  pugi::xml_document original_styles;
  if (source) {
    std::string styles_part = "xl/styles.xml";
    for (const auto& [id, rel] : source->LoadRelationships(source->MainPartPath())) {
      if (rel.is_external) continue;
      if (rel.type.ends_with("/styles")) styles_part = rel.resolved_target;
      if (rel.type.ends_with("/theme")) {
        auto xml = source->ReadXmlPart(rel.resolved_target);
        if (xml.Succeeded()) {
          theme = std::move(xml.Value());
          palette.theme.Load(theme.document_element());
        }
      }
    }
    auto original = source->ReadXmlPart(styles_part);
    if (original.Succeeded()) original_styles = std::move(original.Value());
  }
  auto original_root = original_styles.document_element();
  auto original_dxfs = internal::FindChildLocal(original_root, "dxfs");
  palette.LoadIndexed(original_root);
  std::vector<DxfDef> source_dxfs;
  for (auto node : original_dxfs.children()) {
    if (internal::NodeLocalName(node) != "dxf") continue;
    auto font = internal::FindChildLocal(node, "font");
    auto bold = internal::FindChildLocal(font, "b");
    auto pattern = internal::FindChildLocal(internal::FindChildLocal(node, "fill"), "patternFill");
    auto fill = palette.Resolve(internal::FindChildLocal(pattern, "bgColor"));
    if (fill.empty()) fill = palette.Resolve(internal::FindChildLocal(pattern, "fgColor"));
    source_dxfs.push_back({fill, palette.Resolve(internal::FindChildLocal(font, "color")),
                           bold && bold.attribute("val").as_bool(true)});
  }
  const auto dxf_offset = static_cast<std::uint32_t>(source_dxfs.size());
  std::vector<DxfDef> dxfs;
  auto intern_dxf = [&](const std::string& fill_rgb, const std::string& text_rgb, bool bold) -> std::uint32_t {
    DxfDef d{NormalizeRgb6(fill_rgb), NormalizeRgb6(text_rgb), bold};
    auto found = std::find(source_dxfs.begin(), source_dxfs.end(), d);
    if (found != source_dxfs.end()) return static_cast<std::uint32_t>(found - source_dxfs.begin());
    for (std::size_t i = 0; i < dxfs.size(); ++i) {
      if (dxfs[i] == d) return dxf_offset + static_cast<std::uint32_t>(i);
    }
    dxfs.push_back(std::move(d));
    return dxf_offset + static_cast<std::uint32_t>(dxfs.size() - 1);
  };

  std::vector<internal::ZipWriteEntry> entries;
  pugi::xml_document ct;
  AddXmlDecl(ct);
  auto troot = ct.append_child("Types");
  troot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/content-types";
  auto add_def = [&](const char* ext, const char* mime) {
    auto d = troot.append_child("Default");
    d.append_attribute("Extension") = ext;
    d.append_attribute("ContentType") = mime;
  };
  auto add_ovr = [&](const std::string& part, const char* mime) {
    auto o = troot.append_child("Override");
    o.append_attribute("PartName") = part.c_str();
    o.append_attribute("ContentType") = mime;
  };
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
  add_ovr("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
  add_ovr("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");

  pugi::xml_document wb_doc;
  AddXmlDecl(wb_doc);
  auto wroot = wb_doc.append_child("workbook");
  wroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  wroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  auto wpr = wroot.append_child("workbookPr");
  if (wb->date_system_1904) wpr.append_attribute("date1904") = "1";
  auto sheets_node = wroot.append_child("sheets");

  pugi::xml_document wrels;
  AddXmlDecl(wrels);
  auto wr = wrels.append_child("Relationships");
  wr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  auto add_wrel = [&](const std::string& id, const char* type, const std::string& target) {
    auto r = wr.append_child("Relationship");
    r.append_attribute("Id") = id.c_str();
    r.append_attribute("Type") = type;
    r.append_attribute("Target") = target.c_str();
  };
  if (theme.document_element()) {
    add_ovr("/xl/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
    add_wrel("rTheme", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme", "theme/theme1.xml");
    entries.push_back(MakeXmlEntry("xl/theme/theme1.xml", theme, opts.compress));
  }
  add_wrel("rStyles", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
  add_wrel("rSst", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings", "sharedStrings.xml");

  std::size_t next_chart_id = 1;
  CommentAuthors people(false);
  std::size_t next_drawing_id = 1;
  std::size_t next_table_id = 1;
  std::size_t next_picture_id = 1;

  for (std::size_t si = 0; si < wb->sheets.size(); ++si) {
    const auto& sheet = wb->sheets[si];
    const std::string num = std::to_string(si + 1);
    const std::string rid = "rId" + num;
    const std::string folder = sheet.chart_sheet ? "chartsheets" : "worksheets";
    const std::string spath = "xl/" + folder + "/sheet" + num + ".xml";
    add_ovr("/" + spath, sheet.chart_sheet ? "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
                                         : "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
    add_wrel(rid, sheet.chart_sheet ? "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet"
                                  : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
             folder + "/sheet" + num + ".xml");

    auto sn = sheets_node.append_child("sheet");
    sn.append_attribute("name") = sheet.name.empty() ? ("Sheet" + num).c_str() : sheet.name.c_str();
    sn.append_attribute("sheetId") = num.c_str();
    if (sheet.visibility == SheetVisibility::Hidden) sn.append_attribute("state") = "hidden";
    else if (sheet.visibility == SheetVisibility::VeryHidden) sn.append_attribute("state") = "veryHidden";
    sn.append_attribute("r:id") = rid.c_str();

    pugi::xml_document sdoc;
    AddXmlDecl(sdoc);
    auto sroot = sdoc.append_child(sheet.chart_sheet ? "chartsheet" : "worksheet");
    sroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    sroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    // 1. sheetPr (tabColor)
    if (const std::string tab_argb = ToArgb8(sheet.tab_color_rgb); !tab_argb.empty()) {
      sroot.append_child("sheetPr").append_child("tabColor").append_attribute("rgb") = tab_argb.c_str();
    }

    auto sv = sroot.append_child("sheetViews").append_child("sheetView");
    sv.append_attribute("workbookViewId") = "0";
    if (!sheet.show_grid_lines) sv.append_attribute("showGridLines") = "0";
    if (!sheet.show_zeros) sv.append_attribute("showZeros") = "0";
    if (!sheet.view_mode.empty()) sv.append_attribute("view") = sheet.view_mode.c_str();
    if (sheet.zoom_percent != 100) sv.append_attribute("zoomScale") = sheet.zoom_percent;
    if (sheet.frozen_rows > 0 || sheet.frozen_cols > 0) {
      auto pane = sv.append_child("pane");
      if (sheet.frozen_cols > 0) pane.append_attribute("xSplit") = sheet.frozen_cols;
      if (sheet.frozen_rows > 0) pane.append_attribute("ySplit") = sheet.frozen_rows;
      const std::string top_left = CellAddress::Format(sheet.frozen_rows + 1, sheet.frozen_cols + 1);
      pane.append_attribute("topLeftCell") = top_left.c_str();
      pane.append_attribute("activePane") =
          (sheet.frozen_rows > 0 && sheet.frozen_cols > 0) ? "bottomRight"
                                                           : (sheet.frozen_rows > 0 ? "bottomLeft" : "topRight");
      pane.append_attribute("state") = "frozen";
    }

    const double digit = internal::DigitWidthPx(wb->sheets.front());
    if (sheet.default_row_height_pt || sheet.default_col_width_px) {
      auto format = sroot.append_child("sheetFormatPr");
      format.append_attribute("defaultRowHeight") = sheet.default_row_height_pt.value_or(15);
      if (sheet.default_col_width_px) format.append_attribute("defaultColWidth") = *sheet.default_col_width_px / digit;
    }
    if (!sheet.col_widths_pt.empty() || !sheet.hidden_cols.empty()) {
      std::map<std::uint32_t, double> widths(sheet.col_widths_pt.begin(), sheet.col_widths_pt.end());
      const std::set<std::uint32_t> hidden(sheet.hidden_cols.begin(), sheet.hidden_cols.end());
      for (const auto c : hidden) widths.try_emplace(c, 0.0);
      auto cols_node = sroot.append_child("cols");
      for (const auto& [col_idx, w_px] : widths) {
        if (col_idx == 0) continue;
        auto cn = cols_node.append_child("col");
        cn.append_attribute("min") = col_idx;
        cn.append_attribute("max") = col_idx;
        if (hidden.contains(col_idx)) cn.append_attribute("hidden") = "1";
        if (w_px > 0) {
          cn.append_attribute("width") = w_px / digit;
          cn.append_attribute("customWidth") = "1";
        }
      }
    }

    std::vector<std::pair<std::string, std::string>> sheet_links;
    std::vector<std::pair<std::string, OfficeComment>> cell_comments;
    internal::VisitSheetComments(sheet, [&](std::optional<std::size_t> index, CellPosition pos, const std::string& text) {
      if (pos.row && pos.col) {
        cell_comments.emplace_back(CellAddress::Format(pos.row, pos.col),
                                   index ? sheet.comments[*index] : OfficeComment{.text = text});
      }
      return true;
    });

    // 4. sheetData
    auto sdata = sroot.append_child("sheetData");
    for (const auto& row : sheet.rows) {
      auto rn = sdata.append_child("row");
      rn.append_attribute("r") = row.row_index;
      if (row.height_pt.has_value() && *row.height_pt > 0.0) {
        char hbuf[32];
        std::snprintf(hbuf, sizeof(hbuf), "%.2f", *row.height_pt);
        rn.append_attribute("ht") = hbuf;
        rn.append_attribute("customHeight") = "1";
      }
      if (row.hidden) rn.append_attribute("hidden") = "1";
      for (const auto& c : row.cells) {
        const std::string ref = !c.ref.empty() ? c.ref : CellAddress::Format(c.row, c.col);
        const std::uint32_t xf_idx = intern_xf(c);
        const bool is_empty_val = c.formula.empty() && c.type == CellValueType::Empty &&
                                  c.raw_value.empty() && c.formatted_value.empty();
        if (is_empty_val && xf_idx == 0 && c.hyperlink.empty() && c.comment.empty()) {
          continue;
        }
        auto cn = rn.append_child("c");
        cn.append_attribute("r") = ref.c_str();
        if (xf_idx > 0) cn.append_attribute("s") = xf_idx;

        if (!c.formula.empty()) {
          if (c.type == CellValueType::Error) cn.append_attribute("t") = "e";
          else if (c.type == CellValueType::Boolean) cn.append_attribute("t") = "b";
          else if (c.type == CellValueType::String || (c.type == CellValueType::Formula && !c.numeric_value && !c.raw_value.empty()))
            cn.append_attribute("t") = "str";
          cn.append_child("f").text().set(c.formula.c_str());
          if (c.bool_value) cn.append_child("v").text().set(*c.bool_value ? "1" : "0");
          else if (!c.raw_value.empty()) cn.append_child("v").text().set(c.raw_value.c_str());
        } else if ((c.type == CellValueType::Number || c.type == CellValueType::Date) && c.numeric_value.has_value()) {
          char buf[64];
          std::snprintf(buf, sizeof(buf), "%.12g", *c.numeric_value);
          cn.append_child("v").text().set(buf);
        } else if (c.type == CellValueType::Boolean && c.bool_value.has_value()) {
          cn.append_attribute("t") = "b";
          cn.append_child("v").text().set(*c.bool_value ? "1" : "0");
        } else if (c.type == CellValueType::Error) {
          cn.append_attribute("t") = "e";
          cn.append_child("v").text().set(c.raw_value.c_str());
        } else if (!is_empty_val) {
          cn.append_attribute("t") = "s";
          cn.append_child("v").text().set(static_cast<unsigned long long>(intern(std::string(c.DisplayText()))));
        }
        if (!c.hyperlink.empty()) sheet_links.emplace_back(ref, c.hyperlink);
      }
    }

    // 5. autoFilter
    if (!sheet.auto_filter_ref.empty()) {
      sroot.append_child("autoFilter").append_attribute("ref") = sheet.auto_filter_ref.c_str();
    }

    // 6. mergeCells
    if (!sheet.merged_ranges.empty()) {
      auto mcs = sroot.append_child("mergeCells");
      mcs.append_attribute("count") = static_cast<unsigned long long>(sheet.merged_ranges.size());
      for (const auto& mr : sheet.merged_ranges) {
        const std::string mref = !mr.ref.empty()
                                     ? mr.ref
                                     : (CellAddress::Format(mr.start_row, mr.start_col) + ":" +
                                        CellAddress::Format(mr.end_row, mr.end_col));
        mcs.append_child("mergeCell").append_attribute("ref") = mref.c_str();
      }
    }

    // 7. conditionalFormatting
    std::uint32_t cf_priority = 1;
    for (const auto& rule : sheet.conditional_rules) {
      const std::string sqref = CellAddress::Format(rule.start_row, rule.start_col) + ":" +
                                CellAddress::Format(rule.end_row, rule.end_col);
      auto cf = sroot.append_child("conditionalFormatting");
      cf.append_attribute("sqref") = sqref.c_str();
      auto cfr = cf.append_child("cfRule");
      cfr.append_attribute("priority") = cf_priority++;
      if (rule.kind == ConditionalRuleKind::DataBar) {
        cfr.append_attribute("type") = "dataBar";
        auto db = cfr.append_child("dataBar");
        db.append_child("cfvo").append_attribute("type") = "min";
        db.append_child("cfvo").append_attribute("type") = "max";
        const std::string bar_argb = ToArgb8(rule.fill_rgb.empty() ? "638EC6" : rule.fill_rgb);
        db.append_child("color").append_attribute("rgb") = bar_argb.c_str();
      } else if (rule.kind == ConditionalRuleKind::ColorScale) {
        cfr.append_attribute("type") = "colorScale";
        auto cs = cfr.append_child("colorScale");
        cs.append_child("cfvo").append_attribute("type") = "min";
        auto mid = cs.append_child("cfvo");
        mid.append_attribute("type") = "percentile";
        mid.append_attribute("val") = "50";
        cs.append_child("cfvo").append_attribute("type") = "max";
        cs.append_child("color").append_attribute("rgb") = "FFF8696B";
        cs.append_child("color").append_attribute("rgb") = "FFFFEB84";
        cs.append_child("color").append_attribute("rgb") = "FF63BE7B";
      } else if (rule.kind == ConditionalRuleKind::DuplicateValues) {
        cfr.append_attribute("type") = "duplicateValues";
        const std::uint32_t dxf_id = intern_dxf(rule.fill_rgb.empty() ? "FFDDE0" : rule.fill_rgb,
                                                rule.text_rgb.empty() ? "9C0006" : rule.text_rgb, rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
      } else {
        cfr.append_attribute("type") = "cellIs";
        cfr.append_attribute("operator") =
            (rule.kind == ConditionalRuleKind::GreaterThan) ? "greaterThan" : "lessThan";
        const std::uint32_t dxf_id = intern_dxf(rule.fill_rgb, rule.text_rgb, rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
        char tbuf[64];
        std::snprintf(tbuf, sizeof(tbuf), "%.12g", rule.threshold);
        cfr.append_child("formula").text().set(tbuf);
      }
    }

    // 8. hyperlinks + worksheet relationships (hyperlinks + comments)
    pugi::xml_document srels;
    AddXmlDecl(srels);
    auto sr = srels.append_child("Relationships");
    sr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
    bool has_sheet_rels = false;
    std::uint32_t next_hl_id = 1;

    if (!sheet_links.empty()) {
      auto hls = sroot.append_child("hyperlinks");
      for (const auto& [ref, target] : sheet_links) {
        auto hl = hls.append_child("hyperlink");
        hl.append_attribute("ref") = ref.c_str();
        if (!target.empty() && target.front() == '#') {
          hl.append_attribute("location") = target.substr(1).c_str();
        } else {
          const std::string hl_rid = "rHl" + std::to_string(next_hl_id++);
          hl.append_attribute("r:id") = hl_rid.c_str();
          auto r = sr.append_child("Relationship");
          r.append_attribute("Id") = hl_rid.c_str();
          r.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
          r.append_attribute("Target") = target.c_str();
          r.append_attribute("TargetMode") = "External";
          has_sheet_rels = true;
        }
      }
    }

    if (!cell_comments.empty()) {
      const std::string cpath = "xl/comments" + num + ".xml";
      add_ovr("/" + cpath, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml");
      auto cr = sr.append_child("Relationship");
      cr.append_attribute("Id") = "rComments";
      cr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
      cr.append_attribute("Target") = ("../comments" + num + ".xml").c_str();
      has_sheet_rels = true;

      pugi::xml_document cdoc;
      AddXmlDecl(cdoc);
      auto croot = cdoc.append_child("comments");
      croot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
      auto authors = croot.append_child("authors");
      std::unordered_map<std::string, unsigned> author_index;
      auto clist = croot.append_child("commentList");
      pugi::xml_document threaded;
      AddXmlDecl(threaded);
      auto threads = threaded.append_child("ThreadedComments");
      threads.append_attribute("xmlns") = kThreadedCommentsNs;
      for (const auto& [ref, comment] : cell_comments) {
        const auto [author, added] = author_index.emplace(comment.author.empty() ? "Reviewer" : comment.author,
                                                          static_cast<unsigned>(author_index.size()));
        if (added) authors.append_child("author").text().set(author->first.c_str());
        auto cn = clist.append_child("comment");
        cn.append_attribute("ref") = ref.c_str();
        cn.append_attribute("authorId") = author->second;
        auto tn = cn.append_child("text").append_child("t");
        tn.append_attribute("xml:space") = "preserve";
        tn.text().set(comment.text.c_str());
        if (comment.replies.empty() && !comment.resolved) continue;
        auto message = [&](const std::string& text, const std::string& parent) {
          const auto id = CommentGuid();
          auto node = threads.append_child("threadedComment");
          node.append_attribute("ref") = ref.c_str();
          node.append_attribute("id") = id.c_str();
          node.append_attribute("personId") = people.Id(comment.author).c_str();
          if (!parent.empty()) node.append_attribute("parentId") = parent.c_str();
          else {
            if (!comment.date.empty()) node.append_attribute("dT") = comment.date.c_str();
            node.append_attribute("done") = comment.resolved;
          }
          node.append_child("text").text().set(text.c_str());
          return id;
        };
        const auto parent = message(comment.text, {});
        for (const auto& reply : comment.replies) message(reply, parent);
      }
      if (threads.first_child()) {
        const auto part = "threadedComments/threadedComment" + num + ".xml";
        add_ovr("/xl/" + part, "application/vnd.ms-excel.threadedcomments+xml");
        auto rel = sr.append_child("Relationship");
        rel.append_attribute("Id") = "rThreadedComments";
        rel.append_attribute("Type") = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
        rel.append_attribute("Target") = ("../" + part).c_str();
        entries.push_back(MakeXmlEntry("xl/" + part, threaded, opts.compress));
      }
      entries.push_back(MakeXmlEntry(cpath, cdoc, opts.compress));
    }

    if (sheet.chart_sheet) {
      while (sroot.first_child()) sroot.remove_child(sroot.first_child());
      sroot.append_child("sheetViews").append_child("sheetView").append_attribute("workbookViewId") = "0";
    }
    if (!sheet.charts.empty() || !sheet.drawings.empty()) {
      const std::string dnum = std::to_string(next_drawing_id++);
      const std::string dpath = "xl/drawings/drawing" + dnum + ".xml";
      add_ovr("/" + dpath, "application/vnd.openxmlformats-officedocument.drawing+xml");
      auto dr = sr.append_child("Relationship");
      dr.append_attribute("Id") = "rDrawing";
      dr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
      dr.append_attribute("Target") = ("../drawings/drawing" + dnum + ".xml").c_str();
      has_sheet_rels = true;
      sroot.append_child("drawing").append_attribute("r:id") = "rDrawing";

      pugi::xml_document ddoc;
      AddXmlDecl(ddoc);
      auto droot = ddoc.append_child("xdr:wsDr");
      droot.append_attribute("xmlns:xdr") = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
      droot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
      droot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

      pugi::xml_document drels;
      AddXmlDecl(drels);
      auto dr_root = drels.append_child("Relationships");
      dr_root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";

      for (std::size_t ci = 0; ci < sheet.charts.size(); ++ci) {
        const auto& ch = sheet.charts[ci];
        const std::string cnum = std::to_string(next_chart_id++);
        const std::string cpath = "xl/charts/chart" + cnum + ".xml";
        const std::string crid = "rChart" + std::to_string(ci + 1);
        add_ovr("/" + cpath, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");

        auto rel = dr_root.append_child("Relationship");
        rel.append_attribute("Id") = crid.c_str();
        rel.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
        rel.append_attribute("Target") = ("../charts/chart" + cnum + ".xml").c_str();

        auto anchor = droot.append_child("xdr:absoluteAnchor");
        auto pos = anchor.append_child("xdr:pos");
        pos.append_attribute("x") = std::llround(ch.anchor_x_pt * 12700);
        pos.append_attribute("y") = std::llround(ch.anchor_y_pt * 12700);
        auto ext = anchor.append_child("xdr:ext");
        ext.append_attribute("cx") = std::llround(ch.width_pt * 12700);
        ext.append_attribute("cy") = std::llround(ch.height_pt * 12700);

        auto gf = anchor.append_child("xdr:graphicFrame");
        gf.append_attribute("macro") = "";
        auto nv = gf.append_child("xdr:nvGraphicFramePr");
        auto cnv = nv.append_child("xdr:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(ci + 2);
        cnv.append_attribute("name") = ("Chart " + std::to_string(ci + 1)).c_str();
        nv.append_child("xdr:cNvGraphicFramePr");
        auto xf = gf.append_child("xdr:xfrm");
        auto xoff = xf.append_child("a:off");
        xoff.append_attribute("x") = "0";
        xoff.append_attribute("y") = "0";
        auto xext = xf.append_child("a:ext");
        xext.append_attribute("cx") = ext.attribute("cx").value();
        xext.append_attribute("cy") = ext.attribute("cy").value();
        auto gd = gf.append_child("a:graphic").append_child("a:graphicData");
        gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        auto cref = gd.append_child("c:chart");
        cref.append_attribute("xmlns:c") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        cref.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        cref.append_attribute("r:id") = crid.c_str();
        anchor.append_child("xdr:clientData");

        pugi::xml_document chdoc;
        AddXmlDecl(chdoc);
        auto cs = chdoc.append_child("c:chartSpace");
        cs.append_attribute("xmlns:c") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        cs.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
        cs.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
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
          chart_type_node.append_child("c:barDir").append_attribute("val") = "col";
          chart_type_node.append_child("c:grouping").append_attribute("val") = "clustered";
        }

        auto write_series = [&](std::size_t idx, const std::string& sname, const std::vector<double>& vals,
                                const std::string& rgb, bool write_source_ref) {
          auto ser = chart_type_node.append_child("c:ser");
          ser.append_child("c:idx").append_attribute("val") = static_cast<unsigned long long>(idx);
          ser.append_child("c:order").append_attribute("val") = static_cast<unsigned long long>(idx);
          if (!sname.empty()) {
            ser.append_child("c:tx").append_child("c:v").text().set(sname.c_str());
          }
          if (rgb.size() == 6) {
            ser.append_child("c:spPr").append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") =
                rgb.c_str();
          }
          if (!ch.categories.empty()) {
            auto cat = ser.append_child("c:cat");
            pugi::xml_node cache;
            if (write_source_ref && !ch.source_range.empty()) {
              auto sr_node = cat.append_child("c:strRef");
              sr_node.append_child("c:f").text().set(ch.source_range.c_str());
              cache = sr_node.append_child("c:strCache");
            } else {
              cache = cat.append_child("c:strLit");
            }
            cache.append_child("c:ptCount").append_attribute("val") =
                static_cast<unsigned long long>(ch.categories.size());
            for (std::size_t k = 0; k < ch.categories.size(); ++k) {
              auto pt = cache.append_child("c:pt");
              pt.append_attribute("idx") = static_cast<unsigned long long>(k);
              pt.append_child("c:v").text().set(ch.categories[k].c_str());
            }
          }
          auto val = ser.append_child("c:val");
          pugi::xml_node val_cache;
          if (idx < ch.series_ranges.size() && !ch.series_ranges[idx].empty()) {
            auto ref = val.append_child("c:numRef");
            ref.append_child("c:f").text().set(ch.series_ranges[idx].c_str());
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
        };

        write_series(0, ch.series_name, ch.values, ch.accent_rgb, true);
        for (std::size_t es = 0; es < ch.extra_series.size(); ++es) {
          write_series(es + 1, ch.extra_series[es].name, ch.extra_series[es].values,
                       ch.extra_series[es].color_rgb, false);
        }

        auto dlbls = chart_type_node.append_child("c:dLbls");
        dlbls.append_child("c:showVal").append_attribute("val") = ch.show_data_labels ? "1" : "0";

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
        entries.push_back(MakeXmlEntry(cpath, chdoc, opts.compress));
      }

      for (const auto& drawing : sheet.drawings) {
        const auto id = std::to_string(next_picture_id++);
        const bool picture = !drawing.image_id.empty();
        auto anchor = droot.append_child("xdr:absoluteAnchor");
        auto pos = anchor.append_child("xdr:pos");
        pos.append_attribute("x") = std::llround(drawing.x_pt * 12700);
        pos.append_attribute("y") = std::llround(drawing.y_pt * 12700);
        auto ext = anchor.append_child("xdr:ext");
        ext.append_attribute("cx") = std::llround(drawing.width_pt * 12700);
        ext.append_attribute("cy") = std::llround(drawing.height_pt * 12700);
        auto object = anchor.append_child(picture ? "xdr:pic" : "xdr:sp");
        auto nv = object.append_child(picture ? "xdr:nvPicPr" : "xdr:nvSpPr");
        auto prop = nv.append_child("xdr:cNvPr");
        prop.append_attribute("id") = static_cast<unsigned long long>(sheet.charts.size() + next_picture_id);
        prop.append_attribute("name") = ("Drawing " + id).c_str();
        prop.append_attribute("descr") = drawing.text.c_str();
        nv.append_child(picture ? "xdr:cNvPicPr" : "xdr:cNvSpPr");
        if (picture) {
          auto data = internal::PackageImpl::ReadMedia(doc, drawing.image_id);
          if (!data.Succeeded()) return OfficeResult<Bytes>::Failure(data.Error());
          const auto* asset = doc.FindMedia(drawing.image_id);
          const auto file = "media/image" + id + "." + MediaExtFromMimeOrPath(*asset);
          entries.push_back({"xl/" + file, std::move(data.Value()), opts.compress});
          add_ovr("/xl/" + file, asset->content_type.c_str());
          auto rel = dr_root.append_child("Relationship");
          rel.append_attribute("Id") = ("rImg" + id).c_str();
          rel.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
          rel.append_attribute("Target") = ("../" + file).c_str();
          auto fill = object.append_child("xdr:blipFill");
          fill.append_child("a:blip").append_attribute("r:embed") = ("rImg" + id).c_str();
          fill.append_child("a:stretch").append_child("a:fillRect");
        }
        auto sp = object.append_child("xdr:spPr");
        auto geom = sp.append_child("a:prstGeom");
        geom.append_attribute("prst") = "rect";
        geom.append_child("a:avLst");
        if (!picture) {
          if (!drawing.fill_rgb.empty()) sp.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = drawing.fill_rgb.c_str();
          auto body = object.append_child("xdr:txBody");
          body.append_child("a:bodyPr");
          body.append_child("a:p").append_child("a:r").append_child("a:t").text().set(drawing.text.c_str());
        }
        anchor.append_child("xdr:clientData");
      }
      entries.push_back(MakeXmlEntry("xl/drawings/_rels/drawing" + dnum + ".xml.rels", drels, opts.compress));
      entries.push_back(MakeXmlEntry(dpath, ddoc, opts.compress));
    }

    if (!sheet.tables.empty()) {
      auto parts = sroot.append_child("tableParts");
      parts.append_attribute("count") = static_cast<unsigned>(sheet.tables.size());
      for (const auto& table : sheet.tables) {
        const auto id = std::to_string(next_table_id++);
        const auto path = "tables/table" + id + ".xml";
        auto rel = sr.append_child("Relationship");
        rel.append_attribute("Id") = ("rTable" + id).c_str();
        rel.append_attribute("Target") = ("../" + path).c_str();
        rel.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
        has_sheet_rels = true;
        parts.append_child("tablePart").append_attribute("r:id") = ("rTable" + id).c_str();
        pugi::xml_document xml;
        if (source && !table.source_part.empty()) {
          auto orig = source->ReadXmlPart(table.source_part);
          if (orig.Succeeded() && internal::NodeLocalName(orig.Value().document_element()) == "table") xml = std::move(orig.Value());
        }
        auto t = xml.document_element();
        if (!t) {
          t = xml.append_child("table");
          t.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        }
        auto set = [](pugi::xml_node node, const char* key, const std::string& value) {
          auto attr = node.attribute(key);
          if (!attr) attr = node.append_attribute(key);
          attr.set_value(value.c_str());
        };
        set(t, "id", id);
        set(t, "name", table.name);
        set(t, "displayName", table.display_name.empty() ? table.name : table.display_name);
        set(t, "ref", internal::PrintAreaRef(table.range));
        set(t, "headerRowCount", table.header ? "1" : "0");
        set(t, "totalsRowCount", table.totals ? "1" : "0");
        auto cols = internal::FindChildLocal(t, "tableColumns");
        if (!cols) cols = t.append_child("tableColumns");
        set(cols, "count", std::to_string(table.columns.size()));
        auto col = cols.first_child();
        for (std::size_t i = 0; i < table.columns.size(); ++i) {
          if (!col) col = cols.append_child("tableColumn");
          if (!col.attribute("id")) set(col, "id", std::to_string(i + 1));
          set(col, "name", table.columns[i]);
          col = col.next_sibling();
        }
        auto style = internal::FindChildLocal(t, "tableStyleInfo");
        if (!style) style = t.append_child("tableStyleInfo");
        set(style, "name", table.style_name);
        set(style, "showRowStripes", table.banded_rows ? "1" : "0");
        set(style, "showColumnStripes", table.banded_columns ? "1" : "0");
        add_ovr("/xl/" + path, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
        entries.push_back(MakeXmlEntry("xl/" + path, xml, opts.compress));
      }
    }
    if (has_sheet_rels) {
      entries.push_back(MakeXmlEntry("xl/" + folder + "/_rels/sheet" + num + ".xml.rels", srels, opts.compress));
    }
    entries.push_back(MakeXmlEntry(spath, sdoc, opts.compress));
  }

  if (!people.ids.empty()) {
    add_wrel("rPersons", "http://schemas.microsoft.com/office/2017/10/relationships/person", "persons/person.xml");
    add_ovr("/xl/persons/person.xml", "application/vnd.ms-excel.person+xml");
    entries.push_back(MakeXmlEntry("xl/persons/person.xml", people.xml, opts.compress));
  }

  auto defined_names = wb->defined_names;
  for (std::size_t i = 0; i < wb->sheets.size(); ++i) {
    const auto& sheet = wb->sheets[i];
    if (sheet.print_area_ref.empty()) continue;
    auto area = internal::PrintAreaRange(sheet.print_area_ref);
    if (!area) {
      return OfficeResult<Bytes>::Failure(
          {OfficeErrorCode::InvalidArgument, "Invalid worksheet print area", sheet.name, std::nullopt});
    }
    std::erase_if(defined_names, [i](const DefinedName& item) {
      return item.name == internal::kPrintAreaName && item.local_sheet_id == i;
    });
    defined_names.push_back(DefinedName{std::string(internal::kPrintAreaName),
                                       internal::PrintAreaFormula(sheet.name, *area), static_cast<std::uint32_t>(i)});
  }
  if (!defined_names.empty()) {
    auto dns = wroot.append_child("definedNames");
    for (const auto& dn : defined_names) {
      auto n = dns.append_child("definedName");
      n.append_attribute("name") = dn.name.c_str();
      if (dn.local_sheet_id.has_value()) n.append_attribute("localSheetId") = *dn.local_sheet_id;
      n.text().set(dn.formula.c_str());
    }
  }

  pugi::xml_document sst_doc;
  AddXmlDecl(sst_doc);
  auto sst_root = sst_doc.append_child("sst");
  sst_root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  sst_root.append_attribute("count") = static_cast<unsigned long long>(sst.size());
  sst_root.append_attribute("uniqueCount") = static_cast<unsigned long long>(sst.size());
  for (const auto& s : sst) {
    auto t = sst_root.append_child("si").append_child("t");
    t.append_attribute("xml:space") = "preserve";
    t.text().set(s.c_str());
  }

  pugi::xml_document styles_doc;
  AddXmlDecl(styles_doc);
  auto stroot = styles_doc.append_child("styleSheet");
  stroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

  if (!custom_num_fmts.empty()) {
    auto nfs = stroot.append_child("numFmts");
    nfs.append_attribute("count") = static_cast<unsigned long long>(custom_num_fmts.size());
    for (const auto& [id, code] : custom_num_fmts) {
      auto nf = nfs.append_child("numFmt");
      nf.append_attribute("numFmtId") = id;
      nf.append_attribute("formatCode") = code.c_str();
    }
  }

  auto fonts_node = stroot.append_child("fonts");
  fonts_node.append_attribute("count") = static_cast<unsigned long long>(fonts.size());
  for (const auto& f : fonts) {
    auto fn = fonts_node.append_child("font");
    if (f.bold) fn.append_child("b");
    if (f.italic) fn.append_child("i");
    if (f.underline) fn.append_child("u");
    char sbuf[32];
    std::snprintf(sbuf, sizeof(sbuf), "%.4g", f.size_pt);
    fn.append_child("sz").append_attribute("val") = sbuf;
    if (!f.color_rgb.empty()) {
      fn.append_child("color").append_attribute("rgb") = ("FF" + f.color_rgb).c_str();
    }
    fn.append_child("name").append_attribute("val") = f.family.c_str();
  }

  auto fills_node = stroot.append_child("fills");
  fills_node.append_attribute("count") = static_cast<unsigned long long>(solid_fills.size() + 2);
  fills_node.append_child("fill").append_child("patternFill").append_attribute("patternType") = "none";
  fills_node.append_child("fill").append_child("patternFill").append_attribute("patternType") = "gray125";
  for (const auto& rgb : solid_fills) {
    auto pf = fills_node.append_child("fill").append_child("patternFill");
    pf.append_attribute("patternType") = "solid";
    pf.append_child("fgColor").append_attribute("rgb") = ("FF" + rgb).c_str();
    pf.append_child("bgColor").append_attribute("indexed") = "64";
  }

  auto borders_node = stroot.append_child("borders");
  borders_node.append_attribute("count") = static_cast<unsigned long long>(borders.size());
  for (const auto& b : borders) {
    auto bn = borders_node.append_child("border");
    auto emit_side = [&](const char* name, bool on) {
      auto side = bn.append_child(name);
      if (on) {
        side.append_attribute("style") = "thin";
        if (!b.color_rgb.empty()) {
          side.append_child("color").append_attribute("rgb") = ("FF" + b.color_rgb).c_str();
        }
      }
    };
    emit_side("left", b.left);
    emit_side("right", b.right);
    emit_side("top", b.top);
    emit_side("bottom", b.bottom);
    bn.append_child("diagonal");
  }

  auto xfs_node = stroot.append_child("cellXfs");
  xfs_node.append_attribute("count") = static_cast<unsigned long long>(xfs.size());
  for (const auto& xf : xfs) {
    auto xn = xfs_node.append_child("xf");
    xn.append_attribute("numFmtId") = xf.num_fmt_id;
    xn.append_attribute("fontId") = xf.font_id;
    xn.append_attribute("fillId") = xf.fill_id;
    xn.append_attribute("borderId") = xf.border_id;
    xn.append_attribute("xfId") = "0";
    if (xf.num_fmt_id > 0) xn.append_attribute("applyNumberFormat") = "1";
    if (xf.font_id > 0) xn.append_attribute("applyFont") = "1";
    if (xf.fill_id > 0) xn.append_attribute("applyFill") = "1";
    if (xf.border_id > 0) xn.append_attribute("applyBorder") = "1";
    if (xf.align != ParagraphAlign::Default || xf.valign != TableVerticalAlign::Center || xf.wrap_text) {
      xn.append_attribute("applyAlignment") = "1";
      auto al = xn.append_child("alignment");
      if (xf.align == ParagraphAlign::Left) al.append_attribute("horizontal") = "left";
      else if (xf.align == ParagraphAlign::Center) al.append_attribute("horizontal") = "center";
      else if (xf.align == ParagraphAlign::Right) al.append_attribute("horizontal") = "right";
      else if (xf.align == ParagraphAlign::Justify) al.append_attribute("horizontal") = "justify";
      if (xf.valign == TableVerticalAlign::Top) al.append_attribute("vertical") = "top";
      else if (xf.valign == TableVerticalAlign::Bottom) al.append_attribute("vertical") = "bottom";
      else al.append_attribute("vertical") = "center";
      if (xf.wrap_text) al.append_attribute("wrapText") = "1";
    }
  }

  if (!dxfs.empty() || dxf_offset) {
    auto dxfs_node = stroot.append_child("dxfs");
    dxfs_node.append_attribute("count") = static_cast<unsigned long long>(dxf_offset + dxfs.size());
    for (auto node : original_dxfs.children()) {
      if (internal::NodeLocalName(node) == "dxf") dxfs_node.append_copy(node);
    }
    for (const auto& d : dxfs) {
      auto dn = dxfs_node.append_child("dxf");
      if (d.bold || !d.text_rgb.empty()) {
        auto font = dn.append_child("font");
        if (d.bold) font.append_child("b");
        if (!d.text_rgb.empty()) font.append_child("color").append_attribute("rgb") = ("FF" + d.text_rgb).c_str();
      }
      if (!d.fill_rgb.empty()) {
        auto pf = dn.append_child("fill").append_child("patternFill");
        pf.append_attribute("patternType") = "solid";
        pf.append_child("bgColor").append_attribute("rgb") = ("FF" + d.fill_rgb).c_str();
      }
    }
  }

  if (auto styles = internal::FindChildLocal(original_root, "tableStyles")) stroot.append_copy(styles);
  if (auto colors = internal::FindChildLocal(original_root, "colors")) stroot.append_copy(colors);
  for (auto attr : original_root.attributes()) {
    if (std::string_view(attr.name()).starts_with("xmlns:") && !stroot.attribute(attr.name())) stroot.append_copy(attr);
  }
  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", BuildRootRels("xl/workbook.xml"), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("xl/workbook.xml", wb_doc, opts.compress));
  entries.push_back(MakeXmlEntry("xl/_rels/workbook.xml.rels", wrels, opts.compress));
  entries.push_back(MakeXmlEntry("xl/sharedStrings.xml", sst_doc, opts.compress));
  entries.push_back(MakeXmlEntry("xl/styles.xml", styles_doc, opts.compress));
  return internal::BuildZipArchive(entries);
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

OfficeResult<Bytes> SerializePptx(const OfficeDocument& doc, const WriteOptions& opts) {
  const Presentation* pres = doc.AsPresentation();
  if (!pres || pres->slides.empty()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document must contain at least one Slide", {}, std::nullopt});
  }

  std::vector<internal::ZipWriteEntry> entries;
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

  const auto* source = internal::PackageImpl::Source(doc);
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
        if (internal::MatchesSourceChart(*source, slide, el)) {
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
      auto copy_part = [&](const internal::ZipEntryMeta& entry) -> OfficeResult<void> {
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
    entries.push_back(internal::ZipWriteEntry{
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
    entries.push_back(internal::ZipWriteEntry{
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
    entries.push_back(internal::ZipWriteEntry{
        .path = "ppt/slideLayouts/slideLayout1.xml",
        .data = StrToBytes(kLayoutXml),
        .compress = opts.compress,
    });

    const char* kLayoutRels =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/>"
        "</Relationships>";
    entries.push_back(internal::ZipWriteEntry{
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
    auto bytes = internal::PackageImpl::ReadMedia(doc, media_id);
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
    entries.push_back(internal::ZipWriteEntry{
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
    entries.push_back(internal::ZipWriteEntry{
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
  return internal::BuildZipArchive(entries);
}

} // namespace

OfficeResult<Bytes> OfficeDocument::SaveToBytes(WriteOptions options) const {
  switch (Format()) {
    case DocumentFormat::Docx: return SerializeDocx(*this, options);
    case DocumentFormat::Xlsx: return SerializeXlsx(*this, options);
    case DocumentFormat::Pptx: return SerializePptx(*this, options);
    case DocumentFormat::Unknown:
      return OfficeResult<Bytes>::Failure(
          {OfficeErrorCode::UnsupportedFormat, "Cannot save document with Unknown format", {}, std::nullopt});
  }
  return OfficeResult<Bytes>::Failure(
      {OfficeErrorCode::UnsupportedFormat, "Unsupported format", {}, std::nullopt});
}

} // namespace huxerui::office
