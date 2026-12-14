#include "internal/format_writers.h"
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
                              : std::string("0.1.1");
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
  switch (Format()) {
    case DocumentFormat::Docx: return internal::SerializeDocx(*this, options);
    case DocumentFormat::Xlsx: return internal::SerializeXlsx(*this, options);
    case DocumentFormat::Pptx: return internal::SerializePptx(*this, options);
    case DocumentFormat::Unknown:
      return OfficeResult<Bytes>::Failure(
          {OfficeErrorCode::UnsupportedFormat, "Cannot save document with Unknown format", {}, std::nullopt});
  }
  return OfficeResult<Bytes>::Failure(
      {OfficeErrorCode::UnsupportedFormat, "Unsupported format", {}, std::nullopt});
}

} // namespace huxerui::office
