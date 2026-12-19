#include "ooxml/opc.h"
#include "core/text_util.h"

#include <charconv>

namespace huxerui::office::internal {

namespace {

std::string PercentDecode(std::string_view s) {
  std::string out;
  out.reserve(s.size());
  auto hex = [](char c) -> int {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return c - 'a' + 10;
    if (c >= 'A' && c <= 'F') return c - 'A' + 10;
    return -1;
  };
  for (std::size_t i = 0; i < s.size(); ++i) {
    if (s[i] == '%' && i + 2 < s.size()) {
      const int hi = hex(s[i + 1]);
      const int lo = hex(s[i + 2]);
      if (hi >= 0 && lo >= 0) {
        out.push_back(static_cast<char>((hi << 4) | lo));
        i += 2;
        continue;
      }
    }
    out.push_back(s[i]);
  }
  return out;
}

std::string RelsPathForPart(std::string_view part_path) {
  if (part_path.empty()) return "_rels/.rels";
  const std::size_t slash = part_path.rfind('/');
  if (slash == std::string_view::npos) return "_rels/" + std::string(part_path) + ".rels";
  return std::string(part_path.substr(0, slash + 1)) + "_rels/" +
         std::string(part_path.substr(slash + 1)) + ".rels";
}

std::string DirOf(std::string_view path) {
  const std::size_t slash = path.rfind('/');
  return slash == std::string_view::npos ? std::string{} : std::string(path.substr(0, slash));
}

std::string BasenameOf(std::string_view path) {
  const std::size_t slash = path.rfind('/');
  return slash == std::string_view::npos ? std::string(path) : std::string(path.substr(slash + 1));
}

std::string ExtensionLower(std::string_view path) {
  const std::size_t dot = path.rfind('.');
  const std::size_t slash = path.rfind('/');
  if (dot == std::string_view::npos || (slash != std::string_view::npos && dot < slash)) return {};
  return ToLowerAscii(path.substr(dot + 1));
}

bool IsMainDocumentRelationship(const OpcRelationship& rel) {
  return !rel.is_external && ToLowerAscii(BasenameOf(rel.type)) == "officedocument";
}

bool ContainsCI(std::string_view haystack, std::string_view needle) {
  return ToLowerAscii(haystack).find(ToLowerAscii(needle)) != std::string::npos;
}

std::optional<std::uint64_t> ParseU64(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t' || s.front() == '\r' || s.front() == '\n'))
    s.remove_prefix(1);
  while (!s.empty() && (s.back() == ' ' || s.back() == '\t' || s.back() == '\r' || s.back() == '\n'))
    s.remove_suffix(1);
  if (s.empty()) return std::nullopt;
  std::uint64_t v = 0;
  const auto res = std::from_chars(s.data(), s.data() + s.size(), v);
  if (res.ec == std::errc{} && res.ptr == s.data() + s.size()) return v;
  return std::nullopt;
}

} // namespace

PackageImpl::PackageImpl(ZipStore store, OpenOptions options)
    : store_(std::make_shared<ZipStore>(std::move(store))), options_(options) {}

std::shared_ptr<PackageImpl> PackageImpl::TruncatedSource() const {
  // Readers can materialize the same package with different limits.
  auto source = std::make_shared<PackageImpl>(*this);
  source->truncated_ = true;
  return source;
}

std::string PackageImpl::ResolveTarget(std::string_view source_part, std::string_view target) {
  std::string decoded = PercentDecode(target);
  for (char& c : decoded) {
    if (c == '\\') c = '/';
  }
  if (const std::size_t hash = decoded.find('#'); hash != std::string::npos) {
    decoded.resize(hash);
  }
  if (decoded.empty()) return {};

  std::string combined;
  if (decoded.front() == '/') {
    combined = decoded.substr(1);
  } else {
    const std::string dir = DirOf(source_part);
    combined = dir.empty() ? decoded : (dir + "/" + decoded);
  }
  return ZipStore::NormalizePath(combined);
}

OfficeResult<std::shared_ptr<PackageImpl>> PackageImpl::Create(ZipStore store, OpenOptions options) {
  auto impl = std::shared_ptr<PackageImpl>(new PackageImpl(std::move(store), options));

  auto ct_str = impl->Store().ReadEntryAsString(
      "[Content_Types].xml", options.max_part_bytes, options.wps_compatibility_mode);
  if (ct_str.Succeeded()) {
    auto xml = LoadXmlDocument(ct_str.Value(), "[Content_Types].xml");
    if (xml.Succeeded()) {
      for (pugi::xml_node child : xml->document_element().children()) {
        if (child.type() != pugi::node_element) continue;
        const std::string_view name = NodeLocalName(child);
        if (name == "Default") {
          auto ext = AttrLocal(child, "Extension");
          auto ct = AttrLocal(child, "ContentType");
          if (ext && ct) impl->default_types_[ToLowerAscii(*ext)] = std::string(*ct);
        } else if (name == "Override") {
          auto part = AttrLocal(child, "PartName");
          auto ct = AttrLocal(child, "ContentType");
          if (part && ct) {
            impl->override_types_[ToLowerAscii(ZipStore::NormalizePath(*part))] =
                std::string(*ct);
          }
        }
      }
    }
  } else if (!options.wps_compatibility_mode) {
    return OfficeResult<std::shared_ptr<PackageImpl>>::Failure(
        {OfficeErrorCode::MissingRequiredPart, "Missing required [Content_Types].xml",
         "[Content_Types].xml", std::nullopt});
  }

  impl->root_rels_ = impl->LoadRelationships({});
  impl->format_ = impl->DetectFormat();
  if (impl->format_ == DocumentFormat::Unknown) {
    return OfficeResult<std::shared_ptr<PackageImpl>>::Failure(
        {OfficeErrorCode::UnsupportedFormat,
         "ZIP container is not a recognized OOXML document (DOCX, XLSX, or PPTX)", {}, std::nullopt});
  }
  impl->LoadProperties();
  return OfficeResult<std::shared_ptr<PackageImpl>>::Success(std::move(impl));
}

RelationshipMap PackageImpl::LoadRelationships(std::string_view part_path) const {
  RelationshipMap map;
  const std::string rels_path = RelsPathForPart(part_path);
  auto rels_str = Store().ReadEntryAsString(
      rels_path, options_.max_part_bytes, options_.wps_compatibility_mode);
  if (!rels_str.Succeeded()) return map;
  auto xml = LoadXmlDocument(rels_str.Value(), rels_path);
  if (!xml.Succeeded()) return map;

  for (pugi::xml_node child : xml->document_element().children()) {
    if (child.type() != pugi::node_element || NodeLocalName(child) != "Relationship") continue;
    auto id = AttrLocal(child, "Id");
    auto target = AttrLocal(child, "Target");
    if (!id || !target) continue;
    OpcRelationship rel;
    rel.id = std::string(*id);
    if (auto t = AttrLocal(child, "Type")) rel.type = std::string(*t);
    rel.raw_target = std::string(*target);
    auto mode = AttrLocal(child, "TargetMode");
    rel.is_external = (mode && ToLowerAscii(*mode) == "external");
    rel.resolved_target = rel.is_external ? rel.raw_target : ResolveTarget(part_path, rel.raw_target);
    map[rel.id] = std::move(rel);
  }
  return map;
}

std::string PackageImpl::ContentTypeForPart(std::string_view part_path) const {
  const std::string norm = ZipStore::NormalizePath(part_path);
  const std::string low = ToLowerAscii(norm);
  if (auto it = override_types_.find(low); it != override_types_.end()) return it->second;
  const std::string ext = ExtensionLower(norm);
  if (auto it = default_types_.find(ext); it != default_types_.end()) return it->second;
  if (ext == "png") return "image/png";
  if (ext == "jpg" || ext == "jpeg") return "image/jpeg";
  if (ext == "gif") return "image/gif";
  if (ext == "svg") return "image/svg+xml";
  if (ext == "webp") return "image/webp";
  return "application/octet-stream";
}

DocumentFormat PackageImpl::DetectFormat() const noexcept {
  for (const auto& [id, rel] : root_rels_) {
    if (IsMainDocumentRelationship(rel)) {
      const std::string ct = ToLowerAscii(ContentTypeForPart(rel.resolved_target));
      if (ct.find("wordprocessingml") != std::string::npos || ct.find("ms-word.document.macroenabled") != std::string::npos) {
        return DocumentFormat::Docx;
      }
      if (ct.find("spreadsheetml") != std::string::npos || ct.find("ms-excel.sheet.macroenabled") != std::string::npos) {
        return DocumentFormat::Xlsx;
      }
      if (ct.find("presentationml") != std::string::npos || ct.find("ms-powerpoint.presentation.macroenabled") != std::string::npos) {
        return DocumentFormat::Pptx;
      }
      const std::string lt = ToLowerAscii(rel.resolved_target);
      if (lt.starts_with("word/")) return DocumentFormat::Docx;
      if (lt.starts_with("xl/")) return DocumentFormat::Xlsx;
      if (lt.starts_with("ppt/")) return DocumentFormat::Pptx;
    }
  }
  for (const auto& [part, ct] : override_types_) {
    const std::string lct = ToLowerAscii(ct);
    if (lct.find("wordprocessingml.document.main") != std::string::npos) return DocumentFormat::Docx;
    if (lct.find("spreadsheetml.sheet.main") != std::string::npos) return DocumentFormat::Xlsx;
    if (lct.find("presentationml.presentation.main") != std::string::npos) return DocumentFormat::Pptx;
  }
  if (Store().FindEntry("word/document.xml", true)) return DocumentFormat::Docx;
  if (Store().FindEntry("xl/workbook.xml", true)) return DocumentFormat::Xlsx;
  if (Store().FindEntry("ppt/presentation.xml", true)) return DocumentFormat::Pptx;
  return DocumentFormat::Unknown;
}

std::string PackageImpl::MainPartPath() const {
  for (const auto& [id, rel] : root_rels_) {
    if (IsMainDocumentRelationship(rel) &&
        Store().FindEntry(rel.resolved_target, options_.wps_compatibility_mode)) {
      return rel.resolved_target;
    }
  }
  switch (format_) {
    case DocumentFormat::Docx: return "word/document.xml";
    case DocumentFormat::Xlsx: return "xl/workbook.xml";
    case DocumentFormat::Pptx: return "ppt/presentation.xml";
    case DocumentFormat::Unknown: return {};
  }
  return {};
}

OfficeResult<pugi::xml_document> PackageImpl::ReadXmlPart(std::string_view part_path) const {
  auto str = Store().ReadEntryAsString(
      part_path, options_.max_part_bytes, options_.wps_compatibility_mode);
  if (!str.Succeeded()) return OfficeResult<pugi::xml_document>::Failure(std::move(str.Error()));
  return LoadXmlDocument(str.Value(), part_path);
}

void PackageImpl::LoadProperties() {
  std::string core_path = "docProps/core.xml";
  std::string app_path = "docProps/app.xml";
  std::string custom_path = "docProps/custom.xml";
  for (const auto& [id, rel] : root_rels_) {
    if (rel.is_external) continue;
    if (ContainsCI(rel.type, "core-properties")) core_path = rel.resolved_target;
    else if (ContainsCI(rel.type, "extended-properties")) app_path = rel.resolved_target;
    else if (ContainsCI(rel.type, "custom-properties")) custom_path = rel.resolved_target;
  }

  if (Store().FindEntry(core_path, options_.wps_compatibility_mode)) {
    if (auto xml = ReadXmlPart(core_path); xml.Succeeded()) {
      for (pugi::xml_node c : xml->document_element().children()) {
        if (c.type() != pugi::node_element) continue;
        const std::string_view n = NodeLocalName(c);
        const std::string v = InnerText(c);
        if (n == "title") metadata_.title = v;
        else if (n == "subject") metadata_.subject = v;
        else if (n == "creator") metadata_.creator = v;
        else if (n == "lastModifiedBy") metadata_.last_modified_by = v;
        else if (n == "description") metadata_.description = v;
        else if (n == "keywords") metadata_.keywords = v;
        else if (n == "category") metadata_.category = v;
        else if (n == "language") metadata_.language = v;
        else if (n == "created") metadata_.created = v;
        else if (n == "modified") metadata_.modified = v;
        else if (n == "revision") metadata_.revision = v;
      }
    }
  }

  if (Store().FindEntry(app_path, options_.wps_compatibility_mode)) {
    if (auto xml = ReadXmlPart(app_path); xml.Succeeded()) {
      for (pugi::xml_node c : xml->document_element().children()) {
        if (c.type() != pugi::node_element) continue;
        const std::string_view n = NodeLocalName(c);
        const std::string v = InnerText(c);
        if (n == "Application") {
          metadata_.application = v;
          producer_.application = v;
        } else if (n == "AppVersion") {
          metadata_.app_version = v;
          producer_.app_version = v;
        } else if (n == "Company") {
          metadata_.company = v;
        } else if (n == "Pages") {
          metadata_.declared_pages = ParseU64(v);
        } else if (n == "Words") {
          metadata_.declared_words = ParseU64(v);
        } else if (n == "Slides") {
          metadata_.declared_slides = ParseU64(v);
        }
      }
    }
  }

  if (Store().FindEntry(custom_path, options_.wps_compatibility_mode)) {
    if (auto xml = ReadXmlPart(custom_path); xml.Succeeded()) {
      for (pugi::xml_node c : xml->document_element().children()) {
        if (c.type() != pugi::node_element || NodeLocalName(c) != "property") continue;
        auto name = AttrLocal(c, "name");
        if (!name) continue;
        std::string val;
        for (pugi::xml_node sub : c.children()) {
          if (sub.type() == pugi::node_element) {
            val = InnerText(sub);
            break;
          }
        }
        metadata_.custom_properties.emplace_back(std::string(*name), val);
        if (*name == "KSOProductBuildVer" || *name == "ICV" || ContainsCI(*name, "WPS")) {
          producer_.has_wps_extensions = true;
          if (*name == "KSOProductBuildVer") producer_.kso_product_build = val;
        }
      }
    }
  }

  const std::string& app = producer_.application;
  if (producer_.has_wps_extensions || ContainsCI(app, "wps") || ContainsCI(app, "kingsoft") ||
      app.find("文字") != std::string::npos || app.find("表格") != std::string::npos ||
      app.find("演示") != std::string::npos) {
    producer_.producer = DocumentProducer::WpsOffice;
  } else if (ContainsCI(app, "huxerui") || ContainsCI(app, "lib-office")) {
    producer_.producer = DocumentProducer::LibOffice;
  } else if (ContainsCI(app, "microsoft")) {
    producer_.producer = DocumentProducer::MicrosoftOffice;
  } else if (ContainsCI(app, "libreoffice") || ContainsCI(app, "openoffice")) {
    producer_.producer = DocumentProducer::LibreOffice;
  } else if (ContainsCI(app, "google")) {
    producer_.producer = DocumentProducer::GoogleDocs;
  } else if (ContainsCI(app, "apple") || ContainsCI(app, "pages") || ContainsCI(app, "keynote")) {
    producer_.producer = DocumentProducer::AppleIWork;
  }
}

void PackageImpl::ResolveVideo(OfficeVideo& video, const OpcRelationship& rel, std::vector<MediaAsset>* media,
                               bool extract_bytes) const {
  if (rel.is_external) {
    video.source_path = rel.raw_target;
    return;
  }
  const auto mime = ToLowerAscii(ContentTypeForPart(rel.resolved_target));
  if (!mime.empty() && mime != "application/octet-stream") video.mime_type = mime;
  if (video.title.empty()) video.title = BasenameOf(rel.resolved_target);
  if (media) {
    video.media_id = FindOrRegisterMedia(*media, rel.resolved_target, extract_bytes, video.title,
                                         video.width_pt, video.height_pt);
    for (auto& asset : *media) {
      if (asset.id == video.media_id) {
        asset.content_type = video.mime_type;
        break;
      }
    }
  }
}

OfficeResult<Bytes> PackageImpl::ReadMedia(const OfficeDocument& doc, std::string_view id) {
  const auto* asset = doc.FindMedia(id);
  if (asset && !asset->bytes.empty()) return OfficeResult<Bytes>::Success(asset->bytes);
  if (asset && doc.media_source_) {
    const auto& source = *doc.media_source_;
    if (const auto* entry = source.Store().FindEntry(asset->part_path, source.Options().wps_compatibility_mode)) {
      return source.Store().ReadEntry(*entry, source.Options().max_part_bytes);
    }
  }
  return OfficeResult<Bytes>::Failure(
      {OfficeErrorCode::MissingRequiredPart, "Embedded media is unavailable", std::string(id), std::nullopt});
}

std::string PackageImpl::FindOrRegisterMedia(std::vector<MediaAsset>& media,
                                              std::string_view part_path,
                                              bool extract_bytes,
                                              std::string_view alt_text,
                                              std::optional<double> width_pt,
                                              std::optional<double> height_pt) const {
  const std::string norm = ZipStore::NormalizePath(part_path);
  const std::string low = ToLowerAscii(norm);
  for (auto& m : media) {
    if (ToLowerAscii(m.part_path) == low) {
      if (m.alt_text.empty() && !alt_text.empty()) m.alt_text = std::string(alt_text);
      if (!m.width_pt && width_pt) m.width_pt = width_pt;
      if (!m.height_pt && height_pt) m.height_pt = height_pt;
      return m.id;
    }
  }

  MediaAsset asset;
  asset.id = "media_" + std::to_string(media.size() + 1);
  asset.part_path = norm;
  asset.filename = BasenameOf(norm);
  asset.content_type = ContentTypeForPart(norm);
  asset.alt_text = std::string(alt_text);
  asset.width_pt = width_pt;
  asset.height_pt = height_pt;

  if (const ZipEntryMeta* entry = Store().FindEntry(norm, options_.wps_compatibility_mode)) {
    asset.byte_size = entry->uncompressed_size;
    if (extract_bytes) {
      if (auto bytes = Store().ReadEntry(*entry, options_.max_part_bytes); bytes.Succeeded()) {
        asset.bytes = std::move(bytes.Value());
      }
    }
  }

  media.push_back(std::move(asset));
  return media.back().id;
}

} // namespace huxerui::office::internal
