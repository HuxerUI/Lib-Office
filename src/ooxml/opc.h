#pragma once

#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include <huxerui/office/document.h>
#include <huxerui/office/types.h>
#include "ooxml/xml_util.h"
#include "ooxml/zip.h"

namespace huxerui::office::internal {

struct OpcRelationship {
  std::string id;
  std::string type;
  std::string raw_target;
  std::string resolved_target;
  bool is_external = false;
};

using RelationshipMap = std::unordered_map<std::string, OpcRelationship>;

/// @brief OPC package implementation shared by OfficePackage and its readers.
class PackageImpl final {
public:
  static OfficeResult<std::shared_ptr<PackageImpl>> Create(ZipStore store, OpenOptions options);

  const ZipStore& Store() const noexcept { return *store_; }

  bool Truncated() const noexcept { return truncated_; }

  std::shared_ptr<PackageImpl> TruncatedSource() const;

  const OpenOptions& Options() const noexcept { return options_; }

  DocumentFormat Format() const noexcept { return format_; }

  const ProducerInfo& Producer() const noexcept { return producer_; }

  const DocumentMetadata& Metadata() const noexcept { return metadata_; }

  std::string MainPartPath() const;

  std::string ContentTypeForPart(std::string_view part_path) const;

  const std::unordered_map<std::string, std::string>& DefaultContentTypes() const noexcept { return default_types_; }

  const std::unordered_map<std::string, std::string>& OverrideContentTypes() const noexcept { return override_types_; }

  RelationshipMap LoadRelationships(std::string_view part_path) const;

  OfficeResult<pugi::xml_document> ReadXmlPart(std::string_view part_path) const;

  static const PackageImpl* Source(const OfficeDocument& doc) noexcept { return doc.media_source_.get(); }

  static OfficeResult<Bytes> ReadMedia(const OfficeDocument& doc, std::string_view id);

  static std::string ResolveTarget(std::string_view source_part, std::string_view target);

  void ResolveVideo(OfficeVideo& video, const OpcRelationship& rel, std::vector<MediaAsset>* media,
                    bool extract_bytes) const;

  std::string FindOrRegisterMedia(std::vector<MediaAsset>& media,
                                  std::string_view part_path,
                                  bool extract_bytes,
                                  std::string_view alt_text = {},
                                  std::optional<double> width_pt = std::nullopt,
                                  std::optional<double> height_pt = std::nullopt) const;

private:
  PackageImpl(ZipStore store, OpenOptions options);

  DocumentFormat DetectFormat() const noexcept;

  void LoadProperties();

  std::shared_ptr<const ZipStore> store_;
  bool truncated_ = false;
  OpenOptions options_;
  DocumentFormat format_ = DocumentFormat::Unknown;
  ProducerInfo producer_;
  DocumentMetadata metadata_;
  std::unordered_map<std::string, std::string> default_types_;
  std::unordered_map<std::string, std::string> override_types_;
  RelationshipMap root_rels_;
};

} // namespace huxerui::office::internal
