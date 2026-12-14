#pragma once

#include <huxerui/office/document.h>
#include "internal/zip.h"

#include <pugixml.hpp>

#include <cstddef>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace huxerui::office::internal {

class PackageImpl;

OfficeResult<Bytes> SerializeDocx(const OfficeDocument& doc, const WriteOptions& opts);

OfficeResult<Bytes> SerializeXlsx(const OfficeDocument& doc, const WriteOptions& opts);

OfficeResult<Bytes> SerializePptx(const OfficeDocument& doc, const WriteOptions& opts);

std::vector<std::byte> StrToBytes(std::string_view s);

ZipWriteEntry MakeXmlEntry(std::string path, const pugi::xml_document& xml, bool compress);

void AddXmlDecl(pugi::xml_document& doc);

pugi::xml_document BuildCoreXml(const DocumentMetadata& m);

pugi::xml_document BuildAppXml(const DocumentMetadata& m, const WriteOptions& opts);

pugi::xml_document BuildRootRels(const char* main_target);

pugi::xml_document BuildChartSpaceXml(const OfficeChart& ch, bool include_sheet_refs = false);

std::string NormalizeRgb6(std::string_view hex);

std::string MediaExtFromMimeOrPath(const MediaAsset& asset);

const char* MimeForImageExt(std::string_view ext);

std::string CommentGuid();

inline constexpr auto kThreadedCommentsNs = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
inline constexpr auto kSlideCommentsNs = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";

struct CommentAuthors {
  pugi::xml_document xml;
  std::unordered_map<std::string, std::string> ids;
  bool slides;

  explicit CommentAuthors(bool presentation);

  const std::string& Id(const std::string& name);
};

inline constexpr auto kVideoRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video";
inline constexpr auto kVideoMetadata = "urn:huxerui:office:video";

struct VideoParts {
  const OfficeDocument& doc;
  std::vector<ZipWriteEntry>& entries;
  pugi::xml_node types;
  std::unordered_map<std::string, std::string> names;

  OfficeResult<std::string> Add(const OfficeVideo& video, const std::string& directory);
};

/// Copies unmodeled source OOXML parts (customXml, themes, embeddings, activeX, presProps,
/// custom.xml, thumbnails, VBA parts, etc.) and merges their Content-Types and relationships
/// without overwriting regenerated parts or introducing duplicate IDs / dangling targets.
void PreserveUnknownSourceParts(const PackageImpl* source,
                                DocumentFormat format,
                                std::string_view main_part_path,
                                std::vector<ZipWriteEntry>& entries,
                                pugi::xml_document& content_types,
                                pugi::xml_document& root_rels,
                                pugi::xml_document& main_rels,
                                bool compress);

} // namespace huxerui::office::internal
