#pragma once

#include <huxerui/office/document.h>

namespace huxerui::office::internal {

struct VideoAccess {
  static bool CanInsert(const OfficeDocument& doc, const OfficeVideo& video, const Bytes& data);

  static void Embed(OfficeDocument& doc, OfficeVideo& video, Bytes data);

  static OfficeResult<Bytes> Read(const OfficeDocument& doc, const OfficeVideo& video);

  static std::string Mime(const OfficeDocument& doc, const OfficeVideo& video);

  static std::string_view Extension(std::string_view mime);

  static std::string_view MimeForFilename(std::string_view filename);

  static OfficeResult<std::shared_ptr<File>> PlaybackFile(const OfficeDocument& doc, const OfficeVideo& video,
                                                          const File& directory);
};

} // namespace huxerui::office::internal
