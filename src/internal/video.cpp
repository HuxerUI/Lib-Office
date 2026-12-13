#include "internal/video.h"

#include "internal/opc.h"
#include "internal/text_util.h"

#include <random>

namespace huxerui::office::internal {

namespace {

struct VideoFormat {
  std::string_view mime;
  std::string_view extension;
};

constexpr VideoFormat kVideoFormats[] = {
    {"video/mp4", ".mp4"},
    {"video/quicktime", ".mov"},
    {"video/webm", ".webm"},
    {"video/x-matroska", ".mkv"},
    {"video/x-msvideo", ".avi"},
    {"video/avi", ".avi"},
    {"video/x-ms-wmv", ".wmv"},
    {"video/x-m4v", ".m4v"},
    {"video/mpeg", ".mpeg"},
    {"video/ogg", ".ogv"},
    {"video/3gpp", ".3gp"},
};

} // namespace

bool VideoAccess::CanInsert(const OfficeDocument& doc, const OfficeVideo& video, const Bytes& data) {
  if (!data.empty()) {
    return video.source_path.empty() && video.media_id.empty() && !Extension(Mime(doc, video)).empty();
  }
  if (video.media_id.empty()) return !video.source_path.empty();
  const auto* asset = doc.FindMedia(video.media_id);
  return asset && (!asset->bytes.empty() || (doc.video_source_ && !asset->part_path.empty())) &&
         !Extension(Mime(doc, video)).empty();
}

void VideoAccess::Embed(OfficeDocument& doc, OfficeVideo& video, Bytes data) {
  video.mime_type = Mime(doc, video);
  auto index = doc.Media().size() + 1;
  do { video.media_id = "video_" + std::to_string(index++); } while (doc.FindMedia(video.media_id));
  const auto name = video.media_id + std::string(Extension(video.mime_type));
  doc.Media().push_back({.id = video.media_id, .part_path = (doc.AsWord() ? "word/media/" : "ppt/media/") + name,
                         .filename = name, .content_type = video.mime_type, .alt_text = video.title,
                         .byte_size = data.size(), .width_pt = video.width_pt, .height_pt = video.height_pt,
                         .bytes = std::move(data)});
}

OfficeResult<Bytes> VideoAccess::Read(const OfficeDocument& doc, const OfficeVideo& video) {
  const auto* asset = doc.FindMedia(video.media_id);
  if (asset && !asset->bytes.empty()) return OfficeResult<Bytes>::Success(asset->bytes);
  if (asset && doc.video_source_) {
    const auto& source = *doc.video_source_;
    if (const auto* entry = source.Store().FindEntry(asset->part_path, source.Options().wps_compatibility_mode)) {
      return source.Store().ReadEntry(*entry, source.Options().max_part_bytes);
    }
  }
  return OfficeResult<Bytes>::Failure(
      {OfficeErrorCode::MissingRequiredPart, "Embedded video is unavailable", video.media_id, std::nullopt});
}

std::string VideoAccess::Mime(const OfficeDocument& doc, const OfficeVideo& video) {
  const auto* asset = video.media_id.empty() ? nullptr : doc.FindMedia(video.media_id);
  auto type = ToLowerAscii(asset ? asset->content_type : "");
  if (type.empty() || type == "application/octet-stream") type = ToLowerAscii(video.mime_type);
  if (auto pos = type.find(';'); pos != std::string::npos) type.resize(pos);
  return type;
}

std::string_view VideoAccess::Extension(std::string_view mime) {
  for (const auto& format : kVideoFormats) {
    if (format.mime == mime) return format.extension;
  }
  return {};
}

std::string_view VideoAccess::MimeForFilename(std::string_view filename) {
  const auto dot = filename.rfind('.');
  if (dot == std::string_view::npos) return {};
  const auto extension = ToLowerAscii(filename.substr(dot));
  for (const auto& format : kVideoFormats) {
    if (format.extension == extension) return format.mime;
  }
  return {};
}

OfficeResult<std::shared_ptr<File>> VideoAccess::PlaybackFile(const OfficeDocument& doc, const OfficeVideo& video,
                                                              const File& directory) {
  using Result = OfficeResult<std::shared_ptr<File>>;
  const auto extension = Extension(Mime(doc, video));
  if (extension.empty()) {
    return Result::Failure({OfficeErrorCode::UnsupportedFormat, "Unsupported embedded video type", video.media_id});
  }
  auto bytes = Read(doc, video);
  if (!bytes.Succeeded()) return Result::Failure(std::move(bytes.Error()));
  std::random_device random;
  const auto name = "office-video-" + std::to_string(random()) + "-" + std::to_string(random()) + std::string(extension);
  const File target = directory.Child(name);
  if (target.Exists()) return Result::Failure({OfficeErrorCode::IoError, "Temporary video path already exists"});
  auto file = std::shared_ptr<File>(new File(target), [](File* temp) {
    (void)temp->Delete();
    delete temp;
  });
  if (bytes.Value().empty() || !file->WriteBytes(bytes.Value())) {
    return Result::Failure({OfficeErrorCode::IoError, "Cannot prepare embedded video for playback", video.media_id});
  }
  return Result::Success(std::move(file));
}

} // namespace huxerui::office::internal
