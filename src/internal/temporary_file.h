#pragma once

#include <huxerui/file.h>

#include <atomic>
#include <chrono>
#include <string>

namespace huxerui::office::internal {

inline std::string UniqueFileId() {
  static std::atomic<std::uint64_t> sequence{0};
  const auto tick = std::chrono::system_clock::now().time_since_epoch().count();
  return std::to_string(tick) + "-" + std::to_string(sequence.fetch_add(1, std::memory_order_relaxed));
}

struct TemporaryFile {
  explicit TemporaryFile(const File& directory, const std::string& extension)
      : file(directory.Child("office-" + UniqueFileId() + "." + extension)) {}
  TemporaryFile(const TemporaryFile&) = delete;
  TemporaryFile& operator=(const TemporaryFile&) = delete;
  ~TemporaryFile() { (void)file.Delete(); }

  const File file;
};

} // namespace huxerui::office::internal
