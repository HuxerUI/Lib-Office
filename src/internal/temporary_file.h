#pragma once

#include <huxerui/file.h>

#include <atomic>
#include <chrono>
#include <filesystem>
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
  ~TemporaryFile() {
    if (!committed_) (void)file.Delete();
  }

  bool Commit(const File& destination) {
    const auto path = [](const File& value) {
      return std::filesystem::path(reinterpret_cast<const char8_t*>(value.Path().c_str()));
    };
    std::error_code ec;
    std::filesystem::rename(path(file), path(destination), ec);
    committed_ = !ec;
    return committed_;
  }

  const File file;

 private:
  bool committed_ = false;
};

inline bool WriteAtomically(const File& destination, const Bytes& bytes) {
  const auto directory = destination.Parent();
  if (!directory || !directory->CreateDirectories()) return false;
  TemporaryFile pending(*directory, "tmp");
  return pending.file.WriteBytes(bytes) && pending.Commit(destination);
}

} // namespace huxerui::office::internal
