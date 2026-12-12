#pragma once

#include <cstddef>
#include <cstdint>
#include <functional>
#include <memory>
#include <span>
#include <string>
#include <string_view>
#include <vector>

#include <huxerui/data.h>
#include <huxerui/office/types.h>

namespace huxerui::office::internal {

struct ZipEntryMeta {
  std::uint32_t archive_index = 0;
  std::string raw_name;
  std::string normalized_name;
  std::string lower_name;
  std::uint64_t compressed_size = 0;
  std::uint64_t uncompressed_size = 0;
  bool is_directory = false;
  bool is_encrypted = false;
};

struct Ole2ProbeInfo {
  bool is_ole2 = false;
  bool is_encrypted_ooxml = false;
  std::string legacy_hint;
};

Ole2ProbeInfo ProbeOle2Container(std::span<const std::byte> data) noexcept;

/// @brief O(1) random-access & chunked-streaming ZIP container backed by HuxerUI::Archive.
class ZipStore final {
public:
  ZipStore(const ZipStore&) = delete;
  ZipStore& operator=(const ZipStore&) = delete;
  ZipStore(ZipStore&&) noexcept;
  ZipStore& operator=(ZipStore&&) noexcept;
  ~ZipStore();

  static OfficeResult<ZipStore> OpenMemory(huxerui::Bytes owned_bytes, const OpenOptions& options = {});
  static OfficeResult<ZipStore> OpenMemorySpan(std::span<const std::byte> bytes, const OpenOptions& options = {});
  static OfficeResult<ZipStore> OpenFilePath(std::string_view utf8_path, const OpenOptions& options = {});

  const std::vector<ZipEntryMeta>& Entries() const noexcept;
  const ZipEntryMeta* FindEntry(std::string_view path, bool case_insensitive_fallback = true) const noexcept;

  /// Random-access O(1) extraction into memory (bounded by max_bytes).
  OfficeResult<huxerui::Bytes> ReadEntry(const ZipEntryMeta& entry, std::uint64_t max_bytes) const;
  OfficeResult<std::string> ReadEntryAsString(std::string_view path,
                                              std::uint64_t max_bytes,
                                              bool case_insensitive_fallback = true) const;

  /// Chunked streaming inflation (constant memory — for huge 500MB XLSX sheet XMLs).
  /// Callback receives decoded byte chunks; returning false stops inflation cleanly.
  OfficeResult<void> StreamEntry(const ZipEntryMeta& entry,
                                 std::function<bool(std::string_view chunk)> on_chunk) const;

  static std::string NormalizePath(std::string_view raw);
  static std::string ToLowerAscii(std::string_view s);

private:
  struct Impl;
  explicit ZipStore(std::unique_ptr<Impl> impl);
  std::unique_ptr<Impl> impl_;
};

struct ZipWriteEntry {
  std::string path;
  std::vector<std::byte> data;
  bool compress = true;
};

OfficeResult<huxerui::Bytes> BuildZipArchive(std::span<const ZipWriteEntry> entries);

} // namespace huxerui::office::internal
