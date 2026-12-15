#include "internal/zip.h"
#include "internal/text_util.h"

#include <huxerui/archive.h>
#include <huxerui/file.h>
#include <huxerui/stream.h>

#include <algorithm>
#include <array>
#include <cstring>
#include <mutex>
#include <unordered_map>

namespace huxerui::office::internal {

namespace {

namespace arch = huxerui::archive;

bool ContainsUtf16LeAscii(std::span<const std::byte> data, std::string_view needle) noexcept {
  const std::size_t nlen = needle.size() * 2;
  if (nlen == 0 || data.size() < nlen) return false;
  const std::size_t limit = std::min<std::size_t>(data.size(), 256ull * 1024ull);
  if (limit < nlen) return false;
  for (std::size_t i = 0; i + nlen <= limit; ++i) {
    bool ok = true;
    for (std::size_t j = 0; j < needle.size(); ++j) {
      if (std::to_integer<std::uint8_t>(data[i + j * 2]) != static_cast<std::uint8_t>(needle[j]) ||
          std::to_integer<std::uint8_t>(data[i + j * 2 + 1]) != 0) {
        ok = false;
        break;
      }
    }
    if (ok) return true;
  }
  return false;
}

OfficeError MapArchiveError(const arch::ArchiveError& err, std::string part_path = {}) {
  OfficeErrorCode code = OfficeErrorCode::InvalidArchive;
  switch (err.code) {
    case arch::ArchiveErrorCode::UnsupportedFormat:
      code = OfficeErrorCode::UnsupportedFormat;
      break;
    case arch::ArchiveErrorCode::InvalidArgument:
      code = OfficeErrorCode::InvalidArgument;
      break;
    case arch::ArchiveErrorCode::EntryNotFound:
      code = OfficeErrorCode::MissingRequiredPart;
      break;
    case arch::ArchiveErrorCode::LimitExceeded:
      code = OfficeErrorCode::LimitExceeded;
      break;
    case arch::ArchiveErrorCode::Io:
      if (err.io_error && err.io_error->code == huxerui::IoErrorCode::NotFound) {
        code = OfficeErrorCode::FileNotFound;
      } else {
        code = OfficeErrorCode::IoError;
      }
      break;
    case arch::ArchiveErrorCode::InvalidState:
    case arch::ArchiveErrorCode::InvalidData:
    case arch::ArchiveErrorCode::DuplicateEntryPath:
    case arch::ArchiveErrorCode::UnsafeEntry:
      code = OfficeErrorCode::InvalidArchive;
      break;
  }
  if (err.message.find("encrypt") != std::string::npos ||
      err.message.find("Encrypt") != std::string::npos) {
    code = OfficeErrorCode::EncryptedDocument;
  }
  return OfficeError{code, err.message, std::move(part_path), err.io_error};
}

} // namespace

Ole2ProbeInfo ProbeOle2Container(std::span<const std::byte> data) noexcept {
  Ole2ProbeInfo info;
  static constexpr std::array<std::uint8_t, 8> kOle2Magic = {
      0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
  if (data.size() < 8) return info;
  for (std::size_t i = 0; i < 8; ++i) {
    if (std::to_integer<std::uint8_t>(data[i]) != kOle2Magic[i]) return info;
  }
  info.is_ole2 = true;
  auto match_span = [](std::span<const std::byte> s, std::string_view needle) noexcept {
    return ContainsUtf16LeAscii(s, needle);
  };
  // Also inspect the CFBF first directory sector directly when it sits past the first 256 KiB
  std::span<const std::byte> dir_slice{};
  if (data.size() >= 512) {
    const auto le16 = [&](std::size_t off) -> std::uint16_t {
      return static_cast<std::uint16_t>(std::to_integer<std::uint8_t>(data[off]) |
                                        (static_cast<std::uint16_t>(std::to_integer<std::uint8_t>(data[off + 1])) << 8));
    };
    const auto le32 = [&](std::size_t off) -> std::uint32_t {
      return static_cast<std::uint32_t>(std::to_integer<std::uint8_t>(data[off])) |
             (static_cast<std::uint32_t>(std::to_integer<std::uint8_t>(data[off + 1])) << 8) |
             (static_cast<std::uint32_t>(std::to_integer<std::uint8_t>(data[off + 2])) << 16) |
             (static_cast<std::uint32_t>(std::to_integer<std::uint8_t>(data[off + 3])) << 24);
    };
    const std::uint16_t sec_shift = le16(30);
    const std::uint32_t dir_sec = le32(48);
    if ((sec_shift == 9 || sec_shift == 12) && dir_sec < 0xFFFFFFFAu) {
      const std::size_t sec_size = std::size_t{1} << sec_shift;
      const std::uint64_t dir_off = (static_cast<std::uint64_t>(dir_sec) + 1ULL) * sec_size;
      if (dir_off < data.size()) {
        dir_slice = data.subspan(static_cast<std::size_t>(dir_off),
                                 std::min<std::size_t>(data.size() - static_cast<std::size_t>(dir_off), sec_size * 4));
      }
    }
  }
  auto has_stream = [&](std::string_view needle) noexcept {
    return match_span(data, needle) || (!dir_slice.empty() && match_span(dir_slice, needle));
  };
  if (has_stream("EncryptionInfo") || has_stream("EncryptedPackage")) {
    info.is_encrypted_ooxml = true;
    info.legacy_hint = "encrypted-ooxml";
  } else if (has_stream("WordDocument")) {
    info.legacy_hint = "doc";
  } else if (has_stream("Workbook") || has_stream("Book")) {
    info.legacy_hint = "xls";
  } else if (has_stream("PowerPoint Document")) {
    info.legacy_hint = "ppt";
  } else {
    info.legacy_hint = "ole2";
  }
  return info;
}

struct ZipStore::Impl {
  arch::ArchiveReader reader;
  mutable std::mutex io_mutex;
  std::vector<ZipEntryMeta> entries;
  std::unordered_map<std::string, std::size_t> exact_index;
  std::unordered_map<std::string, std::size_t> lower_index;

  explicit Impl(arch::ArchiveReader r) : reader(std::move(r)) {}

  OfficeResult<void> BuildDirectoryIndex(const OpenOptions& options) {
    auto listed = reader.ListEntries();
    if (!listed.Succeeded()) {
      return OfficeResult<void>::Failure(MapArchiveError(listed.Error()));
    }
    if (listed->size() > options.max_entries) {
      return OfficeResult<void>::Failure(
          {OfficeErrorCode::LimitExceeded, "ZIP entry count exceeds OpenOptions::max_entries",
           {}, std::nullopt});
    }

    entries.reserve(listed->size());
    for (std::size_t i = 0; i < listed->size(); ++i) {
      const auto& ae = listed->at(i);
      ZipEntryMeta meta;
      meta.archive_index = static_cast<std::uint32_t>(i);
      meta.raw_name = ae.path;
      meta.normalized_name = ZipStore::NormalizePath(ae.path);
      meta.lower_name = ToLowerAscii(meta.normalized_name);
      meta.uncompressed_size = ae.size.value_or(0);
      meta.is_directory = (ae.kind == arch::EntryKind::Directory);

      const std::size_t idx = entries.size();
      if (!meta.is_directory && !meta.normalized_name.empty()) {
        exact_index[meta.normalized_name] = idx;
        lower_index[meta.lower_name] = idx;
      }
      entries.push_back(std::move(meta));
    }
    return OfficeResult<void>::Success();
  }
};

ZipStore::ZipStore(std::unique_ptr<Impl> impl) : impl_(std::move(impl)) {}
ZipStore::ZipStore(ZipStore&&) noexcept = default;
ZipStore& ZipStore::operator=(ZipStore&&) noexcept = default;
ZipStore::~ZipStore() = default;

std::string ZipStore::NormalizePath(std::string_view raw) {
  std::string tmp;
  tmp.reserve(raw.size());
  for (char c : raw) {
    if (c == '\0') continue;
    tmp.push_back(c == '\\' ? '/' : c);
  }
  std::vector<std::string_view> segs;
  std::size_t pos = 0;
  while (pos < tmp.size()) {
    while (pos < tmp.size() && tmp[pos] == '/') ++pos;
    if (pos >= tmp.size()) break;
    const std::size_t next = tmp.find('/', pos);
    const std::string_view seg = (next == std::string_view::npos)
                                     ? std::string_view(tmp).substr(pos)
                                     : std::string_view(tmp).substr(pos, next - pos);
    if (seg == "..") {
      if (!segs.empty()) segs.pop_back();
    } else if (seg != "." && !seg.empty()) {
      segs.push_back(seg);
    }
    if (next == std::string_view::npos) break;
    pos = next + 1;
  }
  std::string out;
  for (std::size_t i = 0; i < segs.size(); ++i) {
    if (i > 0) out.push_back('/');
    out.append(segs[i]);
  }
  return out;
}

OfficeResult<ZipStore> ZipStore::OpenMemory(huxerui::Bytes owned_bytes, const OpenOptions& options) {
  const auto ole2 = ProbeOle2Container(owned_bytes);
  if (ole2.is_ole2) {
    if (ole2.is_encrypted_ooxml) {
      return OfficeResult<ZipStore>::Failure(
          {OfficeErrorCode::EncryptedDocument,
           "Encrypted OOXML document (OLE2 EncryptedPackage) requires decryption", {}, std::nullopt});
    }
    return OfficeResult<ZipStore>::Failure(
        {OfficeErrorCode::LegacyBinaryFormat,
         "Legacy OLE2 binary Office format (" + ole2.legacy_hint + ") is not an OOXML package",
         {}, std::nullopt});
  }

  arch::ArchiveReadOptions arch_opts;
  arch_opts.max_entries = options.max_entries;
  arch_opts.max_output_bytes = std::max<std::uint64_t>(options.max_part_bytes, 1ull << 30);

  auto reader = arch::ArchiveReader::Open(std::move(owned_bytes), arch_opts);
  if (!reader.Succeeded()) {
    return OfficeResult<ZipStore>::Failure(MapArchiveError(reader.Error()));
  }

  auto impl = std::make_unique<Impl>(std::move(reader.Value()));
  auto idx_res = impl->BuildDirectoryIndex(options);
  if (!idx_res.Succeeded()) {
    return OfficeResult<ZipStore>::Failure(std::move(idx_res.Error()));
  }
  return OfficeResult<ZipStore>::Success(ZipStore(std::move(impl)));
}

OfficeResult<ZipStore> ZipStore::OpenMemorySpan(std::span<const std::byte> bytes,
                                                const OpenOptions& options) {
  huxerui::Bytes copy(bytes.begin(), bytes.end());
  return OpenMemory(std::move(copy), options);
}

OfficeResult<ZipStore> ZipStore::OpenFilePath(std::string_view utf8_path,
                                              const OpenOptions& options) {
  if (utf8_path.empty()) {
    return OfficeResult<ZipStore>::Failure(
        {OfficeErrorCode::InvalidArgument, "Empty file path", {}, std::nullopt});
  }
  const huxerui::File file(utf8_path);
  if (!file.Exists()) {
    return OfficeResult<ZipStore>::Failure(
        {OfficeErrorCode::FileNotFound, "File not found: " + std::string(utf8_path), {}, std::nullopt});
  }

  // Probe first 64 KiB via HuxerUI InputStream for OLE2 / Encrypted OOXML before opening as ZIP
  if (auto stream = file.OpenRead(); stream.Succeeded()) {
    huxerui::Bytes header(65536);
    std::size_t filled = 0;
    while (filled < header.size()) {
      auto n = stream->Read(std::span<std::byte>(header.data() + filled, header.size() - filled));
      if (!n.Succeeded() || n.Value() == 0) break;
      filled += n.Value();
    }
    header.resize(filled);
    auto ole2 = ProbeOle2Container(header);
    if (ole2.is_ole2) {
      // If the CFBF directory sector sits past the first 64 KiB, read the full file to probe it accurately
      if (!ole2.is_encrypted_ooxml && ole2.legacy_hint == "ole2" && filled == header.size()) {
        if (auto full = file.ReadBytes(); full.Succeeded()) {
          ole2 = ProbeOle2Container(full.Value());
        }
      }
      if (ole2.is_encrypted_ooxml) {
        return OfficeResult<ZipStore>::Failure(
            {OfficeErrorCode::EncryptedDocument,
             "Encrypted OOXML document (OLE2 EncryptedPackage) requires decryption", {}, std::nullopt});
      }
      return OfficeResult<ZipStore>::Failure(
          {OfficeErrorCode::LegacyBinaryFormat,
           "Legacy OLE2 binary Office format (" + ole2.legacy_hint + ") is not an OOXML package",
           {}, std::nullopt});
    }
  }

  arch::ArchiveReadOptions arch_opts;
  arch_opts.max_entries = options.max_entries;
  arch_opts.max_output_bytes = std::max<std::uint64_t>(options.max_part_bytes, 1ull << 30);

  auto reader = arch::ArchiveReader::Open(file, arch_opts);
  if (!reader.Succeeded()) {
    return OfficeResult<ZipStore>::Failure(MapArchiveError(reader.Error()));
  }

  auto impl = std::make_unique<Impl>(std::move(reader.Value()));
  auto idx_res = impl->BuildDirectoryIndex(options);
  if (!idx_res.Succeeded()) {
    return OfficeResult<ZipStore>::Failure(std::move(idx_res.Error()));
  }
  return OfficeResult<ZipStore>::Success(ZipStore(std::move(impl)));
}

const std::vector<ZipEntryMeta>& ZipStore::Entries() const noexcept {
  return impl_->entries;
}

const ZipEntryMeta* ZipStore::FindEntry(std::string_view path,
                                        bool case_insensitive_fallback) const noexcept {
  const std::string norm = NormalizePath(path);
  if (auto it = impl_->exact_index.find(norm); it != impl_->exact_index.end()) {
    return &impl_->entries[it->second];
  }
  if (case_insensitive_fallback) {
    const std::string low = ToLowerAscii(norm);
    if (auto it = impl_->lower_index.find(low); it != impl_->lower_index.end()) {
      return &impl_->entries[it->second];
    }
  }
  return nullptr;
}

OfficeResult<huxerui::Bytes> ZipStore::ReadEntry(const ZipEntryMeta& entry,
                                                 std::uint64_t max_bytes) const {
  if (entry.uncompressed_size > max_bytes) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::LimitExceeded, "ZIP entry exceeds OpenOptions::max_part_bytes",
         entry.normalized_name, std::nullopt});
  }

  std::lock_guard<std::mutex> lock(impl_->io_mutex);
  auto data = impl_->reader.ReadEntryAt(entry.archive_index);
  if (!data.Succeeded()) {
    return OfficeResult<huxerui::Bytes>::Failure(
        MapArchiveError(data.Error(), entry.normalized_name));
  }
  if (data->size() > max_bytes) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::LimitExceeded, "Extracted ZIP entry exceeds OpenOptions::max_part_bytes",
         entry.normalized_name, std::nullopt});
  }
  return OfficeResult<huxerui::Bytes>::Success(std::move(data.Value()));
}

OfficeResult<std::string> ZipStore::ReadEntryAsString(std::string_view path,
                                                      std::uint64_t max_bytes,
                                                      bool case_insensitive_fallback) const {
  const ZipEntryMeta* entry = FindEntry(path, case_insensitive_fallback);
  if (!entry) {
    return OfficeResult<std::string>::Failure(
        {OfficeErrorCode::MissingRequiredPart, "Part not found: " + std::string(path),
         std::string(path), std::nullopt});
  }
  auto bytes = ReadEntry(*entry, max_bytes);
  if (!bytes.Succeeded()) {
    return OfficeResult<std::string>::Failure(std::move(bytes.Error()));
  }
  std::string out(bytes->size(), '\0');
  if (!out.empty()) {
    std::memcpy(out.data(), bytes->data(), out.size());
  }
  return OfficeResult<std::string>::Success(std::move(out));
}

OfficeResult<void> ZipStore::StreamEntry(const ZipEntryMeta& entry,
                                         std::function<bool(std::string_view chunk)> on_chunk) const {
  // OpenEntryStreamAt retains the underlying archive source and streams incrementally in O(1)
  auto stream = [&]() {
    std::lock_guard<std::mutex> lock(impl_->io_mutex);
    return impl_->reader.OpenEntryStreamAt(entry.archive_index);
  }();
  if (!stream.Succeeded()) {
    return OfficeResult<void>::Failure(
        MapArchiveError(stream.Error(), entry.normalized_name));
  }

  std::array<std::byte, 65536> buf{};
  while (true) {
    auto n = stream->Read(buf);
    if (!n.Succeeded()) {
      const auto& ioe = n.Error();
      const OfficeErrorCode code = (ioe.code == huxerui::IoErrorCode::TooLarge)
                                       ? OfficeErrorCode::LimitExceeded
                                       : OfficeErrorCode::InvalidArchive;
      return OfficeResult<void>::Failure({code, ioe.message, entry.normalized_name, ioe});
    }
    if (n.Value() == 0) {
      break;
    }
    const std::string_view view(reinterpret_cast<const char*>(buf.data()), n.Value());
    if (!on_chunk(view)) {
      break;
    }
  }
  return OfficeResult<void>::Success();
}

OfficeResult<huxerui::Bytes> BuildZipArchive(std::span<const ZipWriteEntry> entries) {
  auto buffer = std::make_shared<huxerui::Bytes>();
  buffer->reserve(65536);

  auto out_stream = huxerui::OutputStream::FromWriter(
      [buffer](std::span<const std::byte> chunk) -> huxerui::IoResult<void> {
        buffer->insert(buffer->end(), chunk.begin(), chunk.end());
        return huxerui::IoResult<void>::Success();
      });

  auto writer = arch::ArchiveWriter::Create(std::move(out_stream), arch::ArchiveFormat::Zip);
  if (!writer.Succeeded()) {
    return OfficeResult<huxerui::Bytes>::Failure(MapArchiveError(writer.Error()));
  }

  for (const auto& e : entries) {
    auto added = writer->AddEntry(e.path, e.data);
    if (!added.Succeeded()) {
      return OfficeResult<huxerui::Bytes>::Failure(MapArchiveError(added.Error(), e.path));
    }
  }

  auto finished = writer->Finish();
  if (!finished.Succeeded()) {
    return OfficeResult<huxerui::Bytes>::Failure(MapArchiveError(finished.Error()));
  }

  return OfficeResult<huxerui::Bytes>::Success(std::move(*buffer));
}

} // namespace huxerui::office::internal
