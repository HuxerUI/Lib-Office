#include "internal/temporary_file.h"

#include <filesystem>

#if defined(_WIN32)
#ifndef NOMINMAX
#define NOMINMAX
#endif
#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif
#include <windows.h>

#include <cstddef>
#include <cstring>
#include <memory>
#endif

namespace huxerui::office::internal {
namespace {

std::filesystem::path NativePath(const File& file) {
  return std::filesystem::path(reinterpret_cast<const char8_t*>(file.Path().c_str())).make_preferred();
}

#if defined(FILE_RENAME_FLAG_POSIX_SEMANTICS) && NTDDI_VERSION >= NTDDI_WIN10_RS1
// A Windows picker reference keeps an open handle with delete sharing. A normal
// rename can still fail until that handle closes. Keep the replacement atomic.
bool ReplaceOpenFile(const std::filesystem::path& source, const std::filesystem::path& destination) {
  const auto& name = destination.native();
  const auto bytes = name.size() * sizeof(wchar_t);
  const auto size = sizeof(FILE_RENAME_INFO) + bytes;
  auto buffer = std::make_unique<std::byte[]>(size);
  auto* info = reinterpret_cast<FILE_RENAME_INFO*>(buffer.get());
  info->Flags = FILE_RENAME_FLAG_REPLACE_IF_EXISTS | FILE_RENAME_FLAG_POSIX_SEMANTICS;
  info->RootDirectory = nullptr;
  info->FileNameLength = static_cast<DWORD>(bytes);
  std::memcpy(info->FileName, name.data(), bytes);
  HANDLE handle = CreateFileW(source.c_str(), DELETE, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                              nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
  if (handle == INVALID_HANDLE_VALUE) return false;
  const bool ok = SetFileInformationByHandle(handle, FileRenameInfoEx, info, static_cast<DWORD>(size)) != FALSE;
  CloseHandle(handle);
  return ok;
}
#endif

} // namespace

bool TemporaryFile::Commit(const File& destination) {
  const auto source = NativePath(file);
  const auto target = NativePath(destination);
  std::error_code ec;
  std::filesystem::rename(source, target, ec);
  committed_ = !ec;
#if defined(FILE_RENAME_FLAG_POSIX_SEMANTICS) && NTDDI_VERSION >= NTDDI_WIN10_RS1
  if (ec.value() == ERROR_ACCESS_DENIED && destination.IsFile()) {
    committed_ = ReplaceOpenFile(source, target);
  }
#endif
  return committed_;
}

} // namespace huxerui::office::internal
