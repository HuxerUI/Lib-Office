#pragma once

#include "temporary_file.h"

#include <huxerui/office/document.h>

#include <stdexcept>
#include <utility>

namespace huxerui::office::internal {

template <class Reference, class TemporaryDirectory>
Task<OfficeResult<void>> SaveReferenceAsync(const OfficeDocument& document, Reference destination,
                                           WriteOptions options, TemporaryDirectory temporary_directory) {
  if (destination.Type() != FileType::File) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "Destination is not a file", {}, std::nullopt});
  }
  if (!destination.CanWrite()) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Destination file reference is read-only", {}, std::nullopt});
  }

  // Keep the grant alive across the local write. Never retry a failed rename as a truncating replacement.
  if (auto local = destination.AsFile()) {
    co_return co_await document.SaveAsync(std::move(*local), std::move(options));
  }

  std::optional<File> directory;
  try {
    directory = temporary_directory();
  } catch (const std::logic_error&) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "No application temporary directory for provider save", {}, std::nullopt});
  }
  TemporaryFile staged(*directory, "tmp");
  auto saved = co_await document.SaveAsync(staged.file, std::move(options));
  if (!saved.Succeeded()) co_return saved;
  if (!(co_await destination.ReplaceWithAsync(staged.file))) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed replacing provider file contents", {}, std::nullopt});
  }
  co_return OfficeResult<void>::Success();
}

} // namespace huxerui::office::internal
