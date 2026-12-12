#pragma once

#include <cstddef>
#include <cstdint>
#include <memory>
#include <unordered_map>

#include <huxerui/office/view.h>

namespace huxerui::office::internal {

struct ControllerAccess {
  static std::shared_ptr<const OfficeDocument> SharedDoc(const OfficeController& ctrl);
  static std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>
  SheetRowLookup(const OfficeController& ctrl, std::size_t sheet_index);
  static std::uint64_t DocRevision(const OfficeController& ctrl);
};

} // namespace huxerui::office::internal
