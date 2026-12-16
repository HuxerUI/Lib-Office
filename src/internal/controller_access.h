#pragma once

#include <cstddef>
#include <cstdint>
#include <functional>
#include <memory>
#include <unordered_map>

#include <huxerui/event.h>
#include <huxerui/office/controller.h>

namespace huxerui::office::internal {

enum class WordRulerHandle {
  LeftMargin, RightMargin, TopMargin, BottomMargin, FirstLine, LeftIndent, RightIndent,
};

struct ControllerAccess {
  class SuppressObserveScope {
  public:
    explicit SuppressObserveScope(const OfficeController& ctrl);
    ~SuppressObserveScope();
    SuppressObserveScope(const SuppressObserveScope&) = delete;
    SuppressObserveScope& operator=(const SuppressObserveScope&) = delete;

  private:
    OfficeController ctrl_;
  };

  static void BindEvents(const OfficeController& ctrl, EventEmitter events);

  static std::function<void()> SubscribeChanges(const OfficeController& ctrl, std::function<void()> listener);

  static void ActivateLink(const OfficeController& ctrl, std::string_view target);

  static void SelectOutline(const OfficeController& ctrl, std::size_t block_index);

  static std::shared_ptr<const OfficeDocument> SharedDoc(const OfficeController& ctrl);

  static std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>
  SheetRowLookup(const OfficeController& ctrl, std::size_t sheet_index);

  static std::uint64_t MetaRevision(const OfficeController& ctrl);

  static std::uint64_t ShellRevision(const OfficeController& ctrl);

  static std::uint64_t DocRevision(const OfficeController& ctrl);

  static std::uint64_t UiRevision(const OfficeController& ctrl);

  // The edit target may differ from the selection that undo should restore.
  static bool ReplaceWordRange(const OfficeController& ctrl, WordPosition start, WordPosition end,
                               std::string_view replacement, bool coalesce_edit = false);

  static void SetWordRulerValue(const OfficeController& ctrl, WordRulerHandle handle, std::size_t section, double value);

  static void SetWordPageMetrics(const OfficeController& ctrl, std::size_t active_page, std::size_t total_pages);
};

} // namespace huxerui::office::internal
