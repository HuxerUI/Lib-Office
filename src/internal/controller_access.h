#pragma once

#include <cstddef>
#include <cstdint>
#include <memory>
#include <unordered_map>

#include <huxerui/event.h>
#include <huxerui/text_input.h>
#include <huxerui/office/controller.h>

namespace huxerui::office::internal {

enum class WordRulerHandle {
  LeftMargin, RightMargin, TopMargin, BottomMargin, FirstLine, LeftIndent, RightIndent,
};

struct ControllerAccess {
  static void BindEvents(const OfficeController& ctrl, EventEmitter events);

  static void ActivateLink(const OfficeController& ctrl, std::string_view target);

  static void SelectOutline(const OfficeController& ctrl, std::size_t block_index);

  static std::shared_ptr<const OfficeDocument> SharedDoc(const OfficeController& ctrl);

  static void LoadDocument(const OfficeController& ctrl, OfficeDocument doc, std::string name,
                           std::string password, bool recovered);

  static bool MarkSaved(const OfficeController& ctrl, const std::shared_ptr<const OfficeDocument>& snapshot,
                        std::string_view password, std::string saved_name = {});

  static std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>
  SheetRowLookup(const OfficeController& ctrl, std::size_t sheet_index);

  static const std::optional<TextEditingValue>& CellDraft(const OfficeController& ctrl);

  static void SetCellDraft(const OfficeController& ctrl, const TextEditingValue& value);

  static bool CommitCellDraft(const OfficeController& ctrl);

  static std::uint64_t MetaRevision(const OfficeController& ctrl);

  static std::uint64_t DocRevision(const OfficeController& ctrl);

  static std::uint64_t UiRevision(const OfficeController& ctrl);

  // The edit target may differ from the selection that undo should restore.
  static bool ReplaceWordRange(const OfficeController& ctrl, WordPosition start, WordPosition end,
                               std::string_view replacement, bool coalesce_edit = false);

  static void SetWordRulerValue(const OfficeController& ctrl, WordRulerHandle handle, std::size_t section, double value);

  static void SetWordPageMetrics(const OfficeController& ctrl, std::size_t active_page, std::size_t total_pages);
};

} // namespace huxerui::office::internal
