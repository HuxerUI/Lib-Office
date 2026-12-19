#pragma once

#include "controller/controller_access.h"

#include <atomic>
#include <chrono>
#include <utility>

namespace huxerui::office::internal {

class DocumentHistory {
public:
  static constexpr std::size_t kMaxHistory = 200;

  std::uint64_t document_id = 0;
  std::uint64_t content_version = 0;
  struct HistoryEntry {
    std::shared_ptr<OfficeDocument> doc;
    std::uint64_t version;
    WordSelection selection;
    TextAffinity affinity;
    std::size_t block;
    std::size_t row;
    std::size_t col;
    std::optional<SlideTextEdit> slide_edit;
    std::optional<OfficeRun> pending_typing_style;
    std::size_t active_slide = 0;
    std::optional<std::size_t> primary_element;
    std::vector<std::size_t> selected_elements;
  };

  struct Changes {
    bool doc_mutated = false;
    bool edited = false;
    bool ui_mutated = false;
    bool meta_mutated = false;
    struct CellEdit {
      std::uint32_t row;
      std::uint32_t col;
      std::string input;
    };
    std::vector<CellEdit> cell_edits;
  };

  Changes pending;

  void BeginTransaction() { ++depth_; }

  bool InTransaction() const { return depth_ != 0; }

  std::optional<Changes> EndTransaction() {
    if (--depth_ != 0) return std::nullopt;
    return std::exchange(pending, {});
  }

  void MarkSaved(const SaveSnapshot& snapshot) {
    saved_version = snapshot.version;
    saved_password = snapshot.password;
  }

  bool IsDirty(std::string_view password) const {
    return content_version != saved_version || password != saved_password;
  }

  void RecordEdit() {
    content_version = NextVersion();
    if (InTransaction()) pending.edited = true;
    else CommitHistory();
  }

  void Push(HistoryEntry entry) {
    undo_stack.push_back(std::move(entry));
  }

  void CommitTransaction(HistoryEntry before) {
    StopTyping();
    Push(std::move(before));
    CommitHistory();
  }

  void Rollback(std::shared_ptr<OfficeDocument>& doc) {
    if (InTransaction() || undo_stack.empty()) return;
    doc = std::move(undo_stack.back().doc);
    undo_stack.pop_back();
  }

  std::size_t UndoCount() const { return undo_stack.size(); }

  std::size_t RedoCount() const { return redo_stack.size(); }

  std::optional<HistoryEntry> Step(HistoryEntry current, bool redo) {
    auto& source = redo ? redo_stack : undo_stack;
    if (!current.doc || source.empty()) return std::nullopt;
    StopTyping();
    (redo ? undo_stack : redo_stack).push_back(std::move(current));
    auto entry = std::move(source.back());
    source.pop_back();
    content_version = entry.version;
    return entry;
  }

  void StopTyping() { typing_coalesce_active = false; }

  bool CanCoalesceTyping(std::size_t block, std::size_t utf16) const {
    if (!typing_coalesce_active || undo_stack.empty()) return false;
    if (block != typing_coalesce_block || utf16 != typing_coalesce_utf16) return false;
    const auto elapsed = std::chrono::duration_cast<std::chrono::milliseconds>(
        std::chrono::steady_clock::now() - typing_coalesce_time);
    return elapsed.count() >= 0 && elapsed.count() <= 650;
  }

  void MarkTyping(std::size_t block, std::size_t utf16) {
    typing_coalesce_active = true;
    typing_coalesce_block = block;
    typing_coalesce_utf16 = utf16;
    typing_coalesce_time = std::chrono::steady_clock::now();
  }

  // UI revisions also advance on navigation and history restores. Content identities must survive both,
  // and must never be reused after a history branch, a reload or a rolled-back transaction.
  static std::uint64_t NextVersion() {
    static std::atomic<std::uint64_t> next{1};
    return next.fetch_add(1, std::memory_order_relaxed);
  }

  void Reset(bool loaded, const std::string& password, bool recovered = false) {
    undo_stack.clear();
    redo_stack.clear();
    typing_coalesce_active = false;
    document_id = loaded ? NextVersion() : 0;
    content_version = document_id;
    saved_version = recovered ? 0 : content_version;
    saved_password = password;
  }

private:
  void CommitHistory() {
    if (undo_stack.size() > kMaxHistory) undo_stack.erase(undo_stack.begin());
    redo_stack.clear();
  }

  std::uint64_t saved_version = 0;
  std::string saved_password;

  std::vector<HistoryEntry> undo_stack;
  std::vector<HistoryEntry> redo_stack;
  std::size_t depth_ = 0;
  bool typing_coalesce_active = false;
  std::size_t typing_coalesce_block = 0;
  std::size_t typing_coalesce_utf16 = 0;
  std::chrono::steady_clock::time_point typing_coalesce_time{};
};

} // namespace huxerui::office::internal
