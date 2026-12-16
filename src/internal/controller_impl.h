#pragma once

#include <huxerui/office/view.h>
#include <huxerui/state.h>

#include <algorithm>
#include <chrono>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

namespace huxerui::office::internal {

struct MetaRev {
  std::uint64_t value = 0;
  bool operator==(const MetaRev&) const = default;
};

struct DocRev {
  std::uint64_t value = 0;
  bool operator==(const DocRev&) const = default;
};

struct UiRev {
  std::uint64_t value = 0;
  bool operator==(const UiRev&) const = default;
};

struct ShellRev {
  std::uint64_t value = 0;
  bool operator==(const ShellRev&) const = default;
};

void CoalesceRuns(std::vector<OfficeRun>& runs);

void ApplyDeltaEditPreservingRuns(OfficeParagraph& p, std::string_view new_text);

struct ControllerImpl {
  std::shared_ptr<OfficeDocument> doc;
  std::shared_ptr<OfficePackage> streaming_pkg;
  std::string display_name;
  std::string document_password;
  bool dirty = false;

  struct HistoryEntry {
    std::shared_ptr<OfficeDocument> doc;
    WordSelection selection;
    std::size_t block;
    std::size_t row;
    std::size_t col;
  };

  std::vector<HistoryEntry> undo_stack;
  std::vector<HistoryEntry> redo_stack;
  static constexpr std::size_t kMaxHistory = 200;
  std::size_t transaction_depth = 0;
  bool transaction_doc_mutated = false;
  bool transaction_ui_mutated = false;
  bool transaction_shell_mutated = false;
  bool last_notified_dirty = false;
  bool typing_coalesce_active = false;
  std::size_t typing_coalesce_block = 0;
  std::size_t typing_coalesce_utf16 = 0;
  std::chrono::steady_clock::time_point typing_coalesce_time{};

  float zoom = 1.0F;

  std::string search_query;
  SearchOptions search_opts;
  std::vector<SearchMatch> search_matches;
  std::size_t active_match = 0;

  WordLayoutMode word_mode = WordLayoutMode::PageLayout;
  bool show_comments = true;
  bool show_tracked_changes = true;
  bool show_ruler = true;
  bool show_formatting_marks = false;
  bool track_changes_recording = false;
  std::size_t selected_block = 0;
  std::size_t selected_table_row = 0;
  std::size_t selected_table_col = 0;
  WordSelection word_selection{};
  std::size_t word_active_page = 1;
  std::size_t word_page_count = 1;
  HeaderFooterEditTarget hf_edit_target = HeaderFooterEditTarget::None;
  bool typing_caret_mode = false;
  std::optional<OfficeRun> pending_typing_style;
  std::vector<std::vector<OfficeRun>> rich_clipboard_lines;
  std::string rich_clipboard_plain;

  struct CopiedSheetRange {
    std::uint32_t src_row = 1;
    std::uint32_t src_col = 1;
    std::uint32_t row_count = 0;
    std::uint32_t col_count = 0;
    std::vector<std::vector<std::optional<OfficeCell>>> cells;
    std::string plain_tsv;
  } copied_sheet_range;

  std::size_t active_sheet = 0;
  CellSelection active_cell{1, 1, 1, 1};
  bool show_grid_lines = true;
  bool show_formula_bar = true;
  bool show_formulas = false;
  bool formula_pick_active = false;
  std::string formula_draft;
  std::optional<CellPosition> formula_trace_cell;
  bool page_break_preview = false;

  std::size_t active_slide = 0;
  std::optional<std::size_t> selected_slide_element;
  std::vector<std::size_t> selected_slide_elements;
  bool show_speaker_notes = true;
  bool show_slide_grid = false;
  bool is_presenting = false;
  bool presenter_view_mode = false;
  bool slide_sorter_mode = false;
  bool slide_master_edit_mode = false;
  bool anim_preview_playing = false;
  double anim_preview_elapsed_ms = 0.0;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  OfficeLayoutMode layout_mode = OfficeLayoutMode::Auto;
  bool compact_edit_mode = true;
  WordPageViewMode word_page_view = WordPageViewMode::SinglePage;
  bool word_split_view = false;
  bool backstage_open = false;
  bool print_preview_open = false;
  bool ribbon_collapsed = false;
  bool format_painter_locked = false;
  std::vector<RecentDocumentEntry> recent_docs;

  struct CopiedFormat {
    bool valid = false;
    bool bold = false;
    bool italic = false;
    bool underline = false;
    bool strikethrough = false;
    std::string font_family;
    std::optional<double> font_size_pt;
    std::string color_rgb;
    std::string highlight;
    std::string shading_rgb;
    ParagraphAlign align = ParagraphAlign::Default;
    double line_spacing = 1.15;
    ParagraphLineHeight line_height;
  } copied_format;

  // Derived caches invalidated only on document mutation
  mutable DocumentStats cached_stats;
  mutable bool stats_valid = false;
  mutable std::vector<OutlineItem> cached_outline;
  mutable bool outline_valid = false;
  mutable std::vector<std::shared_ptr<std::unordered_map<std::uint32_t, std::size_t>>> sheet_row_maps;

  std::uint64_t plain_meta_rev = 0;
  std::uint64_t plain_doc_rev = 0;
  std::uint64_t plain_ui_rev = 0;
  std::uint64_t plain_shell_rev = 0;
  std::optional<State<MetaRev>> meta_rev_state;
  std::optional<State<DocRev>> doc_rev_state;
  std::optional<State<UiRev>> ui_rev_state;
  std::optional<State<ShellRev>> shell_rev_state;

  mutable int suppress_observe_depth = 0;
  std::uint64_t next_change_listener_id = 1;
  std::vector<std::pair<std::uint64_t, std::function<void()>>> change_listeners;

  std::vector<std::shared_ptr<EventEmitter>> event_targets;
  std::size_t last_sheet = 0;
  std::size_t last_slide = 0;
  CellSelection last_cell;

  template <class Event, class... Args>
  void Emit(const Args&... args) const {
    // A handler may switch tabs or unmount its view during dispatch.
    const auto targets = event_targets;
    for (const auto& target : targets) target->Emit<Event>(args...);
  }

  void PublishNavigation();

  void InvalidateDocCaches() {
    stats_valid = false;
    outline_valid = false;
    sheet_row_maps.clear();
  }

  void SyncDirtyToShell() {
    if (dirty != last_notified_dirty) {
      last_notified_dirty = dirty;
      ++plain_shell_rev;
      if (shell_rev_state.has_value()) {
        *shell_rev_state = ShellRev{plain_shell_rev};
      }
    }
  }

  void NotifyChangeListeners() const {
    if (change_listeners.empty()) return;
    const auto snapshot = change_listeners;
    for (const auto& [id, fn] : snapshot) {
      if (fn) fn();
    }
  }

  void NotifyShellChanged() {
    if (transaction_depth > 0) {
      transaction_shell_mutated = true;
      transaction_ui_mutated = true;
      return;
    }
    last_notified_dirty = dirty;
    ++plain_shell_rev;
    if (shell_rev_state.has_value()) {
      *shell_rev_state = ShellRev{plain_shell_rev};
    }
    ++plain_ui_rev;
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
    PublishNavigation();
    NotifyChangeListeners();
  }

  void NotifyUiChanged() {
    if (transaction_depth > 0) {
      transaction_ui_mutated = true;
      return;
    }
    SyncDirtyToShell();
    ++plain_ui_rev;
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
    PublishNavigation();
    NotifyChangeListeners();
  }

  void NotifyDocChanged(bool content_changed = true, std::optional<std::size_t> focus_match = std::nullopt) {
    InvalidateDocCaches();
    if (transaction_depth > 0) {
      if (content_changed) {
        transaction_doc_mutated = true;
      } else {
        transaction_ui_mutated = true;
      }
      return;
    }
    if (content_changed && !search_query.empty()) {
      RefreshSearch();
      if (focus_match && !search_matches.empty()) {
        active_match = std::min(*focus_match, search_matches.size() - 1);
        ApplySearchFocus();
      }
    }
    SyncDirtyToShell();
    ++plain_doc_rev;
    ++plain_ui_rev;
    if (doc_rev_state.has_value()) {
      *doc_rev_state = DocRev{plain_doc_rev};
    }
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
    PublishNavigation();
    NotifyChangeListeners();
    if (content_changed) Emit<OfficeEvents::DocumentChanged>();
  }

  void NotifyMetaChanged() {
    InvalidateDocCaches();
    last_notified_dirty = dirty;
    ++plain_meta_rev;
    ++plain_shell_rev;
    ++plain_doc_rev;
    ++plain_ui_rev;
    if (meta_rev_state.has_value()) {
      *meta_rev_state = MetaRev{plain_meta_rev};
    }
    if (shell_rev_state.has_value()) {
      *shell_rev_state = ShellRev{plain_shell_rev};
    }
    if (doc_rev_state.has_value()) {
      *doc_rev_state = DocRev{plain_doc_rev};
    }
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
    NotifyChangeListeners();
  }

  std::uint64_t ObserveMeta() const {
    if (suppress_observe_depth == 0 && meta_rev_state.has_value()) {
      const MetaRev r = *meta_rev_state;
      return r.value;
    }
    return plain_meta_rev;
  }

  std::uint64_t ObserveShell() const {
    if (suppress_observe_depth == 0 && shell_rev_state.has_value()) {
      const ShellRev r = *shell_rev_state;
      return r.value;
    }
    return plain_shell_rev;
  }

  std::uint64_t ObserveDoc() const {
    if (suppress_observe_depth == 0 && doc_rev_state.has_value()) {
      const DocRev r = *doc_rev_state;
      return r.value;
    }
    return plain_doc_rev;
  }

  std::uint64_t ObserveUi() const {
    if (suppress_observe_depth == 0 && ui_rev_state.has_value()) {
      const UiRev r = *ui_rev_state;
      return r.value;
    }
    return plain_ui_rev;
  }

  HistoryEntry Snapshot() const {
    return {doc, word_selection, selected_block, selected_table_row, selected_table_col};
  }

  bool RestoreHistory(std::vector<HistoryEntry>& source, std::vector<HistoryEntry>& destination) {
    if (source.empty() || !doc) return false;
    typing_coalesce_active = false;
    destination.push_back(Snapshot());
    auto entry = std::move(source.back());
    source.pop_back();
    doc = std::move(entry.doc);
    if (doc->AsWord()) {
      word_selection = entry.selection;
      selected_block = entry.block;
      selected_table_row = entry.row;
      selected_table_col = entry.col;
    }
    dirty = true;
    NotifyDocChanged();
    return true;
  }

  bool CanCoalesceWordTyping(std::size_t block, std::size_t utf16) const {
    if (!typing_coalesce_active || undo_stack.empty()) return false;
    if (block != typing_coalesce_block || utf16 != typing_coalesce_utf16) return false;
    const auto elapsed = std::chrono::duration_cast<std::chrono::milliseconds>(
        std::chrono::steady_clock::now() - typing_coalesce_time);
    return elapsed.count() >= 0 && elapsed.count() <= 650;
  }

  void MarkWordTyping(std::size_t block, std::size_t utf16) {
    typing_coalesce_active = true;
    typing_coalesce_block = block;
    typing_coalesce_utf16 = utf16;
    typing_coalesce_time = std::chrono::steady_clock::now();
  }

  void DetachForCoalescedTyping() {
    if (!doc) return;
    if (transaction_depth > 0) {
      transaction_doc_mutated = true;
    }
    redo_stack.clear();
    if (doc.use_count() > 1) {
      doc = std::make_shared<OfficeDocument>(*doc);
    }
  }

  void PushUndoAndDetach() {
    if (!doc) return;
    typing_coalesce_active = false;
    if (transaction_depth > 0) {
      transaction_doc_mutated = true;
      redo_stack.clear();
      if (doc.use_count() > 1) {
        doc = std::make_shared<OfficeDocument>(*doc);
      }
      return;
    }
    undo_stack.push_back(Snapshot());
    if (undo_stack.size() > kMaxHistory) {
      undo_stack.erase(undo_stack.begin());
    }
    redo_stack.clear();
    doc = std::make_shared<OfficeDocument>(*doc);
  }

  void RollbackUndoDetach() {
    if (undo_stack.empty()) return;
    doc = std::move(undo_stack.back().doc);
    undo_stack.pop_back();
  }

  void RefreshSearch() {
    if (!doc || search_query.empty()) {
      search_matches.clear();
      active_match = 0;
      return;
    }
    search_matches = doc->Search(search_query, search_opts);
    if (active_match >= search_matches.size()) active_match = 0;
  }

  void ApplySearchFocus() {
    if (active_match >= search_matches.size() || !doc) return;
    const auto& m = search_matches[active_match];
    if (doc->Format() == DocumentFormat::Docx) {
      if (!m.block_index) return;
      selected_block = *m.block_index;
      selected_table_row = selected_table_col = 0;
      word_selection = WordSelection{selected_block, 0, 0, selected_block, 0, selected_block, 0};
      pending_typing_style.reset();
    } else if (doc->Format() == DocumentFormat::Xlsx) {
      if (active_sheet != m.sheet_index) active_cell = CellSelection{1, 1, 1, 1};
      active_sheet = m.sheet_index;
      if (m.row && m.col) active_cell = CellSelection{m.row, m.col, m.row, m.col};
    } else if (doc->Format() == DocumentFormat::Pptx) {
      if (active_slide != m.slide_index) {
        selected_slide_element.reset();
        selected_slide_elements.clear();
      }
      active_slide = m.slide_index;
    }
  }
};

} // namespace huxerui::office::internal
