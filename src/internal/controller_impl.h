#pragma once

#include "internal/controller_access.h"

#include <huxerui/office/view.h>
#include <huxerui/state.h>
#include <huxerui/text_input.h>

#include <algorithm>
#include <atomic>
#include <chrono>
#include <cstddef>
#include <cstdint>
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

struct ControllerImpl {
  std::shared_ptr<OfficeDocument> doc;
  std::shared_ptr<OfficePackage> streaming_pkg;
  std::string display_name;
  std::string document_password;
  std::uint64_t document_id = 0;
  std::uint64_t content_version = 0;
  std::uint64_t saved_version = 0;
  std::string saved_password;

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
  };

  std::vector<HistoryEntry> undo_stack;
  std::vector<HistoryEntry> redo_stack;
  static constexpr std::size_t kMaxHistory = 200;
  std::size_t transaction_depth = 0;
  bool transaction_doc_mutated = false;
  bool transaction_edited = false;
  bool transaction_ui_mutated = false;
  bool transaction_meta_mutated = false;
  struct CellEdit {
    std::uint32_t row;
    std::uint32_t col;
    std::string input;
  };
  std::vector<CellEdit> transaction_cell_edits;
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
  TextAffinity word_affinity = TextAffinity::Downstream;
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
    bool has_rich_text = false;

    bool Matches(std::string_view text) const {
      return row_count && col_count && (text.empty() || text == plain_tsv);
    }
  };

  std::shared_ptr<CopiedSheetRange> copied_sheet_range = std::make_shared<CopiedSheetRange>();

  bool PasteCopiedSheetRange(std::optional<PasteMode> mode);

  bool WriteCell(std::uint32_t row, std::uint32_t col, std::string_view input,
                 std::vector<OfficeRun> runs = {}, bool format_only = false);

  std::size_t active_sheet = 0;
  CellSelection active_cell{1, 1, 1, 1};
  bool show_grid_lines = true;
  bool show_formula_bar = true;
  bool show_formulas = false;
  std::optional<CellEditSession> cell_edit;
  std::uint64_t cell_edit_revision = 0;
  std::optional<CellPosition> formula_trace_cell;
  bool page_break_preview = false;

  std::size_t active_slide = 0;
  std::optional<SlideTextEdit> slide_edit;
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
  std::optional<State<MetaRev>> meta_rev_state;
  std::optional<State<DocRev>> doc_rev_state;
  std::optional<State<UiRev>> ui_rev_state;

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

  // CreateSession shares the reactive counters across tabs. A tab-local counter
  // could move a focused editor's input revision backwards when another tab publishes.
  void PublishUiRevision() {
    if (ui_rev_state) ui_rev_state->Update([](UiRev& rev) { ++rev.value; });
    else ++plain_ui_rev;
  }

  void PublishDocRevision() {
    if (doc_rev_state) doc_rev_state->Update([](DocRev& rev) { ++rev.value; });
    else ++plain_doc_rev;
    PublishUiRevision();
  }

  void NotifyUiChanged() {
    if (transaction_depth > 0) {
      transaction_ui_mutated = true;
      return;
    }
    PublishUiRevision();
    PublishNavigation();
  }

  // UI revisions also advance on navigation and history restores. Content identities must survive both,
  // and must never be reused after a history branch, a reload or a rolled-back transaction.
  static std::uint64_t NextVersion() {
    static std::atomic<std::uint64_t> next{1};
    return next.fetch_add(1, std::memory_order_relaxed);
  }

  void ResetHistory(bool recovered = false) {
    undo_stack.clear();
    redo_stack.clear();
    typing_coalesce_active = false;
    document_id = doc ? NextVersion() : 0;
    content_version = document_id;
    saved_version = recovered ? 0 : content_version;
    saved_password = document_password;
  }

  void CommitHistory() {
    if (undo_stack.size() > kMaxHistory) undo_stack.erase(undo_stack.begin());
    redo_stack.clear();
  }

  void NotifyDocChanged(std::optional<std::size_t> focus_match = std::nullopt) {
    content_version = NextVersion();
    if (transaction_depth == 0) CommitHistory();
    else transaction_edited = true;
    PublishDocumentChange(true, focus_match);
  }

  void PublishDocumentChange(bool content_changed, std::optional<std::size_t> focus_match = std::nullopt) {
    InvalidateDocCaches();
    if (transaction_depth > 0) {
      if (content_changed) transaction_doc_mutated = true;
      else transaction_meta_mutated = true;
      return;
    }
    if (content_changed && !search_query.empty()) {
      RefreshSearch();
      if (focus_match && !search_matches.empty()) {
        active_match = std::min(*focus_match, search_matches.size() - 1);
        ApplySearchFocus();
      }
    }
    PublishDocRevision();
    PublishNavigation();
    if (content_changed) Emit<OfficeEvents::DocumentChanged>();
  }

  void PublishMetaRevision() {
    if (meta_rev_state) meta_rev_state->Update([](MetaRev& rev) { ++rev.value; });
    else ++plain_meta_rev;
  }

  void NotifyMetaChanged() {
    InvalidateDocCaches();
    if (transaction_depth > 0) {
      transaction_meta_mutated = true;
      return;
    }
    PublishMetaRevision();
    PublishDocRevision();
  }

  std::uint64_t ObserveMeta() const {
    if (meta_rev_state.has_value()) {
      const MetaRev r = *meta_rev_state;
      return r.value;
    }
    return plain_meta_rev;
  }

  std::uint64_t ObserveDoc() const {
    if (doc_rev_state.has_value()) {
      const DocRev r = *doc_rev_state;
      return r.value;
    }
    return plain_doc_rev;
  }

  std::uint64_t ObserveUi() const {
    if (ui_rev_state.has_value()) {
      const UiRev r = *ui_rev_state;
      return r.value;
    }
    return plain_ui_rev;
  }

  void ResetWordTyping() {
    pending_typing_style.reset();
    typing_coalesce_active = false;
  }

  void FocusWordBlock(std::size_t block) {
    selected_block = block;
    selected_table_row = selected_table_col = 0;
    word_affinity = TextAffinity::Downstream;
    word_selection = WordSelection{block, 0, 0, block, 0, block, 0};
    ResetWordTyping();
  }

  HistoryEntry Snapshot() const {
    return {doc, content_version, word_selection, word_affinity, selected_block, selected_table_row,
            selected_table_col, slide_edit, pending_typing_style};
  }

  bool RestoreHistory(std::vector<HistoryEntry>& source, std::vector<HistoryEntry>& destination) {
    if (source.empty() || !doc) return false;
    typing_coalesce_active = false;
    destination.push_back(Snapshot());
    auto entry = std::move(source.back());
    source.pop_back();
    doc = std::move(entry.doc);
    content_version = entry.version;
    if (doc->AsWord()) {
      word_selection = entry.selection;
      word_affinity = entry.affinity;
      selected_block = entry.block;
      selected_table_row = entry.row;
      selected_table_col = entry.col;
      pending_typing_style = std::move(entry.pending_typing_style);
    } else if (doc->AsPresentation()) {
      slide_edit = std::move(entry.slide_edit);
      if (slide_edit) {
        active_slide = slide_edit->slide;
        selected_slide_element = slide_edit->element;
        selected_slide_elements = {slide_edit->element};
      }
    }
    PublishDocumentChange(true);
    return true;
  }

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

  void DetachForCoalescedTyping() {
    if (!doc) return;
    if (doc.use_count() > 1) {
      doc = std::make_shared<OfficeDocument>(*doc);
    }
  }

  void PushUndoAndDetach(bool keep_slide_edit = false) {
    if (!doc) return;
    typing_coalesce_active = false;
    if (transaction_depth > 0) {
      // Only a successful command calls NotifyDocChanged and commits the edit.
      if (doc.use_count() > 1) {
        doc = std::make_shared<OfficeDocument>(*doc);
      }
      return;
    }
    undo_stack.push_back(Snapshot());
    if (!keep_slide_edit) slide_edit.reset();
    doc = std::make_shared<OfficeDocument>(*doc);
  }

  void RollbackUndoDetach() {
    if (transaction_depth > 0 || undo_stack.empty()) return;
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
      FocusWordBlock(*m.block_index);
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
