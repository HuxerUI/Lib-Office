#include <huxerui/office/view.h>
#include "internal/controller_access.h"

#include <huxerui/huxerui.h>

#include <algorithm>
#include <cmath>
#include <limits>
#include <unordered_map>

namespace huxerui::office {

namespace {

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

} // namespace

struct OfficeController::StateData {
  std::shared_ptr<OfficeDocument> doc;
  std::shared_ptr<OfficePackage> streaming_pkg;
  std::string display_name;
  bool dirty = false;

  std::vector<std::shared_ptr<OfficeDocument>> undo_stack;
  std::vector<std::shared_ptr<OfficeDocument>> redo_stack;
  static constexpr std::size_t kMaxHistory = 50;

  float zoom = 1.0F;

  std::string search_query;
  SearchOptions search_opts;
  std::vector<SearchMatch> search_matches;
  std::size_t active_match = 0;

  WordLayoutMode word_mode = WordLayoutMode::PageLayout;
  bool show_comments = true;
  bool show_tracked_changes = true;
  std::size_t selected_block = 0;

  std::size_t active_sheet = 0;
  CellSelection active_cell{1, 1, 1, 1};
  bool show_grid_lines = true;

  std::size_t active_slide = 0;
  bool show_speaker_notes = true;

  // Derived caches invalidated only on document mutation
  mutable DocumentStats cached_stats;
  mutable bool stats_valid = false;
  mutable std::vector<OutlineItem> cached_outline;
  mutable bool outline_valid = false;
  mutable std::vector<std::shared_ptr<std::unordered_map<std::uint32_t, std::size_t>>> sheet_row_maps;

  std::uint64_t plain_meta_rev = 0;
  std::uint64_t plain_doc_rev = 0;
  std::uint64_t plain_ui_rev = 0;
  std::optional<huxerui::State<MetaRev>> meta_rev_state;
  std::optional<huxerui::State<DocRev>> doc_rev_state;
  std::optional<huxerui::State<UiRev>> ui_rev_state;

  void InvalidateDocCaches() {
    stats_valid = false;
    outline_valid = false;
    sheet_row_maps.clear();
  }

  void NotifyUiChanged() {
    ++plain_ui_rev;
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
  }

  void NotifyDocChanged() {
    InvalidateDocCaches();
    ++plain_doc_rev;
    ++plain_ui_rev;
    if (doc_rev_state.has_value()) {
      *doc_rev_state = DocRev{plain_doc_rev};
    }
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
  }

  void NotifyMetaChanged() {
    InvalidateDocCaches();
    ++plain_meta_rev;
    ++plain_doc_rev;
    ++plain_ui_rev;
    if (meta_rev_state.has_value()) {
      *meta_rev_state = MetaRev{plain_meta_rev};
    }
    if (doc_rev_state.has_value()) {
      *doc_rev_state = DocRev{plain_doc_rev};
    }
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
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

  // Saves current immutable snapshot on undo stack in O(1) and detaches a mutable copy.
  void PushUndoAndDetach() {
    if (!doc) return;
    undo_stack.push_back(doc);
    if (undo_stack.size() > kMaxHistory) {
      undo_stack.erase(undo_stack.begin());
    }
    redo_stack.clear();
    doc = std::make_shared<OfficeDocument>(*doc);
  }

  void RollbackUndoDetach() {
    if (undo_stack.empty()) return;
    doc = std::move(undo_stack.back());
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
      selected_block = m.block_index;
    } else if (doc->Format() == DocumentFormat::Xlsx) {
      active_sheet = m.sheet_index;
      active_cell = CellSelection{m.row, m.col, m.row, m.col};
    } else if (doc->Format() == DocumentFormat::Pptx) {
      active_slide = m.slide_index;
    }
  }
};

namespace internal {

std::shared_ptr<const OfficeDocument> ControllerAccess::SharedDoc(const OfficeController& ctrl) {
  (void)ctrl.state_->ObserveDoc();
  return ctrl.state_->doc;
}

std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>
ControllerAccess::SheetRowLookup(const OfficeController& ctrl, std::size_t sheet_index) {
  (void)ctrl.state_->ObserveDoc();
  auto& st = *ctrl.state_;
  if (!st.doc || !st.doc->WorkbookData()) return {};
  const auto& sheets = st.doc->WorkbookData()->sheets;
  if (sheet_index >= sheets.size()) return {};
  if (st.sheet_row_maps.size() < sheets.size()) {
    st.sheet_row_maps.resize(sheets.size());
  }
  if (!st.sheet_row_maps[sheet_index]) {
    const auto& rows = sheets[sheet_index].rows;
    auto map = std::make_shared<std::unordered_map<std::uint32_t, std::size_t>>();
    map->reserve(rows.size());
    for (std::size_t i = 0; i < rows.size(); ++i) {
      (*map)[rows[i].row_index] = i;
    }
    st.sheet_row_maps[sheet_index] = std::move(map);
  }
  return st.sheet_row_maps[sheet_index];
}

std::uint64_t ControllerAccess::DocRevision(const OfficeController& ctrl) {
  return ctrl.state_->ObserveDoc();
}

} // namespace internal

OfficeController::OfficeController() : state_(std::make_shared<StateData>()) {}

OfficeController::OfficeController(OfficeDocument initial_doc)
    : state_(std::make_shared<StateData>()) {
  Load(std::move(initial_doc));
}

void OfficeController::Load(OfficeDocument doc, std::string display_name) const {
  state_->streaming_pkg.reset();
  if (display_name.empty()) {
    display_name = !doc.Metadata().title.empty() ? doc.Metadata().title : "Untitled";
  }
  state_->doc = std::make_shared<OfficeDocument>(std::move(doc));
  state_->display_name = std::move(display_name);
  state_->dirty = false;
  state_->undo_stack.clear();
  state_->redo_stack.clear();
  state_->selected_block = 0;
  state_->active_sheet = 0;
  state_->active_cell = CellSelection{1, 1, 1, 1};
  state_->active_slide = 0;
  state_->RefreshSearch();
  state_->NotifyMetaChanged();
}

void OfficeController::LoadStreamingPackage(std::shared_ptr<OfficePackage> package,
                                            std::string display_name) const {
  state_->streaming_pkg = std::move(package);
  if (!state_->streaming_pkg) {
    Clear();
    return;
  }
  if (display_name.empty()) {
    display_name = !state_->streaming_pkg->Metadata().title.empty()
                       ? state_->streaming_pkg->Metadata().title
                       : "Large Document";
  }
  ParseOptions opts;
  opts.max_cells = 250'000;
  auto res = state_->streaming_pkg->ReadDocument(opts);
  if (res.Succeeded()) state_->doc = std::make_shared<OfficeDocument>(std::move(res.Value()));
  else state_->doc.reset();
  state_->display_name = std::move(display_name);
  state_->dirty = false;
  state_->undo_stack.clear();
  state_->redo_stack.clear();
  state_->active_sheet = 0;
  state_->active_cell = CellSelection{1, 1, 1, 1};
  state_->active_slide = 0;
  state_->NotifyMetaChanged();
}

void OfficeController::Clear() const {
  state_->doc.reset();
  state_->streaming_pkg.reset();
  state_->display_name.clear();
  state_->dirty = false;
  state_->undo_stack.clear();
  state_->redo_stack.clear();
  state_->search_matches.clear();
  state_->NotifyMetaChanged();
}

bool OfficeController::HasDocument() const { (void)state_->ObserveMeta(); return state_->doc != nullptr; }
bool OfficeController::IsDirty() const { (void)state_->ObserveDoc(); return state_->dirty; }
bool OfficeController::IsStreamingMode() const { (void)state_->ObserveMeta(); return state_->streaming_pkg != nullptr; }
DocumentFormat OfficeController::Format() const { (void)state_->ObserveMeta(); return state_->doc ? state_->doc->Format() : DocumentFormat::Unknown; }
std::string OfficeController::DisplayName() const { (void)state_->ObserveMeta(); return state_->display_name; }

std::uint64_t OfficeController::Revision() const {
  return state_->ObserveUi();
}

const OfficeDocument* OfficeController::Document() const {
  (void)state_->ObserveDoc();
  return state_->doc ? state_->doc.get() : nullptr;
}

DocumentStats OfficeController::Stats() const {
  (void)state_->ObserveDoc();
  if (!state_->doc) return DocumentStats{};
  if (!state_->stats_valid) {
    state_->cached_stats = state_->doc->Stats();
    state_->stats_valid = true;
  }
  return state_->cached_stats;
}

bool OfficeController::CanUndo() const { (void)state_->ObserveDoc(); return !state_->undo_stack.empty(); }
bool OfficeController::CanRedo() const { (void)state_->ObserveDoc(); return !state_->redo_stack.empty(); }

bool OfficeController::Undo() const {
  if (state_->undo_stack.empty() || !state_->doc) return false;
  state_->redo_stack.push_back(std::move(state_->doc));
  state_->doc = std::move(state_->undo_stack.back());
  state_->undo_stack.pop_back();
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::Redo() const {
  if (state_->redo_stack.empty() || !state_->doc) return false;
  state_->undo_stack.push_back(std::move(state_->doc));
  state_->doc = std::move(state_->redo_stack.back());
  state_->redo_stack.pop_back();
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

OfficeResult<huxerui::Bytes> OfficeController::SaveToBytes(WriteOptions options) const {
  if (!state_->doc) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  return state_->doc->SaveToBytes(options);
}

OfficeResult<void> OfficeController::Save(const huxerui::File& destination, WriteOptions options) const {
  if (!state_->doc) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  auto res = state_->doc->Save(destination, options);
  if (res.Succeeded()) {
    state_->dirty = false;
    state_->NotifyDocChanged();
  }
  return res;
}

huxerui::Task<OfficeResult<void>> OfficeController::SaveAsync(huxerui::File destination,
                                                              WriteOptions options) const {
  if (!state_->doc) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  auto snap = state_->doc;
  auto res = co_await snap->SaveAsync(std::move(destination), options);
  if (res.Succeeded()) {
    state_->dirty = false;
    state_->NotifyDocChanged();
  }
  co_return res;
}

std::string OfficeController::ExportMarkdown(MarkdownOptions options) const {
  (void)state_->ObserveDoc();
  return state_->doc ? OfficeExporter::ToMarkdown(*state_->doc, options) : std::string{};
}

std::string OfficeController::ExportJson(JsonOptions options) const {
  (void)state_->ObserveDoc();
  return state_->doc ? OfficeExporter::ToJson(*state_->doc, options) : std::string{};
}

std::vector<DocumentChunk> OfficeController::BuildLlmChunks(ChunkOptions options) const {
  (void)state_->ObserveDoc();
  if (!state_->doc) return {};
  DocumentChunker chunker(options);
  return chunker.Chunk(*state_->doc);
}

float OfficeController::Zoom() const { (void)state_->ObserveUi(); return state_->zoom; }

void OfficeController::SetZoom(float scale) const {
  const float clamped = std::clamp(scale, 0.5F, 3.0F);
  if (std::fabs(clamped - state_->zoom) > 0.001F) {
    state_->zoom = clamped;
    state_->NotifyUiChanged();
  }
}

void OfficeController::ZoomIn() const { SetZoom(state_->zoom + 0.1F); }
void OfficeController::ZoomOut() const { SetZoom(state_->zoom - 0.1F); }
void OfficeController::ResetZoom() const { SetZoom(1.0F); }

std::string OfficeController::SearchQuery() const { (void)state_->ObserveUi(); return state_->search_query; }

void OfficeController::SetSearchQuery(std::string query, SearchOptions options) const {
  state_->search_query = std::move(query);
  state_->search_opts = options;
  state_->active_match = 0;
  state_->RefreshSearch();
  state_->ApplySearchFocus();
  state_->NotifyUiChanged();
}

std::vector<SearchMatch> OfficeController::SearchMatches() const { (void)state_->ObserveUi(); return state_->search_matches; }
std::size_t OfficeController::ActiveSearchMatchIndex() const { (void)state_->ObserveUi(); return state_->active_match; }

void OfficeController::NextSearchMatch() const {
  if (state_->search_matches.empty()) return;
  state_->active_match = (state_->active_match + 1) % state_->search_matches.size();
  state_->ApplySearchFocus();
  state_->NotifyUiChanged();
}

void OfficeController::PrevSearchMatch() const {
  if (state_->search_matches.empty()) return;
  state_->active_match =
      (state_->active_match + state_->search_matches.size() - 1) % state_->search_matches.size();
  state_->ApplySearchFocus();
  state_->NotifyUiChanged();
}

WordLayoutMode OfficeController::WordMode() const { (void)state_->ObserveUi(); return state_->word_mode; }
void OfficeController::SetWordMode(WordLayoutMode mode) const {
  if (state_->word_mode != mode) { state_->word_mode = mode; state_->NotifyUiChanged(); }
}

bool OfficeController::ShowComments() const { (void)state_->ObserveUi(); return state_->show_comments; }
void OfficeController::SetShowComments(bool show) const {
  if (state_->show_comments != show) { state_->show_comments = show; state_->NotifyUiChanged(); }
}

bool OfficeController::ShowTrackedChanges() const { (void)state_->ObserveUi(); return state_->show_tracked_changes; }
void OfficeController::SetShowTrackedChanges(bool show) const {
  if (state_->show_tracked_changes != show) { state_->show_tracked_changes = show; state_->NotifyUiChanged(); }
}

std::size_t OfficeController::SelectedBlockIndex() const { (void)state_->ObserveUi(); return state_->selected_block; }
void OfficeController::SelectBlock(std::size_t block_index) const {
  if (state_->selected_block != block_index) { state_->selected_block = block_index; state_->NotifyUiChanged(); }
}

std::vector<OutlineItem> OfficeController::WordOutline() const {
  (void)state_->ObserveDoc();
  if (!state_->doc || !state_->doc->Word()) return {};
  if (!state_->outline_valid) {
    state_->cached_outline = state_->doc->Word()->BuildOutline();
    state_->outline_valid = true;
  }
  return state_->cached_outline;
}

bool OfficeController::EditParagraphText(std::size_t block_index, std::string new_text) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (block_index < state_->doc->Word()->blocks.size() &&
      state_->doc->Word()->blocks[block_index].kind == BlockKind::Paragraph &&
      state_->doc->Word()->blocks[block_index].paragraph.PlainText() == new_text) {
    return false;
  }
  state_->PushUndoAndDetach();
  if (!state_->doc->SetParagraphText(block_index, std::move(new_text))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::AddParagraph(std::string text, std::uint32_t heading_level) const {
  if (!state_->doc) return 0;
  state_->PushUndoAndDetach();
  const std::size_t idx = state_->doc->AppendParagraph(std::move(text), heading_level);
  state_->selected_block = idx;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return idx;
}

bool OfficeController::ToggleSelectedParagraphBold() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph ||
      cur_blocks[state_->selected_block].paragraph.runs.empty()) return false;
  state_->PushUndoAndDetach();
  auto& runs = state_->doc->Word()->blocks[state_->selected_block].paragraph.runs;
  const bool next = !runs.front().bold;
  for (auto& r : runs) r.bold = next;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedParagraphItalic() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph ||
      cur_blocks[state_->selected_block].paragraph.runs.empty()) return false;
  state_->PushUndoAndDetach();
  auto& runs = state_->doc->Word()->blocks[state_->selected_block].paragraph.runs;
  const bool next = !runs.front().italic;
  for (auto& r : runs) r.italic = next;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedParagraphUnderline() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph ||
      cur_blocks[state_->selected_block].paragraph.runs.empty()) return false;
  state_->PushUndoAndDetach();
  auto& runs = state_->doc->Word()->blocks[state_->selected_block].paragraph.runs;
  const bool next = !runs.front().underline;
  for (auto& r : runs) r.underline = next;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedParagraphStrike() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph ||
      cur_blocks[state_->selected_block].paragraph.runs.empty()) return false;
  state_->PushUndoAndDetach();
  auto& runs = state_->doc->Word()->blocks[state_->selected_block].paragraph.runs;
  const bool next = !runs.front().strikethrough;
  for (auto& r : runs) r.strikethrough = next;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphAlign(ParagraphAlign align) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[state_->selected_block].paragraph.align = align;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphHeading(std::uint32_t level) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  p.heading_level = std::min<std::uint32_t>(level, 6);
  p.style_id = p.heading_level > 0 ? ("Heading" + std::to_string(p.heading_level)) : "Normal";
  for (auto& r : p.runs) {
    r.bold = (p.heading_level > 0);
    r.font_size_pt.reset();
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedParagraphList(bool ordered) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  if (p.list.has_value() && p.list->is_ordered == ordered) {
    p.list.reset();
  } else {
    p.list = ListInfo{
        .is_ordered = ordered,
        .level = 0,
        .num_id = ordered ? "2" : "1",
        .format = ordered ? "decimal" : "bullet",
        .marker = ordered ? "1." : "-",
    };
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphColor(std::string color_rgb) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  for (auto& r : state_->doc->Word()->blocks[state_->selected_block].paragraph.runs) {
    r.color_rgb = color_rgb;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AdjustSelectedParagraphFontSize(double delta_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph ||
      cur_blocks[state_->selected_block].paragraph.runs.empty()) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  double base = 11.0;
  if (p.heading_level == 1) base = 20.0;
  else if (p.heading_level == 2) base = 15.0;
  else if (p.heading_level == 3) base = 13.0;
  const double cur = p.runs.front().font_size_pt.value_or(base);
  const double next = std::clamp(cur + delta_pt, 8.0, 48.0);
  for (auto& r : p.runs) r.font_size_pt = next;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertTable(std::size_t rows, std::size_t cols) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  rows = std::clamp<std::size_t>(rows, 1, 20);
  cols = std::clamp<std::size_t>(cols, 1, 12);
  state_->PushUndoAndDetach();
  OfficeTable tbl;
  for (std::size_t r = 0; r < rows; ++r) {
    OfficeTableRow row;
    row.is_header_row = (r == 0);
    for (std::size_t c = 0; c < cols; ++c) {
      OfficeTableCell cell;
      cell.is_header = (r == 0);
      OfficeParagraph cp;
      cp.runs.push_back(OfficeRun{
          .text = (r == 0) ? ("Column " + std::to_string(c + 1)) : ("Cell " + std::to_string(r) + "," + std::to_string(c + 1)),
          .bold = (r == 0),
      });
      cell.paragraphs.push_back(std::move(cp));
      row.cells.push_back(std::move(cell));
    }
    tbl.rows.push_back(std::move(row));
  }
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t insert_pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(insert_pos),
                DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});
  state_->selected_block = insert_pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return insert_pos;
}

std::size_t OfficeController::InsertPageBreak() const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t insert_pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(insert_pos),
                DocumentBlock{.kind = BlockKind::PageBreak});
  state_->selected_block = insert_pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return insert_pos;
}

bool OfficeController::DeleteSelectedBlock() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (state_->doc->Word()->blocks.size() <= 1 || state_->selected_block >= state_->doc->Word()->blocks.size()) return false;
  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
  blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(state_->selected_block));
  if (state_->selected_block >= blocks.size()) state_->selected_block = blocks.size() - 1;
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AcceptAllTrackedChanges() const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->AcceptAllTrackedChanges()) { state_->RollbackUndoDetach(); return false; }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RejectAllTrackedChanges() const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->RejectAllTrackedChanges()) { state_->RollbackUndoDetach(); return false; }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::ActiveSheetIndex() const { (void)state_->ObserveUi(); return state_->active_sheet; }

void OfficeController::SetActiveSheet(std::size_t sheet_index) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return;
  if (sheet_index >= state_->doc->WorkbookData()->sheets.size()) return;
  if (state_->active_sheet != sheet_index) {
    state_->active_sheet = sheet_index;
    state_->active_cell = CellSelection{1, 1, 1, 1};
    state_->NotifyUiChanged();
  }
}

CellSelection OfficeController::ActiveCellSelection() const { (void)state_->ObserveUi(); return state_->active_cell; }

void OfficeController::SelectCell(std::uint32_t row, std::uint32_t col) const {
  const CellSelection next{std::max<std::uint32_t>(1, row), std::max<std::uint32_t>(1, col),
                           std::max<std::uint32_t>(1, row), std::max<std::uint32_t>(1, col)};
  if (state_->active_cell != next) {
    state_->active_cell = next;
    state_->NotifyUiChanged();
  }
}

void OfficeController::SelectRange(std::uint32_t start_row, std::uint32_t start_col,
                                   std::uint32_t end_row, std::uint32_t end_col) const {
  const CellSelection next{std::max<std::uint32_t>(1, start_row), std::max<std::uint32_t>(1, start_col),
                           std::max<std::uint32_t>(1, end_row), std::max<std::uint32_t>(1, end_col)};
  if (state_->active_cell != next) {
    state_->active_cell = next;
    state_->NotifyUiChanged();
  }
}

std::string OfficeController::ActiveFormulaBarText() const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->WorkbookData()) return {};
  const auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return {};
  const OfficeCell* c =
      sheets[state_->active_sheet].CellAt(state_->active_cell.anchor_row, state_->active_cell.anchor_col);
  return c ? c->FormulaBarText() : std::string{};
}

SelectionMetrics OfficeController::ActiveSelectionMetrics() const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  SelectionMetrics m;
  if (!state_->doc || !state_->doc->WorkbookData()) return m;
  const auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return m;
  const auto& ws = sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);

  double min_v = std::numeric_limits<double>::infinity();
  double max_v = -std::numeric_limits<double>::infinity();
  // O(1) fast path for single-cell selection
  if (r0 == r1 && c0 == c1) {
    if (const OfficeCell* cell = ws.CellAt(r0, c0)) {
      if (!cell->DisplayText().empty()) ++m.non_empty_count;
      if (cell->numeric_value.has_value()) {
        ++m.numeric_count;
        m.sum = *cell->numeric_value;
        m.average = m.sum;
        m.min_value = m.sum;
        m.max_value = m.sum;
      }
    }
    return m;
  }

  for (const auto& row : ws.rows) {
    if (row.row_index < r0 || row.row_index > r1) continue;
    for (const auto& cell : row.cells) {
      if (cell.col < c0 || cell.col > c1) continue;
      if (!cell.DisplayText().empty()) ++m.non_empty_count;
      if (cell.numeric_value.has_value()) {
        ++m.numeric_count;
        m.sum += *cell.numeric_value;
        min_v = std::min(min_v, *cell.numeric_value);
        max_v = std::max(max_v, *cell.numeric_value);
      }
    }
  }
  if (m.numeric_count > 0) {
    m.average = m.sum / static_cast<double>(m.numeric_count);
    m.min_value = min_v;
    m.max_value = max_v;
  }
  return m;
}

bool OfficeController::ShowGridLines() const { (void)state_->ObserveUi(); return state_->show_grid_lines; }
void OfficeController::SetShowGridLines(bool show) const {
  if (state_->show_grid_lines != show) { state_->show_grid_lines = show; state_->NotifyUiChanged(); }
}

bool OfficeController::EditCell(std::uint32_t row, std::uint32_t col, std::string_view input) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->SetCellInput(state_->active_sheet, row, col, input)) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::CommitFormulaBar(std::string_view input) const {
  return EditCell(state_->active_cell.anchor_row, state_->active_cell.anchor_col, input);
}

std::size_t OfficeController::AddSheet(std::string name) const {
  if (!state_->doc) return 0;
  state_->PushUndoAndDetach();
  const std::size_t idx = state_->doc->AddWorksheet(std::move(name));
  state_->active_sheet = idx;
  state_->active_cell = CellSelection{1, 1, 1, 1};
  state_->dirty = true;
  state_->NotifyDocChanged();
  return idx;
}

bool OfficeController::RenameActiveSheet(std::string new_name) const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->RenameWorksheet(state_->active_sheet, std::move(new_name))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::InsertRowAtSelection() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->WorkbookData()->sheets[state_->active_sheet].InsertRow(state_->active_cell.anchor_row);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ClearActiveCell() const {
  return CommitFormulaBar({});
}

bool OfficeController::AutoSumActiveCell() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  const auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return false;
  const auto& ws = sheets[state_->active_sheet];
  const std::uint32_t r = state_->active_cell.anchor_row;
  const std::uint32_t c = state_->active_cell.anchor_col;
  if (r <= 1) return false;
  std::uint32_t top = r - 1;
  while (top > 1) {
    const OfficeCell* prev = ws.CellAt(top - 1, c);
    if (!prev || !prev->numeric_value.has_value()) break;
    --top;
  }
  const std::string formula = "=SUM(" + CellAddress::Format(top, c) + ":" + CellAddress::Format(r - 1, c) + ")";
  return EditCell(r, c, formula);
}

std::size_t OfficeController::ActiveSlideIndex() const { (void)state_->ObserveUi(); return state_->active_slide; }
void OfficeController::SetActiveSlide(std::size_t slide_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return;
  if (slide_index >= state_->doc->PresentationData()->slides.size()) return;
  if (state_->active_slide != slide_index) { state_->active_slide = slide_index; state_->NotifyUiChanged(); }
}

void OfficeController::NextSlide() const {
  if (!state_->doc || !state_->doc->PresentationData()) return;
  if (state_->active_slide + 1 < state_->doc->PresentationData()->slides.size()) {
    state_->active_slide += 1;
    state_->NotifyUiChanged();
  }
}

void OfficeController::PrevSlide() const {
  if (state_->active_slide > 0) { state_->active_slide -= 1; state_->NotifyUiChanged(); }
}

bool OfficeController::ShowSpeakerNotes() const { (void)state_->ObserveUi(); return state_->show_speaker_notes; }
void OfficeController::SetShowSpeakerNotes(bool show) const {
  if (state_->show_speaker_notes != show) { state_->show_speaker_notes = show; state_->NotifyUiChanged(); }
}

std::size_t OfficeController::AddSlide(std::string title, std::string body) const {
  if (!state_->doc) return 0;
  state_->PushUndoAndDetach();
  const std::size_t idx = state_->doc->AddSlide(std::move(title), std::move(body));
  state_->active_slide = idx;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return idx;
}

bool OfficeController::DeleteActiveSlide() const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->DeleteSlide(state_->active_slide)) { state_->RollbackUndoDetach(); return false; }
  const std::size_t count = state_->doc->PresentationData()->slides.size();
  if (state_->active_slide >= count) state_->active_slide = count - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MoveActiveSlide(int delta) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto count = static_cast<int>(state_->doc->PresentationData()->slides.size());
  const int target = static_cast<int>(state_->active_slide) + delta;
  if (target < 0 || target >= count) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->MoveSlide(state_->active_slide, static_cast<std::size_t>(target))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->active_slide = static_cast<std::size_t>(target);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideTitle(std::string title) const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->SetSlideTitle(state_->active_slide, std::move(title))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideBody(std::string body_text) const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->SetSlideBodyText(state_->active_slide, std::move(body_text))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideNotes(std::string notes_text) const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->SetSlideNotes(state_->active_slide, std::move(notes_text))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

OfficeController UseOfficeController(const std::source_location& location) {
  auto meta_rev = huxerui::UseState<MetaRev>(MetaRev{0}, location);
  auto doc_rev = huxerui::UseState<DocRev>(DocRev{0}, location);
  auto ui_rev = huxerui::UseState<UiRev>(UiRev{0}, location);
  auto holder = huxerui::UseState<OfficeController>(OfficeController{}, location);
  OfficeController ctrl = holder;
  if (!ctrl.state_->ui_rev_state.has_value()) {
    ctrl.state_->meta_rev_state = meta_rev;
    ctrl.state_->doc_rev_state = doc_rev;
    ctrl.state_->ui_rev_state = ui_rev;
  }
  return ctrl;
}

} // namespace huxerui::office
