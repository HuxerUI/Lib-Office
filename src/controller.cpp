#include <huxerui/office/view.h>

#include <huxerui/huxerui.h>

#include <algorithm>
#include <cmath>
#include <limits>

namespace huxerui::office {

struct OfficeController::StateData {
  std::optional<OfficeDocument> doc;
  std::shared_ptr<OfficePackage> streaming_pkg;
  std::string display_name;
  bool dirty = false;

  std::vector<OfficeDocument> undo_stack;
  std::vector<OfficeDocument> redo_stack;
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

  std::uint64_t plain_rev = 0;
  std::optional<huxerui::State<std::uint64_t>> ui_rev;

  void NotifyChanged() {
    ++plain_rev;
    if (ui_rev.has_value()) {
      *ui_rev = plain_rev;
    }
  }

  void PushUndoSnapshot() {
    if (!doc.has_value()) return;
    undo_stack.push_back(*doc);
    if (undo_stack.size() > kMaxHistory) {
      undo_stack.erase(undo_stack.begin());
    }
    redo_stack.clear();
  }

  void RefreshSearch() {
    if (!doc.has_value() || search_query.empty()) {
      search_matches.clear();
      active_match = 0;
      return;
    }
    search_matches = doc->Search(search_query, search_opts);
    if (active_match >= search_matches.size()) active_match = 0;
  }

  void ApplySearchFocus() {
    if (active_match >= search_matches.size() || !doc.has_value()) return;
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
  state_->doc = std::move(doc);
  state_->display_name = std::move(display_name);
  state_->dirty = false;
  state_->undo_stack.clear();
  state_->redo_stack.clear();
  state_->selected_block = 0;
  state_->active_sheet = 0;
  state_->active_cell = CellSelection{1, 1, 1, 1};
  state_->active_slide = 0;
  state_->RefreshSearch();
  state_->NotifyChanged();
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
  if (res.Succeeded()) state_->doc = std::move(res.Value());
  else state_->doc.reset();
  state_->display_name = std::move(display_name);
  state_->dirty = false;
  state_->undo_stack.clear();
  state_->redo_stack.clear();
  state_->active_sheet = 0;
  state_->active_cell = CellSelection{1, 1, 1, 1};
  state_->active_slide = 0;
  state_->NotifyChanged();
}

void OfficeController::Clear() const {
  state_->doc.reset();
  state_->streaming_pkg.reset();
  state_->display_name.clear();
  state_->dirty = false;
  state_->undo_stack.clear();
  state_->redo_stack.clear();
  state_->search_matches.clear();
  state_->NotifyChanged();
}

bool OfficeController::HasDocument() const { (void)Revision(); return state_->doc.has_value(); }
bool OfficeController::IsDirty() const { (void)Revision(); return state_->dirty; }
bool OfficeController::IsStreamingMode() const { (void)Revision(); return state_->streaming_pkg != nullptr; }
DocumentFormat OfficeController::Format() const { (void)Revision(); return state_->doc ? state_->doc->Format() : DocumentFormat::Unknown; }
std::string OfficeController::DisplayName() const { (void)Revision(); return state_->display_name; }

std::uint64_t OfficeController::Revision() const {
  if (state_->ui_rev.has_value()) {
    const std::uint64_t rev = *state_->ui_rev;
    return rev;
  }
  return state_->plain_rev;
}

const OfficeDocument* OfficeController::Document() const {
  (void)Revision();
  return state_->doc ? &*state_->doc : nullptr;
}

DocumentStats OfficeController::Stats() const {
  (void)Revision();
  return state_->doc ? state_->doc->Stats() : DocumentStats{};
}

bool OfficeController::CanUndo() const { (void)Revision(); return !state_->undo_stack.empty(); }
bool OfficeController::CanRedo() const { (void)Revision(); return !state_->redo_stack.empty(); }

bool OfficeController::Undo() const {
  if (state_->undo_stack.empty() || !state_->doc.has_value()) return false;
  state_->redo_stack.push_back(std::move(*state_->doc));
  state_->doc = std::move(state_->undo_stack.back());
  state_->undo_stack.pop_back();
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyChanged();
  return true;
}

bool OfficeController::Redo() const {
  if (state_->redo_stack.empty() || !state_->doc.has_value()) return false;
  state_->undo_stack.push_back(std::move(*state_->doc));
  state_->doc = std::move(state_->redo_stack.back());
  state_->redo_stack.pop_back();
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyChanged();
  return true;
}

OfficeResult<huxerui::Bytes> OfficeController::SaveToBytes(WriteOptions options) const {
  if (!state_->doc.has_value()) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  return state_->doc->SaveToBytes(options);
}

OfficeResult<void> OfficeController::Save(const huxerui::File& destination, WriteOptions options) const {
  if (!state_->doc.has_value()) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  auto res = state_->doc->Save(destination, options);
  if (res.Succeeded()) {
    state_->dirty = false;
    state_->NotifyChanged();
  }
  return res;
}

huxerui::Task<OfficeResult<void>> OfficeController::SaveAsync(huxerui::File destination,
                                                              WriteOptions options) const {
  if (!state_->doc.has_value()) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  auto res = co_await state_->doc->SaveAsync(std::move(destination), options);
  if (res.Succeeded()) {
    state_->dirty = false;
    state_->NotifyChanged();
  }
  co_return res;
}

std::string OfficeController::ExportMarkdown(MarkdownOptions options) const {
  return state_->doc ? OfficeExporter::ToMarkdown(*state_->doc, options) : std::string{};
}

std::string OfficeController::ExportJson(JsonOptions options) const {
  return state_->doc ? OfficeExporter::ToJson(*state_->doc, options) : std::string{};
}

std::vector<DocumentChunk> OfficeController::BuildLlmChunks(ChunkOptions options) const {
  if (!state_->doc) return {};
  DocumentChunker chunker(options);
  return chunker.Chunk(*state_->doc);
}

float OfficeController::Zoom() const { (void)Revision(); return state_->zoom; }

void OfficeController::SetZoom(float scale) const {
  const float clamped = std::clamp(scale, 0.5F, 3.0F);
  if (std::fabs(clamped - state_->zoom) > 0.001F) {
    state_->zoom = clamped;
    state_->NotifyChanged();
  }
}

void OfficeController::ZoomIn() const { SetZoom(state_->zoom + 0.1F); }
void OfficeController::ZoomOut() const { SetZoom(state_->zoom - 0.1F); }
void OfficeController::ResetZoom() const { SetZoom(1.0F); }

std::string OfficeController::SearchQuery() const { (void)Revision(); return state_->search_query; }

void OfficeController::SetSearchQuery(std::string query, SearchOptions options) const {
  state_->search_query = std::move(query);
  state_->search_opts = options;
  state_->active_match = 0;
  state_->RefreshSearch();
  state_->ApplySearchFocus();
  state_->NotifyChanged();
}

std::vector<SearchMatch> OfficeController::SearchMatches() const { (void)Revision(); return state_->search_matches; }
std::size_t OfficeController::ActiveSearchMatchIndex() const { (void)Revision(); return state_->active_match; }

void OfficeController::NextSearchMatch() const {
  if (state_->search_matches.empty()) return;
  state_->active_match = (state_->active_match + 1) % state_->search_matches.size();
  state_->ApplySearchFocus();
  state_->NotifyChanged();
}

void OfficeController::PrevSearchMatch() const {
  if (state_->search_matches.empty()) return;
  state_->active_match =
      (state_->active_match + state_->search_matches.size() - 1) % state_->search_matches.size();
  state_->ApplySearchFocus();
  state_->NotifyChanged();
}

WordLayoutMode OfficeController::WordMode() const { (void)Revision(); return state_->word_mode; }
void OfficeController::SetWordMode(WordLayoutMode mode) const {
  if (state_->word_mode != mode) { state_->word_mode = mode; state_->NotifyChanged(); }
}

bool OfficeController::ShowComments() const { (void)Revision(); return state_->show_comments; }
void OfficeController::SetShowComments(bool show) const {
  if (state_->show_comments != show) { state_->show_comments = show; state_->NotifyChanged(); }
}

bool OfficeController::ShowTrackedChanges() const { (void)Revision(); return state_->show_tracked_changes; }
void OfficeController::SetShowTrackedChanges(bool show) const {
  if (state_->show_tracked_changes != show) { state_->show_tracked_changes = show; state_->NotifyChanged(); }
}

std::size_t OfficeController::SelectedBlockIndex() const { (void)Revision(); return state_->selected_block; }
void OfficeController::SelectBlock(std::size_t block_index) const {
  if (state_->selected_block != block_index) { state_->selected_block = block_index; state_->NotifyChanged(); }
}

std::vector<OutlineItem> OfficeController::WordOutline() const {
  (void)Revision();
  if (state_->doc && state_->doc->Word()) return state_->doc->Word()->BuildOutline();
  return {};
}

bool OfficeController::EditParagraphText(std::size_t block_index, std::string new_text) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (block_index < state_->doc->Word()->blocks.size() &&
      state_->doc->Word()->blocks[block_index].kind == BlockKind::Paragraph &&
      state_->doc->Word()->blocks[block_index].paragraph.PlainText() == new_text) {
    return false;
  }
  state_->PushUndoSnapshot();
  if (!state_->doc->SetParagraphText(block_index, std::move(new_text))) return false;
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyChanged();
  return true;
}

std::size_t OfficeController::AddParagraph(std::string text, std::uint32_t heading_level) const {
  if (!state_->doc) return 0;
  state_->PushUndoSnapshot();
  const std::size_t idx = state_->doc->AppendParagraph(std::move(text), heading_level);
  state_->selected_block = idx;
  state_->dirty = true;
  state_->NotifyChanged();
  return idx;
}

bool OfficeController::AcceptAllTrackedChanges() const {
  if (!state_->doc) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->AcceptAllTrackedChanges()) { state_->undo_stack.pop_back(); return false; }
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

bool OfficeController::RejectAllTrackedChanges() const {
  if (!state_->doc) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->RejectAllTrackedChanges()) { state_->undo_stack.pop_back(); return false; }
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

std::size_t OfficeController::ActiveSheetIndex() const { (void)Revision(); return state_->active_sheet; }
void OfficeController::SetActiveSheet(std::size_t sheet_index) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return;
  if (sheet_index >= state_->doc->WorkbookData()->sheets.size()) return;
  if (state_->active_sheet != sheet_index) {
    state_->active_sheet = sheet_index;
    state_->active_cell = CellSelection{1, 1, 1, 1};
    state_->NotifyChanged();
  }
}

CellSelection OfficeController::ActiveCellSelection() const { (void)Revision(); return state_->active_cell; }
void OfficeController::SelectCell(std::uint32_t row, std::uint32_t col) const {
  SelectRange(row, col, row, col);
}
void OfficeController::SelectRange(std::uint32_t start_row, std::uint32_t start_col,
                                   std::uint32_t end_row, std::uint32_t end_col) const {
  if (start_row == 0 || start_col == 0 || end_row == 0 || end_col == 0) return;
  CellSelection next{start_row, start_col, end_row, end_col};
  if (state_->active_cell != next) {
    state_->active_cell = next;
    state_->NotifyChanged();
  }
}

std::string OfficeController::ActiveFormulaBarText() const {
  (void)Revision();
  if (!state_->doc || !state_->doc->WorkbookData()) return {};
  const auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return {};
  if (const OfficeCell* c =
          sheets[state_->active_sheet].CellAt(state_->active_cell.anchor_row, state_->active_cell.anchor_col)) {
    return c->FormulaBarText();
  }
  return {};
}

SelectionMetrics OfficeController::ActiveSelectionMetrics() const {
  (void)Revision();
  SelectionMetrics m;
  if (!state_->doc || !state_->doc->WorkbookData()) return m;
  const auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return m;
  const auto& ws = sheets[state_->active_sheet];
  const std::uint32_t r1 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r2 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c1 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c2 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  double min_v = std::numeric_limits<double>::infinity();
  double max_v = -std::numeric_limits<double>::infinity();
  for (const auto& row : ws.rows) {
    if (row.row_index < r1 || row.row_index > r2) continue;
    for (const auto& cell : row.cells) {
      if (cell.col < c1 || cell.col > c2) continue;
      if (!cell.DisplayText().empty()) ++m.non_empty_count;
      if (cell.numeric_value.has_value()) {
        ++m.numeric_count;
        const double v = *cell.numeric_value;
        m.sum += v;
        min_v = std::min(min_v, v);
        max_v = std::max(max_v, v);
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

bool OfficeController::ShowGridLines() const { (void)Revision(); return state_->show_grid_lines; }
void OfficeController::SetShowGridLines(bool show) const {
  if (state_->show_grid_lines != show) { state_->show_grid_lines = show; state_->NotifyChanged(); }
}

bool OfficeController::EditCell(std::uint32_t row, std::uint32_t col, std::string_view input) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->SetCellInput(state_->active_sheet, row, col, input)) return false;
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyChanged();
  return true;
}

bool OfficeController::CommitFormulaBar(std::string_view input) const {
  return EditCell(state_->active_cell.anchor_row, state_->active_cell.anchor_col, input);
}

std::size_t OfficeController::AddSheet(std::string name) const {
  if (!state_->doc) return 0;
  state_->PushUndoSnapshot();
  const std::size_t idx = state_->doc->AddWorksheet(std::move(name));
  state_->active_sheet = idx;
  state_->active_cell = CellSelection{1, 1, 1, 1};
  state_->dirty = true;
  state_->NotifyChanged();
  return idx;
}

bool OfficeController::RenameActiveSheet(std::string new_name) const {
  if (!state_->doc) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->RenameWorksheet(state_->active_sheet, std::move(new_name))) return false;
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

bool OfficeController::InsertRowAtSelection() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return false;
  state_->PushUndoSnapshot();
  sheets[state_->active_sheet].InsertRow(state_->active_cell.anchor_row);
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

std::size_t OfficeController::ActiveSlideIndex() const { (void)Revision(); return state_->active_slide; }
void OfficeController::SetActiveSlide(std::size_t slide_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return;
  if (slide_index >= state_->doc->PresentationData()->slides.size()) return;
  if (state_->active_slide != slide_index) { state_->active_slide = slide_index; state_->NotifyChanged(); }
}

void OfficeController::NextSlide() const {
  if (!state_->doc || !state_->doc->PresentationData()) return;
  if (state_->active_slide + 1 < state_->doc->PresentationData()->slides.size()) {
    state_->active_slide += 1;
    state_->NotifyChanged();
  }
}

void OfficeController::PrevSlide() const {
  if (state_->active_slide > 0) { state_->active_slide -= 1; state_->NotifyChanged(); }
}

bool OfficeController::ShowSpeakerNotes() const { (void)Revision(); return state_->show_speaker_notes; }
void OfficeController::SetShowSpeakerNotes(bool show) const {
  if (state_->show_speaker_notes != show) { state_->show_speaker_notes = show; state_->NotifyChanged(); }
}

std::size_t OfficeController::AddSlide(std::string title, std::string body) const {
  if (!state_->doc) return 0;
  state_->PushUndoSnapshot();
  const std::size_t idx = state_->doc->AddSlide(std::move(title), std::move(body));
  state_->active_slide = idx;
  state_->dirty = true;
  state_->NotifyChanged();
  return idx;
}

bool OfficeController::DeleteActiveSlide() const {
  if (!state_->doc) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->DeleteSlide(state_->active_slide)) { state_->undo_stack.pop_back(); return false; }
  const std::size_t count = state_->doc->PresentationData()->slides.size();
  if (state_->active_slide >= count) state_->active_slide = count - 1;
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

bool OfficeController::MoveActiveSlide(int delta) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto count = static_cast<int>(state_->doc->PresentationData()->slides.size());
  const int target = static_cast<int>(state_->active_slide) + delta;
  if (target < 0 || target >= count) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->MoveSlide(state_->active_slide, static_cast<std::size_t>(target))) {
    state_->undo_stack.pop_back();
    return false;
  }
  state_->active_slide = static_cast<std::size_t>(target);
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

bool OfficeController::EditActiveSlideTitle(std::string title) const {
  if (!state_->doc) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->SetSlideTitle(state_->active_slide, std::move(title))) return false;
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

bool OfficeController::EditActiveSlideBody(std::string body_text) const {
  if (!state_->doc) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->SetSlideBodyText(state_->active_slide, std::move(body_text))) return false;
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

bool OfficeController::EditActiveSlideNotes(std::string notes_text) const {
  if (!state_->doc) return false;
  state_->PushUndoSnapshot();
  if (!state_->doc->SetSlideNotes(state_->active_slide, std::move(notes_text))) return false;
  state_->dirty = true;
  state_->NotifyChanged();
  return true;
}

OfficeController UseOfficeController(const std::source_location& location) {
  auto rev = huxerui::UseState<std::uint64_t>(0, location);
  auto holder = huxerui::UseState<OfficeController>(OfficeController{}, location);
  OfficeController ctrl = holder;
  if (!ctrl.state_->ui_rev.has_value()) {
    ctrl.state_->ui_rev = rev;
  }
  return ctrl;
}

} // namespace huxerui::office
