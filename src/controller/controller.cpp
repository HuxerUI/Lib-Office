#include "spreadsheet/cell_value.h"
#include "core/comments.h"
#include "controller/controller_access.h"
#include "controller/controller_impl.h"
#include "editor/rich_text.h"
#include "core/document_text.h"
#include "core/text_util.h"

#include <cmath>
#include <utility>

#include <huxerui/lifecycle.h>
#include <huxerui/media_player.h>
#include <huxerui/print.h>

namespace huxerui::office {

namespace strings = huxerui_office::strings;
using internal::DocumentText;

using internal::ApplyDeltaEditPreservingRuns;

namespace internal {

bool ControllerAccess::CanStepHistory(const OfficeController& ctrl, bool redo) {
  if (const auto* edit = CellEdit(ctrl)) return edit->CanStep(redo);
  return redo ? ctrl.CanRedo() : ctrl.CanUndo();
}

bool ControllerAccess::StepHistory(const OfficeController& ctrl, bool redo) {
  auto& state = *ctrl.impl_;
  if (!state.cell_edit) return redo ? ctrl.Redo() : ctrl.Undo();
  if (!state.cell_edit->Step(redo)) return false;
  ++state.cell_edit_revision;
  state.NotifyUiChanged();
  return true;
}

void ControllerAccess::BindEvents(const OfficeController& ctrl, EventEmitter events) {
  Lifecycle([impl = ctrl.impl_, events] {
    auto target = std::make_shared<EventEmitter>(events);
    impl->event_targets.push_back(target);
    return [impl, target] { std::erase(impl->event_targets, target); };
  }, ctrl);
}

void ControllerAccess::ActivateLink(const OfficeController& ctrl, std::string_view target) {
  if (target.empty()) return;
  const std::string url(target);
  ctrl.impl_->Emit<OfficeEvents::LinkActivated>(std::string_view(url));
}

void ControllerAccess::SelectOutline(const OfficeController& ctrl, std::size_t block_index) {
  ctrl.Word().SelectBlock(block_index);
  ctrl.impl_->Emit<OfficeEvents::OutlineSelected>(block_index);
}

void ControllerImpl::PublishNavigation() {
  if (doc && doc->AsWorkbook() && active_sheet >= doc->AsWorkbook()->sheets.size()) {
    const auto count = doc->AsWorkbook()->sheets.size();
    active_sheet = count ? count - 1 : 0;
    active_cell = {};
  }
  if (doc && doc->AsPresentation() && active_slide >= doc->AsPresentation()->slides.size()) {
    const auto count = doc->AsPresentation()->slides.size();
    active_slide = count ? count - 1 : 0;
  }
  if (slide_edit && (slide_edit->slide != active_slide || slide_edit->element != selected_slide_element ||
                     selected_slide_elements.size() > 1 || is_presenting || anim_preview_playing)) {
    slide_edit.reset();
    history.StopTyping();
  }
  const auto sheet = active_sheet;
  const auto slide = active_slide;
  const auto cell = active_cell;
  const bool sheet_changed = std::exchange(last_sheet, sheet) != sheet;
  const bool slide_changed = std::exchange(last_slide, slide) != slide;
  const bool cell_changed = std::exchange(last_cell, cell) != cell;
  if (sheet_changed) Emit<OfficeEvents::SheetChanged>(sheet);
  if (cell_changed && doc && doc->AsWorkbook()) Emit<OfficeEvents::CellSelected>(cell);
  if (slide_changed) Emit<OfficeEvents::SlideChanged>(slide);
}

std::shared_ptr<const OfficeDocument> ControllerAccess::SharedDoc(const OfficeController& ctrl) {
  (void)ctrl.impl_->ObserveDoc();
  return ctrl.impl_->doc;
}

SaveSnapshot ControllerAccess::BeginSave(const OfficeController& ctrl) {
  auto& state = *ctrl.impl_;
  // Later keystrokes must be undoable back to this snapshot, even while the picker is open.
  state.history.StopTyping();
  return {state.doc, state.history.document_id, state.history.content_version, state.document_password};
}

bool ControllerAccess::FinishSave(const OfficeController& ctrl, const SaveSnapshot& snapshot, std::string saved_name) {
  auto& state = *ctrl.impl_;
  if (!snapshot.document || !state.doc || state.history.document_id != snapshot.document_id) return false;
  if (!saved_name.empty() && state.display_name != saved_name) {
    state.display_name = std::move(saved_name);
    state.PublishMetaRevision();
  }
  // The file now contains this version, even if the user edited or undid changes during the write.
  state.history.MarkSaved(snapshot);
  state.PublishDocumentChange(false);
  return true;
}

std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>
ControllerAccess::SheetRowLookup(const OfficeController& ctrl, std::size_t sheet_index) {
  (void)ctrl.impl_->ObserveDoc();
  auto& st = *ctrl.impl_;
  if (!st.doc || !st.doc->AsWorkbook()) return {};
  const auto& sheets = st.doc->AsWorkbook()->sheets;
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

std::uint64_t ControllerAccess::MetaRevision(const OfficeController& ctrl) {
  return ctrl.impl_->ObserveMeta();
}

std::uint64_t ControllerAccess::DocRevision(const OfficeController& ctrl) {
  return ctrl.impl_->ObserveDoc();
}

std::uint64_t ControllerAccess::UiRevision(const OfficeController& ctrl) {
  return ctrl.impl_->ObserveUi();
}

void ControllerAccess::SetWordPageMetrics(const OfficeController& ctrl, std::size_t active_page,
                                          std::size_t total_pages) {
  const std::size_t tp = std::max<std::size_t>(1, total_pages);
  const std::size_t ap = std::clamp<std::size_t>(active_page, 1, tp);
  if (ctrl.impl_->word_active_page != ap || ctrl.impl_->word_page_count != tp) {
    ctrl.impl_->word_active_page = ap;
    ctrl.impl_->word_page_count = tp;
    ctrl.impl_->PublishUiRevision();
  }
}

} // namespace internal

void Install(ApplicationContext& context) {
  print::Install(context);
  media::Install(context);
}

OfficeController::OfficeController() : impl_(std::make_shared<internal::ControllerImpl>()) {}
OfficeController::OfficeController(OfficeDocument initial_doc)
    : impl_(std::make_shared<internal::ControllerImpl>()) {
  Load(std::move(initial_doc));
}

OfficeController OfficeController::CreateSession() const {
  OfficeController next;
  next.impl_->meta_rev_state = impl_->meta_rev_state;
  next.impl_->doc_rev_state = impl_->doc_rev_state;
  next.impl_->ui_rev_state = impl_->ui_rev_state;
  next.impl_->clipboard.sheet_range = impl_->clipboard.sheet_range;
  return next;
}

void OfficeController::Load(OfficeDocument doc, std::string display_name) const {
  internal::ControllerAccess::LoadDocument(*this, std::move(doc), std::move(display_name), {}, false);
}

void internal::ControllerAccess::LoadDocument(const OfficeController& ctrl, OfficeDocument doc, std::string display_name,
                                              std::string password, bool recovered) {
  const auto& impl_ = ctrl.impl_;
  impl_->streaming_pkg.reset();
  if (display_name.empty()) {
    display_name = !doc.Metadata().title.empty() ? doc.Metadata().title : DocumentText(strings::doc_untitled, "Untitled");
  }
  impl_->doc = std::make_shared<OfficeDocument>(std::move(doc));
  impl_->display_name = std::move(display_name);
  impl_->document_password = std::move(password);
  impl_->history.Reset(true, impl_->document_password, recovered);
  impl_->ResetDocumentState();
  if (auto* wb = impl_->doc->AsWorkbook(); wb && !wb->sheets.empty()) {
    impl_->zoom = wb->sheets.front().zoom_percent / 100.0F;
    impl_->show_grid_lines = wb->sheets.front().show_grid_lines;
  }
  impl_->NotifyMetaChanged();
}

OfficeResult<void> OfficeController::LoadStreamingPackage(std::shared_ptr<OfficePackage> package,
                                                          std::string display_name) const {
  if (!package) {
    Clear();
    return OfficeResult<void>::Success();
  }
  ParseOptions options;
  options.max_cells = 250'000;
  auto result = package->ReadDocument(options);
  if (!result.Succeeded()) return OfficeResult<void>::Failure(std::move(result.Error()));
  if (display_name.empty() && package->Metadata().title.empty()) display_name = DocumentText(strings::doc_large, "Large Document");
  Load(std::move(result.Value()), std::move(display_name));
  impl_->streaming_pkg = std::move(package);
  return OfficeResult<void>::Success();
}

void internal::ControllerImpl::ResetDocumentState() {
  search_query.clear();
  search_opts = {};
  search_matches.clear();
  active_match = 0;
  FocusWordBlock(0);
  word_active_page = word_page_count = 1;
  hf_edit_target = HeaderFooterEditTarget::None;
  typing_caret_mode = false;
  cell_edit.reset();
  cell_edit_revision = 0;
  formula_trace_cell.reset();
  active_sheet = last_sheet = 0;
  active_cell = last_cell = CellSelection{};
  FocusSlide(0);
  last_slide = 0;
  is_presenting = false;
  slide_master_edit_mode = false;
  slide_sorter_mode = false;
}

void OfficeController::Clear() const {
  impl_->doc.reset();
  impl_->streaming_pkg.reset();
  impl_->display_name.clear();
  impl_->document_password.clear();
  impl_->history.Reset(false, impl_->document_password);
  impl_->ResetDocumentState();
  impl_->NotifyMetaChanged();
}

bool OfficeController::HasDocument() const { (void)impl_->ObserveMeta(); return impl_->doc != nullptr; }

bool OfficeController::IsDirty() const {
  (void)impl_->ObserveDoc();
  if (!impl_->doc) return false;
  if (impl_->history.IsDirty(impl_->document_password)) return true;
  if (!impl_->doc->AsWorkbook()) return false;
  const auto* edit = internal::ControllerAccess::CellEdit(*this);
  return edit && edit->Changed();
}

bool OfficeController::IsStreamingMode() const { (void)impl_->ObserveMeta(); return impl_->streaming_pkg != nullptr; }

DocumentFormat OfficeController::Format() const { (void)impl_->ObserveMeta(); return impl_->doc ? impl_->doc->Format() : DocumentFormat::Unknown; }

std::string OfficeController::DisplayName() const { (void)impl_->ObserveMeta(); return impl_->display_name; }

std::uint64_t OfficeController::Revision() const {
  return impl_->ObserveUi();
}

const OfficeDocument* OfficeController::Document() const {
  (void)impl_->ObserveDoc();
  return impl_->doc ? impl_->doc.get() : nullptr;
}

DocumentStats OfficeController::Stats() const {
  (void)impl_->ObserveDoc();
  if (!impl_->doc) return DocumentStats{};
  if (!impl_->stats_valid) {
    impl_->cached_stats = impl_->doc->Stats();
    impl_->stats_valid = true;
  }
  return impl_->cached_stats;
}

bool OfficeController::CanUndo() const { return UndoCount() != 0; }

bool OfficeController::CanRedo() const { return RedoCount() != 0; }

std::size_t OfficeController::UndoCount() const { (void)impl_->ObserveDoc(); return impl_->history.UndoCount(); }

std::size_t OfficeController::RedoCount() const { (void)impl_->ObserveDoc(); return impl_->history.RedoCount(); }

bool OfficeController::Undo() const {
  return impl_->RestoreHistory(false);
}

bool OfficeController::Redo() const {
  return impl_->RestoreHistory(true);
}

bool OfficeController::RunTransaction(const std::function<bool()>& fn) const {
  if (!fn || !impl_ || !impl_->doc) return false;
  auto& st = *impl_;
  // Keep the document shared until the first edit. Nested scopes also need the
  // previous history, session settings and any events queued by the outer scope.
  auto before = st;
  st.history.BeginTransaction();
  try {
    if (!fn()) {
      st = std::move(before);
      return false;
    }
  } catch (...) {
    st = std::move(before);
    throw;
  }
  const auto changes = st.history.EndTransaction();
  if (!changes) return true;
  if (changes->doc_mutated) {
    // Restoring a history entry or changing only the password does not create another undo step.
    if (changes->edited && st.doc && st.history.document_id == before.history.document_id &&
        st.history.content_version != before.history.content_version) {
      st.history.CommitTransaction(before.Snapshot());
    }
    if (changes->meta_mutated) st.PublishMetaRevision();
    st.PublishDocumentChange(true);
    for (const auto& edit : changes->cell_edits) {
      st.Emit<OfficeEvents::CellEdited>(edit.row, edit.col, std::string_view(edit.input));
    }
  } else if (changes->meta_mutated) {
    st.NotifyMetaChanged();
  } else if (changes->ui_mutated) {
    st.NotifyUiChanged();
  }
  return true;
}

namespace {

OfficeError PendingCellError() {
  return {OfficeErrorCode::InvalidArgument, "Finish composing and check the cell value before saving", {}, std::nullopt};
}

} // namespace

OfficeResult<Bytes> OfficeController::SaveToBytes(WriteOptions options) const {
  if (!impl_->doc) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  if (options.password.empty() && !impl_->document_password.empty()) {
    options.password = impl_->document_password;
  }
  const auto snapshot = internal::ControllerAccess::SnapshotWithCellEdit(*this);
  if (!snapshot) return OfficeResult<Bytes>::Failure(PendingCellError());
  return snapshot->SaveToBytes(options);
}

OfficeResult<void> OfficeController::Save(const File& destination, WriteOptions options) const {
  if (!impl_->doc) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  if (options.password.empty() && !impl_->document_password.empty()) {
    options.password = impl_->document_password;
  }
  if (!internal::ControllerAccess::CommitCellEdit(*this)) return OfficeResult<void>::Failure(PendingCellError());
  const auto snapshot = internal::ControllerAccess::BeginSave(*this);
  auto res = snapshot.document->Save(destination, options);
  if (res.Succeeded()) internal::ControllerAccess::FinishSave(*this, snapshot);
  return res;
}

namespace {

template <class Destination>
Task<OfficeResult<void>> SaveSessionAsync(OfficeController session, Destination destination, WriteOptions options) {
  if (!internal::ControllerAccess::CommitCellEdit(session)) co_return OfficeResult<void>::Failure(PendingCellError());
  const auto snapshot = internal::ControllerAccess::BeginSave(session);
  if (!snapshot.document) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  if (options.password.empty()) options.password = snapshot.password;
  auto res = co_await snapshot.document->SaveAsync(std::move(destination), std::move(options));
  if (res.Succeeded()) internal::ControllerAccess::FinishSave(session, snapshot);
  co_return res;
}

} // namespace

Task<OfficeResult<void>> OfficeController::SaveAsync(File destination, WriteOptions options) const {
  return SaveSessionAsync(*this, std::move(destination), std::move(options));
}

Task<OfficeResult<void>> OfficeController::SaveAsync(FileReference destination, WriteOptions options) const {
  return SaveSessionAsync(*this, std::move(destination), std::move(options));
}

std::string OfficeController::DocumentPassword() const {
  (void)impl_->ObserveUi();
  return impl_->document_password;
}

bool OfficeController::IsPasswordProtected() const {
  (void)impl_->ObserveUi();
  return !impl_->document_password.empty();
}

void OfficeController::SetDocumentPassword(std::string password) const {
  if (impl_->document_password == password) return;
  impl_->document_password = std::move(password);
  if (impl_->doc) {
    impl_->history.StopTyping();
    impl_->PublishDocumentChange(true);
  } else {
    impl_->NotifyUiChanged();
  }
}

std::string OfficeController::ExportMarkdown(MarkdownOptions options) const {
  (void)impl_->ObserveDoc();
  return impl_->doc ? OfficeExporter::ToMarkdown(*impl_->doc, options) : std::string{};
}

std::string OfficeController::ExportJson(JsonOptions options) const {
  (void)impl_->ObserveDoc();
  return impl_->doc ? OfficeExporter::ToJson(*impl_->doc, options) : std::string{};
}

std::vector<DocumentChunk> OfficeController::BuildLlmChunks(ChunkOptions options) const {
  (void)impl_->ObserveDoc();
  if (!impl_->doc) return {};
  DocumentChunker chunker(options);
  return chunker.Chunk(*impl_->doc);
}

print::PrintableDocument OfficeController::BuildPrintableDocument() const {
  if (!impl_->doc) {
    return print::PrintableDocument{
        .paginate = [](print::PageGeometry) {
          return print::PrintResult<std::vector<print::PagePainter>>::Failure(
              {print::PrintErrorCode::InvalidDocument, "No document loaded."});
        }};
  }
  return office::BuildPrintableDocument(*impl_->doc, impl_->active_sheet);
}

print::PrintOptions OfficeController::DefaultPrintOptions() const {
  if (!impl_->doc) return {};
  return office::DefaultPrintOptions(*impl_->doc, impl_->display_name);
}

float OfficeController::Zoom() const { (void)impl_->ObserveUi(); return impl_->zoom; }

void OfficeController::SetZoom(float scale) const {
  const float clamped = std::clamp(scale, 0.5F, 3.0F);
  if (std::fabs(clamped - impl_->zoom) > 0.001F) {
    impl_->zoom = clamped;
    if (impl_->doc && impl_->doc->AsWorkbook() && impl_->active_sheet < impl_->doc->AsWorkbook()->sheets.size()) {
      impl_->DetachForCoalescedTyping();
      impl_->doc->AsWorkbook()->sheets[impl_->active_sheet].zoom_percent =
          static_cast<std::uint32_t>(std::round(clamped * 100));
    }
    impl_->NotifyUiChanged();
  }
}

void OfficeController::ZoomIn() const { SetZoom(impl_->zoom + 0.1F); }

void OfficeController::ZoomOut() const { SetZoom(impl_->zoom - 0.1F); }

void OfficeController::ResetZoom() const { SetZoom(1.0F); }

OfficeThemeMode OfficeController::ThemeMode() const {
  (void)impl_->ObserveUi();
  return impl_->theme_mode;
}

void OfficeController::SetThemeMode(OfficeThemeMode mode) const {
  if (impl_->theme_mode != mode) {
    impl_->theme_mode = mode;
    impl_->NotifyUiChanged();
  }
}

OfficeLayoutMode OfficeController::LayoutMode() const {
  (void)impl_->ObserveUi();
  return impl_->layout_mode;
}

void OfficeController::SetLayoutMode(OfficeLayoutMode mode) const {
  if (impl_->layout_mode != mode) {
    impl_->layout_mode = mode;
    impl_->NotifyUiChanged();
  }
}

bool OfficeController::CompactEditMode() const {
  (void)impl_->ObserveUi();
  return impl_->compact_edit_mode;
}

void OfficeController::SetCompactEditMode(bool editing) const {
  if (impl_->compact_edit_mode != editing) {
    impl_->compact_edit_mode = editing;
    impl_->NotifyUiChanged();
  }
}

WordPageViewMode WordController::PageView() const {
  (void)impl_->ObserveUi();
  return impl_->word_page_view;
}

void WordController::SetPageView(WordPageViewMode mode) const {
  if (impl_->word_page_view != mode) {
    impl_->word_page_view = mode;
    impl_->NotifyUiChanged();
  }
}

bool OfficeController::BackstageOpen() const {
  (void)impl_->ObserveMeta();
  return impl_->backstage_open;
}

void OfficeController::SetBackstageOpen(bool open) const {
  if (impl_->backstage_open != open) {
    impl_->backstage_open = open;
    if (open) impl_->print_preview_open = false;
    impl_->NotifyMetaChanged();
  }
}

bool OfficeController::PrintPreviewOpen() const {
  (void)impl_->ObserveMeta();
  return impl_->print_preview_open;
}

void OfficeController::SetPrintPreviewOpen(bool open) const {
  if (impl_->print_preview_open != open) {
    impl_->print_preview_open = open;
    if (open) impl_->backstage_open = false;
    impl_->NotifyMetaChanged();
  }
}

bool OfficeController::RibbonCollapsed() const {
  (void)impl_->ObserveUi();
  return impl_->ribbon_collapsed;
}

void OfficeController::SetRibbonCollapsed(bool collapsed) const {
  if (impl_->ribbon_collapsed != collapsed) {
    impl_->ribbon_collapsed = collapsed;
    impl_->NotifyUiChanged();
  }
}

bool OfficeController::FormatPainterLocked() const {
  (void)impl_->ObserveUi();
  return impl_->format_painter_locked;
}

void OfficeController::SetFormatPainterLocked(bool locked) const {
  if (impl_->format_painter_locked != locked) {
    impl_->format_painter_locked = locked;
    impl_->NotifyUiChanged();
  }
}

std::vector<RecentDocumentEntry> OfficeController::RecentDocuments() const {
  (void)impl_->ObserveUi();
  return impl_->recent_docs;
}

void OfficeController::RecordRecentDocument(std::string title, std::string path, DocumentFormat format) const {
  auto& list = impl_->recent_docs;
  list.erase(std::remove_if(list.begin(), list.end(), [&](const RecentDocumentEntry& e) {
               return (!path.empty() && e.path == path) || (path.empty() && e.title == title && e.format == format);
             }),
             list.end());
  list.insert(list.begin(), RecentDocumentEntry{.title = std::move(title), .path = std::move(path), .format = format});
  if (list.size() > 12) list.resize(12);
  impl_->NotifyUiChanged();
}

void OfficeController::ClearRecentDocuments() const {
  if (!impl_->recent_docs.empty()) {
    impl_->recent_docs.clear();
    impl_->NotifyUiChanged();
  }
}

OfficeDocument OfficeController::CreateDocumentFromTemplate(DocumentTemplate template_id) {
  if (template_id == DocumentTemplate::BusinessReport) {
    OfficeDocument doc = OfficeDocument::CreateWord(DocumentText(strings::report_title, "Quarterly Business Report"));
    doc.AppendParagraph(DocumentText(strings::report_summary, "Executive Summary"), 2);
    doc.AppendParagraph(DocumentText(
        strings::report_revenue, "Revenue expanded 24% year-over-year across core enterprise accounts with healthy operating margins."));
    doc.AppendParagraph(DocumentText(strings::report_milestones, "Key Milestones"), 2);
    doc.AppendParagraph(DocumentText(
        strings::report_launch, "Launched unified cross-platform Office workstation with live OOXML editing."));
    doc.AppendParagraph(DocumentText(
        strings::report_workbook, "Completed high-throughput streaming workbook verification for 100k+ rows."));
    if (auto* w = doc.AsWord()) {
      w->header_text = doc.Metadata().title;
      w->footer_text = DocumentText(strings::report_confidential, "Confidential");
      w->show_page_numbers = true;
    }
    return doc;
  }
  if (template_id == DocumentTemplate::BudgetSheet) {
    OfficeDocument doc = OfficeDocument::CreateWorkbook(DocumentText(strings::budget_title, "Q4 Budget Planner"));
    if (auto* wb = doc.AsWorkbook(); wb && !wb->sheets.empty()) {
      auto& ws = wb->sheets[0];
      ws.name = DocumentText(strings::budget_tab, "Budget");
      ws.SetCellInput(1, 1, DocumentText(strings::budget_category, "Category"));
      ws.SetCellInput(1, 2, DocumentText(strings::budget_planned, "Planned"));
      ws.SetCellInput(1, 3, DocumentText(strings::budget_actual, "Actual"));
      ws.SetCellInput(1, 4, DocumentText(strings::budget_variance, "Variance"));
      ws.SetCellInput(2, 1, DocumentText(strings::budget_engineering, "Engineering"));
      ws.SetCellInput(2, 2, "180000");
      ws.SetCellInput(2, 3, "172500");
      ws.SetCellInput(2, 4, "=B2-C2");
      ws.SetCellInput(3, 1, DocumentText(strings::budget_design, "Design"));
      ws.SetCellInput(3, 2, "65000");
      ws.SetCellInput(3, 3, "62000");
      ws.SetCellInput(3, 4, "=B3-C3");
      ws.SetCellInput(4, 1, DocumentText(strings::budget_marketing, "Marketing"));
      ws.SetCellInput(4, 2, "95000");
      ws.SetCellInput(4, 3, "91000");
      ws.SetCellInput(4, 4, "=B4-C4");
      ws.SetCellInput(5, 1, DocumentText(strings::budget_total, "Total"));
      ws.SetCellInput(5, 2, "=SUM(B2:B4)");
      ws.SetCellInput(5, 3, "=SUM(C2:C4)");
      ws.SetCellInput(5, 4, "=SUM(D2:D4)");
      wb->RecalculateFormulas();
    }
    return doc;
  }
  if (template_id == DocumentTemplate::PitchDeck) {
    OfficeDocument doc = OfficeDocument::CreatePresentation(DocumentText(strings::pitch_title, "Product Pitch Deck"));
    doc.AddSlide(DocumentText(strings::pitch_problem, "Problem & Opportunity"),
                 DocumentText(strings::pitch_problem_body, "Modern teams need fast, native, zero-GPL OOXML document workflows."));
    doc.AddSlide(DocumentText(strings::pitch_architecture, "Product Architecture"),
                 DocumentText(strings::pitch_architecture_body, "Native C++20 rendering for Word, Excel, and PowerPoint on HuxerUI."));
    doc.AddSlide(DocumentText(strings::pitch_roadmap, "Roadmap & Next Steps"),
                 DocumentText(strings::pitch_q1, "Q1: Core suite launch") + "\n" +
                 DocumentText(strings::pitch_q2, "Q2: Cloud collaboration") + "\n" +
                 DocumentText(strings::pitch_q3, "Q3: AI Agent integration"));
    if (auto* pres = doc.AsPresentation()) {
      pres->theme = SlideTheme::OfficeBlue;
      pres->master.logo_text = "HUXERUI";
      pres->master.footer_text = doc.Metadata().title;
    }
    return doc;
  }
  return OfficeDocument::CreateWord(DocumentText(strings::doc_blank, "Untitled Document"));
}

std::string OfficeController::SearchQuery() const { (void)impl_->ObserveUi(); return impl_->search_query; }

SearchOptions OfficeController::ActiveSearchOptions() const { (void)impl_->ObserveUi(); return impl_->search_opts; }

void OfficeController::SetSearchQuery(std::string query, SearchOptions options) const {
  if (!query.empty() && !internal::ControllerAccess::CommitCellEdit(*this)) return;
  impl_->search_query = std::move(query);
  impl_->search_opts = options;
  impl_->active_match = 0;
  impl_->RefreshSearch();
  impl_->ApplySearchFocus();
  impl_->NotifyUiChanged();
}

std::vector<SearchMatch> OfficeController::SearchMatches() const { (void)impl_->ObserveUi(); return impl_->search_matches; }

std::size_t OfficeController::ActiveSearchMatchIndex() const { (void)impl_->ObserveUi(); return impl_->active_match; }

void OfficeController::NextSearchMatch() const {
  if (!internal::ControllerAccess::CommitCellEdit(*this) || impl_->search_matches.empty()) return;
  impl_->active_match = (impl_->active_match + 1) % impl_->search_matches.size();
  impl_->ApplySearchFocus();
  impl_->NotifyUiChanged();
}

void OfficeController::PrevSearchMatch() const {
  if (!internal::ControllerAccess::CommitCellEdit(*this) || impl_->search_matches.empty()) return;
  impl_->active_match =
      (impl_->active_match + impl_->search_matches.size() - 1) % impl_->search_matches.size();
  impl_->ApplySearchFocus();
  impl_->NotifyUiChanged();
}

namespace {

struct SearchReplacement {
  std::string_view query;
  std::string_view replacement;
  SearchOptions options;
  bool first_only;

  std::size_t Text(std::string& text) const {
    if (first_only) return internal::ReplaceFirstMatch(text, query, replacement, options) ? 1 : 0;
    return internal::ReplaceAllMatches(text, query, replacement, options);
  }

  std::size_t Paragraph(OfficeParagraph& paragraph) const {
    std::string plain;
    for (const auto& run : paragraph.runs) {
      if (!run.is_deletion && !run.hidden) plain += run.text;
    }
    const auto count = Text(plain);
    if (count) ApplyDeltaEditPreservingRuns(paragraph, plain);
    return count;
  }

  std::size_t Paragraphs(std::vector<OfficeParagraph>& paragraphs) const {
    std::size_t count = 0;
    for (auto& p : paragraphs) {
      count += Paragraph(p);
      if (first_only && count) break;
    }
    return count;
  }

  std::size_t Table(OfficeTable& table) const {
    std::size_t count = 0;
    for (auto& row : table.rows) {
      for (auto& cell : row.cells) {
        count += Paragraphs(cell.paragraphs);
        if (first_only && count) return count;
      }
    }
    return count;
  }

  std::size_t Block(DocumentBlock& block) const {
    if (block.kind == BlockKind::Paragraph) return Paragraph(block.paragraph);
    if (block.kind == BlockKind::TextBox) return Paragraphs(block.textbox_paragraphs);
    if (block.kind == BlockKind::Table) return Table(block.table);
    return 0;
  }

  std::size_t Cell(OfficeCell& cell) const {
    if (!cell.formula.empty()) {
      if (!options.search_formulas) return 0;
      const auto count = Text(cell.formula);
      if (count && cell.formula.empty()) internal::ClearCellValue(cell);
      return count;
    }
    if (internal::HasCellRichText(cell)) {
      auto matches = internal::FindQuerySpans(cell.raw_value, query, options);
      if (matches.empty()) return 0;
      if (first_only) matches.resize(1);
      auto runs = std::move(cell.rich_runs);
      internal::ReplaceRunMatches(runs, matches, replacement);
      std::string text;
      for (const auto& run : runs) text += run.text;
      internal::UpdateCellLiteral(cell, text);
      if (cell.type == CellValueType::String) cell.rich_runs = std::move(runs);
      return matches.size();
    }
    const auto count = Text(cell.raw_value);
    if (count) {
      if (cell.numeric_value || cell.bool_value || cell.raw_value.empty()) {
        internal::UpdateCellLiteral(cell, cell.raw_value);
      } else {
        cell.rich_runs.clear();
        cell.formatted_value = cell.raw_value;
      }
    }
    return count;
  }

  std::size_t Element(SlideElement& element) const {
    auto count = Paragraphs(element.paragraphs);
    if (element.table && !(first_only && count)) count += Table(*element.table);
    for (auto& child : element.children) {
      if (first_only && count) break;
      count += Element(child);
    }
    return count;
  }

  std::size_t SlideContent(Slide& slide) const {
    // The title field mirrors the first title shape in a parsed slide.
    auto title = std::find_if(slide.elements.begin(), slide.elements.end(), [](const SlideElement& element) {
      return element.kind == SlideElementKind::Title;
    });
    std::size_t count = 0;
    if (title != slide.elements.end() && title->PlainText() == slide.title) {
      count = Element(*title);
      if (count) slide.title = title->PlainText();
    } else {
      title = slide.elements.end();
      count = Text(slide.title);
    }
    for (auto it = slide.elements.begin(); it != slide.elements.end(); ++it) {
      if (first_only && count) return count;
      if (it != title) count += Element(*it);
    }
    if (options.search_notes && !(first_only && count)) count += Paragraphs(slide.notes);
    return count;
  }
};

bool ReplaceCommentMatch(OfficeDocument& doc, const SearchMatch& match, std::string_view query,
                         std::string_view replacement, const SearchOptions& options) {
  Worksheet* sheet = nullptr;
  std::vector<OfficeComment>* comments = nullptr;
  if (auto* word = doc.AsWord()) {
    comments = &word->comments;
  } else if (auto* book = doc.AsWorkbook(); book && match.sheet_index < book->sheets.size()) {
    sheet = &book->sheets[match.sheet_index];
    comments = &sheet->comments;
  } else if (auto* deck = doc.AsPresentation(); deck && match.slide_index < deck->slides.size()) {
    comments = &deck->slides[match.slide_index].comments;
  }

  auto* cell = sheet ? sheet->MutableCellAt(match.row, match.col) : nullptr;
  if (!match.comment_index) {
    return cell && internal::ReplaceFirstMatch(cell->comment, query, replacement, options);
  }
  if (!comments || *match.comment_index >= comments->size()) return false;
  auto& comment = (*comments)[*match.comment_index];
  if (match.kind == SearchMatchKind::CommentReply) {
    return match.reply_index < comment.replies.size() &&
           internal::ReplaceFirstMatch(comment.replies[match.reply_index], query, replacement, options);
  }
  if (!internal::ReplaceFirstMatch(comment.text, query, replacement, options)) return false;
  if (cell) cell->comment = comment.text;
  return true;
}

} // namespace

bool OfficeController::ReplaceCurrentSearchMatch(std::string_view replacement) const {
  if (!internal::ControllerAccess::CommitCellEdit(*this)) return false;
  if (!impl_->doc || impl_->search_query.empty() || impl_->search_matches.empty()) return false;
  const std::size_t idx = std::min(impl_->active_match, impl_->search_matches.size() - 1);
  const SearchMatch match = impl_->search_matches[idx];
  if (const auto* book = impl_->doc->AsWorkbook()) {
    if (match.sheet_index >= book->sheets.size() ||
        !internal::CanWriteCell(book->sheets[match.sheet_index], match.row, match.col)) return false;
  }
  const std::string query = impl_->search_query;
  const SearchOptions sopts = impl_->search_opts;

  const SearchReplacement edit{query, replacement, sopts, true};
  impl_->PushUndoAndDetach();
  bool changed = false;
  if (match.kind != SearchMatchKind::Content) {
    changed = ReplaceCommentMatch(*impl_->doc, match, query, replacement, sopts);
  } else if (auto* word = impl_->doc->AsWord()) {
    if (match.block_index && *match.block_index < word->blocks.size()) {
      changed = edit.Block(word->blocks[*match.block_index]) != 0;
    }
  } else if (auto* book = impl_->doc->AsWorkbook()) {
    if (match.sheet_index < book->sheets.size()) {
      auto* cell = book->sheets[match.sheet_index].MutableCellAt(match.row, match.col);
      changed = cell && edit.Cell(*cell) != 0;
      if (changed) book->RecalculateFormulas();
    }
  } else if (auto* deck = impl_->doc->AsPresentation()) {
    if (match.slide_index < deck->slides.size()) {
      changed = edit.SlideContent(deck->slides[match.slide_index]) != 0;
    }
  }
  if (!changed) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->NotifyDocChanged(idx);
  return true;
}

std::size_t OfficeController::ReplaceAll(std::string_view find_text, std::string_view replacement,
                                         SearchOptions options) const {
  if (!impl_->doc || find_text.empty() || !internal::ControllerAccess::CommitCellEdit(*this)) return 0;
  impl_->PushUndoAndDetach();
  std::size_t replaced = 0;
  auto replace_comment = [&](OfficeComment& comment) {
    const auto n = internal::ReplaceAllMatches(comment.text, find_text, replacement, options);
    replaced += n;
    for (auto& reply : comment.replies) {
      replaced += internal::ReplaceAllMatches(reply, find_text, replacement, options);
    }
    return n != 0;
  };
  const SearchReplacement edit{find_text, replacement, options, false};
  if (auto* word = impl_->doc->AsWord()) {
    if (options.search_comments) {
      for (auto& comment : word->comments) replace_comment(comment);
    }
    for (auto& block : word->blocks) replaced += edit.Block(block);
  } else if (auto* wb = impl_->doc->AsWorkbook()) {
    std::size_t cell_edits = 0;
    for (auto& sh : wb->sheets) {
      if (options.search_comments) {
        internal::VisitSheetComments(sh, [&](std::optional<std::size_t> index, CellPosition pos, std::string& text) {
          if (!internal::CanWriteCell(sh, pos.row, pos.col)) return true;
          if (!index) {
            replaced += internal::ReplaceAllMatches(text, find_text, replacement, options);
          } else if (replace_comment(sh.comments[*index])) {
            if (auto* cell = sh.MutableCellAt(pos.row, pos.col)) cell->comment = text;
          }
          return true;
        });
      }
      for (auto& row : sh.rows) {
        for (auto& cell : row.cells) {
          if (!sh.protection.enabled || !cell.locked) cell_edits += edit.Cell(cell);
        }
      }
    }
    if (cell_edits) wb->RecalculateFormulas();
    replaced += cell_edits;
  } else if (auto* deck = impl_->doc->AsPresentation()) {
    for (auto& slide : deck->slides) {
      if (options.search_comments) {
        for (auto& comment : slide.comments) replace_comment(comment);
      }
      replaced += edit.SlideContent(slide);
    }
  }
  if (replaced == 0) {
    impl_->RollbackUndoDetach();
    return 0;
  }
  impl_->NotifyDocChanged();
  return replaced;
}

OfficeResult<Bytes> OfficeController::ExportPdfToBytes(PdfExportOptions options) const {
  if (!impl_->doc) {
    return OfficeResult<Bytes>::Failure(OfficeError{
        .code = OfficeErrorCode::InvalidArgument,
        .message = "No document loaded to export as PDF",
    });
  }
  return OfficeExporter::ToPdf(*impl_->doc, options);
}

OfficeResult<void> OfficeController::ExportPdf(const File& destination, PdfExportOptions options) const {
  if (!impl_->doc) {
    return OfficeResult<void>::Failure(OfficeError{
        .code = OfficeErrorCode::InvalidArgument,
        .message = "No document loaded to export as PDF",
    });
  }
  return OfficeExporter::ExportPdf(*impl_->doc, destination, options);
}

OfficeResult<void> OfficeController::SaveRecoveryDraft(const File& draft_file) const {
  if (!impl_->doc) {
    return OfficeResult<void>::Failure(OfficeError{
        .code = OfficeErrorCode::InvalidArgument,
        .message = "No document loaded to save recovery draft",
    });
  }
  WriteOptions opts;
  if (!impl_->document_password.empty()) opts.password = impl_->document_password;
  const auto snapshot = internal::ControllerAccess::SnapshotWithCellEdit(*this);
  if (!snapshot) return OfficeResult<void>::Failure(PendingCellError());
  return snapshot->Save(draft_file, opts);
}

OfficeResult<void> OfficeController::RestoreRecoveryDraft(const File& draft_file, std::string display_name) const {
  ParseOptions popts;
  if (!impl_->document_password.empty()) popts.open.password = impl_->document_password;
  auto opened = OfficeDocument::Open(draft_file, popts);
  if (!opened.Succeeded()) return OfficeResult<void>::Failure(opened.Error());
  if (display_name.empty()) display_name = "Recovered Document";
  internal::ControllerAccess::LoadDocument(*this, std::move(opened.Value()), std::move(display_name),
                                           std::move(popts.open.password), true);
  return OfficeResult<void>::Success();
}

bool OfficeController::HasRecoveryDraft(const File& draft_file) noexcept {
  const auto info = draft_file.Stat();
  return info.Succeeded() && info->type == FileType::File && info->size != 0;
}

bool OfficeController::ClearRecoveryDraft(const File& draft_file) noexcept {
  return draft_file.IsFile() && draft_file.Delete();
}

OfficeController UseOfficeController(const std::source_location& location) {
  auto meta_rev = UseState<internal::MetaRev>(internal::MetaRev{0}, location);
  auto doc_rev = UseState<internal::DocRev>(internal::DocRev{0}, location);
  auto ui_rev = UseState<internal::UiRev>(internal::UiRev{0}, location);
  auto holder = UseState<OfficeController>(OfficeController{}, location);
  OfficeController ctrl = holder;
  if (!ctrl.impl_->ui_rev_state.has_value()) {
    ctrl.impl_->meta_rev_state = meta_rev;
    ctrl.impl_->doc_rev_state = doc_rev;
    ctrl.impl_->ui_rev_state = ui_rev;
  }
  return ctrl;
}

} // namespace huxerui::office
