#include "internal/cell_value.h"
#include "internal/comments.h"
#include "internal/controller_access.h"
#include "internal/controller_impl.h"
#include "internal/rich_text.h"
#include "internal/document_text.h"
#include "internal/number_format.h"
#include "internal/text_util.h"

#include <cmath>
#include <utility>

#include <huxerui/lifecycle.h>
#include <huxerui/media_player.h>
#include <huxerui/print.h>

namespace huxerui::office {

namespace strings = huxerui_office::strings;
using internal::DocumentText;

using internal::ApplyDeltaEditPreservingRuns;
using internal::CoalesceRuns;
using internal::Utf16OffsetToUtf8Byte;
using internal::Utf8ToUtf16Len;

namespace internal {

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
    typing_coalesce_active = false;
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
  state.typing_coalesce_active = false;
  return {state.doc, state.document_id, state.content_version, state.document_password};
}

bool ControllerAccess::FinishSave(const OfficeController& ctrl, const SaveSnapshot& snapshot, std::string saved_name) {
  auto& state = *ctrl.impl_;
  if (!snapshot.document || !state.doc || state.document_id != snapshot.document_id) return false;
  if (!saved_name.empty() && state.display_name != saved_name) {
    state.display_name = std::move(saved_name);
    state.PublishMetaRevision();
  }
  // The file now contains this version, even if the user edited or undid changes during the write.
  state.saved_version = snapshot.version;
  state.saved_password = snapshot.password;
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

namespace {

std::vector<OfficeRun> ExtractRunsUtf16Slice(const OfficeParagraph& p, std::size_t u16_s, std::size_t u16_e) {
  std::vector<OfficeRun> out;
  std::size_t pos = 0;
  for (const auto& r : p.runs) {
    if (r.is_deletion || r.hidden) continue;
    const auto end = pos + Utf8ToUtf16Len(r.text);
    if (end > u16_s && pos < u16_e) {
      const auto from = Utf16OffsetToUtf8Byte(r.text, std::max(pos, u16_s) - pos);
      const auto to = Utf16OffsetToUtf8Byte(r.text, std::min(end, u16_e) - pos);
      if (from < to) out.emplace_back(r).text = r.text.substr(from, to - from);
    }
    pos = end;
    if (pos >= u16_e) break;
  }
  CoalesceRuns(out);
  return out;
}

bool ReplaceCellSelection(const OfficeController& controller, std::string_view text,
                          std::span<const OfficeRun> runs = {}) {
  const auto* edit = internal::ControllerAccess::CellEdit(controller);
  if (!edit || edit->value.composition) return false;
  const auto range = edit->value.selection.Range();
  const auto& old = edit->value.text;
  const auto first = Utf16OffsetToUtf8Byte(old, range.start);
  const auto last = Utf16OffsetToUtf8Byte(old, range.end);
  auto value = edit->value;
  value.text.replace(first, last - first, text);
  const auto end = range.start + static_cast<TextOffset>(Utf8ToUtf16Len(text));
  value.selection = {end, end};
  internal::CellEditBuffer next = *edit;
  if (runs.empty() || !edit->in_grid || !edit->CanFormat()) {
    next.Update(std::move(value));
  } else {
    OfficeParagraph p{.runs = edit->rich_runs};
    if (p.runs.empty()) {
      p.runs.push_back(edit->base_style);
      p.runs.front().text = old;
    }
    auto prefix = ExtractRunsUtf16Slice(p, 0, range.start);
    const auto suffix = ExtractRunsUtf16Slice(p, range.end, Utf8ToUtf16Len(old));
    prefix.insert(prefix.end(), runs.begin(), runs.end());
    prefix.insert(prefix.end(), suffix.begin(), suffix.end());
    CoalesceRuns(prefix);
    next.rich_runs = std::move(prefix);
    next.typing_style.reset();
    next.value = std::move(value);
  }
  internal::ControllerAccess::PublishCellEdit(controller, std::move(next));
  return true;
}

} // namespace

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
  next.impl_->copied_sheet_range = impl_->copied_sheet_range;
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
  impl_->ResetHistory(recovered);
  impl_->selected_block = 0;
  impl_->selected_table_row = 0;
  impl_->selected_table_col = 0;
  impl_->word_selection = {};
  impl_->word_affinity = TextAffinity::Downstream;
  impl_->pending_typing_style.reset();
  impl_->cell_edit.reset();
  impl_->cell_edit_revision = 0;
  impl_->active_sheet = 0;
  if (auto* wb = impl_->doc->AsWorkbook(); wb && !wb->sheets.empty()) {
    impl_->zoom = wb->sheets.front().zoom_percent / 100.0F;
    impl_->show_grid_lines = wb->sheets.front().show_grid_lines;
  }
  impl_->active_cell = CellSelection{1, 1, 1, 1};
  impl_->active_slide = 0;
  impl_->slide_edit.reset();
  impl_->last_sheet = impl_->active_sheet;
  impl_->last_cell = impl_->active_cell;
  impl_->last_slide = impl_->active_slide;
  impl_->RefreshSearch();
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

void OfficeController::Clear() const {
  impl_->cell_edit.reset();
  impl_->cell_edit_revision = 0;
  impl_->slide_edit.reset();
  impl_->doc.reset();
  impl_->streaming_pkg.reset();
  impl_->display_name.clear();
  impl_->document_password.clear();
  impl_->ResetHistory();
  impl_->search_matches.clear();
  impl_->NotifyMetaChanged();
}

bool OfficeController::HasDocument() const { (void)impl_->ObserveMeta(); return impl_->doc != nullptr; }

bool OfficeController::IsDirty() const {
  (void)impl_->ObserveDoc();
  if (!impl_->doc) return false;
  if (impl_->content_version != impl_->saved_version || impl_->document_password != impl_->saved_password) return true;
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

bool OfficeController::CanUndo() const { (void)impl_->ObserveDoc(); return !impl_->undo_stack.empty(); }

bool OfficeController::CanRedo() const { (void)impl_->ObserveDoc(); return !impl_->redo_stack.empty(); }

std::size_t OfficeController::UndoCount() const { (void)impl_->ObserveDoc(); return impl_->undo_stack.size(); }

std::size_t OfficeController::RedoCount() const { (void)impl_->ObserveDoc(); return impl_->redo_stack.size(); }

bool OfficeController::Undo() const {
  return impl_->RestoreHistory(impl_->undo_stack, impl_->redo_stack);
}

bool OfficeController::Redo() const {
  return impl_->RestoreHistory(impl_->redo_stack, impl_->undo_stack);
}

bool OfficeController::RunTransaction(const std::function<bool()>& fn) const {
  if (!fn || !impl_ || !impl_->doc) return false;
  auto& st = *impl_;
  // Keep the document shared until the first edit. Nested scopes also need the
  // previous history, session settings and any events queued by the outer scope.
  auto before = st;
  ++st.transaction_depth;
  try {
    if (!fn()) {
      st = std::move(before);
      return false;
    }
  } catch (...) {
    st = std::move(before);
    throw;
  }
  if (--st.transaction_depth != 0) return true;

  const bool doc_changed = std::exchange(st.transaction_doc_mutated, false);
  const bool edited = std::exchange(st.transaction_edited, false);
  const bool ui_changed = std::exchange(st.transaction_ui_mutated, false);
  const bool meta_changed = std::exchange(st.transaction_meta_mutated, false);
  const auto edits = std::exchange(st.transaction_cell_edits, {});
  if (doc_changed) {
    // Restoring a history entry or changing only the password does not create another undo step.
    if (edited && st.doc && st.document_id == before.document_id && st.content_version != before.content_version) {
      st.typing_coalesce_active = false;
      st.undo_stack.push_back(before.Snapshot());
      st.CommitHistory();
    }
    if (meta_changed) st.PublishMetaRevision();
    st.PublishDocumentChange(true);
    for (const auto& edit : edits) {
      st.Emit<OfficeEvents::CellEdited>(edit.row, edit.col, std::string_view(edit.input));
    }
  } else if (meta_changed) {
    st.NotifyMetaChanged();
  } else if (ui_changed) {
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
    impl_->typing_coalesce_active = false;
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
          if (!index) {
            replaced += internal::ReplaceAllMatches(text, find_text, replacement, options);
          } else if (replace_comment(sh.comments[*index])) {
            if (auto* cell = sh.MutableCellAt(pos.row, pos.col)) cell->comment = text;
          }
          return true;
        });
      }
      for (auto& row : sh.rows) {
        for (auto& cell : row.cells) cell_edits += edit.Cell(cell);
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

namespace {

struct WordSelectionContent {
  std::string plain;
  std::vector<std::vector<OfficeRun>> lines;
};

WordSelectionContent ReadWordRange(const WordDocument& word, const WordSelection& selection) {
  WordSelectionContent content;
  auto& [plain, lines] = content;
  const auto spans = internal::ResolveWordRange(word, selection);
  auto newline = [&] {
    if (!lines.empty()) plain += '\n';
    lines.emplace_back();
  };
  auto append = [&](const OfficeParagraph& p, std::size_t from, std::size_t to) {
    for (auto& run : ExtractRunsUtf16Slice(p, from, to)) {
      plain += run.text;
      lines.back().push_back(std::move(run));
    }
  };
  const internal::WordEditSpan* previous = nullptr;
  for (const auto& part : spans) {
    const auto& block = word.blocks[part.first.block];
    if (previous && previous->first.block == part.first.block && previous->row == part.row) {
      plain += '\t';
      lines.back().push_back(OfficeRun{.text = "\t"});
    } else {
      newline();
    }
    previous = &part;
    if (block.kind == BlockKind::Paragraph) {
      for (auto bi = part.first.block; bi <= part.last.block; ++bi) {
        if (bi != part.first.block) newline();
        const auto& p = word.blocks[bi].paragraph;
        append(p, bi == part.first.block ? part.first.utf16 : 0,
               bi == part.last.block ? part.last.utf16 : internal::VisibleRunLength(p.runs));
      }
    } else {
      const auto& paragraphs = block.kind == BlockKind::Table ? block.table.rows[part.row].cells[part.col].paragraphs
                                                              : block.textbox_paragraphs;
      if (paragraphs.empty()) continue;
      const auto [first, from] = internal::LocateParagraph(paragraphs, part.first.utf16);
      const auto [last, to] = internal::LocateParagraph(paragraphs, part.last.utf16);
      for (auto i = first; i <= last; ++i) {
        if (i != first) newline();
        const auto& p = paragraphs[i];
        append(p, i == first ? from : 0, i == last ? to : internal::VisibleRunLength(p.runs));
      }
    }
  }
  return content;
}

} // namespace

std::string internal::ControllerAccess::ReadWordSelectionText(const OfficeController& ctrl) {
  const auto* doc = ctrl.Document();
  const auto selection = ctrl.Word().Selection();
  if (!doc || !doc->AsWord() || !selection.HasRange()) return {};
  return ReadWordRange(*doc->AsWord(), selection).plain;
}

std::string OfficeController::CopySelectionText() const {
  if (!impl_->doc) return {};
  if (const auto& edit = impl_->cell_edit) {
    if (edit->value.composition || edit->value.selection.IsCollapsed()) return {};
    const auto range = edit->value.selection.Range();
    const auto& text = edit->value.text;
    const auto start = Utf16OffsetToUtf8Byte(text, range.start);
    auto& clip = *impl_->copied_sheet_range;
    clip.plain_tsv = text.substr(start, Utf16OffsetToUtf8Byte(text, range.end) - start);
    clip.src_row = edit->position.row;
    clip.src_col = edit->position.col;
    clip.row_count = clip.col_count = 1;
    OfficeCell cell;
    std::vector<OfficeRun> runs;
    if (edit->in_grid && !edit->rich_runs.empty()) {
      runs = ExtractRunsUtf16Slice(OfficeParagraph{.runs = edit->rich_runs}, range.start, range.end);
    }
    clip.has_rich_text = !runs.empty();
    internal::SetCellString(cell, clip.plain_tsv, std::move(runs));
    clip.cells = {{std::move(cell)}};
    return clip.plain_tsv;
  }
  if (impl_->slide_edit) {
    const auto* paragraphs = internal::ControllerAccess::SlideParagraphs(*this);
    if (!paragraphs || paragraphs->empty() || impl_->slide_edit->selection.IsCollapsed()) return {};
    const auto range = impl_->slide_edit->selection.Range();
    const auto [first, start] = internal::LocateParagraph(*paragraphs, range.start);
    const auto [last, end] = internal::LocateParagraph(*paragraphs, range.end);
    impl_->rich_clipboard_lines.clear();
    impl_->rich_clipboard_plain.clear();
    for (auto i = first; i <= last; ++i) {
      if (i != first) impl_->rich_clipboard_plain += '\n';
      const auto& p = (*paragraphs)[i];
      auto runs = ExtractRunsUtf16Slice(p, i == first ? start : 0, i == last ? end : Utf8ToUtf16Len(p.PlainText()));
      for (const auto& run : runs) impl_->rich_clipboard_plain += run.text;
      impl_->rich_clipboard_lines.push_back(std::move(runs));
    }
    return impl_->rich_clipboard_plain;
  }
  if (const WordDocument* w = impl_->doc->AsWord()) {
    impl_->rich_clipboard_lines.clear();
    impl_->rich_clipboard_plain.clear();
    if (impl_->word_selection.HasRange()) {
      auto content = ReadWordRange(*w, impl_->word_selection);
      impl_->rich_clipboard_lines = std::move(content.lines);
      impl_->rich_clipboard_plain = std::move(content.plain);
      return impl_->rich_clipboard_plain;
    }
    if (impl_->selected_block < w->blocks.size()) {
      const auto& blk = w->blocks[impl_->selected_block];
      if (blk.kind == BlockKind::Paragraph) {
        return blk.paragraph.PlainText();
      }
      if (blk.kind == BlockKind::Table && impl_->selected_table_row < blk.table.rows.size() &&
          impl_->selected_table_col < blk.table.rows[impl_->selected_table_row].cells.size()) {
        return blk.table.rows[impl_->selected_table_row].cells[impl_->selected_table_col].PlainText();
      }
    }
  } else if (const Workbook* wb = impl_->doc->AsWorkbook()) {
    if (impl_->active_sheet < wb->sheets.size()) {
      const auto& sh = wb->sheets[impl_->active_sheet];
      const CellSelection sel = impl_->active_cell;
      const std::uint32_t r0 = std::min(sel.anchor_row, sel.end_row);
      const std::uint32_t r1 = std::max(sel.anchor_row, sel.end_row);
      const std::uint32_t c0 = std::min(sel.anchor_col, sel.end_col);
      const std::uint32_t c1 = std::max(sel.anchor_col, sel.end_col);
      const std::uint32_t eff_r1 = std::min(r1, std::max(r0, std::max(sh.max_row, r0)));
      const std::uint32_t eff_c1 = std::min(c1, std::max(c0, std::max(sh.max_col, c0)));
      const std::uint64_t total_cells =
          static_cast<std::uint64_t>(eff_r1 - r0 + 1) * static_cast<std::uint64_t>(eff_c1 - c0 + 1);
      constexpr std::uint64_t kMaxCopyCells = 100'000;

      auto& clip = *impl_->copied_sheet_range;
      clip.has_rich_text = false;
      clip.src_row = r0;
      clip.src_col = c0;
      if (total_cells <= kMaxCopyCells) {
        clip.row_count = eff_r1 - r0 + 1;
        clip.col_count = eff_c1 - c0 + 1;
        clip.cells.assign(clip.row_count, std::vector<std::optional<OfficeCell>>(clip.col_count));
        for (std::uint32_t r = r0; r <= eff_r1; ++r) {
          for (std::uint32_t c = c0; c <= eff_c1; ++c) {
            if (const OfficeCell* cell = sh.CellAt(r, c)) {
              clip.cells[r - r0][c - c0] = *cell;
              if (internal::HasCellRichText(*cell)) clip.has_rich_text = true;
            }
          }
        }
      } else {
        clip.row_count = 0;
        clip.col_count = 0;
        clip.cells.clear();
      }

      if (r0 == r1 && c0 == c1) {
        const OfficeCell* c = sh.CellAt(r0, c0);
        clip.plain_tsv = c ? c->FormulaBarText() : std::string{};
        return clip.plain_tsv;
      }
      if (total_cells > kMaxCopyCells) {
        clip.plain_tsv.clear();
        return {};
      }
      std::string tsv;
      for (std::uint32_t r = r0; r <= eff_r1; ++r) {
        if (r > r0) tsv += '\n';
        for (std::uint32_t c = c0; c <= eff_c1; ++c) {
          if (c > c0) tsv += '\t';
          if (const OfficeCell* cell = sh.CellAt(r, c)) tsv += cell->DisplayText();
        }
      }
      clip.plain_tsv = tsv;
      return tsv;
    }
  } else if (const auto* pr = impl_->doc->AsPresentation()) {
    if (impl_->active_slide < pr->slides.size()) {
      return pr->slides[impl_->active_slide].title;
    }
  }
  return {};
}

std::string OfficeController::CutSelectionText() const {
  std::string copied = CopySelectionText();
  if (!impl_->doc || copied.empty()) return copied;
  if (impl_->cell_edit) {
    ReplaceCellSelection(*this, {});
    return copied;
  }
  if (impl_->slide_edit) {
    internal::ControllerAccess::ReplaceSlideText(*this, impl_->slide_edit->selection.Range(), {});
    return copied;
  }
  if (const WordDocument* w = impl_->doc->AsWord()) {
    if (impl_->word_selection.HasRange()) {
      Word().ReplaceSelection("");
      return copied;
    }
    if (impl_->selected_block < w->blocks.size()) {
      const auto& blk = w->blocks[impl_->selected_block];
      if (blk.kind == BlockKind::Paragraph) {
        Word().EditParagraphText(impl_->selected_block, {});
      } else if (blk.kind == BlockKind::Table) {
        Word().EditTableCellText(impl_->selected_block, impl_->selected_table_row, impl_->selected_table_col, {});
      }
    }
  } else if (impl_->doc->AsWorkbook()) {
    Spreadsheet().ClearActiveCell();
  }
  return copied;
}

bool OfficeController::PasteTextAtSelection(std::string_view text) const {
  if (!impl_->doc || text.empty()) return false;
  if (impl_->cell_edit) return ReplaceCellSelection(*this, text);
  if (impl_->slide_edit) {
    return internal::ControllerAccess::ReplaceSlideText(*this, impl_->slide_edit->selection.Range(), text);
  }
  if (impl_->doc->AsWord()) return Word().ReplaceSelection(text);
  if (impl_->doc->AsWorkbook()) {
    const bool is_tsv = (text.find('\t') != std::string_view::npos || text.find('\n') != std::string_view::npos);
    if (!is_tsv) {
      return impl_->WriteCell(impl_->active_cell.anchor_row, impl_->active_cell.anchor_col, text);
    }
    if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
    const auto& ws0 = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
    const std::uint32_t base_r = std::min(impl_->active_cell.anchor_row, impl_->active_cell.end_row);
    const std::uint32_t base_c = std::min(impl_->active_cell.anchor_col, impl_->active_cell.end_col);
    if (ws0.protection.enabled) {
      const OfficeCell* anchor_cell = ws0.CellAt(base_r, base_c);
      if (!anchor_cell || anchor_cell->locked) return false;
    }
    impl_->PushUndoAndDetach();
    auto& wb = *impl_->doc->AsWorkbook();
    auto& ws = wb.sheets[impl_->active_sheet];
    std::uint32_t max_r = base_r;
    std::uint32_t max_c = base_c;
    std::size_t lp = 0;
    std::uint32_t row_off = 0;
    while (lp <= text.size()) {
      const std::size_t nl = text.find('\n', lp);
      std::string_view line = (nl == std::string_view::npos) ? text.substr(lp) : text.substr(lp, nl - lp);
      if (!line.empty() && line.back() == '\r') line.remove_suffix(1);
      if (nl == std::string_view::npos && line.empty() && row_off > 0) break;
      std::size_t cp = 0;
      std::uint32_t col_off = 0;
      while (cp <= line.size()) {
        const std::size_t tb = line.find('\t', cp);
        std::string_view val = (tb == std::string_view::npos) ? line.substr(cp) : line.substr(cp, tb - cp);
        const std::uint32_t tr = base_r + row_off;
        const std::uint32_t tc = base_c + col_off;
        const OfficeCell* ex = ws.CellAt(tr, tc);
        if (!ws.protection.enabled || (ex && !ex->locked)) {
          ws.SetCellInput(tr, tc, val);
        }
        max_r = std::max(max_r, tr);
        max_c = std::max(max_c, tc);
        if (tb == std::string_view::npos) break;
        cp = tb + 1;
        ++col_off;
      }
      if (nl == std::string_view::npos) break;
      lp = nl + 1;
      ++row_off;
    }
    wb.RecalculateFormulas();
    impl_->active_cell = CellSelection{base_r, base_c, max_r, max_c};
    impl_->NotifyDocChanged();
    return true;
  }
  if (impl_->doc->AsPresentation()) {
    return Presentation().EditActiveSlideBody(std::string(text));
  }
  return false;
}

bool OfficeController::HasRichClipboard() const {
  (void)impl_->ObserveUi();
  if (impl_->doc && impl_->doc->AsWorkbook()) return impl_->copied_sheet_range->has_rich_text;
  return !impl_->rich_clipboard_lines.empty();
}

bool OfficeController::PasteRichAtSelection(std::string_view fallback_plain_text, bool plain_only) const {
  if (!impl_->doc) return false;
  if (!plain_only && impl_->doc->AsWorkbook() && impl_->copied_sheet_range->Matches(fallback_plain_text)) {
    if (impl_->cell_edit) {
      const auto& clip = *impl_->copied_sheet_range;
      if (clip.has_rich_text && clip.row_count == 1 && clip.col_count == 1 && clip.cells.front().front()) {
        return ReplaceCellSelection(*this, clip.plain_tsv, clip.cells.front().front()->rich_runs);
      }
      return PasteTextAtSelection(clip.plain_tsv);
    }
    return impl_->PasteCopiedSheetRange(std::nullopt);
  }
  const bool use_rich = !plain_only && (impl_->doc->AsWord() || impl_->slide_edit) &&
                        !impl_->rich_clipboard_lines.empty() &&
                        (fallback_plain_text.empty() || fallback_plain_text == impl_->rich_clipboard_plain);
  if (!use_rich) {
    return PasteTextAtSelection(fallback_plain_text);
  }
  if (impl_->slide_edit) {
    return internal::ControllerAccess::ReplaceSlideText(*this, impl_->slide_edit->selection.Range(),
                                                        impl_->rich_clipboard_plain, false, false, true);
  }
  return internal::ControllerAccess::ReplaceWordRange(*this, impl_->word_selection, impl_->rich_clipboard_plain, true);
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
