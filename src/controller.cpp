#include "internal/controller_state.h"
#include "internal/search_util.h"
#include <huxerui/media_player.h>
#include <huxerui/print.h>

namespace huxerui::office {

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

std::uint64_t ControllerAccess::UiRevision(const OfficeController& ctrl) {
  return ctrl.state_->ObserveUi();
}

void ControllerAccess::SetWordPageMetrics(const OfficeController& ctrl, std::size_t active_page,
                                          std::size_t total_pages) {
  const std::size_t tp = std::max<std::size_t>(1, total_pages);
  const std::size_t ap = std::clamp<std::size_t>(active_page, 1, tp);
  if (ctrl.state_->word_active_page != ap || ctrl.state_->word_page_count != tp) {
    ctrl.state_->word_active_page = ap;
    ctrl.state_->word_page_count = tp;
    ctrl.state_->NotifyUiChanged();
  }
}

std::vector<OfficeRun> ExtractRunsUtf16Slice(const OfficeParagraph& p, std::size_t u16_s, std::size_t u16_e) {
  std::vector<OfficeRun> out;
  const std::string plain = p.PlainText();
  const std::size_t b0 = Utf16OffsetToUtf8Byte(plain, u16_s);
  const std::size_t b1 = Utf16OffsetToUtf8Byte(plain, u16_e);
  if (b1 <= b0) return out;
  std::size_t pos = 0;
  for (const auto& r : p.runs) {
    if (r.is_deletion || r.hidden) continue;
    const std::size_t r_end = pos + r.text.size();
    const std::size_t cs = std::max(pos, b0);
    const std::size_t ce = std::min(r_end, b1);
    if (ce > cs) {
      OfficeRun sub = r;
      sub.text = r.text.substr(cs - pos, ce - cs);
      out.push_back(std::move(sub));
    }
    pos = r_end;
  }
  CoalesceRuns(out);
  return out;
}

} // namespace internal

void Install(ApplicationContext& context) {
  print::Install(context);
  media::Install(context);
}

OfficeController::OfficeController() : state_(std::make_shared<StateData>()) {}

OfficeController::OfficeController(OfficeDocument initial_doc)
    : state_(std::make_shared<StateData>()) {
  Load(std::move(initial_doc));
}

OfficeController OfficeController::CreateSession() const {
  OfficeController next;
  next.state_->meta_rev_state = state_->meta_rev_state;
  next.state_->doc_rev_state = state_->doc_rev_state;
  next.state_->ui_rev_state = state_->ui_rev_state;
  return next;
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

OfficeResult<Bytes> OfficeController::SaveToBytes(WriteOptions options) const {
  if (!state_->doc) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "No document loaded", {}, std::nullopt});
  }
  return state_->doc->SaveToBytes(options);
}

OfficeResult<void> OfficeController::Save(const File& destination, WriteOptions options) const {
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

Task<OfficeResult<void>> OfficeController::SaveAsync(File destination,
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

print::PrintableDocument OfficeController::BuildPrintableDocument() const {
  if (!state_->doc) {
    return print::PrintableDocument{
        .paginate = [](print::PageGeometry) {
          return print::PrintResult<std::vector<print::PagePainter>>::Failure(
              {print::PrintErrorCode::InvalidDocument, "No document loaded."});
        }};
  }
  return office::BuildPrintableDocument(*state_->doc, state_->active_sheet);
}

print::PrintOptions OfficeController::DefaultPrintOptions() const {
  if (!state_->doc) return {};
  return office::DefaultPrintOptions(*state_->doc, state_->display_name);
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

OfficeThemeMode OfficeController::ThemeMode() const {
  (void)state_->ObserveUi();
  return state_->theme_mode;
}

void OfficeController::SetThemeMode(OfficeThemeMode mode) const {
  if (state_->theme_mode != mode) {
    state_->theme_mode = mode;
    state_->NotifyUiChanged();
  }
}

WordPageViewMode OfficeController::WordPageView() const {
  (void)state_->ObserveUi();
  return state_->word_page_view;
}

void OfficeController::SetWordPageView(WordPageViewMode mode) const {
  if (state_->word_page_view != mode) {
    state_->word_page_view = mode;
    state_->NotifyUiChanged();
  }
}

bool OfficeController::BackstageOpen() const {
  (void)state_->ObserveMeta();
  return state_->backstage_open;
}

void OfficeController::SetBackstageOpen(bool open) const {
  if (state_->backstage_open != open) {
    state_->backstage_open = open;
    state_->NotifyMetaChanged();
  }
}

std::vector<RecentDocumentEntry> OfficeController::RecentDocuments() const {
  (void)state_->ObserveUi();
  return state_->recent_docs;
}

void OfficeController::RecordRecentDocument(std::string title, std::string path, DocumentFormat format) const {
  auto& list = state_->recent_docs;
  list.erase(std::remove_if(list.begin(), list.end(), [&](const RecentDocumentEntry& e) {
               return (!path.empty() && e.path == path) || (path.empty() && e.title == title && e.format == format);
             }),
             list.end());
  list.insert(list.begin(), RecentDocumentEntry{.title = std::move(title), .path = std::move(path), .format = format});
  if (list.size() > 12) list.resize(12);
  state_->NotifyUiChanged();
}

void OfficeController::ClearRecentDocuments() const {
  if (!state_->recent_docs.empty()) {
    state_->recent_docs.clear();
    state_->NotifyUiChanged();
  }
}

OfficeDocument OfficeController::CreateDocumentFromTemplate(std::string_view template_id) {
  if (template_id == "business_report") {
    OfficeDocument doc = OfficeDocument::CreateWord("Quarterly Business Report");
    doc.AppendParagraph("Executive Summary", 2);
    doc.AppendParagraph("Revenue expanded 24% year-over-year across core enterprise accounts with healthy operating margins.");
    doc.AppendParagraph("Key Milestones", 2);
    doc.AppendParagraph("Launched unified cross-platform Office workstation with live OOXML editing.");
    doc.AppendParagraph("Completed high-throughput streaming workbook verification for 100k+ rows.");
    if (auto* w = doc.Word()) {
      w->header_text = "Quarterly Business Report";
      w->footer_text = "Confidential";
      w->show_page_numbers = true;
    }
    return doc;
  }
  if (template_id == "budget_sheet") {
    OfficeDocument doc = OfficeDocument::CreateWorkbook("Q4 Budget Planner");
    if (auto* wb = doc.WorkbookData(); wb && !wb->sheets.empty()) {
      auto& ws = wb->sheets[0];
      ws.name = "Budget";
      ws.SetCellInput(1, 1, "Category");
      ws.SetCellInput(1, 2, "Planned");
      ws.SetCellInput(1, 3, "Actual");
      ws.SetCellInput(1, 4, "Variance");
      ws.SetCellInput(2, 1, "Engineering"); ws.SetCellInput(2, 2, "180000"); ws.SetCellInput(2, 3, "172500"); ws.SetCellInput(2, 4, "=B2-C2");
      ws.SetCellInput(3, 1, "Design"); ws.SetCellInput(3, 2, "65000"); ws.SetCellInput(3, 3, "62000"); ws.SetCellInput(3, 4, "=B3-C3");
      ws.SetCellInput(4, 1, "Marketing"); ws.SetCellInput(4, 2, "95000"); ws.SetCellInput(4, 3, "91000"); ws.SetCellInput(4, 4, "=B4-C4");
      ws.SetCellInput(5, 1, "Total"); ws.SetCellInput(5, 2, "=SUM(B2:B4)"); ws.SetCellInput(5, 3, "=SUM(C2:C4)"); ws.SetCellInput(5, 4, "=SUM(D2:D4)");
      wb->RecalculateFormulas();
    }
    return doc;
  }
  if (template_id == "pitch_deck") {
    OfficeDocument doc = OfficeDocument::CreatePresentation("Product Pitch Deck");
    doc.AddSlide("Problem & Opportunity", "Modern teams need fast, native, zero-GPL OOXML document workflows.");
    doc.AddSlide("Product Architecture", "Native C++20 rendering for Word, Excel, and PowerPoint on HuxerUI.");
    doc.AddSlide("Roadmap & Next Steps", "Q1: Core suite launch\nQ2: Cloud collaboration\nQ3: AI Agent integration");
    if (auto* pres = doc.PresentationData()) {
      pres->theme_id = "office_blue";
      pres->master.logo_text = "HUXERUI";
      pres->master.footer_text = "Product Pitch Deck";
    }
    return doc;
  }
  return OfficeDocument::CreateWord("Untitled Document");
}

std::string OfficeController::SearchQuery() const { (void)state_->ObserveUi(); return state_->search_query; }

SearchOptions OfficeController::ActiveSearchOptions() const { (void)state_->ObserveUi(); return state_->search_opts; }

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

bool OfficeController::ReplaceCurrentSearchMatch(std::string_view replacement) const {
  if (!state_->doc || state_->search_query.empty() || state_->search_matches.empty()) return false;
  const std::size_t idx = std::min(state_->active_match, state_->search_matches.size() - 1);
  const SearchMatch match = state_->search_matches[idx];
  const std::string query = state_->search_query;
  const SearchOptions sopts = state_->search_opts;

  auto replace_first_in_runs = [&](std::vector<OfficeRun>& runs) -> bool {
    std::string plain;
    for (const auto& r : runs) {
      if (!r.is_deletion && !r.hidden) plain += r.text;
    }
    std::string updated = plain;
    if (!internal::ReplaceFirstMatch(updated, query, replacement, sopts)) return false;
    OfficeParagraph tmp;
    tmp.runs = std::move(runs);
    ApplyDeltaEditPreservingRuns(tmp, updated);
    runs = std::move(tmp.runs);
    return true;
  };

  state_->PushUndoAndDetach();
  bool changed = false;
  if (WordDocument* w = state_->doc->Word()) {
    if (match.block_index < w->blocks.size()) {
      auto& blk = w->blocks[match.block_index];
      if (blk.kind == BlockKind::Paragraph) {
        changed = replace_first_in_runs(blk.paragraph.runs);
      } else if (blk.kind == BlockKind::Table) {
        for (auto& row : blk.table.rows) {
          for (auto& cell : row.cells) {
            for (auto& p : cell.paragraphs) {
              if (replace_first_in_runs(p.runs)) { changed = true; break; }
            }
            if (changed) break;
          }
          if (changed) break;
        }
      }
    }
  } else if (Workbook* wb = state_->doc->WorkbookData()) {
    if (match.sheet_index < wb->sheets.size()) {
      auto& sh = wb->sheets[match.sheet_index];
      if (OfficeCell* cell = sh.MutableCellAt(match.row, match.col); cell && cell->formula.empty()) {
        if (internal::ReplaceFirstMatch(cell->raw_value, query, replacement, sopts)) {
          cell->formatted_value = cell->raw_value;
          sh.RecalculateFormulas();
          changed = true;
        }
      }
    }
  } else if (Presentation* pr = state_->doc->PresentationData()) {
    if (match.slide_index < pr->slides.size()) {
      auto& sl = pr->slides[match.slide_index];
      if (internal::ReplaceFirstMatch(sl.title, query, replacement, sopts)) {
        changed = true;
      } else {
        for (auto& el : sl.elements) {
          for (auto& p : el.paragraphs) {
            if (replace_first_in_runs(p.runs)) { changed = true; break; }
          }
          if (changed) break;
        }
      }
    }
  }
  if (!changed) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->RefreshSearch();
  if (!state_->search_matches.empty()) {
    state_->active_match = std::min(idx, state_->search_matches.size() - 1);
    state_->ApplySearchFocus();
  }
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::ReplaceAll(std::string_view find_text, std::string_view replacement,
                                         SearchOptions options) const {
  if (!state_->doc || find_text.empty()) return 0;
  state_->PushUndoAndDetach();
  std::size_t replaced = 0;
  auto replace_all_in_runs = [&](std::vector<OfficeRun>& runs) -> std::size_t {
    std::string plain;
    for (const auto& r : runs) {
      if (!r.is_deletion && !r.hidden) plain += r.text;
    }
    std::string updated = plain;
    const std::size_t n = internal::ReplaceAllMatches(updated, find_text, replacement, options);
    if (n == 0) return 0;
    OfficeParagraph tmp;
    tmp.runs = std::move(runs);
    ApplyDeltaEditPreservingRuns(tmp, updated);
    runs = std::move(tmp.runs);
    return n;
  };
  if (WordDocument* w = state_->doc->Word()) {
    for (auto& blk : w->blocks) {
      if (blk.kind == BlockKind::Paragraph) {
        replaced += replace_all_in_runs(blk.paragraph.runs);
      } else if (blk.kind == BlockKind::Table) {
        for (auto& row : blk.table.rows) {
          for (auto& cell : row.cells) {
            for (auto& p : cell.paragraphs) {
              replaced += replace_all_in_runs(p.runs);
            }
          }
        }
      } else if (blk.kind == BlockKind::TextBox) {
        for (auto& p : blk.textbox_paragraphs) {
          replaced += replace_all_in_runs(p.runs);
        }
      }
    }
  } else if (Workbook* wb = state_->doc->WorkbookData()) {
    for (auto& sh : wb->sheets) {
      bool sheet_changed = false;
      for (auto& row : sh.rows) {
        for (auto& cell : row.cells) {
          if (!cell.formula.empty()) continue;
          const std::size_t n = internal::ReplaceAllMatches(cell.raw_value, find_text, replacement, options);
          if (n > 0) {
            cell.formatted_value = cell.raw_value;
            replaced += n;
            sheet_changed = true;
          }
        }
      }
      if (sheet_changed) sh.RecalculateFormulas();
    }
  } else if (Presentation* pr = state_->doc->PresentationData()) {
    for (auto& sl : pr->slides) {
      replaced += internal::ReplaceAllMatches(sl.title, find_text, replacement, options);
      for (auto& el : sl.elements) {
        for (auto& p : el.paragraphs) {
          replaced += replace_all_in_runs(p.runs);
        }
      }
    }
  }
  if (replaced == 0) {
    state_->RollbackUndoDetach();
    return 0;
  }
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return replaced;
}

std::string OfficeController::CopySelectionText() const {
  if (!state_->doc) return {};
  if (const WordDocument* w = state_->doc->Word()) {
    state_->rich_clipboard_lines.clear();
    state_->rich_clipboard_plain.clear();
    if (state_->word_selection.in_table_cell && state_->word_selection.HasRange() &&
        state_->word_selection.anchor_block == state_->word_selection.focus_block &&
        state_->word_selection.focus_block < w->blocks.size() &&
        w->blocks[state_->word_selection.focus_block].kind == BlockKind::Table) {
      const auto& tbl = w->blocks[state_->word_selection.focus_block].table;
      const auto [sr, sc, su] = state_->word_selection.OrderedTableStart();
      const auto [er, ec, eu] = state_->word_selection.OrderedTableEnd();
      if (sr == er && sc == ec && sr < tbl.rows.size() && sc < tbl.rows[sr].cells.size()) {
        const auto& cell = tbl.rows[sr].cells[sc];
        const std::string full = cell.PlainText();
        const std::size_t b0 = Utf16OffsetToUtf8Byte(full, su);
        const std::size_t b1 = Utf16OffsetToUtf8Byte(full, eu);
        if (b1 > b0) {
          std::size_t cur_u16 = 0;
          for (const auto& cp : cell.paragraphs) {
            const std::size_t plen = Utf8ToUtf16Len(cp.PlainText());
            const std::size_t pend = cur_u16 + plen;
            if (eu > cur_u16 && su < pend) {
              const std::size_t ls = (su > cur_u16) ? (su - cur_u16) : 0;
              const std::size_t le = std::min(eu, pend) - cur_u16;
              state_->rich_clipboard_lines.push_back(ExtractRunsUtf16Slice(cp, ls, le));
            }
            cur_u16 = pend + 1;
          }
          state_->rich_clipboard_plain = full.substr(b0, b1 - b0);
          return state_->rich_clipboard_plain;
        }
      } else {
        std::string out;
        for (std::size_t r = sr; r <= er && r < tbl.rows.size(); ++r) {
          if (r > sr) out += '\n';
          const std::size_t cs = (r == sr) ? sc : 0;
          const std::size_t ce = (r == er) ? ec : (tbl.rows[r].cells.empty() ? 0 : tbl.rows[r].cells.size() - 1);
          for (std::size_t c = cs; c <= ce && c < tbl.rows[r].cells.size(); ++c) {
            if (c > cs) out += '\t';
            const std::string full = tbl.rows[r].cells[c].PlainText();
            const std::size_t b0 = (r == sr && c == sc) ? Utf16OffsetToUtf8Byte(full, su) : 0;
            const std::size_t b1 = (r == er && c == ec) ? Utf16OffsetToUtf8Byte(full, eu) : full.size();
            if (b1 > b0) out.append(full, b0, b1 - b0);
          }
        }
        if (!out.empty()) return out;
      }
    }
    if (state_->word_selection.HasRange()) {
      const auto [sb, so] = state_->word_selection.OrderedStart();
      const auto [eb, eo] = state_->word_selection.OrderedEnd();
      if (sb == eb && sb < w->blocks.size() && w->blocks[sb].kind == BlockKind::Paragraph) {
        const std::string full = w->blocks[sb].paragraph.PlainText();
        const std::size_t b0 = Utf16OffsetToUtf8Byte(full, so);
        const std::size_t b1 = Utf16OffsetToUtf8Byte(full, eo);
        if (b1 > b0) {
          state_->rich_clipboard_lines.push_back(ExtractRunsUtf16Slice(w->blocks[sb].paragraph, so, eo));
          state_->rich_clipboard_plain = full.substr(b0, b1 - b0);
          return state_->rich_clipboard_plain;
        }
      } else if (sb < eb && sb < w->blocks.size()) {
        std::string out;
        for (std::size_t bi = sb; bi <= eb && bi < w->blocks.size(); ++bi) {
          if (w->blocks[bi].kind == BlockKind::Paragraph) {
            if (!out.empty()) out += '\n';
            const std::string full = w->blocks[bi].paragraph.PlainText();
            const std::size_t u0 = (bi == sb) ? so : 0;
            const std::size_t u1 = (bi == eb) ? eo : Utf8ToUtf16Len(full);
            const std::size_t b0 = Utf16OffsetToUtf8Byte(full, u0);
            const std::size_t b1 = Utf16OffsetToUtf8Byte(full, u1);
            if (b1 > b0) out.append(full, b0, b1 - b0);
            state_->rich_clipboard_lines.push_back(ExtractRunsUtf16Slice(w->blocks[bi].paragraph, u0, u1));
          } else if (w->blocks[bi].kind == BlockKind::Table) {
            for (const auto& row : w->blocks[bi].table.rows) {
              if (!out.empty()) out += '\n';
              for (std::size_t ci = 0; ci < row.cells.size(); ++ci) {
                if (ci > 0) out += '\t';
                out += row.cells[ci].PlainText();
              }
            }
          }
        }
        if (!out.empty()) {
          state_->rich_clipboard_plain = out;
          return out;
        }
      }
    }
    if (state_->selected_block < w->blocks.size()) {
      const auto& blk = w->blocks[state_->selected_block];
      if (blk.kind == BlockKind::Paragraph) {
        return blk.paragraph.PlainText();
      }
      if (blk.kind == BlockKind::Table && state_->selected_table_row < blk.table.rows.size() &&
          state_->selected_table_col < blk.table.rows[state_->selected_table_row].cells.size()) {
        return blk.table.rows[state_->selected_table_row].cells[state_->selected_table_col].PlainText();
      }
    }
  } else if (const Workbook* wb = state_->doc->WorkbookData()) {
    if (state_->active_sheet < wb->sheets.size()) {
      const auto& sh = wb->sheets[state_->active_sheet];
      const CellSelection sel = state_->active_cell;
      const std::uint32_t r0 = std::min(sel.anchor_row, sel.end_row);
      const std::uint32_t r1 = std::max(sel.anchor_row, sel.end_row);
      const std::uint32_t c0 = std::min(sel.anchor_col, sel.end_col);
      const std::uint32_t c1 = std::max(sel.anchor_col, sel.end_col);
      if (r0 == r1 && c0 == c1) {
        const OfficeCell* c = sh.CellAt(r0, c0);
        return c ? c->FormulaBarText() : std::string{};
      }
      std::string tsv;
      for (std::uint32_t r = r0; r <= r1; ++r) {
        if (r > r0) tsv += '\n';
        for (std::uint32_t c = c0; c <= c1; ++c) {
          if (c > c0) tsv += '\t';
          if (const OfficeCell* cell = sh.CellAt(r, c)) tsv += cell->DisplayText();
        }
      }
      return tsv;
    }
  } else if (const Presentation* pr = state_->doc->PresentationData()) {
    if (state_->active_slide < pr->slides.size()) {
      return pr->slides[state_->active_slide].title;
    }
  }
  return {};
}

std::string OfficeController::CutSelectionText() const {
  std::string copied = CopySelectionText();
  if (!state_->doc || copied.empty()) return copied;
  if (const WordDocument* w = state_->doc->Word()) {
    if (state_->word_selection.in_table_cell && state_->word_selection.HasRange() &&
        state_->word_selection.anchor_block == state_->word_selection.focus_block &&
        state_->word_selection.focus_block < w->blocks.size() &&
        w->blocks[state_->word_selection.focus_block].kind == BlockKind::Table) {
      const auto& tbl = w->blocks[state_->word_selection.focus_block].table;
      const auto [sr, sc, su] = state_->word_selection.OrderedTableStart();
      const auto [er, ec, eu] = state_->word_selection.OrderedTableEnd();
      if (sr == er && sc == ec && sr < tbl.rows.size() && sc < tbl.rows[sr].cells.size()) {
        const std::string full = tbl.rows[sr].cells[sc].PlainText();
        const std::size_t b0 = Utf16OffsetToUtf8Byte(full, su);
        const std::size_t b1 = Utf16OffsetToUtf8Byte(full, eu);
        if (b1 > b0) return full.substr(b0, b1 - b0);
      } else {
        std::string out;
        for (std::size_t r = sr; r <= er && r < tbl.rows.size(); ++r) {
          if (r > sr) out += '\n';
          const std::size_t cs = (r == sr) ? sc : 0;
          const std::size_t ce = (r == er) ? ec : (tbl.rows[r].cells.empty() ? 0 : tbl.rows[r].cells.size() - 1);
          for (std::size_t c = cs; c <= ce && c < tbl.rows[r].cells.size(); ++c) {
            if (c > cs) out += '\t';
            const std::string full = tbl.rows[r].cells[c].PlainText();
            const std::size_t b0 = (r == sr && c == sc) ? Utf16OffsetToUtf8Byte(full, su) : 0;
            const std::size_t b1 = (r == er && c == ec) ? Utf16OffsetToUtf8Byte(full, eu) : full.size();
            if (b1 > b0) out.append(full, b0, b1 - b0);
          }
        }
        if (!out.empty()) return out;
      }
    }
    if (state_->word_selection.HasRange()) {
      ReplaceWordSelection("");
      return copied;
    }
    if (state_->selected_block < w->blocks.size()) {
      const auto& blk = w->blocks[state_->selected_block];
      if (blk.kind == BlockKind::Paragraph) {
        EditParagraphText(state_->selected_block, {});
      } else if (blk.kind == BlockKind::Table) {
        EditTableCellText(state_->selected_block, state_->selected_table_row, state_->selected_table_col, {});
      }
    }
  } else if (state_->doc->WorkbookData()) {
    ClearActiveCell();
  }
  return copied;
}

bool OfficeController::PasteTextAtSelection(std::string_view text) const {
  if (!state_->doc || text.empty()) return false;
  if (const WordDocument* w = state_->doc->Word()) {
    if (state_->selected_block < w->blocks.size()) {
      const auto& blk = w->blocks[state_->selected_block];
      if (blk.kind == BlockKind::Paragraph) {
        return ReplaceWordSelection(text);
      }
      if (blk.kind == BlockKind::Table) {
        const auto [sr, sc, su] = state_->word_selection.in_table_cell
                                      ? state_->word_selection.OrderedTableStart()
                                      : std::make_tuple(state_->selected_table_row, state_->selected_table_col, std::size_t{0});
        const auto [er, ec, eu] = state_->word_selection.in_table_cell
                                      ? state_->word_selection.OrderedTableEnd()
                                      : std::make_tuple(state_->selected_table_row, state_->selected_table_col, std::size_t{0});
        if (sr == er && sc == ec) {
          return ReplaceTableCellRange(state_->selected_block, sr, sc, su, eu, text);
        }
        return EditTableCellText(state_->selected_block, state_->selected_table_row,
                                 state_->selected_table_col, std::string(text));
      }
    }
    return false;
  }
  if (state_->doc->WorkbookData()) {
    const bool is_tsv = (text.find('\t') != std::string_view::npos || text.find('\n') != std::string_view::npos);
    if (!is_tsv) {
      return CommitFormulaBar(text);
    }
    if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
    state_->PushUndoAndDetach();
    auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
    const std::uint32_t base_r = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
    const std::uint32_t base_c = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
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
        ws.SetCellInput(base_r + row_off, base_c + col_off, val);
        max_r = std::max(max_r, base_r + row_off);
        max_c = std::max(max_c, base_c + col_off);
        if (tb == std::string_view::npos) break;
        cp = tb + 1;
        ++col_off;
      }
      if (nl == std::string_view::npos) break;
      lp = nl + 1;
      ++row_off;
    }
    ws.RecalculateFormulas();
    state_->active_cell = CellSelection{base_r, base_c, max_r, max_c};
    state_->dirty = true;
    state_->RefreshSearch();
    state_->NotifyDocChanged();
    return true;
  }
  if (state_->doc->PresentationData()) {
    return EditActiveSlideBody(std::string(text));
  }
  return false;
}

bool OfficeController::HasRichClipboard() const {
  (void)state_->ObserveUi();
  return !state_->rich_clipboard_lines.empty();
}

bool OfficeController::PasteRichAtSelection(std::string_view fallback_plain_text, bool plain_only) const {
  if (!state_->doc) return false;
  const bool use_rich = !plain_only && state_->doc->Word() != nullptr &&
                        !state_->rich_clipboard_lines.empty() &&
                        (fallback_plain_text.empty() || fallback_plain_text == state_->rich_clipboard_plain);
  if (!use_rich) {
    return PasteTextAtSelection(fallback_plain_text);
  }
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size()) return false;
  const auto lines = state_->rich_clipboard_lines;

  if (cur_blocks[state_->selected_block].kind == BlockKind::Paragraph) {
    // Replace active range first so we have a clean insertion point
    if (state_->word_selection.HasRange()) {
      ReplaceWordSelection("");
    }
    const auto [sb, so] = state_->word_selection.OrderedStart();
    if (sb >= state_->doc->Word()->blocks.size() || state_->doc->Word()->blocks[sb].kind != BlockKind::Paragraph) {
      return false;
    }
    state_->PushUndoAndDetach();
    auto& blocks = state_->doc->Word()->blocks;
    auto& p0 = blocks[sb].paragraph;
    const std::string plain = p0.PlainText();
    const std::size_t b_split = Utf16OffsetToUtf8Byte(plain, so);
    std::vector<OfficeRun> prefix, suffix;
    std::size_t pos = 0;
    for (const auto& r : p0.runs) {
      if (r.is_deletion || r.hidden) { prefix.push_back(r); continue; }
      const std::size_t r_end = pos + r.text.size();
      if (r_end <= b_split) {
        prefix.push_back(r);
      } else if (pos >= b_split) {
        suffix.push_back(r);
      } else {
        OfficeRun l = r; l.text = r.text.substr(0, b_split - pos); prefix.push_back(std::move(l));
        OfficeRun rr = r; rr.text = r.text.substr(b_split - pos); suffix.push_back(std::move(rr));
      }
      pos = r_end;
    }
    std::size_t final_blk = sb;
    std::size_t final_u16 = so;
    if (lines.size() == 1) {
      std::size_t added = 0;
      for (const auto& rr : lines[0]) {
        added += Utf8ToUtf16Len(rr.text);
        prefix.push_back(rr);
      }
      for (auto& sr : suffix) prefix.push_back(std::move(sr));
      p0.runs = std::move(prefix);
      CoalesceRuns(p0.runs);
      final_u16 = std::min(so, Utf8ToUtf16Len(plain)) + added;
    } else {
      for (const auto& rr : lines[0]) prefix.push_back(rr);
      p0.runs = std::move(prefix);
      CoalesceRuns(p0.runs);
      const OfficeParagraph tmpl = p0;
      for (std::size_t li = 1; li < lines.size(); ++li) {
        OfficeParagraph np;
        np.align = tmpl.align;
        np.indent_left_pt = tmpl.indent_left_pt;
        np.line_spacing = tmpl.line_spacing;
        np.runs = lines[li];
        std::size_t line_u16 = 0;
        for (const auto& rr : np.runs) line_u16 += Utf8ToUtf16Len(rr.text);
        if (li + 1 == lines.size()) {
          for (auto& sr : suffix) np.runs.push_back(std::move(sr));
          final_u16 = line_u16;
        }
        CoalesceRuns(np.runs);
        blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(sb + li),
                      DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(np)});
      }
      final_blk = sb + lines.size() - 1;
    }
    state_->selected_block = final_blk;
    state_->word_selection = WordSelection{final_blk, final_u16, final_u16, final_blk, final_u16, final_blk, final_u16};
    state_->dirty = true;
    state_->RefreshSearch();
    state_->NotifyDocChanged();
    return true;
  }

  if (cur_blocks[state_->selected_block].kind == BlockKind::Table) {
    const std::size_t r = state_->word_selection.in_table_cell ? state_->word_selection.focus_row : state_->selected_table_row;
    const std::size_t c = state_->word_selection.in_table_cell ? state_->word_selection.focus_col : state_->selected_table_col;
    const std::size_t su = state_->word_selection.in_table_cell ? std::get<2>(state_->word_selection.OrderedTableStart()) : 0;
    const std::size_t eu = state_->word_selection.in_table_cell ? std::get<2>(state_->word_selection.OrderedTableEnd()) : 0;
    if (eu > su) {
      ReplaceTableCellRange(state_->selected_block, r, c, su, eu, "");
    }
    state_->PushUndoAndDetach();
    auto& cell = state_->doc->Word()->blocks[state_->selected_block].table.rows[r].cells[c];
    if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();
    std::size_t target_p = 0;
    std::size_t local_u16 = su;
    {
      std::size_t cur_u16 = 0;
      for (std::size_t pi = 0; pi < cell.paragraphs.size(); ++pi) {
        const std::size_t plen = Utf8ToUtf16Len(cell.paragraphs[pi].PlainText());
        if (su <= cur_u16 + plen || pi + 1 == cell.paragraphs.size()) {
          target_p = pi;
          local_u16 = std::min(su > cur_u16 ? su - cur_u16 : 0, plen);
          break;
        }
        cur_u16 += plen + 1;
      }
    }
    auto& p0 = cell.paragraphs[target_p];
    const std::string plain = p0.PlainText();
    const std::size_t b_split = Utf16OffsetToUtf8Byte(plain, local_u16);
    std::vector<OfficeRun> prefix, suffix;
    std::size_t pos = 0;
    for (const auto& run : p0.runs) {
      if (run.is_deletion || run.hidden) { prefix.push_back(run); continue; }
      const std::size_t r_end = pos + run.text.size();
      if (r_end <= b_split) prefix.push_back(run);
      else if (pos >= b_split) suffix.push_back(run);
      else {
        OfficeRun l = run; l.text = run.text.substr(0, b_split - pos); prefix.push_back(std::move(l));
        OfficeRun rr = run; rr.text = run.text.substr(b_split - pos); suffix.push_back(std::move(rr));
      }
      pos = r_end;
    }
    std::size_t added_total = 0;
    for (std::size_t li = 0; li < lines.size(); ++li) {
      if (li > 0) added_total += 1;
      for (const auto& rr : lines[li]) added_total += Utf8ToUtf16Len(rr.text);
    }
    if (lines.size() == 1) {
      for (const auto& rr : lines[0]) prefix.push_back(rr);
      for (auto& sr : suffix) prefix.push_back(std::move(sr));
      p0.runs = std::move(prefix);
      CoalesceRuns(p0.runs);
    } else {
      for (const auto& rr : lines[0]) prefix.push_back(rr);
      p0.runs = std::move(prefix);
      CoalesceRuns(p0.runs);
      for (std::size_t li = 1; li < lines.size(); ++li) {
        OfficeParagraph np;
        np.align = cell.align;
        np.runs = lines[li];
        if (li + 1 == lines.size()) {
          for (auto& sr : suffix) np.runs.push_back(std::move(sr));
        }
        CoalesceRuns(np.runs);
        cell.paragraphs.insert(cell.paragraphs.begin() + static_cast<std::ptrdiff_t>(target_p + li), std::move(np));
      }
    }
    const std::size_t final_u16 = su + added_total;
    state_->word_selection = WordSelection{
        .block_index = state_->selected_block, .utf16_start = final_u16, .utf16_end = final_u16,
        .anchor_block = state_->selected_block, .anchor_utf16 = final_u16,
        .focus_block = state_->selected_block, .focus_utf16 = final_u16,
        .in_table_cell = true, .anchor_row = r, .anchor_col = c, .focus_row = r, .focus_col = c,
    };
    state_->dirty = true;
    state_->RefreshSearch();
    state_->NotifyDocChanged();
    return true;
  }
  return PasteTextAtSelection(fallback_plain_text);
}


OfficeController UseOfficeController(const std::source_location& location) {
  auto meta_rev = UseState<MetaRev>(MetaRev{0}, location);
  auto doc_rev = UseState<DocRev>(DocRev{0}, location);
  auto ui_rev = UseState<UiRev>(UiRev{0}, location);
  auto holder = UseState<OfficeController>(OfficeController{}, location);
  OfficeController ctrl = holder;
  if (!ctrl.state_->ui_rev_state.has_value()) {
    ctrl.state_->meta_rev_state = meta_rev;
    ctrl.state_->doc_rev_state = doc_rev;
    ctrl.state_->ui_rev_state = ui_rev;
  }
  return ctrl;
}

} // namespace huxerui::office
