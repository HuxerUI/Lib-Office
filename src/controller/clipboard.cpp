#include "controller/clipboard.h"

#include "spreadsheet/cell_value.h"
#include "controller/controller_impl.h"
#include "editor/rich_text.h"
#include "core/text_util.h"

namespace huxerui::office {

using internal::CoalesceRuns;
using internal::Utf16OffsetToUtf8Byte;
using internal::Utf8ToUtf16Len;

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
    auto& clip = *impl_->clipboard.sheet_range;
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
    impl_->clipboard.rich_lines.clear();
    impl_->clipboard.plain.clear();
    for (auto i = first; i <= last; ++i) {
      if (i != first) impl_->clipboard.plain += '\n';
      const auto& p = (*paragraphs)[i];
      auto runs = ExtractRunsUtf16Slice(p, i == first ? start : 0, i == last ? end : Utf8ToUtf16Len(p.PlainText()));
      for (const auto& run : runs) impl_->clipboard.plain += run.text;
      impl_->clipboard.rich_lines.push_back(std::move(runs));
    }
    return impl_->clipboard.plain;
  }
  if (const WordDocument* w = impl_->doc->AsWord()) {
    impl_->clipboard.rich_lines.clear();
    impl_->clipboard.plain.clear();
    if (impl_->word_selection.HasRange()) {
      auto content = ReadWordRange(*w, impl_->word_selection);
      impl_->clipboard.rich_lines = std::move(content.lines);
      impl_->clipboard.plain = std::move(content.plain);
      return impl_->clipboard.plain;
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

      auto& clip = *impl_->clipboard.sheet_range;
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
  if (impl_->doc && impl_->doc->AsWorkbook()) return impl_->clipboard.sheet_range->has_rich_text;
  return !impl_->clipboard.rich_lines.empty();
}

bool OfficeController::PasteRichAtSelection(std::string_view fallback_plain_text, bool plain_only) const {
  if (!impl_->doc) return false;
  if (!plain_only && impl_->doc->AsWorkbook() && impl_->clipboard.sheet_range->Matches(fallback_plain_text)) {
    if (impl_->cell_edit) {
      const auto& clip = *impl_->clipboard.sheet_range;
      if (clip.has_rich_text && clip.row_count == 1 && clip.col_count == 1 && clip.cells.front().front()) {
        return ReplaceCellSelection(*this, clip.plain_tsv, clip.cells.front().front()->rich_runs);
      }
      return PasteTextAtSelection(clip.plain_tsv);
    }
    return impl_->PasteCopiedSheetRange(std::nullopt);
  }
  const bool use_rich = !plain_only && (impl_->doc->AsWord() || impl_->slide_edit) &&
                        impl_->clipboard.MatchesRichText(fallback_plain_text);
  if (!use_rich) {
    return PasteTextAtSelection(fallback_plain_text);
  }
  if (impl_->slide_edit) {
    return internal::ControllerAccess::ReplaceSlideText(*this, impl_->slide_edit->selection.Range(),
                                                        impl_->clipboard.plain, false, false, true);
  }
  return internal::ControllerAccess::ReplaceWordRange(*this, impl_->word_selection, impl_->clipboard.plain, true);
}

bool OfficeController::CopyFormatFromSelection() const {
  if (!impl_->doc) return false;
  if (const WordDocument* w = impl_->doc->AsWord()) {
    if (impl_->selected_block >= w->blocks.size()) return false;
    const auto& blk = w->blocks[impl_->selected_block];
    if (blk.kind != BlockKind::Paragraph && blk.kind != BlockKind::Table) return false;
    const OfficeRun r = Word().ActiveRunStyle();
    const bool is_para = (blk.kind == BlockKind::Paragraph);
    impl_->clipboard.format = {
        .valid = true,
        .bold = r.bold,
        .italic = r.italic,
        .underline = r.underline,
        .strikethrough = r.strikethrough,
        .font_family = r.font_family,
        .font_size_pt = r.font_size_pt,
        .color_rgb = r.color_rgb,
        .highlight = r.highlight,
        .shading_rgb = is_para ? blk.paragraph.shading_rgb : std::string{},
        .align = is_para ? blk.paragraph.align : ParagraphAlign::Default,
        .line_spacing = is_para ? blk.paragraph.line_spacing : 1.15,
        .line_height = is_para ? blk.paragraph.line_height : ParagraphLineHeight{},
    };
    impl_->NotifyUiChanged();
    return true;
  }
  if (const Workbook* wb = impl_->doc->AsWorkbook()) {
    if (impl_->active_sheet >= wb->sheets.size()) return false;
    const OfficeCell* c = wb->sheets[impl_->active_sheet].CellAt(
        impl_->active_cell.anchor_row, impl_->active_cell.anchor_col);
    impl_->clipboard.format = {
        .valid = true,
        .bold = c ? c->bold : false,
        .italic = c ? c->italic : false,
        .underline = c ? c->underline : false,
        .font_family = c ? c->font_family : std::string{},
        .font_size_pt = c ? c->font_size_pt : std::nullopt,
        .color_rgb = c ? c->text_rgb : std::string{},
        .shading_rgb = c ? c->fill_rgb : std::string{},
        .align = c ? c->align : ParagraphAlign::Default,
    };
    impl_->NotifyUiChanged();
    return true;
  }
  return false;
}

bool OfficeController::ApplyCopiedFormatToSelection() const {
  if (!impl_->doc || !impl_->clipboard.format.valid) return false;
  const auto& f = impl_->clipboard.format;
  if (impl_->doc->AsWord()) {
    return impl_->ApplyCopiedWordFormat();
  }
  if (impl_->doc->AsWorkbook()) {
    if (impl_->active_sheet >= impl_->doc->AsWorkbook()->sheets.size()) return false;
    impl_->PushUndoAndDetach();
    auto& ws = impl_->doc->AsWorkbook()->sheets[impl_->active_sheet];
    const std::uint32_t r0 = std::min(impl_->active_cell.anchor_row, impl_->active_cell.end_row);
    const std::uint32_t r1 = std::max(impl_->active_cell.anchor_row, impl_->active_cell.end_row);
    const std::uint32_t c0 = std::min(impl_->active_cell.anchor_col, impl_->active_cell.end_col);
    const std::uint32_t c1 = std::max(impl_->active_cell.anchor_col, impl_->active_cell.end_col);
    for (std::uint32_t r = r0; r <= r1; ++r) {
      for (std::uint32_t c = c0; c <= c1; ++c) {
        if (OfficeCell* cell = ws.MutableCellAt(r, c)) {
          cell->bold = f.bold;
          cell->italic = f.italic;
          cell->underline = f.underline;
          cell->font_family = f.font_family;
          cell->font_size_pt = f.font_size_pt;
          cell->text_rgb = f.color_rgb;
          cell->fill_rgb = f.shading_rgb;
          cell->align = f.align;
        }
      }
    }
    impl_->NotifyDocChanged();
    return true;
  }
  return false;
}

bool OfficeController::HasCopiedFormat() const {
  (void)impl_->ObserveUi();
  return impl_->clipboard.format.valid;
}

} // namespace huxerui::office
