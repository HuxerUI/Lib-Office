#include "internal/controller_access.h"
#include "internal/controller_impl.h"
#include "internal/document_text.h"
#include "internal/text_util.h"
#include "internal/video.h"

#include <dtl/dtl.hpp>
#include <rapidcsv.h>

#include <cctype>
#include <cmath>
#include <cstdio>
#include <ctime>
#include <sstream>
#include <unordered_set>

namespace huxerui::office {

namespace strings = huxerui_office::strings;
using internal::DocumentText;

using internal::ApplyDeltaEditPreservingRuns;
using internal::CoalesceRuns;
using internal::Utf16OffsetToUtf8Byte;
using internal::Utf8ToUtf16Len;

namespace {

bool SameRunStyle(const OfficeRun& a, const OfficeRun& b) noexcept {
  return a.bold == b.bold && a.italic == b.italic && a.underline == b.underline &&
         a.strikethrough == b.strikethrough && a.superscript == b.superscript &&
         a.subscript == b.subscript && a.monospace == b.monospace && a.hidden == b.hidden &&
         a.font_family == b.font_family && a.font_size_pt == b.font_size_pt &&
         a.color_rgb == b.color_rgb && a.highlight == b.highlight &&
         a.hyperlink == b.hyperlink && a.is_insertion == b.is_insertion &&
         a.is_deletion == b.is_deletion && a.revision_author == b.revision_author &&
         a.merge_field == b.merge_field && a.dynamic_field == b.dynamic_field;
}

template <class Fn>
void MutateWordRangeRuns(OfficeParagraph& p, std::size_t u16_start, std::size_t u16_end, bool has_range, Fn&& fn) {
  if (p.runs.empty()) p.runs.push_back(OfficeRun{});
  const std::string plain = p.PlainText();
  if (!has_range || plain.empty()) {
    for (auto& r : p.runs) {
      if (!r.is_deletion && !r.hidden) fn(r);
    }
    CoalesceRuns(p.runs);
    return;
  }
  const std::size_t b_start = Utf16OffsetToUtf8Byte(plain, u16_start);
  const std::size_t b_end = Utf16OffsetToUtf8Byte(plain, u16_end);
  if (b_start >= b_end) {
    return;
  }
  std::vector<OfficeRun> next_runs;
  std::size_t pos = 0;
  for (const auto& r : p.runs) {
    if (r.is_deletion || r.hidden) {
      next_runs.push_back(r);
      continue;
    }
    const std::size_t r_start = pos;
    const std::size_t r_end = pos + r.text.size();
    pos = r_end;
    if (r_end <= b_start || r_start >= b_end) {
      next_runs.push_back(r);
      continue;
    }
    const std::size_t cut_l = (b_start > r_start) ? (b_start - r_start) : 0;
    const std::size_t cut_r = (b_end < r_end) ? (b_end - r_start) : r.text.size();
    if (cut_l > 0) {
      OfficeRun left = r;
      left.text = r.text.substr(0, cut_l);
      next_runs.push_back(std::move(left));
    }
    if (cut_r > cut_l) {
      OfficeRun mid = r;
      mid.text = r.text.substr(cut_l, cut_r - cut_l);
      fn(mid);
      next_runs.push_back(std::move(mid));
    }
    if (cut_r < r.text.size()) {
      OfficeRun right = r;
      right.text = r.text.substr(cut_r);
      next_runs.push_back(std::move(right));
    }
  }
  p.runs = std::move(next_runs);
  CoalesceRuns(p.runs);
}

template <class Fn>
void MutateWordRangeRuns(OfficeParagraph& p, const WordSelection& sel, std::size_t block_idx, Fn&& fn) {
  if (!sel.HasRange()) {
    MutateWordRangeRuns(p, 0, 0, false, std::forward<Fn>(fn));
    return;
  }
  const auto [sb, so] = sel.OrderedStart();
  const auto [eb, eo] = sel.OrderedEnd();
  if (block_idx < sb || block_idx > eb) return;
  const std::size_t u16_len = Utf8ToUtf16Len(p.PlainText());
  const std::size_t local_s = (block_idx == sb) ? std::min(so, u16_len) : 0;
  const std::size_t local_e = (block_idx == eb) ? std::min(eo, u16_len) : u16_len;
  MutateWordRangeRuns(p, local_s, local_e, true, std::forward<Fn>(fn));
}

template <class Fn>
void MutateTableCellUtf16Range(OfficeTableCell& cell, std::size_t u16_start, std::size_t u16_end,
                               bool has_range, Fn&& fn) {
  if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();
  if (!has_range || u16_start >= u16_end) {
    for (auto& p : cell.paragraphs) {
      MutateWordRangeRuns(p, 0, 0, false, fn);
    }
    return;
  }
  std::size_t cursor = 0;
  for (auto& p : cell.paragraphs) {
    const std::size_t plen = Utf8ToUtf16Len(p.PlainText());
    const std::size_t pend = cursor + plen;
    if (u16_end > cursor && u16_start < pend) {
      const std::size_t ls = (u16_start > cursor) ? (u16_start - cursor) : 0;
      const std::size_t le = std::min(u16_end, pend) - cursor;
      if (le > ls) {
        MutateWordRangeRuns(p, ls, le, true, fn);
      }
    }
    cursor = pend + 1;
  }
}

OfficeRun SampleRunAtParagraphOffset(const OfficeParagraph& p, std::size_t u16_probe) {
  if (p.runs.empty()) return OfficeRun{};
  const std::string plain = p.PlainText();
  const std::size_t probe = Utf16OffsetToUtf8Byte(plain, u16_probe);
  std::size_t pos = 0;
  const OfficeRun* last_visible = nullptr;
  for (const auto& r : p.runs) {
    if (r.is_deletion || r.hidden) continue;
    last_visible = &r;
    const std::size_t r_end = pos + r.text.size();
    if (probe < r_end) {
      return r;
    }
    pos = r_end;
  }
  return last_visible ? *last_visible : p.runs.back();
}

OfficeRun SampleRunInTableCell(const OfficeTableCell& cell, std::size_t u16_offset) {
  if (cell.paragraphs.empty()) return OfficeRun{};
  std::size_t cursor = 0;
  for (std::size_t pi = 0; pi < cell.paragraphs.size(); ++pi) {
    const std::size_t plen = Utf8ToUtf16Len(cell.paragraphs[pi].PlainText());
    if (u16_offset <= cursor + plen || pi + 1 == cell.paragraphs.size()) {
      const std::size_t local = (u16_offset > cursor) ? std::min(u16_offset - cursor, plen) : 0;
      return SampleRunAtParagraphOffset(cell.paragraphs[pi], local);
    }
    cursor += plen + 1;
  }
  return OfficeRun{};
}

template <class Fn>
bool MutateSelectedWordBlocks(WordDocument& w, const WordSelection& sel, std::size_t fallback_block, Fn&& fn) {
  if (sel.in_table_cell && sel.anchor_block == sel.focus_block &&
      sel.focus_block < w.blocks.size() && w.blocks[sel.focus_block].kind == BlockKind::Table) {
    auto& tbl = w.blocks[sel.focus_block].table;
    const auto [sr, sc, su] = sel.OrderedTableStart();
    const auto [er, ec, eu] = sel.OrderedTableEnd();
    bool touched = false;
    if (sr == er && sc == ec) {
      if (sr < tbl.rows.size() && sc < tbl.rows[sr].cells.size()) {
        MutateTableCellUtf16Range(tbl.rows[sr].cells[sc], su, eu, su < eu, fn);
        touched = true;
      }
      return touched;
    }
    for (std::size_t r = sr; r <= er && r < tbl.rows.size(); ++r) {
      const std::size_t c_start = (r == sr) ? sc : 0;
      const std::size_t c_end = (r == er) ? ec : (tbl.rows[r].cells.empty() ? 0 : tbl.rows[r].cells.size() - 1);
      for (std::size_t c = c_start; c <= c_end && c < tbl.rows[r].cells.size(); ++c) {
        auto& cell = tbl.rows[r].cells[c];
        const std::size_t clen = Utf8ToUtf16Len(cell.PlainText());
        const std::size_t ls = (r == sr && c == sc) ? std::min(su, clen) : 0;
        const std::size_t le = (r == er && c == ec) ? std::min(eu, clen) : clen;
        MutateTableCellUtf16Range(cell, ls, le, (r == sr && c == sc) || (r == er && c == ec), fn);
        touched = true;
      }
    }
    return touched;
  }
  if (sel.HasRange()) {
    const auto [sb, so] = sel.OrderedStart();
    const auto [eb, eo] = sel.OrderedEnd();
    bool touched = false;
    for (std::size_t bi = sb; bi <= eb && bi < w.blocks.size(); ++bi) {
      if (w.blocks[bi].kind == BlockKind::Paragraph) {
        MutateWordRangeRuns(w.blocks[bi].paragraph, sel, bi, fn);
        touched = true;
      } else if (w.blocks[bi].kind == BlockKind::TextBox) {
        OfficeTableCell tmp;
        tmp.paragraphs = std::move(w.blocks[bi].textbox_paragraphs);
        const std::size_t clen = Utf8ToUtf16Len(tmp.PlainText());
        const std::size_t ls = (bi == sb) ? std::min(so, clen) : 0;
        const std::size_t le = (bi == eb) ? std::min(eo, clen) : clen;
        MutateTableCellUtf16Range(tmp, ls, le, (bi == sb || bi == eb), fn);
        w.blocks[bi].textbox_paragraphs = std::move(tmp.paragraphs);
        touched = true;
      } else if (w.blocks[bi].kind == BlockKind::Table) {
        for (auto& row : w.blocks[bi].table.rows) {
          for (auto& cell : row.cells) {
            for (auto& p : cell.paragraphs) {
              MutateWordRangeRuns(p, 0, 0, false, fn);
              touched = true;
            }
          }
        }
      }
    }
    return touched;
  }
  if (fallback_block >= w.blocks.size()) return false;
  if (w.blocks[fallback_block].kind == BlockKind::Paragraph) {
    MutateWordRangeRuns(w.blocks[fallback_block].paragraph, 0, 0, false, fn);
    return true;
  }
  if (w.blocks[fallback_block].kind == BlockKind::TextBox) {
    OfficeTableCell tmp;
    tmp.paragraphs = std::move(w.blocks[fallback_block].textbox_paragraphs);
    MutateTableCellUtf16Range(tmp, 0, 0, false, fn);
    w.blocks[fallback_block].textbox_paragraphs = std::move(tmp.paragraphs);
    return true;
  }
  if (w.blocks[fallback_block].kind == BlockKind::Table) {
    auto& tbl = w.blocks[fallback_block].table;
    if (sel.focus_row < tbl.rows.size() && sel.focus_col < tbl.rows[sel.focus_row].cells.size()) {
      MutateTableCellUtf16Range(tbl.rows[sel.focus_row].cells[sel.focus_col], 0, 0, false, fn);
      return true;
    }
  }
  return false;
}

OfficeRun SampleRunAtWordSelection(const OfficeParagraph& p, const WordSelection& sel, std::size_t block_idx) {
  if (p.runs.empty()) return OfficeRun{};
  const auto [sb, so] = sel.OrderedStart();
  std::size_t u16_probe = 0;
  if (block_idx == sb) u16_probe = so;
  else if (block_idx == sel.block_index) u16_probe = sel.utf16_start;
  const std::string plain = p.PlainText();
  const std::size_t probe = Utf16OffsetToUtf8Byte(plain, u16_probe);
  std::size_t pos = 0;
  const OfficeRun* last_visible = nullptr;
  for (const auto& r : p.runs) {
    if (r.is_deletion || r.hidden) continue;
    last_visible = &r;
    const std::size_t r_end = pos + r.text.size();
    if (probe < r_end) {
      return r;
    }
    pos = r_end;
  }
  return last_visible ? *last_visible : p.runs.back();
}

struct RunPrefix {
  std::vector<OfficeRun> runs;
  OfficeRun caret_style;
};

RunPrefix BuildRunPrefix(const OfficeParagraph& paragraph, std::size_t byte_offset, BlockKind kind,
                         const std::optional<OfficeRun>& pending_style) {
  RunPrefix prefix;
  const OfficeRun* style = paragraph.runs.empty() ? nullptr : &paragraph.runs.front();
  if (kind != BlockKind::TextBox) {
    for (const auto& run : paragraph.runs) {
      if (!run.is_deletion && !run.hidden) {
        style = &run;
        break;
      }
    }
  }

  std::size_t pos = 0;
  for (const auto& run : paragraph.runs) {
    if (run.is_deletion || run.hidden) {
      prefix.runs.push_back(run);
      continue;
    }
    const auto end = pos + run.text.size();
    if (end <= byte_offset) {
      style = &run;
      prefix.runs.push_back(run);
    } else if (pos < byte_offset) {
      style = &run;
      prefix.runs.push_back(run);
      prefix.runs.back().text.resize(byte_offset - pos);
    }
    pos = end;
  }
  if (pending_style) style = &*pending_style;
  if (style) prefix.caret_style = *style;
  prefix.caret_style.text.clear();
  return prefix;
}

std::vector<OfficeRun> BuildRunSuffix(const OfficeParagraph& paragraph, std::size_t utf16_offset) {
  const auto byte_offset = Utf16OffsetToUtf8Byte(paragraph.PlainText(), utf16_offset);
  std::vector<OfficeRun> suffix;
  std::size_t pos = 0;
  for (const auto& run : paragraph.runs) {
    if (run.is_deletion || run.hidden) continue;
    const auto end = pos + run.text.size();
    if (pos >= byte_offset) {
      suffix.push_back(run);
    } else if (end > byte_offset) {
      suffix.push_back(run);
      suffix.back().text.erase(0, byte_offset - pos);
    }
    pos = end;
  }
  return suffix;
}

std::pair<std::size_t, std::size_t> LocateParagraph(const std::vector<OfficeParagraph>& paragraphs,
                                                   std::size_t utf16_offset) {
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    const auto length = Utf8ToUtf16Len(paragraphs[i].PlainText());
    if (utf16_offset <= length || i + 1 == paragraphs.size()) return {i, std::min(utf16_offset, length)};
    utf16_offset -= length + 1;
  }
  return {0, 0};
}

void ReplaceNestedRange(std::vector<OfficeParagraph>& paragraphs, BlockKind kind, std::size_t start,
                        std::size_t end, std::string_view replacement, const std::optional<OfficeRun>& pending_style) {
  if (paragraphs.empty()) paragraphs.emplace_back();
  const auto [first, from] = LocateParagraph(paragraphs, start);
  const auto [last, to] = LocateParagraph(paragraphs, end);
  const auto byte_offset = Utf16OffsetToUtf8Byte(paragraphs[first].PlainText(), from);
  auto [prefix, caret_style] = BuildRunPrefix(paragraphs[first], byte_offset, kind, pending_style);
  auto suffix = BuildRunSuffix(paragraphs[last], to);
  const auto lines = internal::SplitWordLines(replacement);

  const auto align = paragraphs[first].align;
  paragraphs.erase(paragraphs.begin() + static_cast<std::ptrdiff_t>(first + 1),
                   paragraphs.begin() + static_cast<std::ptrdiff_t>(last + 1));
  paragraphs.insert(paragraphs.begin() + static_cast<std::ptrdiff_t>(first + 1), lines.size() - 1, OfficeParagraph{});
  paragraphs[first].runs = std::move(prefix);
  for (std::size_t i = 0; i < lines.size(); ++i) {
    auto& paragraph = paragraphs[first + i];
    if (i > 0 && kind == BlockKind::Table) paragraph.align = align;
    if (!lines[i].empty()) {
      paragraph.runs.push_back(caret_style);
      paragraph.runs.back().text = lines[i];
    }
    if (i + 1 == lines.size()) {
      for (auto& run : suffix) paragraph.runs.push_back(std::move(run));
    }
    CoalesceRuns(paragraph.runs);
  }
}

} // namespace

namespace internal {

void CoalesceRuns(std::vector<OfficeRun>& runs) {
  std::vector<OfficeRun> out;
  out.reserve(runs.size());
  for (auto& r : runs) {
    if (r.text.empty()) continue;
    if (!out.empty() && SameRunStyle(out.back(), r)) {
      out.back().text += r.text;
    } else {
      out.push_back(std::move(r));
    }
  }
  if (out.empty()) {
    OfficeRun empty_run;
    if (!runs.empty()) {
      empty_run = runs.front();
      empty_run.text.clear();
    }
    out.push_back(std::move(empty_run));
  }
  runs = std::move(out);
}

void ApplyDeltaEditPreservingRuns(OfficeParagraph& p, std::string_view new_text) {
  if (p.runs.empty()) {
    p.runs.push_back(OfficeRun{.text = std::string(new_text)});
    return;
  }
  if (p.runs.size() == 1) {
    p.runs.front().text = std::string(new_text);
    return;
  }
  const std::string old_text = p.PlainText();
  if (old_text == new_text) return;

  // Find longest valid UTF-8 common prefix.
  std::size_t pref = 0;
  while (pref < old_text.size() && pref < new_text.size()) {
    const std::size_t len = Utf8CharLen(static_cast<unsigned char>(old_text[pref]));
    if (pref + len > old_text.size() || pref + len > new_text.size()) break;
    if (std::string_view(old_text).substr(pref, len) != new_text.substr(pref, len)) break;
    pref += len;
  }
  // Find longest valid UTF-8 common suffix after prefix.
  std::size_t old_suf = old_text.size();
  std::size_t new_suf = new_text.size();
  while (old_suf > pref && new_suf > pref) {
    std::size_t ob = old_suf - 1;
    while (ob > pref && (static_cast<unsigned char>(old_text[ob]) & 0xC0U) == 0x80U) --ob;
    std::size_t nb = new_suf - 1;
    while (nb > pref && (static_cast<unsigned char>(new_text[nb]) & 0xC0U) == 0x80U) --nb;
    const std::size_t olen = old_suf - ob;
    const std::size_t nlen = new_suf - nb;
    if (olen != nlen || std::string_view(old_text).substr(ob, olen) != new_text.substr(nb, nlen)) break;
    old_suf = ob;
    new_suf = nb;
  }

  const std::string_view inserted = new_text.substr(pref, new_suf - pref);
  std::vector<OfficeRun> next_runs;
  bool inserted_done = false;
  OfficeRun inherit_style = p.runs.front();
  for (const auto& r : p.runs) {
    if (!r.is_deletion && !r.hidden) { inherit_style = r; break; }
  }
  std::size_t pos = 0;
  for (const auto& r : p.runs) {
    if (r.is_deletion || r.hidden) {
      next_runs.push_back(r);
      continue;
    }
    const std::size_t r_start = pos;
    const std::size_t r_end = pos + r.text.size();
    pos = r_end;
    if (r_end < pref || (r_end == pref && old_suf > pref)) {
      inherit_style = r;
      next_runs.push_back(r);
      continue;
    }
    if (r_start >= old_suf) {
      if (!inserted_done && !inserted.empty()) {
        OfficeRun ins = inherit_style;
        ins.text = std::string(inserted);
        next_runs.push_back(std::move(ins));
        inserted_done = true;
      }
      next_runs.push_back(r);
      continue;
    }
    inherit_style = r;
    if (r_start < pref) {
      OfficeRun left = r;
      left.text = r.text.substr(0, pref - r_start);
      next_runs.push_back(std::move(left));
    }
    if (!inserted_done && !inserted.empty()) {
      OfficeRun ins = r;
      ins.text = std::string(inserted);
      next_runs.push_back(std::move(ins));
      inserted_done = true;
    }
    if (r_end > old_suf) {
      OfficeRun right = r;
      right.text = r.text.substr(old_suf - r_start);
      next_runs.push_back(std::move(right));
    }
  }
  if (!inserted_done && !inserted.empty()) {
    OfficeRun ins = inherit_style;
    ins.text = std::string(inserted);
    next_runs.push_back(std::move(ins));
  }
  p.runs = std::move(next_runs);
  CoalesceRuns(p.runs);
}

} // namespace internal

WordLayoutMode WordController::LayoutMode() const { (void)impl_->ObserveShell(); return impl_->word_mode; }

void WordController::SetLayoutMode(WordLayoutMode mode) const {
  if (impl_->word_mode != mode) { impl_->word_mode = mode; impl_->NotifyShellChanged(); }
}

bool WordController::ShowComments() const { (void)impl_->ObserveUi(); return impl_->show_comments; }

void WordController::SetShowComments(bool show) const {
  if (impl_->show_comments != show) { impl_->show_comments = show; impl_->NotifyUiChanged(); }
}

bool WordController::ShowTrackedChanges() const { (void)impl_->ObserveUi(); return impl_->show_tracked_changes; }

void WordController::SetShowTrackedChanges(bool show) const {
  if (impl_->show_tracked_changes != show) { impl_->show_tracked_changes = show; impl_->NotifyUiChanged(); }
}

bool WordController::ShowRuler() const { (void)impl_->ObserveShell(); return impl_->show_ruler; }

void WordController::SetShowRuler(bool show) const {
  if (impl_->show_ruler != show) { impl_->show_ruler = show; impl_->NotifyShellChanged(); }
}

bool WordController::ShowFormattingMarks() const { (void)impl_->ObserveUi(); return impl_->show_formatting_marks; }

void WordController::SetShowFormattingMarks(bool show) const {
  if (impl_->show_formatting_marks != show) { impl_->show_formatting_marks = show; impl_->NotifyUiChanged(); }
}

bool WordController::TrackChangesRecording() const { (void)impl_->ObserveUi(); return impl_->track_changes_recording; }

void WordController::SetTrackChangesRecording(bool enabled) const {
  if (impl_->track_changes_recording != enabled) {
    impl_->track_changes_recording = enabled;
    impl_->NotifyUiChanged();
  }
}

std::size_t WordController::SelectedBlockIndex() const { (void)impl_->ObserveUi(); return impl_->selected_block; }

void WordController::SelectBlock(std::size_t block_index) const {
  if (impl_->selected_block != block_index || impl_->word_selection.HasRange()) {
    impl_->selected_block = block_index;
    impl_->selected_table_row = 0;
    impl_->selected_table_col = 0;
    impl_->word_selection = WordSelection{block_index, 0, 0, block_index, 0, block_index, 0};
    impl_->NotifyUiChanged();
  }
}

WordSelection WordController::Selection() const {
  (void)impl_->ObserveUi();
  return impl_->word_selection;
}

namespace {

WordSelection ParagraphSelection(WordPosition anchor, WordPosition focus) {
  const auto start = anchor.block == focus.block ? std::min(anchor.utf16, focus.utf16) : focus.utf16;
  const auto end = anchor.block == focus.block ? std::max(anchor.utf16, focus.utf16) : focus.utf16;
  return {focus.block, start, end, anchor.block, anchor.utf16, focus.block, focus.utf16};
}

bool ReplaceParagraphRange(internal::ControllerImpl& impl, const WordSelection& range,
                           std::string_view replacement, bool coalesce_edit = false) {
  if (!impl.doc || !impl.doc->AsWord()) return false;
  const auto& cur_blocks = impl.doc->AsWord()->blocks;
  if (cur_blocks.empty()) return false;
  const auto [sb_raw, so_raw] = range.OrderedStart();
  const auto [eb_raw, eo_raw] = range.OrderedEnd();
  const std::size_t sb = std::min(sb_raw, cur_blocks.size() - 1);
  const std::size_t eb = std::min(eb_raw, cur_blocks.size() - 1);
  if (cur_blocks[sb].kind != BlockKind::Paragraph) return false;

  const auto lines = internal::SplitWordLines(replacement);
  const bool is_single_word_char =
      (sb == eb && so_raw == eo_raw && lines.size() == 1 && !replacement.empty() && replacement.size() <= 4 &&
       !impl.track_changes_recording &&
       (static_cast<unsigned char>(replacement[0]) >= 0x80 ||
        std::isalnum(static_cast<unsigned char>(replacement[0])) != 0));
  const bool can_coalesce_ime =
      coalesce_edit && sb == eb && lines.size() == 1 && !impl.track_changes_recording &&
      impl.typing_coalesce_active && !impl.undo_stack.empty() && impl.typing_coalesce_block == sb;
  if (can_coalesce_ime || (is_single_word_char && impl.CanCoalesceWordTyping(sb, so_raw))) {
    impl.DetachForCoalescedTyping();
  } else {
    impl.PushUndoAndDetach();
  }
  if (range != impl.word_selection) impl.pending_typing_style.reset();
  auto& blocks = impl.doc->AsWord()->blocks;
  auto& p_start = blocks[sb].paragraph;
  const std::string s_plain = p_start.PlainText();
  const std::size_t b_start = Utf16OffsetToUtf8Byte(s_plain, so_raw);

  auto [prefix_runs, caret_style] = BuildRunPrefix(p_start, b_start, BlockKind::Paragraph, impl.pending_typing_style);
  std::vector<OfficeRun> suffix_runs;
  if (blocks[eb].kind == BlockKind::Paragraph) {
    suffix_runs = BuildRunSuffix(blocks[eb].paragraph, eo_raw);
  }

  // Erase blocks (sb + 1 .. eb) if cross-paragraph
  if (eb > sb && eb < blocks.size()) {
    blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(sb + 1),
                 blocks.begin() + static_cast<std::ptrdiff_t>(eb + 1));
  }

  std::string deleted_for_track;
  if (impl.track_changes_recording && sb == eb && eb < blocks.size() && blocks[eb].kind == BlockKind::Paragraph) {
    const std::size_t b_end = Utf16OffsetToUtf8Byte(s_plain, eo_raw);
    if (b_end > b_start && b_end <= s_plain.size()) {
      deleted_for_track = s_plain.substr(b_start, b_end - b_start);
    }
  }
  const auto& creator = impl.doc->Metadata().creator;
  const std::string track_author = impl.track_changes_recording && creator.empty()
                                       ? DocumentText(strings::author_user, "User") : creator;
  const std::string track_loc = "docx:block=" + std::to_string(sb + 1);

  std::size_t final_block = sb;
  std::size_t final_u16 = so_raw;
  if (lines.size() == 1) {
    const std::string_view ins = lines.front();
    std::vector<OfficeRun> merged = std::move(prefix_runs);
    if (impl.track_changes_recording && !deleted_for_track.empty()) {
      OfficeRun del = caret_style;
      del.text = deleted_for_track;
      del.is_deletion = true;
      del.is_insertion = false;
      del.revision_author = track_author;
      merged.push_back(std::move(del));
      auto& tcs = impl.doc->AsWord()->tracked_changes;
      tcs.push_back(TrackedChange{
          TrackedChange::Kind::Deletion, std::to_string(tcs.size() + 1),
          track_author, "", deleted_for_track, track_loc});
    }
    if (!ins.empty()) {
      OfficeRun nr = caret_style;
      nr.text = std::string(ins);
      if (impl.track_changes_recording) {
        nr.is_insertion = true;
        nr.is_deletion = false;
        nr.revision_author = track_author;
        auto& tcs = impl.doc->AsWord()->tracked_changes;
        if (!tcs.empty() && tcs.back().kind == TrackedChange::Kind::Insertion &&
            tcs.back().locator == track_loc && tcs.back().author == track_author) {
          tcs.back().text.append(ins);
        } else {
          tcs.push_back(TrackedChange{
              TrackedChange::Kind::Insertion, std::to_string(tcs.size() + 1),
              track_author, "", std::string(ins), track_loc});
        }
      }
      merged.push_back(std::move(nr));
    }
    for (auto& sr : suffix_runs) merged.push_back(std::move(sr));
    blocks[sb].paragraph.runs = std::move(merged);
    CoalesceRuns(blocks[sb].paragraph.runs);
    final_block = sb;
    final_u16 = std::min(so_raw, Utf8ToUtf16Len(s_plain)) + Utf8ToUtf16Len(ins);
  } else {
    // First line stays on sb
    std::vector<OfficeRun> first_runs = std::move(prefix_runs);
    if (!lines.front().empty()) {
      OfficeRun nr = caret_style;
      nr.text = std::string(lines.front());
      first_runs.push_back(std::move(nr));
    }
    blocks[sb].paragraph.runs = std::move(first_runs);
    CoalesceRuns(blocks[sb].paragraph.runs);

    const OfficeParagraph tmpl = blocks[sb].paragraph;
    for (std::size_t li = 1; li < lines.size(); ++li) {
      OfficeParagraph np;
      np.align = tmpl.align;
      np.indent_left_pt = tmpl.indent_left_pt;
      np.line_spacing = tmpl.line_spacing;
      np.line_height = tmpl.line_height;
      np.list = tmpl.list;
      np.heading_level = 0;
      np.style_id = "Normal";
      OfficeRun nr = caret_style;
      if (tmpl.heading_level > 0) { nr.bold = false; nr.font_size_pt.reset(); }
      nr.text = std::string(lines[li]);
      np.runs.push_back(std::move(nr));
      if (li + 1 == lines.size()) {
        for (auto& sr : suffix_runs) np.runs.push_back(std::move(sr));
      }
      CoalesceRuns(np.runs);
      blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(sb + li),
                    DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(np)});
    }
    final_block = sb + lines.size() - 1;
    final_u16 = Utf8ToUtf16Len(lines.back());
  }

  impl.selected_block = final_block;
  impl.word_selection = WordSelection{final_block, final_u16, final_u16, final_block, final_u16, final_block, final_u16};
  impl.dirty = true;
  if (is_single_word_char || (coalesce_edit && sb == eb && lines.size() == 1 && !impl.track_changes_recording)) {
    impl.MarkWordTyping(final_block, final_u16);
  }
  impl.NotifyDocChanged();
  return true;
}

} // namespace

bool internal::ControllerAccess::ReplaceWordRange(const OfficeController& ctrl, WordPosition start, WordPosition end,
                                                  std::string_view replacement, bool coalesce_edit) {
  return ReplaceParagraphRange(*ctrl.impl_, ParagraphSelection(start, end), replacement, coalesce_edit);
}

void WordController::SetSelection(std::size_t block_index, std::size_t utf16_start,
                                  std::size_t utf16_end) const {
  SetRangeSelection({block_index, utf16_start}, {block_index, utf16_end});
}

void WordController::SetRangeSelection(WordPosition anchor, WordPosition focus) const {
  const auto next = ParagraphSelection(anchor, focus);
  if (impl_->word_selection != next || impl_->selected_block != focus.block) {
    impl_->selected_block = focus.block;
    impl_->word_selection = next;
    impl_->pending_typing_style.reset();
    impl_->NotifyUiChanged();
  }
}

bool WordController::ReplaceSelection(std::string_view replacement) const {
  return ReplaceParagraphRange(*impl_, impl_->word_selection, replacement);
}

std::size_t WordController::ActivePage() const {
  (void)impl_->ObserveUi();
  return std::max<std::size_t>(1, impl_->word_active_page);
}

std::size_t WordController::PageCount() const {
  (void)impl_->ObserveUi();
  return std::max<std::size_t>(1, impl_->word_page_count);
}

OfficeRun WordController::ActiveRunStyle() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (impl_->pending_typing_style.has_value()) {
    return *impl_->pending_typing_style;
  }
  if (!impl_->doc || !impl_->doc->AsWord()) return {};
  const auto& blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= blocks.size()) return {};
  const auto& blk = blocks[impl_->selected_block];
  if (blk.kind == BlockKind::Paragraph) {
    return SampleRunAtWordSelection(blk.paragraph, impl_->word_selection, impl_->selected_block);
  }
  if (blk.kind == BlockKind::TextBox) {
    OfficeTableCell tmp;
    tmp.paragraphs = blk.textbox_paragraphs;
    return SampleRunInTableCell(tmp, impl_->word_selection.OrderedStart().second);
  }
  if (blk.kind == BlockKind::Table) {
    const std::size_t r = impl_->word_selection.in_table_cell ? impl_->word_selection.focus_row : impl_->selected_table_row;
    const std::size_t c = impl_->word_selection.in_table_cell ? impl_->word_selection.focus_col : impl_->selected_table_col;
    if (r < blk.table.rows.size() && c < blk.table.rows[r].cells.size()) {
      const std::size_t probe = impl_->word_selection.in_table_cell
                                    ? std::get<2>(impl_->word_selection.OrderedTableStart())
                                    : 0;
      OfficeRun sampled = SampleRunInTableCell(blk.table.rows[r].cells[c], probe);
      if (blk.table.rows[r].is_header_row || blk.table.rows[r].cells[c].is_header) {
        sampled.bold = sampled.bold || blk.table.rows[r].cells[c].paragraphs.empty();
      }
      return sampled;
    }
  }
  return {};
}

std::optional<OfficeRun> WordController::PendingTypingStyle() const {
  (void)impl_->ObserveUi();
  return impl_->pending_typing_style;
}

void WordController::SetPendingTypingStyle(std::optional<OfficeRun> style) const {
  if (style) style->text.clear();
  if (impl_->pending_typing_style != style) {
    impl_->pending_typing_style = std::move(style);
    impl_->NotifyUiChanged();
  }
}

void WordController::SetTypingCaretMode(bool active) const {
  impl_->typing_caret_mode = active;
  if (!active) impl_->pending_typing_style.reset();
}

std::optional<std::size_t> WordController::SplitParagraphAt(std::size_t block_index, std::size_t utf16_offset) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Paragraph) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  auto& para = blocks[block_index].paragraph;
  const std::string plain = para.PlainText();
  const std::size_t cut_byte = Utf16OffsetToUtf8Byte(plain, utf16_offset);

  std::vector<OfficeRun> left_runs;
  std::vector<OfficeRun> right_runs;
  std::size_t pos = 0;
  for (const auto& r : para.runs) {
    if (r.is_deletion || r.hidden) {
      left_runs.push_back(r);
      continue;
    }
    const std::size_t r_end = pos + r.text.size();
    if (r_end <= cut_byte) {
      left_runs.push_back(r);
    } else if (pos >= cut_byte) {
      right_runs.push_back(r);
    } else {
      const std::size_t local = cut_byte - pos;
      OfficeRun l = r;
      l.text = r.text.substr(0, local);
      OfficeRun rr = r;
      rr.text = r.text.substr(local);
      if (!l.text.empty()) left_runs.push_back(std::move(l));
      if (!rr.text.empty()) right_runs.push_back(std::move(rr));
    }
    pos = r_end;
  }
  OfficeRun base_style = para.runs.empty() ? OfficeRun{} : para.runs.back();
  base_style.text.clear();
  if (left_runs.empty()) left_runs.push_back(base_style);
  if (right_runs.empty()) {
    OfficeRun nr = base_style;
    if (para.heading_level > 0) {
      nr.bold = false;
      nr.font_size_pt.reset();
    }
    right_runs.push_back(std::move(nr));
  }

  OfficeParagraph next_p;
  next_p.runs = std::move(right_runs);
  next_p.align = para.align;
  next_p.indent_left_pt = para.indent_left_pt;
  next_p.line_spacing = para.line_spacing;
  next_p.line_height = para.line_height;
  next_p.list = para.list;
  next_p.heading_level = 0;
  next_p.style_id = "Normal";

  para.runs = std::move(left_runs);
  CoalesceRuns(para.runs);
  CoalesceRuns(next_p.runs);

  const std::size_t new_idx = block_index + 1;
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(new_idx),
                DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(next_p)});
  impl_->selected_block = new_idx;
  impl_->word_selection = WordSelection{new_idx, 0, 0, new_idx, 0, new_idx, 0};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return new_idx;
}

std::optional<std::size_t> WordController::MergeParagraphWithPrevious(std::size_t block_index) const {
  if (!impl_->doc || !impl_->doc->AsWord() || block_index == 0) return std::nullopt;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Paragraph ||
      cur[block_index - 1].kind != BlockKind::Paragraph) {
    return std::nullopt;
  }
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  auto& prev = blocks[block_index - 1].paragraph;
  auto& curr = blocks[block_index].paragraph;
  const std::size_t join_u16 = Utf8ToUtf16Len(prev.PlainText());
  for (auto& r : curr.runs) {
    if (!r.text.empty()) prev.runs.push_back(std::move(r));
  }
  CoalesceRuns(prev.runs);
  blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(block_index));
  impl_->selected_block = block_index - 1;
  impl_->word_selection = WordSelection{block_index - 1, join_u16, join_u16, block_index - 1, join_u16, block_index - 1, join_u16};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return join_u16;
}

std::pair<std::size_t, std::size_t> WordController::SelectedTableCell() const {
  (void)impl_->ObserveUi();
  return {impl_->selected_table_row, impl_->selected_table_col};
}

void WordController::SelectTableCell(std::size_t block_index, std::size_t row, std::size_t col) const {
  const WordSelection next{
      .block_index = block_index,
      .utf16_start = 0,
      .utf16_end = 0,
      .anchor_block = block_index,
      .anchor_utf16 = 0,
      .focus_block = block_index,
      .focus_utf16 = 0,
      .in_table_cell = true,
      .anchor_row = row,
      .anchor_col = col,
      .focus_row = row,
      .focus_col = col,
  };
  if (impl_->selected_block != block_index || impl_->selected_table_row != row ||
      impl_->selected_table_col != col || impl_->word_selection != next) {
    impl_->selected_block = block_index;
    impl_->selected_table_row = row;
    impl_->selected_table_col = col;
    impl_->word_selection = next;
    impl_->NotifyUiChanged();
  }
}

void WordController::SetTableCellSelection(std::size_t block_index, TableTextPosition anchor, TableTextPosition focus) const {
  const auto [anchor_row, anchor_col, anchor_utf16] = anchor;
  const auto [focus_row, focus_col, focus_utf16] = focus;
  const bool same_cell = (anchor_row == focus_row && anchor_col == focus_col);
  const std::size_t s = same_cell ? std::min(anchor_utf16, focus_utf16) : focus_utf16;
  const std::size_t e = same_cell ? std::max(anchor_utf16, focus_utf16) : focus_utf16;
  const WordSelection next{
      .block_index = block_index,
      .utf16_start = s,
      .utf16_end = e,
      .anchor_block = block_index,
      .anchor_utf16 = anchor_utf16,
      .focus_block = block_index,
      .focus_utf16 = focus_utf16,
      .in_table_cell = true,
      .anchor_row = anchor_row,
      .anchor_col = anchor_col,
      .focus_row = focus_row,
      .focus_col = focus_col,
  };
  if (impl_->selected_block != block_index || impl_->selected_table_row != focus_row ||
      impl_->selected_table_col != focus_col || impl_->word_selection != next) {
    impl_->selected_block = block_index;
    impl_->selected_table_row = focus_row;
    impl_->selected_table_col = focus_col;
    impl_->word_selection = next;
    impl_->pending_typing_style.reset();
    impl_->NotifyUiChanged();
  }
}

bool WordController::ReplaceTableCellRange(std::size_t block_index, std::size_t row, std::size_t col,
                                           std::size_t utf16_start, std::size_t utf16_end,
                                           std::string_view replacement) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur_blocks[block_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;

  const std::size_t u16_s = std::min(utf16_start, utf16_end);
  const std::size_t u16_e = std::max(utf16_start, utf16_end);
  if (u16_s == u16_e && replacement.empty()) return false;

  impl_->PushUndoAndDetach();
  auto& paragraphs = impl_->doc->AsWord()->blocks[block_index].table.rows[row].cells[col].paragraphs;
  ReplaceNestedRange(paragraphs, BlockKind::Table, u16_s, u16_e, replacement, impl_->pending_typing_style);
  const std::size_t final_u16 = u16_s + internal::WordReplacementUtf16Length(replacement);
  impl_->selected_block = block_index;
  impl_->selected_table_row = row;
  impl_->selected_table_col = col;
  impl_->word_selection = WordSelection{
      .block_index = block_index,
      .utf16_start = final_u16,
      .utf16_end = final_u16,
      .anchor_block = block_index,
      .anchor_utf16 = final_u16,
      .focus_block = block_index,
      .focus_utf16 = final_u16,
      .in_table_cell = true,
      .anchor_row = row,
      .anchor_col = col,
      .focus_row = row,
      .focus_col = col,
  };
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::vector<OutlineItem> WordController::Outline() const {
  (void)impl_->ObserveDoc();
  if (!impl_->doc || !impl_->doc->AsWord()) return {};
  if (!impl_->outline_valid) {
    impl_->cached_outline = impl_->doc->AsWord()->BuildOutline();
    impl_->outline_valid = true;
  }
  return impl_->cached_outline;
}

bool WordController::EditParagraphText(std::size_t block_index, std::string new_text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (block_index >= impl_->doc->AsWord()->blocks.size() ||
      impl_->doc->AsWord()->blocks[block_index].kind != BlockKind::Paragraph) {
    return false;
  }
  const std::string old_text = impl_->doc->AsWord()->blocks[block_index].paragraph.PlainText();
  if (old_text == new_text) return false;
  impl_->PushUndoAndDetach();
  if (impl_->track_changes_recording) {
    auto& w = *impl_->doc->AsWord();
    auto& p = w.blocks[block_index].paragraph;
    const auto& creator = impl_->doc->Metadata().creator;
    const std::string track_author = creator.empty() ? DocumentText(strings::author_user, "User") : creator;
    OfficeRun base = p.runs.empty() ? OfficeRun{} : p.runs.front();
    p.runs.clear();
    if (!old_text.empty()) {
      OfficeRun del = base;
      del.text = old_text;
      del.is_deletion = true;
      del.is_insertion = false;
      del.revision_author = track_author;
      p.runs.push_back(std::move(del));
      w.tracked_changes.push_back(TrackedChange{
          TrackedChange::Kind::Deletion, std::to_string(w.tracked_changes.size() + 1),
          track_author,
          "", old_text, "docx:block=" + std::to_string(block_index + 1)});
    }
    if (!new_text.empty()) {
      OfficeRun ins = base;
      ins.text = new_text;
      ins.is_insertion = true;
      ins.is_deletion = false;
      ins.revision_author = track_author;
      p.runs.push_back(std::move(ins));
      w.tracked_changes.push_back(TrackedChange{
          TrackedChange::Kind::Insertion, std::to_string(w.tracked_changes.size() + 1),
          track_author,
          "", new_text, "docx:block=" + std::to_string(block_index + 1)});
    }
  } else {
    ApplyDeltaEditPreservingRuns(impl_->doc->AsWord()->blocks[block_index].paragraph, new_text);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertParagraphAfter(std::size_t block_index, std::string text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(block_index + 1, blocks.size());
  OfficeParagraph p;
  if (!text.empty()) p.runs.push_back(OfficeRun{.text = std::move(text)});
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos),
                DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool WordController::EditTableCellText(std::size_t block_index, std::size_t row, std::size_t col,
                                       std::string new_text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur_blocks[block_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;
  if (cur_tbl.rows[row].cells[col].PlainText() == new_text) return false;
  impl_->PushUndoAndDetach();
  auto& cell = impl_->doc->AsWord()->blocks[block_index].table.rows[row].cells[col];
  if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();
  cell.paragraphs.resize(1);
  OfficeRun base = cell.paragraphs[0].runs.empty() ? OfficeRun{} : cell.paragraphs[0].runs.front();
  base.text = std::move(new_text);
  cell.paragraphs[0].runs = {std::move(base)};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::AddParagraph(std::string text, std::uint32_t heading_level) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  const std::size_t idx = impl_->doc->AppendParagraph(std::move(text), heading_level).value();
  impl_->selected_block = idx;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return idx;
}

namespace {
template <class Fn>
bool ApplyWordCharStyle(internal::ControllerImpl& st, const WordController& ctrl, Fn&& fn) {
  if (!st.doc || !st.doc->AsWord()) return false;
  if (st.typing_caret_mode && !st.word_selection.HasRange()) {
    OfficeRun pending = st.pending_typing_style.value_or(ctrl.ActiveRunStyle());
    fn(pending);
    pending.text.clear();
    st.pending_typing_style = std::move(pending);
    st.NotifyUiChanged();
    return true;
  }
  st.pending_typing_style.reset();
  st.PushUndoAndDetach();
  if (!MutateSelectedWordBlocks(*st.doc->AsWord(), st.word_selection, st.selected_block, std::forward<Fn>(fn))) {
    st.RollbackUndoDetach();
    return false;
  }
  st.dirty = true;
  st.NotifyDocChanged();
  return true;
}
} // namespace

bool WordController::ToggleBold() const {
  const bool next = !ActiveRunStyle().bold;
  return ApplyWordCharStyle(*impl_, *this, [next](OfficeRun& r) { r.bold = next; });
}

bool WordController::ToggleItalic() const {
  const bool next = !ActiveRunStyle().italic;
  return ApplyWordCharStyle(*impl_, *this, [next](OfficeRun& r) { r.italic = next; });
}

bool WordController::ToggleUnderline() const {
  const bool next = !ActiveRunStyle().underline;
  return ApplyWordCharStyle(*impl_, *this, [next](OfficeRun& r) { r.underline = next; });
}

bool WordController::ToggleStrike() const {
  const bool next = !ActiveRunStyle().strikethrough;
  return ApplyWordCharStyle(*impl_, *this, [next](OfficeRun& r) { r.strikethrough = next; });
}

bool WordController::ToggleSuperscript() const {
  const bool next = !ActiveRunStyle().superscript;
  return ApplyWordCharStyle(*impl_, *this, [next](OfficeRun& r) {
    r.superscript = next;
    if (next) r.subscript = false;
  });
}

bool WordController::ToggleSubscript() const {
  const bool next = !ActiveRunStyle().subscript;
  return ApplyWordCharStyle(*impl_, *this, [next](OfficeRun& r) {
    r.subscript = next;
    if (next) r.superscript = false;
  });
}

bool WordController::SetFontFamily(std::string family) const {
  return ApplyWordCharStyle(*impl_, *this, [&family](OfficeRun& r) { r.font_family = family; });
}

bool WordController::SetHighlight(std::string highlight_rgb) const {
  return ApplyWordCharStyle(*impl_, *this, [&highlight_rgb](OfficeRun& r) { r.highlight = highlight_rgb; });
}

bool WordController::ApplyFontSettings(const FontSettings& settings) const {
  const double sz = std::clamp(settings.font_size_pt, 6.0, 144.0);
  const double sp = std::clamp(settings.char_spacing_pt, -10.0, 60.0);
  const int sc = std::clamp(settings.char_scale_percent, 50, 200);
  return ApplyWordCharStyle(*impl_, *this, [&](OfficeRun& r) {
    r.font_family = settings.font_family;
    r.font_size_pt = sz;
    r.bold = settings.bold;
    r.italic = settings.italic;
    r.underline = settings.underline;
    r.strikethrough = settings.strikethrough;
    r.superscript = settings.superscript && !settings.subscript;
    r.subscript = settings.subscript && !settings.superscript;
    r.color_rgb = settings.color_rgb;
    r.highlight = settings.highlight;
    r.char_spacing_pt = sp;
    r.char_scale_percent = sc;
  });
}

bool WordController::ClearFormatting() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size()) return false;
  if (cur_blocks[impl_->selected_block].kind == BlockKind::Table) {
    impl_->PushUndoAndDetach();
    const bool ok = MutateSelectedWordBlocks(*impl_->doc->AsWord(), impl_->word_selection, impl_->selected_block,
                                             [](OfficeRun& r) {
                                               r.bold = false;
                                               r.italic = false;
                                               r.underline = false;
                                               r.strikethrough = false;
                                               r.superscript = false;
                                               r.subscript = false;
                                               r.font_family.clear();
                                               r.font_size_pt.reset();
                                               r.color_rgb.clear();
                                               r.highlight.clear();
                                             });
    if (!ok) { impl_->RollbackUndoDetach(); return false; }
    impl_->dirty = true;
    impl_->NotifyDocChanged();
    return true;
  }
  if (cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.heading_level = 0;
  p.style_id = "Normal";
  p.align = ParagraphAlign::Left;
  p.indent_left_pt = 0.0;
  p.line_spacing = 1.15;
  p.line_height = {};
  p.shading_rgb.clear();
  p.list.reset();
  for (auto& r : p.runs) {
    r.bold = false;
    r.italic = false;
    r.underline = false;
    r.strikethrough = false;
    r.superscript = false;
    r.subscript = false;
    r.font_family.clear();
    r.font_size_pt.reset();
    r.color_rgb.clear();
    r.highlight.clear();
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::AdjustIndent(double delta_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.indent_left_pt = std::clamp(p.indent_left_pt + delta_pt, 0.0, 216.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetIndent(double left_indent_pt, double first_line_indent_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.indent_left_pt = std::clamp(left_indent_pt, 0.0, 240.0);
  p.first_line_indent_pt = std::clamp(first_line_indent_pt, -72.0, 120.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetSpacing(double space_before_pt, double space_after_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.space_before_pt = std::clamp(space_before_pt, 0.0, 72.0);
  p.space_after_pt = std::clamp(space_after_pt, 0.0, 72.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ToggleParagraphChecklistChecked(std::size_t block_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Paragraph) return false;
  if (!cur_blocks[block_index].paragraph.list.has_value()) return false;
  const std::string& m = cur_blocks[block_index].paragraph.list->marker;
  const bool is_unchecked = (m == "[ ]" || m == "\xE2\x98\x90");
  const bool is_checked = (m == "[x]" || m == "\xE2\x98\x91");
  if (!is_unchecked && !is_checked) return false;
  impl_->PushUndoAndDetach();
  auto& lst = *impl_->doc->AsWord()->blocks[block_index].paragraph.list;
  lst.marker = is_unchecked ? "[x]" : "[ ]";
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::AdjustListLevel(int delta) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  if (!cur_blocks[impl_->selected_block].paragraph.list.has_value()) return false;
  impl_->PushUndoAndDetach();
  auto& lst = *impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph.list;
  const int next_lvl = std::clamp(static_cast<int>(lst.level) + delta, 0, 3);
  lst.level = static_cast<std::uint32_t>(next_lvl);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetSelectionHyperlink(std::string url, std::string display_label) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (impl_->word_selection.HasRange()) {
    return ApplyWordCharStyle(*impl_, *this, [&url](OfficeRun& r) { r.hyperlink = url; });
  }
  if (url.empty()) {
    return ApplyWordCharStyle(*impl_, *this, [](OfficeRun& r) { r.hyperlink.clear(); });
  }
  const std::string label = display_label.empty() ? url : std::move(display_label);
  const auto prev_pending = impl_->pending_typing_style;
  OfficeRun link_run = ActiveRunStyle();
  link_run.hyperlink = std::move(url);
  impl_->pending_typing_style = link_run;
  bool ok = false;
  if (impl_->selected_block < impl_->doc->AsWord()->blocks.size() &&
      impl_->doc->AsWord()->blocks[impl_->selected_block].kind == BlockKind::Table) {
    const std::size_t r = impl_->word_selection.in_table_cell ? impl_->word_selection.focus_row : impl_->selected_table_row;
    const std::size_t c = impl_->word_selection.in_table_cell ? impl_->word_selection.focus_col : impl_->selected_table_col;
    const std::size_t u = impl_->word_selection.in_table_cell ? impl_->word_selection.focus_utf16 : 0;
    ok = ReplaceTableCellRange(impl_->selected_block, r, c, u, u, label);
  } else {
    ok = ReplaceSelection(label);
  }
  impl_->pending_typing_style = prev_pending;
  return ok;
}

bool WordController::SetLineSpacing(double spacing) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& paragraph = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  paragraph.line_spacing = std::clamp(spacing, 1.0, 3.0);
  paragraph.line_height = {};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

void internal::ControllerAccess::SetWordRulerValue(const OfficeController& ctrl, WordRulerHandle handle,
                                                  std::size_t section, double value) {
  auto& state = *ctrl.impl_;
  const auto* word = state.doc ? state.doc->AsWord() : nullptr;
  if (!word) return;

  double PageSetup::*margin = nullptr;
  double OfficeParagraph::*indent = nullptr;
  switch (handle) {
    case WordRulerHandle::LeftMargin: margin = &PageSetup::margin_left_pt; break;
    case WordRulerHandle::RightMargin: margin = &PageSetup::margin_right_pt; break;
    case WordRulerHandle::TopMargin: margin = &PageSetup::margin_top_pt; break;
    case WordRulerHandle::BottomMargin: margin = &PageSetup::margin_bottom_pt; break;
    case WordRulerHandle::FirstLine: indent = &OfficeParagraph::first_line_indent_pt; break;
    case WordRulerHandle::LeftIndent: indent = &OfficeParagraph::indent_left_pt; break;
    case WordRulerHandle::RightIndent: indent = &OfficeParagraph::indent_right_pt; break;
  }

  if (margin) {
    if (section >= std::max<std::size_t>(1, word->sections.size())) return;
    state.PushUndoAndDetach();
    auto& sections = state.doc->AsWord()->sections;
    if (sections.empty()) sections.emplace_back();
    sections[section].*margin = value;
  } else {
    const auto block = state.selected_block;
    if (!indent || block >= word->blocks.size() || word->blocks[block].kind != BlockKind::Paragraph) return;
    state.PushUndoAndDetach();
    state.doc->AsWord()->blocks[block].paragraph.*indent = value;
  }
  state.dirty = true;
  state.NotifyDocChanged();
}

bool WordController::SetPageMargins(double left_right_pt, double top_bottom_pt) const {
  return SetPageMargins(top_bottom_pt, left_right_pt, top_bottom_pt, left_right_pt);
}

bool WordController::SetPageMargins(double top_pt, double right_pt, double bottom_pt, double left_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& secs = impl_->doc->AsWord()->sections;
  if (secs.empty()) secs.emplace_back();
  secs[0].margin_top_pt = std::clamp(top_pt, 24.0, 180.0);
  secs[0].margin_right_pt = std::clamp(right_pt, 24.0, 180.0);
  secs[0].margin_bottom_pt = std::clamp(bottom_pt, 24.0, 180.0);
  secs[0].margin_left_pt = std::clamp(left_pt, 24.0, 180.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetHorizontalMargins(double left_pt, double right_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& secs = impl_->doc->AsWord()->sections;
  if (secs.empty()) secs.emplace_back();
  secs[0].margin_left_pt = std::clamp(left_pt, 24.0, 180.0);
  secs[0].margin_right_pt = std::clamp(right_pt, 24.0, 180.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::TogglePageOrientation() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& secs = impl_->doc->AsWord()->sections;
  if (secs.empty()) secs.emplace_back();
  secs[0].landscape = !secs[0].landscape;
  std::swap(secs[0].width_pt, secs[0].height_pt);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertTextBox(std::string text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  OfficeParagraph p;
  p.runs.push_back(OfficeRun{.text = std::move(text)});
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos),
                DocumentBlock{.kind = BlockKind::TextBox, .textbox_paragraphs = {std::move(p)}});
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool WordController::AddComment(std::string author, std::string text) const {
  if (!impl_->doc || !impl_->doc->AsWord() || text.empty()) return false;
  impl_->PushUndoAndDetach();
  auto& comments = impl_->doc->AsWord()->comments;
  comments.push_back(OfficeComment{
      .id = std::to_string(comments.size() + 1),
      .author = author.empty() ? DocumentText(strings::reviewer, "Reviewer") : std::move(author),
      .text = std::move(text),
      .anchor = "docx:block=" + std::to_string(impl_->selected_block + 1),
  });
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ReplyToComment(std::size_t comment_index, std::string author,
                                    std::string reply_text) const {
  if (!impl_->doc || !impl_->doc->AsWord() || reply_text.empty()) return false;
  if (comment_index >= impl_->doc->AsWord()->comments.size()) return false;
  impl_->PushUndoAndDetach();
  const std::string who = author.empty() ? DocumentText(strings::author_you, "You") : std::move(author);
  impl_->doc->AsWord()->comments[comment_index].replies.push_back(who + ": " + std::move(reply_text));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ToggleCommentResolved(std::size_t comment_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (comment_index >= impl_->doc->AsWord()->comments.size()) return false;
  impl_->PushUndoAndDetach();
  auto& c = impl_->doc->AsWord()->comments[comment_index];
  c.resolved = !c.resolved;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DeleteComment(std::size_t comment_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (comment_index >= impl_->doc->AsWord()->comments.size()) return false;
  impl_->PushUndoAndDetach();
  auto& cs = impl_->doc->AsWord()->comments;
  cs.erase(cs.begin() + static_cast<std::ptrdiff_t>(comment_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetAlign(ParagraphAlign align) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size()) return false;
  if (cur_blocks[impl_->selected_block].kind == BlockKind::Table) {
    return SetTableCellAlign(impl_->selected_block, impl_->selected_table_row, impl_->selected_table_col, align);
  }
  if (cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph.align = align;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetHeading(std::uint32_t level) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.heading_level = std::min<std::uint32_t>(level, 6);
  p.style_id = p.heading_level > 0 ? ("Heading" + std::to_string(p.heading_level)) : "Normal";
  for (auto& r : p.runs) {
    r.bold = (p.heading_level > 0);
    r.font_size_pt.reset();
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ToggleList(bool ordered) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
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
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetListNumberFormat(std::string format, std::string level_text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur_blocks.size() || cur_blocks[impl_->selected_block].kind != BlockKind::Paragraph) {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  const bool ordered = (format != "bullet");
  const std::uint32_t lvl = p.list.has_value() ? p.list->level : 0u;
  const std::uint32_t st = p.list.has_value() ? p.list->start : 1u;
  p.list = ListInfo{
      .is_ordered = ordered,
      .level = lvl,
      .num_id = ordered ? "2" : "1",
      .format = format.empty() ? "decimal" : std::move(format),
      .level_text = std::move(level_text),
      .start = st,
      .marker = ordered ? "1." : "-",
  };
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetColor(std::string color_rgb) const {
  return ApplyWordCharStyle(*impl_, *this, [&color_rgb](OfficeRun& r) { r.color_rgb = color_rgb; });
}

bool WordController::AdjustFontSize(double delta_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  const std::size_t sb = impl_->word_selection.HasRange() ? impl_->word_selection.OrderedStart().first : impl_->selected_block;
  if (sb >= cur_blocks.size()) return false;
  double base = 11.0;
  if (cur_blocks[sb].kind == BlockKind::Paragraph) {
    const auto& p0 = cur_blocks[sb].paragraph;
    if (p0.heading_level == 1) base = 20.0;
    else if (p0.heading_level == 2) base = 15.0;
    else if (p0.heading_level == 3) base = 13.0;
  } else if (cur_blocks[sb].kind != BlockKind::Table) {
    return false;
  }
  const double cur = ActiveRunStyle().font_size_pt.value_or(base);
  const double next = std::clamp(cur + delta_pt, 5.0, 72.0);
  return ApplyWordCharStyle(*impl_, *this, [next](OfficeRun& r) { r.font_size_pt = next; });
}

std::optional<std::size_t> WordController::InsertTable(std::size_t rows, std::size_t cols) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  rows = std::clamp<std::size_t>(rows, 1, 20);
  cols = std::clamp<std::size_t>(cols, 1, 12);
  impl_->PushUndoAndDetach();
  OfficeTable tbl;
  for (std::size_t r = 0; r < rows; ++r) {
    OfficeTableRow row;
    row.is_header_row = (r == 0);
    for (std::size_t c = 0; c < cols; ++c) {
      OfficeTableCell cell;
      cell.is_header = (r == 0);
      OfficeParagraph cp;
      cp.runs.push_back(OfficeRun{
          .text = (r == 0)
                      ? DocumentText(StringVariant::Format(strings::doc_column_fmt, c + 1), "Column " + std::to_string(c + 1))
                      : DocumentText(StringVariant::Format(strings::doc_cell_fmt, r, c + 1),
                                     "Cell " + std::to_string(r) + "," + std::to_string(c + 1)),
          .bold = (r == 0),
      });
      cell.paragraphs.push_back(std::move(cp));
      row.cells.push_back(std::move(cell));
    }
    tbl.rows.push_back(std::move(row));
  }
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t insert_pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(insert_pos),
                DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});
  impl_->selected_block = insert_pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return insert_pos;
}

std::optional<std::size_t> WordController::InsertPageBreak() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t insert_pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(insert_pos),
                DocumentBlock{.kind = BlockKind::PageBreak});
  impl_->selected_block = insert_pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return insert_pos;
}

std::optional<std::size_t> WordController::InsertEquation(std::string expression) const {
  if (expression.empty() || !impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  std::size_t target_pos = 0;
  if (impl_->selected_block < blocks.size() &&
      blocks[impl_->selected_block].kind == BlockKind::Paragraph &&
      blocks[impl_->selected_block].paragraph.PlainText().empty() &&
      blocks[impl_->selected_block].paragraph.math_expressions.empty()) {
    target_pos = impl_->selected_block;
    blocks[target_pos].paragraph.align = ParagraphAlign::Center;
    blocks[target_pos].paragraph.math_expressions.push_back(std::move(expression));
  } else {
    target_pos = std::min(impl_->selected_block + 1, blocks.size());
    OfficeParagraph eq_para;
    eq_para.align = ParagraphAlign::Center;
    eq_para.space_before_pt = 6.0;
    eq_para.space_after_pt = 6.0;
    eq_para.math_expressions.push_back(std::move(expression));
    blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(target_pos),
                  DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(eq_para)});
  }
  impl_->selected_block = target_pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return target_pos;
}

bool WordController::EditEquation(std::size_t block_index, std::size_t expr_index, std::string expression) const {
  if (expression.empty() || !impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Paragraph ||
      expr_index >= cur_blocks[block_index].paragraph.math_expressions.size()) {
    return false;
  }
  if (cur_blocks[block_index].paragraph.math_expressions[expr_index] == expression) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].paragraph.math_expressions[expr_index] = std::move(expression);
  impl_->selected_block = block_index;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DeleteEquation(std::size_t block_index, std::size_t expr_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Paragraph ||
      expr_index >= cur_blocks[block_index].paragraph.math_expressions.size()) {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  auto& para = blocks[block_index].paragraph;
  para.math_expressions.erase(para.math_expressions.begin() + static_cast<std::ptrdiff_t>(expr_index));
  if (para.math_expressions.empty() && para.PlainText().empty() && blocks.size() > 1) {
    blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(block_index));
    if (impl_->selected_block >= blocks.size()) impl_->selected_block = blocks.size() - 1;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DeleteSelectedBlock() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (impl_->doc->AsWord()->blocks.size() <= 1 || impl_->selected_block >= impl_->doc->AsWord()->blocks.size()) return false;
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(impl_->selected_block));
  if (impl_->selected_block >= blocks.size()) impl_->selected_block = blocks.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::AcceptTrackedChange(std::size_t change_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_tcs = impl_->doc->AsWord()->tracked_changes;
  if (change_index >= cur_tcs.size()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  const TrackedChange tc = w.tracked_changes[change_index];
  bool matched = false;
  for (auto& blk : w.blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    for (auto it = runs.begin(); it != runs.end(); ++it) {
      if (tc.kind == TrackedChange::Kind::Deletion && it->is_deletion && it->text == tc.text) {
        runs.erase(it);
        matched = true;
        break;
      }
      if (tc.kind == TrackedChange::Kind::Insertion && it->is_insertion && it->text == tc.text) {
        it->is_insertion = false;
        matched = true;
        break;
      }
    }
    if (matched) { CoalesceRuns(runs); break; }
  }
  w.tracked_changes.erase(w.tracked_changes.begin() + static_cast<std::ptrdiff_t>(change_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::RejectTrackedChange(std::size_t change_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur_tcs = impl_->doc->AsWord()->tracked_changes;
  if (change_index >= cur_tcs.size()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  const TrackedChange tc = w.tracked_changes[change_index];
  bool matched = false;
  for (auto& blk : w.blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    for (auto it = runs.begin(); it != runs.end(); ++it) {
      if (tc.kind == TrackedChange::Kind::Deletion && it->is_deletion && it->text == tc.text) {
        it->is_deletion = false;
        matched = true;
        break;
      }
      if (tc.kind == TrackedChange::Kind::Insertion && it->is_insertion && it->text == tc.text) {
        runs.erase(it);
        matched = true;
        break;
      }
    }
    if (matched) { CoalesceRuns(runs); break; }
  }
  w.tracked_changes.erase(w.tracked_changes.begin() + static_cast<std::ptrdiff_t>(change_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::AcceptAllTrackedChanges() const {
  if (!impl_->doc) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->AcceptAllTrackedChanges()) { impl_->RollbackUndoDetach(); return false; }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::RejectAllTrackedChanges() const {
  if (!impl_->doc) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->RejectAllTrackedChanges()) { impl_->RollbackUndoDetach(); return false; }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace {

std::vector<OfficeTocEntry> BuildTocEntriesFromWord(const WordDocument& w, std::uint32_t max_level) {
  std::vector<OfficeTocEntry> out;
  const auto outline = w.BuildOutline();
  std::size_t est_page = 1;
  std::size_t blocks_since_page = 0;
  std::unordered_map<std::size_t, std::size_t> approx_page;
  for (std::size_t bi = 0; bi < w.blocks.size(); ++bi) {
    if (w.blocks[bi].kind == BlockKind::PageBreak ||
        (w.blocks[bi].kind == BlockKind::Paragraph && w.blocks[bi].paragraph.page_break_before && blocks_since_page > 0)) {
      ++est_page;
      blocks_since_page = 0;
    }
    approx_page[bi] = est_page;
    ++blocks_since_page;
    if (blocks_since_page >= 18) {
      ++est_page;
      blocks_since_page = 0;
    }
  }
  const std::uint32_t cap = std::clamp<std::uint32_t>(max_level, 1, 6);
  for (const auto& item : outline) {
    if (item.level <= cap) {
      out.push_back(OfficeTocEntry{
          .target_block_index = item.block_index,
          .level = item.level,
          .title = item.title,
          .page_number = approx_page.count(item.block_index) ? approx_page[item.block_index] : 1,
      });
    }
  }
  return out;
}

} // namespace

std::optional<std::size_t> WordController::InsertTableOfContents(std::string title, std::uint32_t max_level,
                                                                 bool show_page_numbers) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  const auto& cur_blocks = impl_->doc->AsWord()->blocks;
  // If a structured TOC block already exists, update it in place instead of duplicating.
  for (std::size_t i = 0; i < cur_blocks.size(); ++i) {
    if (cur_blocks[i].kind == BlockKind::Toc) {
      impl_->PushUndoAndDetach();
      auto& w = *impl_->doc->AsWord();
      auto& toc = w.blocks[i].toc;
      if (!title.empty()) toc.title = std::move(title);
      toc.max_level = std::clamp<std::uint32_t>(max_level, 1, 6);
      toc.show_page_numbers = show_page_numbers;
      toc.entries = BuildTocEntriesFromWord(w, toc.max_level);
      impl_->selected_block = i;
      impl_->dirty = true;
      impl_->NotifyDocChanged();
      return i;
    }
  }
  const auto outline = impl_->doc->AsWord()->BuildOutline();
  if (outline.empty()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  auto& blocks = w.blocks;
  std::size_t insert_at = (!blocks.empty() && blocks[0].kind == BlockKind::Paragraph &&
                           (blocks[0].paragraph.heading_level == 1 || blocks[0].paragraph.style_id == "Title"))
                              ? 1
                              : 0;
  DocumentBlock toc_blk;
  toc_blk.kind = BlockKind::Toc;
  toc_blk.toc.title = title.empty() ? DocumentText(strings::toc_title, "Table of Contents") : std::move(title);
  toc_blk.toc.max_level = std::clamp<std::uint32_t>(max_level, 1, 6);
  toc_blk.toc.show_page_numbers = show_page_numbers;
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(insert_at), std::move(toc_blk));
  // Rebuild entries AFTER insertion so target_block_index reflects post-insert indices!
  w.blocks[insert_at].toc.entries = BuildTocEntriesFromWord(w, w.blocks[insert_at].toc.max_level);
  impl_->selected_block = insert_at;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return insert_at;
}

bool WordController::UpdateTableOfContents() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  bool has_toc = false;
  for (const auto& blk : impl_->doc->AsWord()->blocks) {
    if (blk.kind == BlockKind::Toc) {
      has_toc = true;
      break;
    }
  }
  if (!has_toc) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  for (auto& blk : w.blocks) {
    if (blk.kind == BlockKind::Toc) {
      blk.toc.entries = BuildTocEntriesFromWord(w, blk.toc.max_level);
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ConfigureTableOfContents(std::size_t block_index, std::string title,
                                              std::uint32_t max_level, bool show_page_numbers) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Toc) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  auto& toc = w.blocks[block_index].toc;
  if (!title.empty()) toc.title = std::move(title);
  toc.max_level = std::clamp<std::uint32_t>(max_level, 1, 6);
  toc.show_page_numbers = show_page_numbers;
  toc.entries = BuildTocEntriesFromWord(w, toc.max_level);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::InsertTableRow(std::size_t block_index, std::size_t row_index, bool below) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  const std::size_t cols = std::max<std::size_t>(1, tbl.ColCount());
  OfficeTableRow nr;
  for (std::size_t c = 0; c < cols; ++c) {
    nr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = ""}}}}});
  }
  const std::size_t pos = std::min(tbl.rows.size(), below ? (row_index + 1) : row_index);
  tbl.rows.insert(tbl.rows.begin() + static_cast<std::ptrdiff_t>(pos), std::move(nr));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DeleteTableRow(std::size_t block_index, std::size_t row_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (cur[block_index].table.rows.size() <= 1 || row_index >= cur[block_index].table.rows.size()) return false;
  impl_->PushUndoAndDetach();
  auto& rows = impl_->doc->AsWord()->blocks[block_index].table.rows;
  rows.erase(rows.begin() + static_cast<std::ptrdiff_t>(row_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::InsertTableColumn(std::size_t block_index, std::size_t col_index, bool right) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  for (auto& r : tbl.rows) {
    const auto header = r.is_header_row ? DocumentText(strings::doc_column, "Column") : "";
    const std::size_t pos = std::min(r.cells.size(), right ? (col_index + 1) : col_index);
    OfficeTableCell nc{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = header}}}},
                       .is_header = r.is_header_row};
    r.cells.insert(r.cells.begin() + static_cast<std::ptrdiff_t>(pos), std::move(nc));
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DeleteTableColumn(std::size_t block_index, std::size_t col_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (cur[block_index].table.ColCount() <= 1) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  for (auto& r : tbl.rows) {
    if (r.cells.size() > 1 && col_index < r.cells.size()) {
      r.cells.erase(r.cells.begin() + static_cast<std::ptrdiff_t>(col_index));
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetTableCellFill(std::size_t block_index, std::size_t row, std::size_t col,
                                      std::string fill_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size() || col >= cur[block_index].table.rows[row].cells.size()) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  const auto& ws = impl_->word_selection;
  if (ws.in_table_cell && ws.anchor_block == block_index && ws.focus_block == block_index &&
      (ws.anchor_row != ws.focus_row || ws.anchor_col != ws.focus_col)) {
    const std::size_t r0 = std::min(ws.anchor_row, ws.focus_row);
    const std::size_t r1 = std::max(ws.anchor_row, ws.focus_row);
    const std::size_t c0 = std::min(ws.anchor_col, ws.focus_col);
    const std::size_t c1 = std::max(ws.anchor_col, ws.focus_col);
    for (std::size_t r = r0; r <= r1 && r < tbl.rows.size(); ++r) {
      for (std::size_t c = c0; c <= c1 && c < tbl.rows[r].cells.size(); ++c) {
        tbl.rows[r].cells[c].background_rgb = fill_rgb;
      }
    }
  } else {
    tbl.rows[row].cells[col].background_rgb = std::move(fill_rgb);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetTableCellAlign(std::size_t block_index, std::size_t row, std::size_t col,
                                       ParagraphAlign align) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size() || col >= cur[block_index].table.rows[row].cells.size()) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  const auto& ws = impl_->word_selection;
  if (ws.in_table_cell && ws.anchor_block == block_index && ws.focus_block == block_index &&
      (ws.anchor_row != ws.focus_row || ws.anchor_col != ws.focus_col)) {
    const std::size_t r0 = std::min(ws.anchor_row, ws.focus_row);
    const std::size_t r1 = std::max(ws.anchor_row, ws.focus_row);
    const std::size_t c0 = std::min(ws.anchor_col, ws.focus_col);
    const std::size_t c1 = std::max(ws.anchor_col, ws.focus_col);
    for (std::size_t r = r0; r <= r1 && r < tbl.rows.size(); ++r) {
      for (std::size_t c = c0; c <= c1 && c < tbl.rows[r].cells.size(); ++c) {
        tbl.rows[r].cells[c].align = align;
        for (auto& p : tbl.rows[r].cells[c].paragraphs) p.align = align;
      }
    }
  } else {
    auto& cell = tbl.rows[row].cells[col];
    cell.align = align;
    for (auto& p : cell.paragraphs) p.align = align;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ToggleTableHeaderRow(std::size_t block_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table || cur[block_index].table.rows.empty()) {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& r0 = impl_->doc->AsWord()->blocks[block_index].table.rows[0];
  r0.is_header_row = !r0.is_header_row;
  for (auto& c : r0.cells) c.is_header = r0.is_header_row;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ToggleTableBandedRows(std::size_t block_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  tbl.banded_rows = !tbl.banded_rows;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ToggleTableBorders(std::size_t block_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  tbl.show_borders = !tbl.show_borders;
  tbl.border_preset = tbl.show_borders ? TableBorderPreset::All : TableBorderPreset::None;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::MergeTableCells(std::size_t block_index, TableCellRange range) const {
  auto [r0, c0, r1, c1] = range;
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur[block_index].table;
  if (cur_tbl.rows.empty()) return false;
  if (r0 > r1) std::swap(r0, r1);
  if (c0 > c1) std::swap(c0, c1);
  if (r0 >= cur_tbl.rows.size()) return false;
  if (r1 >= cur_tbl.rows.size()) r1 = cur_tbl.rows.size() - 1;
  std::size_t max_c = 0;
  for (const auto& row : cur_tbl.rows) max_c = std::max(max_c, row.cells.size());
  if (max_c == 0 || c0 >= max_c) return false;
  if (c1 >= max_c) c1 = max_c - 1;
  if (r0 == r1 && c0 == c1) return false;

  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  // Normalize row lengths to rectangular grid
  for (auto& row : tbl.rows) {
    while (row.cells.size() < max_c) row.cells.emplace_back();
  }

  // Expand rectangle if any touched cell already spans beyond [r0..r1] x [c0..c1]
  for (std::size_t r = r0; r <= r1; ++r) {
    for (std::size_t c = c0; c <= c1; ++c) {
      const auto& cell = tbl.rows[r].cells[c];
      if (!cell.is_merged_continuation) {
        r1 = std::min(tbl.rows.size() - 1, std::max(r1, r + std::max<std::uint32_t>(1, cell.row_span) - 1));
        c1 = std::min(max_c - 1, std::max(c1, c + std::max<std::uint32_t>(1, cell.col_span) - 1));
      }
    }
  }

  auto& anchor = tbl.rows[r0].cells[c0];
  std::vector<OfficeParagraph> merged_paras;
  for (std::size_t r = r0; r <= r1; ++r) {
    for (std::size_t c = c0; c <= c1; ++c) {
      auto& cell = tbl.rows[r].cells[c];
      if (!cell.is_merged_continuation) {
        for (auto& p : cell.paragraphs) {
          if (!p.IsEmpty()) merged_paras.push_back(std::move(p));
        }
      }
      if (r != r0 || c != c0) {
        cell.paragraphs.clear();
        cell.row_span = 1;
        cell.col_span = 1;
        cell.is_merged_continuation = true;
      }
    }
  }
  if (merged_paras.empty()) merged_paras.emplace_back();
  anchor.paragraphs = std::move(merged_paras);
  anchor.is_merged_continuation = false;
  anchor.row_span = static_cast<std::uint32_t>(r1 - r0 + 1);
  anchor.col_span = static_cast<std::uint32_t>(c1 - c0 + 1);

  impl_->selected_block = block_index;
  impl_->selected_table_row = r0;
  impl_->selected_table_col = c0;
  impl_->word_selection = WordSelection{
      .block_index = block_index, .anchor_block = block_index, .focus_block = block_index,
      .in_table_cell = true, .anchor_row = r0, .anchor_col = c0, .focus_row = r0, .focus_col = c0,
  };
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::MergeSelectedTableCells(std::size_t block_index) const {
  const auto& ws = impl_->word_selection;
  if (!ws.in_table_cell || ws.anchor_block != block_index || ws.focus_block != block_index) return false;
  if (ws.anchor_row == ws.focus_row && ws.anchor_col == ws.focus_col) return false;
  return MergeTableCells(block_index, {ws.anchor_row, ws.anchor_col, ws.focus_row, ws.focus_col});
}

bool WordController::SplitTableCell(std::size_t block_index, std::size_t row, std::size_t col) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur[block_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;

  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  auto& anchor = tbl.rows[row].cells[col];
  if (anchor.row_span > 1 || anchor.col_span > 1) {
    const std::size_t r_end = std::min(tbl.rows.size() - 1, row + anchor.row_span - 1);
    const std::size_t c_end = col + anchor.col_span - 1;
    anchor.row_span = 1;
    anchor.col_span = 1;
    for (std::size_t r = row; r <= r_end; ++r) {
      for (std::size_t c = col; c <= c_end && c < tbl.rows[r].cells.size(); ++c) {
        if (r == row && c == col) continue;
        auto& cell = tbl.rows[r].cells[c];
        cell.is_merged_continuation = false;
        cell.row_span = 1;
        cell.col_span = 1;
        if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();
      }
    }
  } else {
    // Splitting a 1x1 cell inserts a sub-column after col and spans other rows seamlessly
    for (std::size_t r = 0; r < tbl.rows.size(); ++r) {
      auto& cells = tbl.rows[r].cells;
      const std::size_t ins_c = std::min(col + 1, cells.size());
      OfficeTableCell nc;
      nc.is_header = tbl.rows[r].is_header_row;
      if (r == row) {
        nc.paragraphs.emplace_back();
      } else {
        nc.is_merged_continuation = true;
        // Find the owning anchor cell covering (r, col) and widen its col_span
        if (!cells.empty()) {
          std::size_t owner_c = std::min(col, cells.size() - 1);
          while (owner_c > 0 && cells[owner_c].is_merged_continuation) --owner_c;
          if (owner_c < cells.size() && !cells[owner_c].is_merged_continuation) {
            cells[owner_c].col_span += 1;
          }
        }
      }
      cells.insert(cells.begin() + static_cast<std::ptrdiff_t>(ins_c), std::move(nc));
    }
    if (!tbl.col_widths_pt.empty() && col < tbl.col_widths_pt.size()) {
      const double half = std::max(36.0, tbl.col_widths_pt[col] * 0.5);
      tbl.col_widths_pt[col] = half;
      tbl.col_widths_pt.insert(tbl.col_widths_pt.begin() + static_cast<std::ptrdiff_t>(col + 1), half);
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ResizeTableColumn(std::size_t block_index, std::size_t col, double width_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const std::size_t col_count = std::max<std::size_t>(1, cur[block_index].table.ColCount());
  if (col >= col_count) return false;

  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  const double default_total = 451.0;
  if (tbl.col_widths_pt.size() != col_count) {
    tbl.col_widths_pt.assign(col_count, default_total / static_cast<double>(col_count));
  }
  const double clamped = std::clamp(width_pt, 36.0, 620.0);
  const double delta = clamped - tbl.col_widths_pt[col];
  tbl.col_widths_pt[col] = clamped;
  if (col + 1 < tbl.col_widths_pt.size()) {
    tbl.col_widths_pt[col + 1] = std::max(36.0, tbl.col_widths_pt[col + 1] - delta);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ResizeTableRow(std::size_t block_index, std::size_t row, double min_height_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].table.rows[row].min_height_pt = std::clamp(min_height_pt, 18.0, 420.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DistributeTableColumnsEvenly(std::size_t block_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const std::size_t cols = cur[block_index].table.ColCount();
  if (cols == 0) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  double printable_w = 450.0;
  if (!w.sections.empty()) {
    const auto& s = w.sections.front();
    printable_w = std::max(180.0, s.width_pt - s.margin_left_pt - s.margin_right_pt);
  }
  const double each = std::clamp(printable_w / static_cast<double>(cols), 36.0, 600.0);
  auto& tbl = w.blocks[block_index].table;
  tbl.col_widths_pt.assign(cols, each);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetPagination(bool page_break_before, bool keep_with_next) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.page_break_before = page_break_before;
  p.keep_with_next = keep_with_next;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ApplyParagraphSettings(const ParagraphSettings& settings) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (cur.empty()) return false;

  std::size_t b0 = impl_->selected_block;
  std::size_t b1 = impl_->selected_block;
  const auto& ws = impl_->word_selection;
  if (!ws.in_table_cell && ws.HasRange() && ws.anchor_block < cur.size() && ws.focus_block < cur.size()) {
    b0 = std::min(ws.anchor_block, ws.focus_block);
    b1 = std::max(ws.anchor_block, ws.focus_block);
  }
  if (b0 >= cur.size()) return false;
  b1 = std::min(b1, cur.size() - 1);

  bool has_para = false;
  for (std::size_t bi = b0; bi <= b1; ++bi) {
    if (cur[bi].kind == BlockKind::Paragraph) {
      has_para = true;
      break;
    }
  }
  if (!has_para) return false;

  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::uint32_t lvl = std::min<std::uint32_t>(settings.outline_level, 6U);
  for (std::size_t bi = b0; bi <= b1; ++bi) {
    if (blocks[bi].kind != BlockKind::Paragraph) continue;
    auto& p = blocks[bi].paragraph;
    p.align = settings.align;
    p.heading_level = lvl;
    if (lvl > 0) {
      p.style_id = "Heading" + std::to_string(lvl);
    } else if (p.style_id.rfind("Heading", 0) == 0) {
      p.style_id.clear();
    }
    p.indent_left_pt = std::clamp(settings.indent_left_pt, 0.0, 240.0);
    p.indent_right_pt = std::clamp(settings.indent_right_pt, 0.0, 240.0);
    p.first_line_indent_pt = std::clamp(settings.first_line_indent_pt, -72.0, 120.0);
    p.space_before_pt = std::clamp(settings.space_before_pt, 0.0, 144.0);
    p.space_after_pt = std::clamp(settings.space_after_pt, 0.0, 144.0);
    if (settings.line_spacing != p.line_spacing) p.line_height = {};
    p.line_spacing = std::clamp(settings.line_spacing, 0.8, 4.0);
    p.shading_rgb = settings.shading_rgb;
    p.page_break_before = settings.page_break_before;
    p.keep_with_next = settings.keep_with_next;
    p.keep_lines_together = settings.keep_lines_together;
    p.widow_control = settings.widow_control;
    p.tab_stops = settings.tab_stops;
    std::sort(p.tab_stops.begin(), p.tab_stops.end(),
              [](const TabStop& a, const TabStop& b) { return a.position_pt < b.position_pt; });
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetTabStops(std::vector<TabStop> stops) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  for (auto& s : stops) s.position_pt = std::clamp(s.position_pt, 0.0, 1584.0);
  std::sort(stops.begin(), stops.end(), [](const TabStop& a, const TabStop& b) { return a.position_pt < b.position_pt; });
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph.tab_stops = std::move(stops);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::AddTabStop(double position_pt, TabAlign align) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  std::vector<TabStop> stops = cur[impl_->selected_block].paragraph.tab_stops;
  stops.erase(std::remove_if(stops.begin(), stops.end(),
                             [&](const TabStop& t) { return std::fabs(t.position_pt - position_pt) < 2.0; }),
              stops.end());
  stops.push_back(TabStop{.position_pt = position_pt, .align = align});
  return SetTabStops(std::move(stops));
}

bool WordController::RemoveTabStop(double position_pt, double tolerance_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  std::vector<TabStop> stops = cur[impl_->selected_block].paragraph.tab_stops;
  auto best = stops.end();
  double best_d = tolerance_pt;
  for (auto it = stops.begin(); it != stops.end(); ++it) {
    const double d = std::fabs(it->position_pt - position_pt);
    if (d <= best_d) {
      best_d = d;
      best = it;
    }
  }
  if (best == stops.end()) return false;
  stops.erase(best);
  return SetTabStops(std::move(stops));
}

bool WordController::SetTableCellVerticalAlign(std::size_t block_index, std::size_t row, std::size_t col,
                                               TableVerticalAlign valign) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size() || col >= cur[block_index].table.rows[row].cells.size()) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  const auto& ws = impl_->word_selection;
  if (ws.in_table_cell && ws.anchor_block == block_index && ws.focus_block == block_index &&
      (ws.anchor_row != ws.focus_row || ws.anchor_col != ws.focus_col)) {
    const std::size_t r0 = std::min(ws.anchor_row, ws.focus_row);
    const std::size_t r1 = std::max(ws.anchor_row, ws.focus_row);
    const std::size_t c0 = std::min(ws.anchor_col, ws.focus_col);
    const std::size_t c1 = std::max(ws.anchor_col, ws.focus_col);
    for (std::size_t r = r0; r <= r1 && r < tbl.rows.size(); ++r) {
      for (std::size_t c = c0; c <= c1 && c < tbl.rows[r].cells.size(); ++c) {
        tbl.rows[r].cells[c].vertical_align = valign;
      }
    }
  } else {
    tbl.rows[row].cells[col].vertical_align = valign;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetTableBorderPreset(std::size_t block_index, TableBorderPreset preset,
                                          std::string border_color_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  tbl.border_preset = preset;
  tbl.show_borders = (preset != TableBorderPreset::None);
  if (!border_color_rgb.empty()) {
    tbl.border_color_rgb = std::move(border_color_rgb);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetTableCustomBorders(std::size_t block_index, TableBorderSides sides, double border_width_pt,
                                           std::string border_color_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  const bool any = sides.top || sides.bottom || sides.left || sides.right || sides.inside_h || sides.inside_v;
  tbl.custom_borders = sides;
  tbl.border_preset = any ? TableBorderPreset::Custom : TableBorderPreset::None;
  tbl.show_borders = any;
  tbl.border_width_pt = std::clamp(border_width_pt, 0.25, 6.0);
  if (!border_color_rgb.empty()) tbl.border_color_rgb = std::move(border_color_rgb);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ApplyTableProperties(std::size_t block_index, const TableProperties& props) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = impl_->doc->AsWord()->blocks[block_index].table;
  tbl.table_align = props.align;
  if (tbl.width_percent != props.width_percent) tbl.width_pt.reset();
  tbl.width_percent = std::clamp(props.width_percent, 10.0, 100.0);
  if (tbl.cell_padding_pt != props.cell_padding_pt && tbl.cell_margins) {
    tbl.cell_margins->left = tbl.cell_margins->right = std::clamp(props.cell_padding_pt, 0.0, 36.0);
  }
  tbl.cell_padding_pt = std::clamp(props.cell_padding_pt, 0.0, 36.0);
  tbl.border_preset = props.border_preset;
  tbl.custom_borders = props.custom_borders;
  const bool any_custom = props.custom_borders.top || props.custom_borders.bottom || props.custom_borders.left ||
                          props.custom_borders.right || props.custom_borders.inside_h || props.custom_borders.inside_v;
  tbl.show_borders = (props.border_preset == TableBorderPreset::Custom) ? any_custom
                                                                        : (props.border_preset != TableBorderPreset::None);
  tbl.border_width_pt = std::clamp(props.border_width_pt, 0.25, 6.0);
  if (!props.border_color_rgb.empty()) tbl.border_color_rgb = props.border_color_rgb;
  tbl.banded_rows = props.banded_rows;
  if (!tbl.rows.empty()) {
    tbl.rows.front().is_header_row = props.header_row;
    for (auto& cell : tbl.rows.front().cells) cell.is_header = props.header_row;
  }
  for (auto& row : tbl.rows) row.cant_split = props.rows_cant_split;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::TransformCase(TextCase mode) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  const bool ok = MutateSelectedWordBlocks(*impl_->doc->AsWord(), impl_->word_selection, impl_->selected_block,
                                           [mode](OfficeRun& r) {
                                             if (r.is_deletion || r.hidden) return;
                                             bool word_start = true;
                                             for (char& ch : r.text) {
                                               const auto u = static_cast<unsigned char>(ch);
                                               if (u < 128U) {
                                                 if (mode == TextCase::Upper) {
                                                   ch = static_cast<char>(std::toupper(u));
                                                 } else if (mode == TextCase::Lower) {
                                                   ch = static_cast<char>(std::tolower(u));
                                                 } else if (mode == TextCase::Title) {
                                                   if (std::isalpha(u)) {
                                                     ch = static_cast<char>(word_start ? std::toupper(u) : std::tolower(u));
                                                     word_start = false;
                                                   } else {
                                                     word_start = true;
                                                   }
                                                 }
                                               } else {
                                                 word_start = false;
                                               }
                                             }
                                           });
  if (!ok) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertImage(Bytes encoded_bytes, std::string filename,
                                                       std::string caption, std::string content_type) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& media = impl_->doc->Media();
  const std::string id = "img_" + std::to_string(media.size() + 1);
  MediaAsset asset;
  asset.id = id;
  asset.filename = filename.empty() ? (id + ".png") : std::move(filename);
  asset.part_path = "word/media/" + asset.filename;
  asset.content_type = content_type.empty() ? "image/png" : std::move(content_type);
  asset.alt_text = caption.empty() ? asset.filename : caption;
  asset.byte_size = encoded_bytes.size();
  asset.bytes = std::move(encoded_bytes);
  media.push_back(std::move(asset));

  DocumentBlock blk;
  blk.kind = BlockKind::Image;
  blk.image_id = id;
  blk.image_caption = std::move(caption);
  blk.image_width_percent = 80.0;
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool WordController::ResizeImageBlock(std::size_t block_index, double width_percent) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Image) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].image_width_percent = std::clamp(width_percent, 25.0, 100.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetImageBlockCaption(std::size_t block_index, std::string caption) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Image) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].image_caption = std::move(caption);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetImageBlockWrapMode(std::size_t block_index, ImageWrapMode mode) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Image) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].image_wrap = mode;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertVideo(std::string title, std::string source_path, std::string duration) const {
  return InsertVideo(OfficeVideo{.title = std::move(title), .source_path = std::move(source_path),
                                 .duration_text = duration.empty() ? "01:30" : std::move(duration)});
}

std::optional<std::size_t> WordController::InsertVideo(OfficeVideo video, Bytes encoded_bytes) const {
  if (!impl_->doc || !impl_->doc->AsWord() ||
      !internal::VideoAccess::CanInsert(*impl_->doc, video, encoded_bytes)) return std::nullopt;
  impl_->PushUndoAndDetach();
  if (video.title.empty()) video.title = DocumentText(strings::doc_video, "Embedded Video");
  if (!encoded_bytes.empty()) internal::VideoAccess::Embed(*impl_->doc, video, std::move(encoded_bytes));
  DocumentBlock blk{.kind = BlockKind::Video, .video = std::move(video)};
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

std::optional<std::size_t> WordController::InsertChart(ChartKind kind, std::string title,
                                                       std::vector<std::string> categories, std::vector<double> values) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  DocumentBlock blk;
  blk.kind = BlockKind::Chart;
  blk.chart.kind = kind;
  blk.chart.title = title.empty() ? DocumentText(strings::doc_quarterly, "Quarterly Performance") : std::move(title);
  blk.chart.categories = categories.empty() ? std::vector<std::string>{"Q1", "Q2", "Q3", "Q4"} : std::move(categories);
  blk.chart.values = values.empty() ? std::vector<double>{42.0, 68.0, 59.0, 94.0} : std::move(values);
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool WordController::SetChartKind(std::size_t block_index, ChartKind kind) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Chart) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].chart.kind = kind;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ResizeChartBlock(std::size_t block_index, double height_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Chart) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].chart.height_pt = std::clamp(height_pt, 100.0, 480.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::EditChartBlockData(std::size_t block_index, std::string title, ChartKind kind,
                                        std::vector<std::string> categories,
                                        std::vector<double> values) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Chart) return false;
  impl_->PushUndoAndDetach();
  auto& ch = impl_->doc->AsWord()->blocks[block_index].chart;
  if (!title.empty()) ch.title = std::move(title);
  ch.kind = kind;
  if (!values.empty()) {
    ch.categories = std::move(categories);
    ch.values = std::move(values);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ReplaceTextBoxRange(std::size_t block_index, std::size_t utf16_start, std::size_t utf16_end,
                                         std::string_view replacement) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& cur = impl_->doc->AsWord()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::TextBox) return false;
  const std::size_t u16_s = std::min(utf16_start, utf16_end);
  const std::size_t u16_e = std::max(utf16_start, utf16_end);
  if (u16_s == u16_e && replacement.empty()) return false;

  impl_->PushUndoAndDetach();
  auto& paragraphs = impl_->doc->AsWord()->blocks[block_index].textbox_paragraphs;
  ReplaceNestedRange(paragraphs, BlockKind::TextBox, u16_s, u16_e, replacement, impl_->pending_typing_style);
  const std::size_t final_u16 = u16_s + internal::WordReplacementUtf16Length(replacement);
  impl_->selected_block = block_index;
  impl_->word_selection = WordSelection{block_index, final_u16, final_u16, block_index, final_u16, block_index, final_u16};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertHyperlink(std::string label, std::string url) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  DocumentBlock blk;
  blk.kind = BlockKind::Paragraph;
  blk.paragraph.runs.push_back(OfficeRun{
      .text = label.empty() ? url : std::move(label),
      .underline = true,
      .color_rgb = "0969DA",
      .hyperlink = std::move(url),
  });
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

std::optional<std::size_t> WordController::InsertHorizontalRule() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  DocumentBlock blk{.kind = BlockKind::HorizontalRule};
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(impl_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool WordController::SetFontSize(double size_pt) const {
  const double clamped = std::clamp(size_pt, 5.0, 96.0);
  return ApplyWordCharStyle(*impl_, *this, [clamped](OfficeRun& r) { r.font_size_pt = clamped; });
}

bool WordController::SetShading(std::string shading_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph.shading_rgb = std::move(shading_rgb);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetQuoteStyle() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.heading_level = 0;
  p.style_id = "Quote";
  p.indent_left_pt = 24.0;
  p.shading_rgb = "F3F6FA";
  p.line_spacing = 1.35;
  if (p.runs.empty()) p.runs.push_back(OfficeRun{});
  for (auto& r : p.runs) {
    r.italic = true;
    r.color_rgb = "4A5568";
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetCodeStyle() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  p.heading_level = 0;
  p.style_id = "Code";
  p.indent_left_pt = 14.0;
  p.shading_rgb = "F1F4F8";
  if (p.runs.empty()) p.runs.push_back(OfficeRun{});
  for (auto& r : p.runs) {
    r.font_family = "Consolas";
    r.font_size_pt = 11.0;
    r.italic = false;
    r.color_rgb = "1F2328";
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::ToggleChecklist() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& cur = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= cur.size() || cur[impl_->selected_block].kind != BlockKind::Paragraph) return false;
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  if (p.list && p.list->marker == "[ ]") {
    p.list->marker = "[x]";
  } else if (p.list && p.list->marker == "[x]") {
    p.list.reset();
  } else {
    p.list = ListInfo{.is_ordered = false, .level = 0, .marker = "[ ]"};
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool OfficeController::CopyFormatFromSelection() const {
  if (!impl_->doc) return false;
  if (const WordDocument* w = impl_->doc->AsWord()) {
    if (impl_->selected_block >= w->blocks.size()) return false;
    const auto& blk = w->blocks[impl_->selected_block];
    if (blk.kind != BlockKind::Paragraph && blk.kind != BlockKind::Table) return false;
    const OfficeRun r = Word().ActiveRunStyle();
    const bool is_para = (blk.kind == BlockKind::Paragraph);
    impl_->copied_format = {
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
    impl_->copied_format = {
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
  if (!impl_->doc || !impl_->copied_format.valid) return false;
  const auto& f = impl_->copied_format;
  if (impl_->doc->AsWord()) {
    const auto& cur = impl_->doc->AsWord()->blocks;
    if (impl_->selected_block >= cur.size()) return false;
    if (cur[impl_->selected_block].kind != BlockKind::Paragraph && cur[impl_->selected_block].kind != BlockKind::Table) {
      return false;
    }
    impl_->PushUndoAndDetach();
    auto& blocks = impl_->doc->AsWord()->blocks;
    if (blocks[impl_->selected_block].kind == BlockKind::Paragraph && !impl_->word_selection.HasRange()) {
      auto& p = blocks[impl_->selected_block].paragraph;
      p.shading_rgb = f.shading_rgb;
      p.align = f.align;
      p.line_spacing = f.line_spacing;
      p.line_height = f.line_height;
    }
    const bool ok = MutateSelectedWordBlocks(*impl_->doc->AsWord(), impl_->word_selection, impl_->selected_block,
                                             [&f](OfficeRun& r) {
                                               r.bold = f.bold;
                                               r.italic = f.italic;
                                               r.underline = f.underline;
                                               r.strikethrough = f.strikethrough;
                                               r.font_family = f.font_family;
                                               r.font_size_pt = f.font_size_pt;
                                               r.color_rgb = f.color_rgb;
                                               r.highlight = f.highlight;
                                             });
    if (!ok) { impl_->RollbackUndoDetach(); return false; }
    impl_->dirty = true;
    impl_->NotifyDocChanged();
    return true;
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
    impl_->dirty = true;
    impl_->NotifyDocChanged();
    return true;
  }
  return false;
}

bool OfficeController::HasCopiedFormat() const {
  (void)impl_->ObserveUi();
  return impl_->copied_format.valid;
}

bool WordController::SetPageSize(double width_pt, double height_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  if (w.sections.empty()) w.sections.emplace_back();
  w.sections.front().width_pt = std::clamp(width_pt, 360.0, 1400.0);
  w.sections.front().height_pt = std::clamp(height_pt, 480.0, 2000.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetWatermark(std::string watermark_text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->watermark_text = std::move(watermark_text);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetPageColor(std::string page_color_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->page_color_rgb = std::move(page_color_rgb);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace {

void SetRunningText(WordDocument& word, HeaderFooterVariant variant, std::string header, std::string footer) {
  auto update = [&](bool is_footer, std::string& field, std::string text) {
    if (field == text) return;
    field = std::move(text);
    for (auto& part : word.headers_footers) {
      if (part.is_footer != is_footer || part.kind != variant) continue;
      part.paragraphs.clear();
      if (!field.empty()) part.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = field}}});
      break;
    }
  };
  if (variant == HeaderFooterVariant::First) {
    update(false, word.first_page_header_text, std::move(header));
    update(true, word.first_page_footer_text, std::move(footer));
  } else if (variant == HeaderFooterVariant::Even) {
    update(false, word.even_page_header_text, std::move(header));
    update(true, word.even_page_footer_text, std::move(footer));
  } else {
    update(false, word.header_text, std::move(header));
    update(true, word.footer_text, std::move(footer));
  }
}

} // namespace

bool WordController::SetHeaderFooter(std::string header_text, std::string footer_text,
                                     bool show_page_numbers) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  SetRunningText(w, HeaderFooterVariant::Default, std::move(header_text), std::move(footer_text));
  w.show_page_numbers = show_page_numbers;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

HeaderFooterEditTarget WordController::HeaderFooterEditMode() const {
  (void)impl_->ObserveShell();
  return impl_->hf_edit_target;
}

void WordController::SetHeaderFooterEditMode(HeaderFooterEditTarget target) const {
  if (impl_->hf_edit_target != target) {
    impl_->hf_edit_target = target;
    impl_->NotifyShellChanged();
  }
}

bool WordController::SetHeaderFooterOptions(HeaderFooterOptions options) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  w.different_first_page = options.different_first_page;
  w.different_odd_even = options.different_odd_even;
  w.page_number_format = options.page_number_format;
  w.header_align = options.header_align;
  w.footer_align = options.footer_align;
  w.page_number_align = options.page_number_align;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetVariantHeaderFooter(HeaderFooterVariant variant, std::string header_text,
                                            std::string footer_text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  SetRunningText(w, variant, std::move(header_text), std::move(footer_text));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetColumns(std::uint32_t columns) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  const auto& w_ro = *impl_->doc->AsWord();
  std::size_t active_sec = 0;
  for (std::size_t i = 0; i < w_ro.blocks.size() && i <= impl_->selected_block; ++i) {
    if (w_ro.blocks[i].kind == BlockKind::SectionBreak) active_sec = w_ro.blocks[i].section_index;
  }
  const double cur_sp = (active_sec < w_ro.sections.size()) ? w_ro.sections[active_sec].column_spacing_pt : 18.0;
  const bool cur_sep = (active_sec < w_ro.sections.size()) ? w_ro.sections[active_sec].column_separator : false;
  return SetColumnLayout(columns, cur_sp, cur_sep, {});
}

bool WordController::SetColumnLayout(std::uint32_t columns, double spacing_pt, bool separator,
                                     std::vector<double> custom_widths_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  if (w.sections.empty()) w.sections.push_back(PageSetup{});
  std::size_t active_sec = 0;
  for (std::size_t i = 0; i < w.blocks.size() && i <= impl_->selected_block; ++i) {
    if (w.blocks[i].kind == BlockKind::SectionBreak) active_sec = w.blocks[i].section_index;
  }
  if (active_sec >= w.sections.size()) active_sec = w.sections.size() - 1;
  const std::uint32_t cols = std::clamp<std::uint32_t>(columns, 1, 4);
  auto& sec = w.sections[active_sec];
  sec.columns = cols;
  sec.column_spacing_pt = std::clamp(spacing_pt, 0.0, 144.0);
  sec.column_separator = (cols > 1) && separator;
  if (cols > 1 && custom_widths_pt.size() == cols) {
    for (double& cw : custom_widths_pt) cw = std::clamp(cw, 36.0, 1440.0);
    sec.column_widths_pt = std::move(custom_widths_pt);
  } else {
    sec.column_widths_pt.clear();
  }
  if (active_sec == 0) w.columns = cols;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertColumnBreak() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(blocks.size(), impl_->selected_block + 1);
  DocumentBlock cb;
  cb.kind = BlockKind::ColumnBreak;
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(cb));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

std::optional<std::size_t> WordController::InsertFootnote(std::string text) const {
  if (!impl_->doc || !impl_->doc->AsWord() || text.empty()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  const std::size_t num = w.footnotes.size() + 1;
  Footnote fn;
  fn.id = std::to_string(num);
  fn.anchor_block = std::min(impl_->selected_block, w.blocks.empty() ? 0 : w.blocks.size() - 1);
  OfficeParagraph fp;
  fp.runs.push_back(OfficeRun{.text = std::move(text)});
  fn.paragraphs.push_back(std::move(fp));
  w.footnotes.push_back(std::move(fn));
  // Append superscript reference marker [N] into active paragraph
  if (impl_->selected_block < w.blocks.size() && w.blocks[impl_->selected_block].kind == BlockKind::Paragraph) {
    w.blocks[impl_->selected_block].paragraph.runs.push_back(OfficeRun{
        .text = "[" + std::to_string(num) + "]",
        .superscript = true,
        .color_rgb = "2B579A",
        .footnote_ref_id = std::to_string(num),
    });
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return num - 1;
}

bool WordController::EditFootnote(std::size_t footnote_index, std::string text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (footnote_index >= impl_->doc->AsWord()->footnotes.size()) return false;
  impl_->PushUndoAndDetach();
  auto& fn = impl_->doc->AsWord()->footnotes[footnote_index];
  fn.paragraphs.clear();
  OfficeParagraph fp;
  fp.runs.push_back(OfficeRun{.text = std::move(text)});
  fn.paragraphs.push_back(std::move(fp));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DeleteFootnote(std::size_t footnote_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (footnote_index >= impl_->doc->AsWord()->footnotes.size()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  auto& fns = w.footnotes;
  const std::string removed_id = fns[footnote_index].id;
  fns.erase(fns.begin() + static_cast<std::ptrdiff_t>(footnote_index));
  std::unordered_map<std::string, std::string> remap;
  for (std::size_t i = 0; i < fns.size(); ++i) {
    const std::string new_id = std::to_string(i + 1);
    remap[fns[i].id] = new_id;
    fns[i].id = new_id;
  }
  for (auto& blk : w.blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [&](const OfficeRun& r) {
                 return !r.footnote_ref_id.empty() && r.footnote_ref_id == removed_id;
               }),
               runs.end());
    for (auto& r : runs) {
      if (!r.footnote_ref_id.empty()) {
        if (auto it = remap.find(r.footnote_ref_id); it != remap.end()) {
          r.footnote_ref_id = it->second;
          r.text = "[" + it->second + "]";
        }
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertEndnote(std::string text) const {
  if (!impl_->doc || !impl_->doc->AsWord() || text.empty()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  const std::size_t num = w.endnotes.size() + 1;
  Footnote en;
  en.id = std::to_string(num);
  en.is_endnote = true;
  en.anchor_block = std::min(impl_->selected_block, w.blocks.empty() ? 0 : w.blocks.size() - 1);
  OfficeParagraph ep;
  ep.runs.push_back(OfficeRun{.text = std::move(text)});
  en.paragraphs.push_back(std::move(ep));
  w.endnotes.push_back(std::move(en));
  if (impl_->selected_block < w.blocks.size() && w.blocks[impl_->selected_block].kind == BlockKind::Paragraph) {
    w.blocks[impl_->selected_block].paragraph.runs.push_back(OfficeRun{
        .text = "[" + std::to_string(num) + "]",
        .superscript = true,
        .color_rgb = "6D28D9",
        .endnote_ref_id = std::to_string(num),
    });
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return num - 1;
}

bool WordController::EditEndnote(std::size_t endnote_index, std::string text) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (endnote_index >= impl_->doc->AsWord()->endnotes.size()) return false;
  impl_->PushUndoAndDetach();
  auto& en = impl_->doc->AsWord()->endnotes[endnote_index];
  en.paragraphs.clear();
  OfficeParagraph ep;
  ep.runs.push_back(OfficeRun{.text = std::move(text)});
  en.paragraphs.push_back(std::move(ep));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::DeleteEndnote(std::size_t endnote_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  if (endnote_index >= impl_->doc->AsWord()->endnotes.size()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  auto& ens = w.endnotes;
  const std::string removed_id = ens[endnote_index].id;
  ens.erase(ens.begin() + static_cast<std::ptrdiff_t>(endnote_index));
  std::unordered_map<std::string, std::string> remap;
  for (std::size_t i = 0; i < ens.size(); ++i) {
    const std::string new_id = std::to_string(i + 1);
    remap[ens[i].id] = new_id;
    ens[i].id = new_id;
  }
  for (auto& blk : w.blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [&](const OfficeRun& r) {
                 return !r.endnote_ref_id.empty() && r.endnote_ref_id == removed_id;
               }),
               runs.end());
    for (auto& r : runs) {
      if (!r.endnote_ref_id.empty()) {
        if (auto it = remap.find(r.endnote_ref_id); it != remap.end()) {
          r.endnote_ref_id = it->second;
          r.text = "[" + it->second + "]";
        }
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetTableRowHeader(std::size_t block_index, std::size_t row, bool is_header) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& blks = impl_->doc->AsWord()->blocks;
  if (block_index >= blks.size() || blks[block_index].kind != BlockKind::Table) return false;
  if (row >= blks[block_index].table.rows.size()) return false;
  impl_->PushUndoAndDetach();
  auto& tr = impl_->doc->AsWord()->blocks[block_index].table.rows[row];
  tr.is_header_row = is_header;
  for (auto& c : tr.cells) c.is_header = is_header;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetTableCellBorders(std::size_t block_index, std::size_t row, std::size_t col,
                                         CellBorderStyle top, CellBorderStyle bottom,
                                         CellBorderStyle left, CellBorderStyle right,
                                         CellBorderStyle diag_down, CellBorderStyle diag_up,
                                         std::string border_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& blks = impl_->doc->AsWord()->blocks;
  if (block_index >= blks.size() || blks[block_index].kind != BlockKind::Table) return false;
  const auto& tbl0 = blks[block_index].table;
  if (row >= tbl0.rows.size() || col >= tbl0.rows[row].cells.size()) return false;
  impl_->PushUndoAndDetach();
  auto& cell = impl_->doc->AsWord()->blocks[block_index].table.rows[row].cells[col];
  cell.border_top_style = top;
  cell.border_bottom_style = bottom;
  cell.border_left_style = left;
  cell.border_right_style = right;
  cell.border_diag_down_style = diag_down;
  cell.border_diag_up_style = diag_up;
  cell.border_rgb = std::move(border_rgb);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::InsertNestedTable(std::size_t block_index, std::size_t row, std::size_t col,
                                       std::size_t nested_rows, std::size_t nested_cols) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& blks = impl_->doc->AsWord()->blocks;
  if (block_index >= blks.size() || blks[block_index].kind != BlockKind::Table) return false;
  const auto& tbl0 = blks[block_index].table;
  if (row >= tbl0.rows.size() || col >= tbl0.rows[row].cells.size()) return false;
  impl_->PushUndoAndDetach();
  const std::size_t nr = std::clamp<std::size_t>(nested_rows, 1, 20);
  const std::size_t nc = std::clamp<std::size_t>(nested_cols, 1, 10);
  OfficeTable nt;
  nt.show_borders = true;
  nt.border_preset = TableBorderPreset::All;
  nt.rows.resize(nr);
  for (std::size_t r = 0; r < nr; ++r) {
    nt.rows[r].is_header_row = (r == 0);
    nt.rows[r].cells.resize(nc);
    for (std::size_t c = 0; c < nc; ++c) {
      nt.rows[r].cells[c].is_header = (r == 0);
      OfficeParagraph p;
      p.runs.push_back(OfficeRun{.text = (r == 0) ? ("Col " + std::to_string(c + 1)) : "", .bold = (r == 0)});
      nt.rows[r].cells[c].paragraphs.push_back(std::move(p));
    }
  }
  impl_->doc->AsWord()->blocks[block_index].table.rows[row].cells[col].nested_tables.push_back(std::move(nt));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertShape(std::string preset, std::string text,
                                                       double width_pt, double height_pt,
                                                       std::string fill_rgb, std::string stroke_rgb) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& blks = impl_->doc->AsWord()->blocks;
  DocumentBlock sb;
  sb.kind = BlockKind::Shape;
  sb.shape.preset = preset.empty() ? std::string("roundRect") : std::move(preset);
  sb.shape.text = std::move(text);
  sb.shape.width_pt = std::clamp(width_pt, 24.0, 520.0);
  sb.shape.height_pt = std::clamp(height_pt, 16.0, 400.0);
  sb.shape.fill_rgb = fill_rgb.empty() ? std::string("DBEAFE") : std::move(fill_rgb);
  sb.shape.stroke_rgb = stroke_rgb.empty() ? std::string("2563EB") : std::move(stroke_rgb);
  const std::size_t pos = std::min(impl_->selected_block + 1, blks.size());
  blks.insert(blks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(sb));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool WordController::EditShape(std::size_t block_index, WordShape shape) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& blks = impl_->doc->AsWord()->blocks;
  if (block_index >= blks.size() || blks[block_index].kind != BlockKind::Shape) return false;
  impl_->PushUndoAndDetach();
  shape.width_pt = std::clamp(shape.width_pt, 24.0, 520.0);
  shape.height_pt = std::clamp(shape.height_pt, 16.0, 400.0);
  impl_->doc->AsWord()->blocks[block_index].shape = std::move(shape);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetShapeWrap(std::size_t block_index, ImageWrapMode wrap, double offset_x_pt,
                                  double offset_y_pt) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& blks = impl_->doc->AsWord()->blocks;
  if (block_index >= blks.size() || blks[block_index].kind != BlockKind::Shape) return false;
  impl_->PushUndoAndDetach();
  auto& sh = impl_->doc->AsWord()->blocks[block_index].shape;
  sh.wrap = wrap;
  sh.offset_x_pt = std::clamp(offset_x_pt, -720.0, 720.0);
  sh.offset_y_pt = std::clamp(offset_y_pt, -720.0, 720.0);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertContentControl(WordContentControl control) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& blocks = impl_->doc->AsWord()->blocks;
  const std::size_t pos = std::min(blocks.size(), impl_->selected_block + 1);
  DocumentBlock b;
  b.kind = BlockKind::ContentControl;
  b.content_control = std::move(control);
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(b));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

bool WordController::ToggleContentControlCheck(std::size_t block_index) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& blks = impl_->doc->AsWord()->blocks;
  if (block_index >= blks.size() || blks[block_index].kind != BlockKind::ContentControl ||
      blks[block_index].content_control.kind != ContentControlKind::CheckBox) {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& cc = impl_->doc->AsWord()->blocks[block_index].content_control;
  cc.checked = !cc.checked;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::SetContentControlValue(std::size_t block_index, std::string value) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return false;
  auto& blks = impl_->doc->AsWord()->blocks;
  if (block_index >= blks.size() || blks[block_index].kind != BlockKind::ContentControl) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsWord()->blocks[block_index].content_control.value = std::move(value);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::UpdateWordStyle(WordStyleDef style_def) const {
  if (!impl_->doc || !impl_->doc->AsWord() || style_def.style_id.empty()) return false;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  if (style_def.name.empty()) style_def.name = style_def.style_id;
  bool replaced = false;
  for (auto& s : w.styles) {
    if (s.style_id == style_def.style_id) {
      s = style_def;
      replaced = true;
      break;
    }
  }
  if (!replaced) w.styles.push_back(style_def);

  std::uint32_t match_heading = 0;
  if (style_def.style_id.size() == 8 && style_def.style_id.rfind("Heading", 0) == 0 &&
      style_def.style_id[7] >= '1' && style_def.style_id[7] <= '6') {
    match_heading = static_cast<std::uint32_t>(style_def.style_id[7] - '0');
  }
  for (auto& blk : w.blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    const bool matches = (blk.paragraph.style_id == style_def.style_id) ||
                         (style_def.style_id == "Normal" && blk.paragraph.style_id.empty() && blk.paragraph.heading_level == 0) ||
                         (match_heading > 0 && blk.paragraph.heading_level == match_heading);
    if (!matches) continue;
    if (style_def.align != ParagraphAlign::Default) blk.paragraph.align = style_def.align;
    blk.paragraph.space_before_pt = style_def.space_before_pt;
    blk.paragraph.space_after_pt = style_def.space_after_pt;
    blk.paragraph.line_spacing = style_def.line_spacing;
    for (auto& r : blk.paragraph.runs) {
      if (!style_def.font_family.empty()) r.font_family = style_def.font_family;
      if (style_def.font_size_pt.has_value()) r.font_size_pt = style_def.font_size_pt;
      r.bold = style_def.bold;
      r.italic = style_def.italic;
      if (!style_def.color_rgb.empty()) r.color_rgb = style_def.color_rgb;
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> WordController::InsertCaption(std::string label, std::string description) const {
  if (!impl_->doc || !impl_->doc->AsWord() || label.empty()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  std::uint32_t count = 0;
  for (const auto& b : w.blocks) {
    if (b.caption_label == label) ++count;
  }
  const std::uint32_t next_num = count + 1;
  const std::string bm = "_Ref_" + label + "_" + std::to_string(next_num);

  DocumentBlock cap;
  cap.kind = BlockKind::Paragraph;
  cap.caption_label = label;
  cap.caption_number = next_num;
  cap.paragraph.style_id = "Caption";
  cap.paragraph.align = ParagraphAlign::Center;
  cap.paragraph.bookmarks.push_back(bm);
  std::string text = label + " " + std::to_string(next_num);
  if (!description.empty()) text += ": " + description;
  cap.paragraph.runs.push_back(OfficeRun{
      .text = std::move(text),
      .italic = true,
      .font_size_pt = 9.5,
      .color_rgb = "475569",
  });
  const std::size_t pos = std::min(impl_->selected_block + 1, w.blocks.size());
  w.blocks.insert(w.blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(cap));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

std::optional<std::size_t> WordController::InsertCrossReference(std::string target_bookmark,
                                                                std::string display_prefix) const {
  if (!impl_->doc || !impl_->doc->AsWord() || target_bookmark.empty()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  std::string ref_label = target_bookmark;
  for (const auto& b : w.blocks) {
    if (!b.caption_label.empty() &&
        std::find(b.paragraph.bookmarks.begin(), b.paragraph.bookmarks.end(), target_bookmark) != b.paragraph.bookmarks.end()) {
      ref_label = b.caption_label + " " + std::to_string(b.caption_number);
      break;
    }
  }
  DocumentBlock xref;
  xref.kind = BlockKind::Paragraph;
  xref.cross_ref_target = target_bookmark;
  if (!display_prefix.empty()) {
    xref.paragraph.runs.push_back(OfficeRun{.text = std::move(display_prefix)});
  }
  xref.paragraph.runs.push_back(OfficeRun{
      .text = ref_label,
      .underline = true,
      .color_rgb = "1D4ED8",
      .hyperlink = "#" + target_bookmark,
  });
  const std::size_t pos = std::min(impl_->selected_block + 1, w.blocks.size());
  w.blocks.insert(w.blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(xref));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

std::size_t WordController::UpdateCrossReferences() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return 0;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  std::unordered_map<std::string, std::uint32_t> label_counters;
  std::unordered_map<std::string, std::string> bm_to_label;
  std::size_t updated = 0;

  for (auto& b : w.blocks) {
    if (b.caption_label.empty()) continue;
    const std::uint32_t n = ++label_counters[b.caption_label];
    const std::string new_prefix = b.caption_label + " " + std::to_string(n);
    if (b.caption_number != n) {
      b.caption_number = n;
      const std::string old_txt = b.paragraph.PlainText();
      const std::size_t colon = old_txt.find(':');
      const std::string suffix = (colon != std::string::npos) ? old_txt.substr(colon) : std::string{};
      b.paragraph.runs.clear();
      b.paragraph.runs.push_back(OfficeRun{
          .text = new_prefix + suffix,
          .italic = true,
          .font_size_pt = 9.5,
          .color_rgb = "475569",
      });
      ++updated;
    }
    for (const auto& bm : b.paragraph.bookmarks) {
      bm_to_label[bm] = new_prefix;
    }
  }
  for (auto& b : w.blocks) {
    if (b.cross_ref_target.empty()) continue;
    if (auto it = bm_to_label.find(b.cross_ref_target); it != bm_to_label.end()) {
      for (auto& r : b.paragraph.runs) {
        if (r.hyperlink == "#" + b.cross_ref_target && r.text != it->second) {
          r.text = it->second;
          ++updated;
        }
      }
    }
  }
  if (updated > 0) {
    impl_->dirty = true;
    impl_->NotifyDocChanged();
  } else {
    impl_->RollbackUndoDetach();
  }
  return updated;
}

OfficeDocument WordController::CompareDocuments(const OfficeDocument& base_doc, const OfficeDocument& revised_doc,
                                                std::string author) {
  OfficeDocument out = OfficeDocument::CreateWord("Comparison");
  auto* ow = out.AsWord();
  if (!ow) return out;
  ow->blocks.clear();

  const WordDocument* bw = base_doc.AsWord();
  const WordDocument* rw = revised_doc.AsWord();
  std::vector<std::string> base_lines;
  std::vector<std::string> rev_lines;
  if (bw) {
    for (const auto& b : bw->blocks) {
      if (b.kind == BlockKind::Paragraph) base_lines.push_back(b.paragraph.PlainText());
    }
  }
  if (rw) {
    for (const auto& b : rw->blocks) {
      if (b.kind == BlockKind::Paragraph) rev_lines.push_back(b.paragraph.PlainText());
    }
  }

  // Run Myers O(ND) diff via dtl (BSD-3-Clause)
  dtl::Diff<std::string> diff(base_lines, rev_lines);
  diff.compose();
  const auto& ses = diff.getSes().getSequence();

  std::size_t change_id = 1;
  auto push_tracked = [&](TrackedChange::Kind kind, const std::string& txt) {
    TrackedChange tc;
    tc.kind = kind;
    tc.id = std::to_string(change_id++);
    tc.author = author.empty() ? std::string("Compare") : author;
    tc.text = txt;
    tc.locator = "docx:block=" + std::to_string(ow->blocks.size());
    ow->tracked_changes.push_back(std::move(tc));
  };

  auto tokenize_words = [](const std::string& s) {
    std::vector<std::string> toks;
    std::size_t i = 0;
    while (i < s.size()) {
      const bool sp = (s[i] == ' ' || s[i] == '\t');
      std::size_t j = i + 1;
      while (j < s.size() && ((s[j] == ' ' || s[j] == '\t') == sp)) ++j;
      toks.push_back(s.substr(i, j - i));
      i = j;
    }
    return toks;
  };

  std::size_t idx = 0;
  while (idx < ses.size()) {
    const auto edit_type = ses[idx].second.type;
    if (edit_type == dtl::SES_COMMON) {
      DocumentBlock blk;
      blk.kind = BlockKind::Paragraph;
      blk.paragraph.runs.push_back(OfficeRun{.text = ses[idx].first});
      ow->blocks.push_back(std::move(blk));
      ++idx;
    } else if (edit_type == dtl::SES_DELETE && idx + 1 < ses.size() && ses[idx + 1].second.type == dtl::SES_ADD) {
      const auto a_toks = tokenize_words(ses[idx].first);
      const auto b_toks = tokenize_words(ses[idx + 1].first);
      dtl::Diff<std::string> wdiff(a_toks, b_toks);
      wdiff.compose();
      DocumentBlock blk;
      blk.kind = BlockKind::Paragraph;
      for (const auto& we : wdiff.getSes().getSequence()) {
        if (we.second.type == dtl::SES_COMMON) {
          blk.paragraph.runs.push_back(OfficeRun{.text = we.first});
        } else if (we.second.type == dtl::SES_DELETE) {
          push_tracked(TrackedChange::Kind::Deletion, we.first);
          blk.paragraph.runs.push_back(OfficeRun{
              .text = we.first,
              .strikethrough = true,
              .color_rgb = "DC2626",
              .is_deletion = true,
              .revision_author = author,
          });
        } else if (we.second.type == dtl::SES_ADD) {
          push_tracked(TrackedChange::Kind::Insertion, we.first);
          blk.paragraph.runs.push_back(OfficeRun{
              .text = we.first,
              .underline = true,
              .color_rgb = "15803D",
              .is_insertion = true,
              .revision_author = author,
          });
        }
      }
      ow->blocks.push_back(std::move(blk));
      idx += 2;
    } else if (edit_type == dtl::SES_DELETE) {
      push_tracked(TrackedChange::Kind::Deletion, ses[idx].first);
      DocumentBlock blk;
      blk.kind = BlockKind::Paragraph;
      blk.paragraph.runs.push_back(OfficeRun{
          .text = ses[idx].first,
          .strikethrough = true,
          .color_rgb = "DC2626",
          .is_deletion = true,
          .revision_author = author,
      });
      ow->blocks.push_back(std::move(blk));
      ++idx;
    } else {
      push_tracked(TrackedChange::Kind::Insertion, ses[idx].first);
      DocumentBlock blk;
      blk.kind = BlockKind::Paragraph;
      blk.paragraph.runs.push_back(OfficeRun{
          .text = ses[idx].first,
          .underline = true,
          .color_rgb = "15803D",
          .is_insertion = true,
          .revision_author = author,
      });
      ow->blocks.push_back(std::move(blk));
      ++idx;
    }
  }
  if (ow->blocks.empty()) {
    ow->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph});
  }
  return out;
}

bool WordController::SplitView() const {
  (void)impl_->ObserveShell();
  return impl_->word_split_view;
}

void WordController::SetSplitView(bool enabled) const {
  if (impl_->word_split_view == enabled) return;
  impl_->word_split_view = enabled;
  impl_->NotifyShellChanged();
}

std::optional<std::size_t> WordController::InsertSectionBreak(bool next_page, bool landscape, std::uint32_t columns) const {
  if (!impl_->doc || !impl_->doc->AsWord()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  if (w.sections.empty()) w.sections.emplace_back();
  PageSetup next_sec = w.sections.back();
  if (next_sec.landscape != landscape) {
    std::swap(next_sec.width_pt, next_sec.height_pt);
    next_sec.landscape = landscape;
  }
  next_sec.columns = std::clamp<std::uint32_t>(columns, 1, 4);
  w.sections.push_back(next_sec);
  const std::size_t sec_idx = w.sections.size() - 1;
  DocumentBlock sb;
  sb.kind = BlockKind::SectionBreak;
  sb.section_index = sec_idx;
  sb.section_continuous = !next_page;
  const std::size_t pos = std::min(impl_->selected_block + 1, w.blocks.size());
  w.blocks.insert(w.blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(sb));
  impl_->selected_block = pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return pos;
}

namespace {

std::string CurrentIsoDateString() {
  const std::time_t now = std::time(nullptr);
  std::tm tm_val{};
#ifdef _WIN32
  localtime_s(&tm_val, &now);
#else
  localtime_r(&now, &tm_val);
#endif
  char buf[16];
  std::snprintf(buf, sizeof(buf), "%04d-%02d-%02d",
                tm_val.tm_year + 1900, tm_val.tm_mon + 1, tm_val.tm_mday);
  return std::string(buf);
}

std::size_t CountWordDocumentWords(const WordDocument& w) {
  std::size_t words = 0;
  auto count_str = [&](std::string_view sv) {
    bool in_w = false;
    for (unsigned char ch : sv) {
      const bool sp = (ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n');
      if (!sp && !in_w) { ++words; in_w = true; }
      else if (sp) in_w = false;
    }
  };
  auto walk_table = [&](auto&& self, const OfficeTable& tbl) -> void {
    for (const auto& row : tbl.rows) {
      for (const auto& cell : row.cells) {
        for (const auto& p : cell.paragraphs) count_str(p.PlainText());
        for (const auto& nt : cell.nested_tables) self(self, nt);
      }
    }
  };
  for (const auto& blk : w.blocks) {
    if (blk.kind == BlockKind::Paragraph) count_str(blk.paragraph.PlainText());
    else if (blk.kind == BlockKind::Table) walk_table(walk_table, blk.table);
    else if (blk.kind == BlockKind::ContentControl) count_str(blk.content_control.value);
  }
  return words;
}

std::string ReplaceMergeTokensInText(const std::string& input,
                                     const std::unordered_map<std::string, std::string>& record) {
  std::string out = input;
  auto replace_delim = [&](std::string_view open, std::string_view close) {
    std::size_t pos = 0;
    while ((pos = out.find(open, pos)) != std::string::npos) {
      const std::size_t end = out.find(close, pos + open.size());
      if (end == std::string::npos) break;
      const std::string_view raw = std::string_view(out).substr(pos + open.size(), end - pos - open.size());
      const std::size_t f = raw.find_first_not_of(" \t");
      const std::size_t l = raw.find_last_not_of(" \t");
      if (f != std::string_view::npos && l != std::string_view::npos) {
        const std::string key(raw.substr(f, l - f + 1));
        if (auto it = record.find(key); it != record.end()) {
          out.replace(pos, (end + close.size()) - pos, it->second);
          pos += it->second.size();
          continue;
        }
      }
      pos = end + close.size();
    }
  };
  replace_delim("\xC2\xAB", "\xC2\xBB");
  replace_delim("{{", "}}");
  return out;
}

void CollectMergeTokensFromText(std::string_view text, std::vector<std::string>& out,
                                std::unordered_set<std::string>& seen) {
  auto scan = [&](std::string_view open, std::string_view close) {
    std::size_t pos = 0;
    while ((pos = text.find(open, pos)) != std::string_view::npos) {
      const std::size_t end = text.find(close, pos + open.size());
      if (end == std::string_view::npos) break;
      const std::string_view raw = text.substr(pos + open.size(), end - pos - open.size());
      const std::size_t f = raw.find_first_not_of(" \t");
      const std::size_t l = raw.find_last_not_of(" \t");
      if (f != std::string_view::npos && l != std::string_view::npos) {
        std::string key(raw.substr(f, l - f + 1));
        if (seen.insert(key).second) out.push_back(std::move(key));
      }
      pos = end + close.size();
    }
  };
  scan("\xC2\xAB", "\xC2\xBB");
  scan("{{", "}}");
}

void SubstituteParagraphMergeFields(OfficeParagraph& para,
                                    const std::unordered_map<std::string, std::string>& record) {
  for (auto& run : para.runs) {
    if (!run.merge_field.empty()) {
      if (auto it = record.find(run.merge_field); it != record.end()) {
        run.text = it->second;
      } else {
        run.text.clear();
      }
      run.merge_field.clear();
    } else if (!run.text.empty()) {
      run.text = ReplaceMergeTokensInText(run.text, record);
    }
  }
}

void SubstituteTableMergeFields(OfficeTable& tbl, const std::unordered_map<std::string, std::string>& record) {
  for (auto& row : tbl.rows) {
    for (auto& cell : row.cells) {
      for (auto& p : cell.paragraphs) SubstituteParagraphMergeFields(p, record);
      for (auto& nt : cell.nested_tables) SubstituteTableMergeFields(nt, record);
    }
  }
}

void CollectParagraphMergeFields(const OfficeParagraph& para, std::vector<std::string>& out,
                                 std::unordered_set<std::string>& seen) {
  for (const auto& run : para.runs) {
    if (!run.merge_field.empty()) {
      if (seen.insert(run.merge_field).second) out.push_back(run.merge_field);
    }
    CollectMergeTokensFromText(run.text, out, seen);
  }
}

void CollectTableMergeFields(const OfficeTable& tbl, std::vector<std::string>& out,
                             std::unordered_set<std::string>& seen) {
  for (const auto& row : tbl.rows) {
    for (const auto& cell : row.cells) {
      for (const auto& p : cell.paragraphs) CollectParagraphMergeFields(p, out, seen);
      for (const auto& nt : cell.nested_tables) CollectTableMergeFields(nt, out, seen);
    }
  }
}

} // namespace

bool WordController::InsertMergeField(std::string field_name) const {
  if (!impl_->doc || !impl_->doc->AsWord() || field_name.empty()) return false;
  const auto& blocks_ro = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= blocks_ro.size() || blocks_ro[impl_->selected_block].kind != BlockKind::Paragraph) {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& p = impl_->doc->AsWord()->blocks[impl_->selected_block].paragraph;
  OfficeRun r;
  r.text = "\xC2\xAB" + field_name + "\xC2\xBB";
  r.merge_field = std::move(field_name);
  r.color_rgb = "1D4ED8";
  p.runs.push_back(std::move(r));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool WordController::InsertDynamicField(std::string field_code) const {
  if (!impl_->doc || !impl_->doc->AsWord() || field_code.empty()) return false;
  const auto& blocks_ro = impl_->doc->AsWord()->blocks;
  if (impl_->selected_block >= blocks_ro.size() || blocks_ro[impl_->selected_block].kind != BlockKind::Paragraph) {
    return false;
  }
  for (char& ch : field_code) {
    if (ch >= 'a' && ch <= 'z') ch = static_cast<char>(ch - ('a' - 'A'));
  }
  if (field_code != "DATE" && field_code != "TITLE" && field_code != "AUTHOR" && field_code != "NUMWORDS") {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  auto& p = w.blocks[impl_->selected_block].paragraph;
  OfficeRun r;
  r.dynamic_field = field_code;
  if (field_code == "DATE") r.text = CurrentIsoDateString();
  else if (field_code == "TITLE") r.text = impl_->doc->Metadata().title.empty() ? "Untitled" : impl_->doc->Metadata().title;
  else if (field_code == "AUTHOR") r.text = impl_->doc->Metadata().creator.empty() ? "Author" : impl_->doc->Metadata().creator;
  else if (field_code == "NUMWORDS") r.text = std::to_string(CountWordDocumentWords(w));
  p.runs.push_back(std::move(r));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::size_t WordController::UpdateAllFields() const {
  if (!impl_->doc || !impl_->doc->AsWord()) return 0;
  std::size_t updated = 0;
  if (UpdateTableOfContents()) ++updated;
  updated += UpdateCrossReferences();

  impl_->PushUndoAndDetach();
  auto& w = *impl_->doc->AsWord();
  const std::string today = CurrentIsoDateString();
  const std::string title = impl_->doc->Metadata().title.empty() ? "Untitled" : impl_->doc->Metadata().title;
  const std::string author = impl_->doc->Metadata().creator.empty() ? "Author" : impl_->doc->Metadata().creator;
  const std::string word_cnt = std::to_string(CountWordDocumentWords(w));
  std::size_t dyn_changed = 0;

  auto refresh_para = [&](OfficeParagraph& p) {
    for (auto& run : p.runs) {
      if (run.dynamic_field.empty()) continue;
      std::string next;
      if (run.dynamic_field == "DATE") next = today;
      else if (run.dynamic_field == "TITLE") next = title;
      else if (run.dynamic_field == "AUTHOR") next = author;
      else if (run.dynamic_field == "NUMWORDS") next = word_cnt;
      else continue;
      if (run.text != next) {
        run.text = std::move(next);
        ++dyn_changed;
      }
    }
  };
  auto refresh_tbl = [&](auto&& self, OfficeTable& tbl) -> void {
    for (auto& row : tbl.rows) {
      for (auto& cell : row.cells) {
        for (auto& p : cell.paragraphs) refresh_para(p);
        for (auto& nt : cell.nested_tables) self(self, nt);
      }
    }
  };
  for (auto& blk : w.blocks) {
    if (blk.kind == BlockKind::Paragraph) refresh_para(blk.paragraph);
    else if (blk.kind == BlockKind::Table) refresh_tbl(refresh_tbl, blk.table);
  }
  for (auto& hf : w.headers_footers) {
    for (auto& hp : hf.paragraphs) refresh_para(hp);
  }

  if (dyn_changed > 0) {
    impl_->dirty = true;
    impl_->NotifyDocChanged();
  } else {
    impl_->RollbackUndoDetach();
  }
  return updated + dyn_changed;
}

std::vector<std::string> WordController::ExtractMergeFields(const OfficeDocument& template_doc) {
  std::vector<std::string> out;
  const WordDocument* w = template_doc.AsWord();
  if (!w) return out;
  std::unordered_set<std::string> seen;
  for (const auto& blk : w->blocks) {
    if (blk.kind == BlockKind::Paragraph) CollectParagraphMergeFields(blk.paragraph, out, seen);
    else if (blk.kind == BlockKind::Table) CollectTableMergeFields(blk.table, out, seen);
    else if (blk.kind == BlockKind::ContentControl) CollectMergeTokensFromText(blk.content_control.value, out, seen);
  }
  CollectMergeTokensFromText(w->header_text, out, seen);
  CollectMergeTokensFromText(w->footer_text, out, seen);
  CollectMergeTokensFromText(w->first_page_header_text, out, seen);
  CollectMergeTokensFromText(w->first_page_footer_text, out, seen);
  CollectMergeTokensFromText(w->even_page_header_text, out, seen);
  CollectMergeTokensFromText(w->even_page_footer_text, out, seen);
  for (const auto& hf : w->headers_footers) {
    for (const auto& hp : hf.paragraphs) CollectParagraphMergeFields(hp, out, seen);
  }
  for (const auto& fn : w->footnotes) {
    for (const auto& fp : fn.paragraphs) CollectParagraphMergeFields(fp, out, seen);
  }
  for (const auto& en : w->endnotes) {
    for (const auto& ep : en.paragraphs) CollectParagraphMergeFields(ep, out, seen);
  }
  return out;
}

std::vector<OfficeDocument> WordController::MailMerge(
    const OfficeDocument& template_doc,
    const std::vector<std::unordered_map<std::string, std::string>>& records) {
  std::vector<OfficeDocument> results;
  if (!template_doc.AsWord()) return results;
  results.reserve(records.size());
  for (const auto& rec : records) {
    OfficeDocument merged = template_doc;
    auto* w = merged.AsWord();
    for (auto& blk : w->blocks) {
      if (blk.kind == BlockKind::Paragraph) {
        SubstituteParagraphMergeFields(blk.paragraph, rec);
      } else if (blk.kind == BlockKind::Table) {
        SubstituteTableMergeFields(blk.table, rec);
      } else if (blk.kind == BlockKind::ContentControl) {
        blk.content_control.value = ReplaceMergeTokensInText(blk.content_control.value, rec);
      } else if (blk.kind == BlockKind::Shape) {
        blk.shape.text = ReplaceMergeTokensInText(blk.shape.text, rec);
      }
    }
    w->header_text = ReplaceMergeTokensInText(w->header_text, rec);
    w->footer_text = ReplaceMergeTokensInText(w->footer_text, rec);
    w->first_page_header_text = ReplaceMergeTokensInText(w->first_page_header_text, rec);
    w->first_page_footer_text = ReplaceMergeTokensInText(w->first_page_footer_text, rec);
    w->even_page_header_text = ReplaceMergeTokensInText(w->even_page_header_text, rec);
    w->even_page_footer_text = ReplaceMergeTokensInText(w->even_page_footer_text, rec);
    for (auto& hf : w->headers_footers) {
      for (auto& hp : hf.paragraphs) SubstituteParagraphMergeFields(hp, rec);
    }
    for (auto& fn : w->footnotes) {
      for (auto& fp : fn.paragraphs) SubstituteParagraphMergeFields(fp, rec);
    }
    for (auto& en : w->endnotes) {
      for (auto& ep : en.paragraphs) SubstituteParagraphMergeFields(ep, rec);
    }
    results.push_back(std::move(merged));
  }
  return results;
}

OfficeDocument WordController::MailMergeCombined(
    const OfficeDocument& template_doc,
    const std::vector<std::unordered_map<std::string, std::string>>& records) {
  auto individual = MailMerge(template_doc, records);
  if (individual.empty()) return template_doc;
  OfficeDocument combined = std::move(individual.front());
  auto* dst = combined.AsWord();
  for (std::size_t i = 1; i < individual.size(); ++i) {
    dst->blocks.push_back(DocumentBlock{.kind = BlockKind::PageBreak});
    auto* src = individual[i].AsWord();
    if (!src) continue;
    for (auto& blk : src->blocks) {
      dst->blocks.push_back(std::move(blk));
    }
  }
  return combined;
}

std::vector<OfficeDocument> WordController::MailMergeFromCsv(const OfficeDocument& template_doc,
                                                             std::string_view csv_text) {
  std::vector<std::unordered_map<std::string, std::string>> records;
  if (csv_text.empty() || !template_doc.AsWord()) return {};
  try {
    std::string buf(csv_text);
    std::istringstream iss(buf);
    rapidcsv::Document csv(iss, rapidcsv::LabelParams(0, -1));
    const std::vector<std::string> headers = csv.GetColumnNames();
    const std::size_t row_count = csv.GetRowCount();
    records.reserve(row_count);
    for (std::size_t r = 0; r < row_count; ++r) {
      std::unordered_map<std::string, std::string> row_map;
      for (std::size_t c = 0; c < headers.size(); ++c) {
        row_map[headers[c]] = csv.GetCell<std::string>(c, r);
      }
      records.push_back(std::move(row_map));
    }
  } catch (...) {
    return {};
  }
  return MailMerge(template_doc, records);
}

} // namespace huxerui::office
