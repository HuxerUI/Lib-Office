#include "internal/controller_state.h"

namespace huxerui::office {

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

bool OfficeController::ShowRuler() const { (void)state_->ObserveUi(); return state_->show_ruler; }
void OfficeController::SetShowRuler(bool show) const {
  if (state_->show_ruler != show) { state_->show_ruler = show; state_->NotifyUiChanged(); }
}

bool OfficeController::ShowFormattingMarks() const { (void)state_->ObserveUi(); return state_->show_formatting_marks; }
void OfficeController::SetShowFormattingMarks(bool show) const {
  if (state_->show_formatting_marks != show) { state_->show_formatting_marks = show; state_->NotifyUiChanged(); }
}

bool OfficeController::TrackChangesRecording() const { (void)state_->ObserveUi(); return state_->track_changes_recording; }
void OfficeController::SetTrackChangesRecording(bool enabled) const {
  if (state_->track_changes_recording != enabled) {
    state_->track_changes_recording = enabled;
    state_->NotifyUiChanged();
  }
}

std::size_t OfficeController::SelectedBlockIndex() const { (void)state_->ObserveUi(); return state_->selected_block; }
void OfficeController::SelectBlock(std::size_t block_index) const {
  if (state_->selected_block != block_index || state_->word_selection.HasRange()) {
    state_->selected_block = block_index;
    state_->selected_table_row = 0;
    state_->selected_table_col = 0;
    state_->word_selection = WordSelection{block_index, 0, 0, block_index, 0, block_index, 0};
    state_->NotifyUiChanged();
  }
}

WordSelection OfficeController::ActiveWordSelection() const {
  (void)state_->ObserveUi();
  return state_->word_selection;
}

void OfficeController::SetWordSelection(std::size_t block_index, std::size_t utf16_start,
                                        std::size_t utf16_end) const {
  const std::size_t s = std::min(utf16_start, utf16_end);
  const std::size_t e = std::max(utf16_start, utf16_end);
  const WordSelection next{block_index, s, e, block_index, utf16_start, block_index, utf16_end};
  if (state_->word_selection != next || state_->selected_block != block_index) {
    state_->selected_block = block_index;
    state_->word_selection = next;
    state_->pending_typing_style.reset();
    state_->NotifyUiChanged();
  }
}

void OfficeController::SetWordRangeSelection(std::size_t anchor_block, std::size_t anchor_utf16,
                                             std::size_t focus_block, std::size_t focus_utf16) const {
  const std::size_t s = (anchor_block == focus_block) ? std::min(anchor_utf16, focus_utf16) : focus_utf16;
  const std::size_t e = (anchor_block == focus_block) ? std::max(anchor_utf16, focus_utf16) : focus_utf16;
  const WordSelection next{focus_block, s, e, anchor_block, anchor_utf16, focus_block, focus_utf16};
  if (state_->word_selection != next || state_->selected_block != focus_block) {
    state_->selected_block = focus_block;
    state_->word_selection = next;
    state_->pending_typing_style.reset();
    state_->NotifyUiChanged();
  }
}

bool OfficeController::ReplaceWordSelection(std::string_view replacement) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (cur_blocks.empty()) return false;
  const auto [sb_raw, so_raw] = state_->word_selection.OrderedStart();
  const auto [eb_raw, eo_raw] = state_->word_selection.OrderedEnd();
  const std::size_t sb = std::min(sb_raw, cur_blocks.size() - 1);
  const std::size_t eb = std::min(eb_raw, cur_blocks.size() - 1);
  if (cur_blocks[sb].kind != BlockKind::Paragraph) return false;

  // Handle multi-line pasted text by splitting on '\n'
  std::vector<std::string_view> lines;
  std::size_t lp = 0;
  while (lp <= replacement.size()) {
    const std::size_t nl = replacement.find('\n', lp);
    std::string_view seg = (nl == std::string_view::npos) ? replacement.substr(lp) : replacement.substr(lp, nl - lp);
    if (!seg.empty() && seg.back() == '\r') seg.remove_suffix(1);
    lines.push_back(seg);
    if (nl == std::string_view::npos) break;
    lp = nl + 1;
  }

  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
  auto& p_start = blocks[sb].paragraph;
  const std::string s_plain = p_start.PlainText();
  const std::size_t b_start = Utf16OffsetToUtf8Byte(s_plain, so_raw);

  // Build prefix runs from p_start [0, b_start) and suffix runs from p_end [b_end, end)
  std::vector<OfficeRun> prefix_runs;
  OfficeRun caret_style = p_start.runs.empty() ? OfficeRun{} : p_start.runs.front();
  for (const auto& r : p_start.runs) {
    if (!r.is_deletion && !r.hidden) { caret_style = r; break; }
  }
  {
    std::size_t pos = 0;
    for (const auto& r : p_start.runs) {
      if (r.is_deletion || r.hidden) { prefix_runs.push_back(r); continue; }
      const std::size_t r_end = pos + r.text.size();
      if (r_end <= b_start) {
        caret_style = r;
        prefix_runs.push_back(r);
      } else if (pos < b_start) {
        caret_style = r;
        OfficeRun l = r;
        l.text = r.text.substr(0, b_start - pos);
        prefix_runs.push_back(std::move(l));
      } else if (pos == b_start && prefix_runs.empty()) {
        caret_style = r;
      }
      pos = r_end;
    }
  }
  if (state_->pending_typing_style.has_value()) {
    caret_style = *state_->pending_typing_style;
  }
  caret_style.text.clear();

  std::vector<OfficeRun> suffix_runs;
  if (eb < blocks.size() && blocks[eb].kind == BlockKind::Paragraph) {
    const auto& p_end = blocks[eb].paragraph;
    const std::string e_plain = p_end.PlainText();
    const std::size_t b_end = Utf16OffsetToUtf8Byte(e_plain, eo_raw);
    std::size_t pos = 0;
    for (const auto& r : p_end.runs) {
      if (r.is_deletion || r.hidden) continue;
      const std::size_t r_end = pos + r.text.size();
      if (pos >= b_end) {
        suffix_runs.push_back(r);
      } else if (r_end > b_end) {
        OfficeRun rr = r;
        rr.text = r.text.substr(b_end - pos);
        suffix_runs.push_back(std::move(rr));
      }
      pos = r_end;
    }
  }

  // Erase blocks (sb + 1 .. eb) if cross-paragraph
  if (eb > sb && eb < blocks.size()) {
    blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(sb + 1),
                 blocks.begin() + static_cast<std::ptrdiff_t>(eb + 1));
  }

  std::string deleted_for_track;
  if (state_->track_changes_recording && sb == eb && eb < blocks.size() && blocks[eb].kind == BlockKind::Paragraph) {
    const std::size_t b_end = Utf16OffsetToUtf8Byte(s_plain, eo_raw);
    if (b_end > b_start && b_end <= s_plain.size()) {
      deleted_for_track = s_plain.substr(b_start, b_end - b_start);
    }
  }
  const std::string track_author =
      state_->doc->Metadata().creator.empty() ? "User" : state_->doc->Metadata().creator;
  const std::string track_loc = "docx:block=" + std::to_string(sb + 1);

  std::size_t final_block = sb;
  std::size_t final_u16 = so_raw;
  if (lines.size() <= 1) {
    const std::string_view ins = lines.empty() ? std::string_view{} : lines.front();
    std::vector<OfficeRun> merged = std::move(prefix_runs);
    if (state_->track_changes_recording && !deleted_for_track.empty()) {
      OfficeRun del = caret_style;
      del.text = deleted_for_track;
      del.is_deletion = true;
      del.is_insertion = false;
      del.revision_author = track_author;
      merged.push_back(std::move(del));
      auto& tcs = state_->doc->Word()->tracked_changes;
      tcs.push_back(TrackedChange{
          TrackedChange::Kind::Deletion, std::to_string(tcs.size() + 1),
          track_author, "", deleted_for_track, track_loc});
    }
    if (!ins.empty()) {
      OfficeRun nr = caret_style;
      nr.text = std::string(ins);
      if (state_->track_changes_recording) {
        nr.is_insertion = true;
        nr.is_deletion = false;
        nr.revision_author = track_author;
        auto& tcs = state_->doc->Word()->tracked_changes;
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

  state_->selected_block = final_block;
  state_->word_selection = WordSelection{final_block, final_u16, final_u16, final_block, final_u16, final_block, final_u16};
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::ActiveWordPage() const {
  (void)state_->ObserveUi();
  return std::max<std::size_t>(1, state_->word_active_page);
}

std::size_t OfficeController::WordPageCount() const {
  (void)state_->ObserveUi();
  return std::max<std::size_t>(1, state_->word_page_count);
}

OfficeRun OfficeController::ActiveWordRunStyle() const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  if (state_->pending_typing_style.has_value()) {
    return *state_->pending_typing_style;
  }
  if (!state_->doc || !state_->doc->Word()) return {};
  const auto& blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= blocks.size()) return {};
  const auto& blk = blocks[state_->selected_block];
  if (blk.kind == BlockKind::Paragraph) {
    return SampleRunAtWordSelection(blk.paragraph, state_->word_selection, state_->selected_block);
  }
  if (blk.kind == BlockKind::TextBox) {
    OfficeTableCell tmp;
    tmp.paragraphs = blk.textbox_paragraphs;
    return SampleRunInTableCell(tmp, state_->word_selection.OrderedStart().second);
  }
  if (blk.kind == BlockKind::Table) {
    const std::size_t r = state_->word_selection.in_table_cell ? state_->word_selection.focus_row : state_->selected_table_row;
    const std::size_t c = state_->word_selection.in_table_cell ? state_->word_selection.focus_col : state_->selected_table_col;
    if (r < blk.table.rows.size() && c < blk.table.rows[r].cells.size()) {
      const std::size_t probe = state_->word_selection.in_table_cell
                                    ? std::get<2>(state_->word_selection.OrderedTableStart())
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

std::optional<OfficeRun> OfficeController::PendingTypingStyle() const {
  (void)state_->ObserveUi();
  return state_->pending_typing_style;
}

void OfficeController::SetPendingTypingStyle(std::optional<OfficeRun> style) const {
  if (style) style->text.clear();
  if (state_->pending_typing_style != style) {
    state_->pending_typing_style = std::move(style);
    state_->NotifyUiChanged();
  }
}

void OfficeController::SetTypingCaretMode(bool active) const {
  state_->typing_caret_mode = active;
  if (!active) state_->pending_typing_style.reset();
}

std::size_t OfficeController::SplitParagraphAt(std::size_t block_index, std::size_t utf16_offset) const {
  if (!state_->doc || !state_->doc->Word()) return block_index;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Paragraph) return block_index;
  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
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
  next_p.list = para.list;
  next_p.heading_level = 0;
  next_p.style_id = "Normal";

  para.runs = std::move(left_runs);
  CoalesceRuns(para.runs);
  CoalesceRuns(next_p.runs);

  const std::size_t new_idx = block_index + 1;
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(new_idx),
                DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(next_p)});
  state_->selected_block = new_idx;
  state_->word_selection = WordSelection{new_idx, 0, 0, new_idx, 0, new_idx, 0};
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return new_idx;
}

std::optional<std::size_t> OfficeController::MergeParagraphWithPrevious(std::size_t block_index) const {
  if (!state_->doc || !state_->doc->Word() || block_index == 0) return std::nullopt;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Paragraph ||
      cur[block_index - 1].kind != BlockKind::Paragraph) {
    return std::nullopt;
  }
  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
  auto& prev = blocks[block_index - 1].paragraph;
  auto& curr = blocks[block_index].paragraph;
  const std::size_t join_u16 = Utf8ToUtf16Len(prev.PlainText());
  for (auto& r : curr.runs) {
    if (!r.text.empty()) prev.runs.push_back(std::move(r));
  }
  CoalesceRuns(prev.runs);
  blocks.erase(blocks.begin() + static_cast<std::ptrdiff_t>(block_index));
  state_->selected_block = block_index - 1;
  state_->word_selection = WordSelection{block_index - 1, join_u16, join_u16, block_index - 1, join_u16, block_index - 1, join_u16};
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return join_u16;
}

std::pair<std::size_t, std::size_t> OfficeController::SelectedTableCell() const {
  (void)state_->ObserveUi();
  return {state_->selected_table_row, state_->selected_table_col};
}

void OfficeController::SelectTableCell(std::size_t block_index, std::size_t row, std::size_t col) const {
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
  if (state_->selected_block != block_index || state_->selected_table_row != row ||
      state_->selected_table_col != col || state_->word_selection != next) {
    state_->selected_block = block_index;
    state_->selected_table_row = row;
    state_->selected_table_col = col;
    state_->word_selection = next;
    state_->NotifyUiChanged();
  }
}

void OfficeController::SetTableCellSelection(std::size_t block_index, std::size_t anchor_row, std::size_t anchor_col,
                                             std::size_t anchor_utf16, std::size_t focus_row, std::size_t focus_col,
                                             std::size_t focus_utf16) const {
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
  if (state_->selected_block != block_index || state_->selected_table_row != focus_row ||
      state_->selected_table_col != focus_col || state_->word_selection != next) {
    state_->selected_block = block_index;
    state_->selected_table_row = focus_row;
    state_->selected_table_col = focus_col;
    state_->word_selection = next;
    state_->pending_typing_style.reset();
    state_->NotifyUiChanged();
  }
}

bool OfficeController::ReplaceTableCellRange(std::size_t block_index, std::size_t row, std::size_t col,
                                             std::size_t utf16_start, std::size_t utf16_end,
                                             std::string_view replacement) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur_blocks[block_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;

  const std::size_t u16_s = std::min(utf16_start, utf16_end);
  const std::size_t u16_e = std::max(utf16_start, utf16_end);
  if (u16_s == u16_e && replacement.empty()) return false;

  std::vector<std::string_view> lines;
  std::size_t lp = 0;
  while (lp <= replacement.size()) {
    const std::size_t nl = replacement.find('\n', lp);
    std::string_view seg = (nl == std::string_view::npos) ? replacement.substr(lp) : replacement.substr(lp, nl - lp);
    if (!seg.empty() && seg.back() == '\r') seg.remove_suffix(1);
    lines.push_back(seg);
    if (nl == std::string_view::npos) break;
    lp = nl + 1;
  }

  state_->PushUndoAndDetach();
  auto& cell = state_->doc->Word()->blocks[block_index].table.rows[row].cells[col];
  if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();

  auto locate = [&](std::size_t off) -> std::pair<std::size_t, std::size_t> {
    std::size_t cursor = 0;
    for (std::size_t pi = 0; pi < cell.paragraphs.size(); ++pi) {
      const std::size_t plen = Utf8ToUtf16Len(cell.paragraphs[pi].PlainText());
      if (off <= cursor + plen || pi + 1 == cell.paragraphs.size()) {
        return {pi, std::min(off > cursor ? off - cursor : 0, plen)};
      }
      cursor += plen + 1;
    }
    return {cell.paragraphs.size() - 1, 0};
  };

  const auto [ps, so] = locate(u16_s);
  const auto [pe, eo] = locate(u16_e);

  const auto& p_start = cell.paragraphs[ps];
  const std::string s_plain = p_start.PlainText();
  const std::size_t b_start = Utf16OffsetToUtf8Byte(s_plain, so);

  std::vector<OfficeRun> prefix_runs;
  OfficeRun caret_style = p_start.runs.empty() ? OfficeRun{} : p_start.runs.front();
  for (const auto& r : p_start.runs) {
    if (!r.is_deletion && !r.hidden) { caret_style = r; break; }
  }
  {
    std::size_t pos = 0;
    for (const auto& r : p_start.runs) {
      if (r.is_deletion || r.hidden) { prefix_runs.push_back(r); continue; }
      const std::size_t r_end = pos + r.text.size();
      if (r_end <= b_start) {
        caret_style = r;
        prefix_runs.push_back(r);
      } else if (pos < b_start) {
        caret_style = r;
        OfficeRun l = r;
        l.text = r.text.substr(0, b_start - pos);
        prefix_runs.push_back(std::move(l));
      } else if (pos == b_start && prefix_runs.empty()) {
        caret_style = r;
      }
      pos = r_end;
    }
  }
  if (state_->pending_typing_style.has_value()) {
    caret_style = *state_->pending_typing_style;
  }
  caret_style.text.clear();

  std::vector<OfficeRun> suffix_runs;
  {
    const auto& p_end = cell.paragraphs[pe];
    const std::string e_plain = p_end.PlainText();
    const std::size_t b_end = Utf16OffsetToUtf8Byte(e_plain, eo);
    std::size_t pos = 0;
    for (const auto& r : p_end.runs) {
      if (r.is_deletion || r.hidden) continue;
      const std::size_t r_end = pos + r.text.size();
      if (pos >= b_end) {
        suffix_runs.push_back(r);
      } else if (r_end > b_end) {
        OfficeRun rr = r;
        rr.text = r.text.substr(b_end - pos);
        suffix_runs.push_back(std::move(rr));
      }
      pos = r_end;
    }
  }

  if (pe > ps) {
    cell.paragraphs.erase(cell.paragraphs.begin() + static_cast<std::ptrdiff_t>(ps + 1),
                          cell.paragraphs.begin() + static_cast<std::ptrdiff_t>(pe + 1));
  }

  if (lines.size() <= 1) {
    const std::string_view ins = lines.empty() ? std::string_view{} : lines.front();
    std::vector<OfficeRun> merged = std::move(prefix_runs);
    if (!ins.empty()) {
      OfficeRun nr = caret_style;
      nr.text = std::string(ins);
      merged.push_back(std::move(nr));
    }
    for (auto& sr : suffix_runs) merged.push_back(std::move(sr));
    cell.paragraphs[ps].runs = std::move(merged);
    CoalesceRuns(cell.paragraphs[ps].runs);
  } else {
    std::vector<OfficeRun> first_runs = std::move(prefix_runs);
    if (!lines.front().empty()) {
      OfficeRun nr = caret_style;
      nr.text = std::string(lines.front());
      first_runs.push_back(std::move(nr));
    }
    cell.paragraphs[ps].runs = std::move(first_runs);
    CoalesceRuns(cell.paragraphs[ps].runs);

    const ParagraphAlign align = cell.paragraphs[ps].align;
    for (std::size_t li = 1; li < lines.size(); ++li) {
      OfficeParagraph np;
      np.align = align;
      if (!lines[li].empty()) {
        OfficeRun nr = caret_style;
        nr.text = std::string(lines[li]);
        np.runs.push_back(std::move(nr));
      }
      if (li + 1 == lines.size()) {
        for (auto& sr : suffix_runs) np.runs.push_back(std::move(sr));
      }
      CoalesceRuns(np.runs);
      cell.paragraphs.insert(cell.paragraphs.begin() + static_cast<std::ptrdiff_t>(ps + li), std::move(np));
    }
  }

  const std::size_t final_u16 = u16_s + Utf8ToUtf16Len(replacement);
  state_->selected_block = block_index;
  state_->selected_table_row = row;
  state_->selected_table_col = col;
  state_->word_selection = WordSelection{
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
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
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
  if (block_index >= state_->doc->Word()->blocks.size() ||
      state_->doc->Word()->blocks[block_index].kind != BlockKind::Paragraph) {
    return false;
  }
  const std::string old_text = state_->doc->Word()->blocks[block_index].paragraph.PlainText();
  if (old_text == new_text) return false;
  state_->PushUndoAndDetach();
  if (state_->track_changes_recording) {
    auto& w = *state_->doc->Word();
    auto& p = w.blocks[block_index].paragraph;
    OfficeRun base = p.runs.empty() ? OfficeRun{} : p.runs.front();
    p.runs.clear();
    if (!old_text.empty()) {
      OfficeRun del = base;
      del.text = old_text;
      del.is_deletion = true;
      del.is_insertion = false;
      del.revision_author = state_->doc->Metadata().creator.empty() ? "User" : state_->doc->Metadata().creator;
      p.runs.push_back(std::move(del));
      w.tracked_changes.push_back(TrackedChange{
          TrackedChange::Kind::Deletion, std::to_string(w.tracked_changes.size() + 1),
          state_->doc->Metadata().creator.empty() ? "User" : state_->doc->Metadata().creator,
          "", old_text, "docx:block=" + std::to_string(block_index + 1)});
    }
    if (!new_text.empty()) {
      OfficeRun ins = base;
      ins.text = new_text;
      ins.is_insertion = true;
      ins.is_deletion = false;
      ins.revision_author = state_->doc->Metadata().creator.empty() ? "User" : state_->doc->Metadata().creator;
      p.runs.push_back(std::move(ins));
      w.tracked_changes.push_back(TrackedChange{
          TrackedChange::Kind::Insertion, std::to_string(w.tracked_changes.size() + 1),
          state_->doc->Metadata().creator.empty() ? "User" : state_->doc->Metadata().creator,
          "", new_text, "docx:block=" + std::to_string(block_index + 1)});
    }
  } else {
    ApplyDeltaEditPreservingRuns(state_->doc->Word()->blocks[block_index].paragraph, new_text);
  }
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertParagraphAfter(std::size_t block_index, std::string text) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t pos = std::min(block_index + 1, blocks.size());
  OfficeParagraph p;
  if (!text.empty()) p.runs.push_back(OfficeRun{.text = std::move(text)});
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos),
                DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

bool OfficeController::EditTableCellText(std::size_t block_index, std::size_t row, std::size_t col,
                                         std::string new_text) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur_blocks[block_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;
  if (cur_tbl.rows[row].cells[col].PlainText() == new_text) return false;
  state_->PushUndoAndDetach();
  auto& cell = state_->doc->Word()->blocks[block_index].table.rows[row].cells[col];
  if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();
  cell.paragraphs.resize(1);
  OfficeRun base = cell.paragraphs[0].runs.empty() ? OfficeRun{} : cell.paragraphs[0].runs.front();
  base.text = std::move(new_text);
  cell.paragraphs[0].runs = {std::move(base)};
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

namespace {
template <class StateT, class Fn>
bool ApplyWordCharStyle(StateT& st, const OfficeController& ctrl, Fn&& fn) {
  if (!st.doc || !st.doc->Word()) return false;
  if (st.typing_caret_mode && !st.word_selection.HasRange()) {
    OfficeRun pending = st.pending_typing_style.value_or(ctrl.ActiveWordRunStyle());
    fn(pending);
    pending.text.clear();
    st.pending_typing_style = std::move(pending);
    st.NotifyUiChanged();
    return true;
  }
  st.pending_typing_style.reset();
  st.PushUndoAndDetach();
  if (!MutateSelectedWordBlocks(*st.doc->Word(), st.word_selection, st.selected_block, std::forward<Fn>(fn))) {
    st.RollbackUndoDetach();
    return false;
  }
  st.dirty = true;
  st.NotifyDocChanged();
  return true;
}
} // namespace

bool OfficeController::ToggleSelectedParagraphBold() const {
  const bool next = !ActiveWordRunStyle().bold;
  return ApplyWordCharStyle(*state_, *this, [next](OfficeRun& r) { r.bold = next; });
}

bool OfficeController::ToggleSelectedParagraphItalic() const {
  const bool next = !ActiveWordRunStyle().italic;
  return ApplyWordCharStyle(*state_, *this, [next](OfficeRun& r) { r.italic = next; });
}

bool OfficeController::ToggleSelectedParagraphUnderline() const {
  const bool next = !ActiveWordRunStyle().underline;
  return ApplyWordCharStyle(*state_, *this, [next](OfficeRun& r) { r.underline = next; });
}

bool OfficeController::ToggleSelectedParagraphStrike() const {
  const bool next = !ActiveWordRunStyle().strikethrough;
  return ApplyWordCharStyle(*state_, *this, [next](OfficeRun& r) { r.strikethrough = next; });
}

bool OfficeController::ToggleSelectedParagraphSuperscript() const {
  const bool next = !ActiveWordRunStyle().superscript;
  return ApplyWordCharStyle(*state_, *this, [next](OfficeRun& r) {
    r.superscript = next;
    if (next) r.subscript = false;
  });
}

bool OfficeController::ToggleSelectedParagraphSubscript() const {
  const bool next = !ActiveWordRunStyle().subscript;
  return ApplyWordCharStyle(*state_, *this, [next](OfficeRun& r) {
    r.subscript = next;
    if (next) r.superscript = false;
  });
}

bool OfficeController::SetSelectedParagraphFontFamily(std::string family) const {
  return ApplyWordCharStyle(*state_, *this, [&family](OfficeRun& r) { r.font_family = family; });
}

bool OfficeController::SetSelectedParagraphHighlight(std::string highlight_rgb) const {
  return ApplyWordCharStyle(*state_, *this, [&highlight_rgb](OfficeRun& r) { r.highlight = highlight_rgb; });
}

bool OfficeController::ApplySelectedFontSettings(const FontSettings& settings) const {
  const double sz = std::clamp(settings.font_size_pt, 6.0, 144.0);
  const double sp = std::clamp(settings.char_spacing_pt, -10.0, 60.0);
  const int sc = std::clamp(settings.char_scale_percent, 50, 200);
  return ApplyWordCharStyle(*state_, *this, [&](OfficeRun& r) {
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

bool OfficeController::ClearSelectedParagraphFormatting() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size()) return false;
  if (cur_blocks[state_->selected_block].kind == BlockKind::Table) {
    state_->PushUndoAndDetach();
    const bool ok = MutateSelectedWordBlocks(*state_->doc->Word(), state_->word_selection, state_->selected_block,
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
    if (!ok) { state_->RollbackUndoDetach(); return false; }
    state_->dirty = true;
    state_->NotifyDocChanged();
    return true;
  }
  if (cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  p.heading_level = 0;
  p.style_id = "Normal";
  p.align = ParagraphAlign::Left;
  p.indent_left_pt = 0.0;
  p.line_spacing = 1.15;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AdjustSelectedParagraphIndent(double delta_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  p.indent_left_pt = std::clamp(p.indent_left_pt + delta_pt, 0.0, 216.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphIndent(double left_indent_pt, double first_line_indent_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  p.indent_left_pt = std::clamp(left_indent_pt, 0.0, 240.0);
  p.first_line_indent_pt = std::clamp(first_line_indent_pt, -72.0, 120.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphSpacing(double space_before_pt, double space_after_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  p.space_before_pt = std::clamp(space_before_pt, 0.0, 72.0);
  p.space_after_pt = std::clamp(space_after_pt, 0.0, 72.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleParagraphChecklistChecked(std::size_t block_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (block_index >= cur_blocks.size() || cur_blocks[block_index].kind != BlockKind::Paragraph) return false;
  if (!cur_blocks[block_index].paragraph.list.has_value()) return false;
  const std::string& m = cur_blocks[block_index].paragraph.list->marker;
  if (m != "[ ]" && m != "[x]") return false;
  state_->PushUndoAndDetach();
  auto& lst = *state_->doc->Word()->blocks[block_index].paragraph.list;
  lst.marker = (lst.marker == "[ ]") ? "[x]" : "[ ]";
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AdjustSelectedParagraphListLevel(int delta) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  if (!cur_blocks[state_->selected_block].paragraph.list.has_value()) return false;
  state_->PushUndoAndDetach();
  auto& lst = *state_->doc->Word()->blocks[state_->selected_block].paragraph.list;
  const int next_lvl = std::clamp(static_cast<int>(lst.level) + delta, 0, 3);
  lst.level = static_cast<std::uint32_t>(next_lvl);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectionHyperlink(std::string url, std::string display_label) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (state_->word_selection.HasRange()) {
    return ApplyWordCharStyle(*state_, *this, [&url](OfficeRun& r) { r.hyperlink = url; });
  }
  if (url.empty()) {
    return ApplyWordCharStyle(*state_, *this, [](OfficeRun& r) { r.hyperlink.clear(); });
  }
  const std::string label = display_label.empty() ? url : std::move(display_label);
  const auto prev_pending = state_->pending_typing_style;
  OfficeRun link_run = ActiveWordRunStyle();
  link_run.hyperlink = std::move(url);
  state_->pending_typing_style = link_run;
  bool ok = false;
  if (state_->selected_block < state_->doc->Word()->blocks.size() &&
      state_->doc->Word()->blocks[state_->selected_block].kind == BlockKind::Table) {
    const std::size_t r = state_->word_selection.in_table_cell ? state_->word_selection.focus_row : state_->selected_table_row;
    const std::size_t c = state_->word_selection.in_table_cell ? state_->word_selection.focus_col : state_->selected_table_col;
    const std::size_t u = state_->word_selection.in_table_cell ? state_->word_selection.focus_utf16 : 0;
    ok = ReplaceTableCellRange(state_->selected_block, r, c, u, u, label);
  } else {
    ok = ReplaceWordSelection(label);
  }
  state_->pending_typing_style = prev_pending;
  return ok;
}

bool OfficeController::SetSelectedParagraphLineSpacing(double spacing) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size() || cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[state_->selected_block].paragraph.line_spacing = std::clamp(spacing, 1.0, 3.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetWordPageMargins(double left_right_pt, double top_bottom_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  auto& secs = state_->doc->Word()->sections;
  if (secs.empty()) secs.emplace_back();
  secs[0].margin_left_pt = std::clamp(left_right_pt, 24.0, 144.0);
  secs[0].margin_right_pt = std::clamp(left_right_pt, 24.0, 144.0);
  secs[0].margin_top_pt = std::clamp(top_bottom_pt, 24.0, 144.0);
  secs[0].margin_bottom_pt = std::clamp(top_bottom_pt, 24.0, 144.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetWordPageMarginsLR(double left_pt, double right_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  auto& secs = state_->doc->Word()->sections;
  if (secs.empty()) secs.emplace_back();
  secs[0].margin_left_pt = std::clamp(left_pt, 24.0, 180.0);
  secs[0].margin_right_pt = std::clamp(right_pt, 24.0, 180.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleWordPageOrientation() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  auto& secs = state_->doc->Word()->sections;
  if (secs.empty()) secs.emplace_back();
  secs[0].landscape = !secs[0].landscape;
  std::swap(secs[0].width_pt, secs[0].height_pt);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertTextBox(std::string text) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  OfficeParagraph p;
  p.runs.push_back(OfficeRun{.text = std::move(text)});
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos),
                DocumentBlock{.kind = BlockKind::TextBox, .textbox_paragraphs = {std::move(p)}});
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

bool OfficeController::AddWordComment(std::string author, std::string text) const {
  if (!state_->doc || !state_->doc->Word() || text.empty()) return false;
  state_->PushUndoAndDetach();
  auto& comments = state_->doc->Word()->comments;
  comments.push_back(OfficeComment{
      .id = std::to_string(comments.size() + 1),
      .author = author.empty() ? "Reviewer" : std::move(author),
      .text = std::move(text),
      .anchor = "docx:block=" + std::to_string(state_->selected_block + 1),
  });
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ReplyToWordComment(std::size_t comment_index, std::string author,
                                          std::string reply_text) const {
  if (!state_->doc || !state_->doc->Word() || reply_text.empty()) return false;
  if (comment_index >= state_->doc->Word()->comments.size()) return false;
  state_->PushUndoAndDetach();
  const std::string who = author.empty() ? "You" : std::move(author);
  state_->doc->Word()->comments[comment_index].replies.push_back(who + ": " + std::move(reply_text));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleWordCommentResolved(std::size_t comment_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (comment_index >= state_->doc->Word()->comments.size()) return false;
  state_->PushUndoAndDetach();
  auto& c = state_->doc->Word()->comments[comment_index];
  c.resolved = !c.resolved;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteWordComment(std::size_t comment_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (comment_index >= state_->doc->Word()->comments.size()) return false;
  state_->PushUndoAndDetach();
  auto& cs = state_->doc->Word()->comments;
  cs.erase(cs.begin() + static_cast<std::ptrdiff_t>(comment_index));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphAlign(ParagraphAlign align) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur_blocks.size()) return false;
  if (cur_blocks[state_->selected_block].kind == BlockKind::Table) {
    return SetTableCellAlign(state_->selected_block, state_->selected_table_row, state_->selected_table_col, align);
  }
  if (cur_blocks[state_->selected_block].kind != BlockKind::Paragraph) return false;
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
  return ApplyWordCharStyle(*state_, *this, [&color_rgb](OfficeRun& r) { r.color_rgb = color_rgb; });
}

bool OfficeController::AdjustSelectedParagraphFontSize(double delta_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  const std::size_t sb = state_->word_selection.HasRange() ? state_->word_selection.OrderedStart().first : state_->selected_block;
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
  const double cur = ActiveWordRunStyle().font_size_pt.value_or(base);
  const double next = std::clamp(cur + delta_pt, 5.0, 72.0);
  return ApplyWordCharStyle(*state_, *this, [next](OfficeRun& r) { r.font_size_pt = next; });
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

bool OfficeController::AcceptTrackedChange(std::size_t change_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_tcs = state_->doc->Word()->tracked_changes;
  if (change_index >= cur_tcs.size()) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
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
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RejectTrackedChange(std::size_t change_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur_tcs = state_->doc->Word()->tracked_changes;
  if (change_index >= cur_tcs.size()) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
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

std::size_t OfficeController::InsertTableOfContents(std::string title, std::uint32_t max_level,
                                                    bool show_page_numbers) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  const auto& cur_blocks = state_->doc->Word()->blocks;
  // If a structured TOC block already exists, update it in place instead of duplicating.
  for (std::size_t i = 0; i < cur_blocks.size(); ++i) {
    if (cur_blocks[i].kind == BlockKind::Toc) {
      state_->PushUndoAndDetach();
      auto& w = *state_->doc->Word();
      auto& toc = w.blocks[i].toc;
      if (!title.empty()) toc.title = std::move(title);
      toc.max_level = std::clamp<std::uint32_t>(max_level, 1, 6);
      toc.show_page_numbers = show_page_numbers;
      toc.entries = BuildTocEntriesFromWord(w, toc.max_level);
      state_->selected_block = i;
      state_->dirty = true;
      state_->RefreshSearch();
      state_->NotifyDocChanged();
      return i;
    }
  }
  const auto outline = state_->doc->Word()->BuildOutline();
  if (outline.empty()) return 0;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  auto& blocks = w.blocks;
  std::size_t insert_at = (!blocks.empty() && blocks[0].kind == BlockKind::Paragraph &&
                           blocks[0].paragraph.heading_level == 1)
                              ? 1
                              : 0;
  DocumentBlock toc_blk;
  toc_blk.kind = BlockKind::Toc;
  toc_blk.toc.title = title.empty() ? "Table of Contents" : std::move(title);
  toc_blk.toc.max_level = std::clamp<std::uint32_t>(max_level, 1, 6);
  toc_blk.toc.show_page_numbers = show_page_numbers;
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(insert_at), std::move(toc_blk));
  // Rebuild entries AFTER insertion so target_block_index reflects post-insert indices!
  w.blocks[insert_at].toc.entries = BuildTocEntriesFromWord(w, w.blocks[insert_at].toc.max_level);
  state_->selected_block = insert_at;
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return insert_at;
}

bool OfficeController::UpdateTableOfContents() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  bool has_toc = false;
  for (const auto& blk : state_->doc->Word()->blocks) {
    if (blk.kind == BlockKind::Toc) {
      has_toc = true;
      break;
    }
  }
  if (!has_toc) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  for (auto& blk : w.blocks) {
    if (blk.kind == BlockKind::Toc) {
      blk.toc.entries = BuildTocEntriesFromWord(w, blk.toc.max_level);
    }
  }
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ConfigureTableOfContents(std::size_t block_index, std::string title,
                                                std::uint32_t max_level, bool show_page_numbers) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Toc) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  auto& toc = w.blocks[block_index].toc;
  if (!title.empty()) toc.title = std::move(title);
  toc.max_level = std::clamp<std::uint32_t>(max_level, 1, 6);
  toc.show_page_numbers = show_page_numbers;
  toc.entries = BuildTocEntriesFromWord(w, toc.max_level);
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::InsertTableRow(std::size_t block_index, std::size_t row_index, bool below) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  const std::size_t cols = std::max<std::size_t>(1, tbl.ColCount());
  OfficeTableRow nr;
  for (std::size_t c = 0; c < cols; ++c) {
    nr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = ""}}}}});
  }
  const std::size_t pos = std::min(tbl.rows.size(), below ? (row_index + 1) : row_index);
  tbl.rows.insert(tbl.rows.begin() + static_cast<std::ptrdiff_t>(pos), std::move(nr));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteTableRow(std::size_t block_index, std::size_t row_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (cur[block_index].table.rows.size() <= 1 || row_index >= cur[block_index].table.rows.size()) return false;
  state_->PushUndoAndDetach();
  auto& rows = state_->doc->Word()->blocks[block_index].table.rows;
  rows.erase(rows.begin() + static_cast<std::ptrdiff_t>(row_index));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::InsertTableColumn(std::size_t block_index, std::size_t col_index, bool right) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  for (auto& r : tbl.rows) {
    const std::size_t pos = std::min(r.cells.size(), right ? (col_index + 1) : col_index);
    OfficeTableCell nc{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = r.is_header_row ? "Column" : ""}}}},
                       .is_header = r.is_header_row};
    r.cells.insert(r.cells.begin() + static_cast<std::ptrdiff_t>(pos), std::move(nc));
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteTableColumn(std::size_t block_index, std::size_t col_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (cur[block_index].table.ColCount() <= 1) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  for (auto& r : tbl.rows) {
    if (r.cells.size() > 1 && col_index < r.cells.size()) {
      r.cells.erase(r.cells.begin() + static_cast<std::ptrdiff_t>(col_index));
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetTableCellFill(std::size_t block_index, std::size_t row, std::size_t col,
                                        std::string fill_rgb) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size() || col >= cur[block_index].table.rows[row].cells.size()) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  const auto& ws = state_->word_selection;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetTableCellAlign(std::size_t block_index, std::size_t row, std::size_t col,
                                         ParagraphAlign align) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size() || col >= cur[block_index].table.rows[row].cells.size()) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  const auto& ws = state_->word_selection;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleTableHeaderRow(std::size_t block_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table || cur[block_index].table.rows.empty()) {
    return false;
  }
  state_->PushUndoAndDetach();
  auto& r0 = state_->doc->Word()->blocks[block_index].table.rows[0];
  r0.is_header_row = !r0.is_header_row;
  for (auto& c : r0.cells) c.is_header = r0.is_header_row;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleTableBandedRows(std::size_t block_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  tbl.banded_rows = !tbl.banded_rows;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleTableBorders(std::size_t block_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  tbl.show_borders = !tbl.show_borders;
  tbl.border_preset = tbl.show_borders ? TableBorderPreset::All : TableBorderPreset::None;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MergeTableCells(std::size_t block_index, std::size_t r0, std::size_t c0,
                                       std::size_t r1, std::size_t c1) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur[block_index].table;
  if (cur_tbl.rows.empty()) return false;
  if (r0 > r1) std::swap(r0, r1);
  if (c0 > c1) std::swap(c0, c1);
  if (r1 >= cur_tbl.rows.size()) r1 = cur_tbl.rows.size() - 1;
  if (r0 == r1 && c0 == c1) return false;

  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  // Normalize row lengths to rectangular grid
  std::size_t max_c = 0;
  for (const auto& row : tbl.rows) max_c = std::max(max_c, row.cells.size());
  if (c1 >= max_c) c1 = (max_c > 0) ? max_c - 1 : 0;
  if (r0 == r1 && c0 == c1) { state_->RollbackUndoDetach(); return false; }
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

  state_->selected_block = block_index;
  state_->selected_table_row = r0;
  state_->selected_table_col = c0;
  state_->word_selection = WordSelection{
      .block_index = block_index, .anchor_block = block_index, .focus_block = block_index,
      .in_table_cell = true, .anchor_row = r0, .anchor_col = c0, .focus_row = r0, .focus_col = c0,
  };
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MergeSelectedTableCells(std::size_t block_index) const {
  const auto& ws = state_->word_selection;
  if (!ws.in_table_cell || ws.anchor_block != block_index || ws.focus_block != block_index) return false;
  if (ws.anchor_row == ws.focus_row && ws.anchor_col == ws.focus_col) return false;
  return MergeTableCells(block_index, ws.anchor_row, ws.anchor_col, ws.focus_row, ws.focus_col);
}

bool OfficeController::SplitTableCell(std::size_t block_index, std::size_t row, std::size_t col) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const auto& cur_tbl = cur[block_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;

  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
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
        std::size_t owner_c = std::min(col, cells.size() - 1);
        while (owner_c > 0 && cells[owner_c].is_merged_continuation) --owner_c;
        if (owner_c < cells.size() && !cells[owner_c].is_merged_continuation) {
          cells[owner_c].col_span += 1;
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
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ResizeTableColumn(std::size_t block_index, std::size_t col, double width_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const std::size_t col_count = std::max<std::size_t>(1, cur[block_index].table.ColCount());
  if (col >= col_count) return false;

  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ResizeTableRow(std::size_t block_index, std::size_t row, double min_height_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[block_index].table.rows[row].min_height_pt = std::clamp(min_height_pt, 18.0, 420.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DistributeTableColumnsEvenly(std::size_t block_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  const std::size_t cols = cur[block_index].table.ColCount();
  if (cols == 0) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  double printable_w = 450.0;
  if (!w.sections.empty()) {
    const auto& s = w.sections.front();
    const double pw = s.landscape ? s.height_pt : s.width_pt;
    printable_w = std::max(180.0, pw - s.margin_left_pt - s.margin_right_pt);
  }
  const double each = std::clamp(printable_w / static_cast<double>(cols), 36.0, 600.0);
  auto& tbl = w.blocks[block_index].table;
  tbl.col_widths_pt.assign(cols, each);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphPagination(bool page_break_before, bool keep_with_next) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  p.page_break_before = page_break_before;
  p.keep_with_next = keep_with_next;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ApplySelectedParagraphSettings(const ParagraphSettings& settings) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (cur.empty()) return false;

  std::size_t b0 = state_->selected_block;
  std::size_t b1 = state_->selected_block;
  const auto& ws = state_->word_selection;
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

  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphTabStops(std::vector<TabStop> stops) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  for (auto& s : stops) s.position_pt = std::clamp(s.position_pt, 0.0, 1584.0);
  std::sort(stops.begin(), stops.end(), [](const TabStop& a, const TabStop& b) { return a.position_pt < b.position_pt; });
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[state_->selected_block].paragraph.tab_stops = std::move(stops);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddSelectedParagraphTabStop(double position_pt, TabAlign align) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  std::vector<TabStop> stops = cur[state_->selected_block].paragraph.tab_stops;
  stops.erase(std::remove_if(stops.begin(), stops.end(),
                             [&](const TabStop& t) { return std::fabs(t.position_pt - position_pt) < 2.0; }),
              stops.end());
  stops.push_back(TabStop{.position_pt = position_pt, .align = align});
  return SetSelectedParagraphTabStops(std::move(stops));
}

bool OfficeController::RemoveSelectedParagraphTabStop(double position_pt, double tolerance_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  std::vector<TabStop> stops = cur[state_->selected_block].paragraph.tab_stops;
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
  return SetSelectedParagraphTabStops(std::move(stops));
}

bool OfficeController::SetTableCellVerticalAlign(std::size_t block_index, std::size_t row, std::size_t col,
                                                 TableVerticalAlign valign) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  if (row >= cur[block_index].table.rows.size() || col >= cur[block_index].table.rows[row].cells.size()) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  const auto& ws = state_->word_selection;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetTableBorderPreset(std::size_t block_index, TableBorderPreset preset,
                                            std::string border_color_rgb) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  tbl.border_preset = preset;
  tbl.show_borders = (preset != TableBorderPreset::None);
  if (!border_color_rgb.empty()) {
    tbl.border_color_rgb = std::move(border_color_rgb);
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetTableCustomBorders(std::size_t block_index, TableBorderSides sides, double border_width_pt,
                                             std::string border_color_rgb) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  const bool any = sides.top || sides.bottom || sides.left || sides.right || sides.inside_h || sides.inside_v;
  tbl.custom_borders = sides;
  tbl.border_preset = any ? TableBorderPreset::Custom : TableBorderPreset::None;
  tbl.show_borders = any;
  tbl.border_width_pt = std::clamp(border_width_pt, 0.25, 6.0);
  if (!border_color_rgb.empty()) tbl.border_color_rgb = std::move(border_color_rgb);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ApplyTableProperties(std::size_t block_index, const TableProperties& props) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = state_->doc->Word()->blocks[block_index].table;
  tbl.table_align = props.align;
  tbl.width_percent = std::clamp(props.width_percent, 10.0, 100.0);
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::TransformSelectedParagraphCase(std::string_view mode) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  const bool ok = MutateSelectedWordBlocks(*state_->doc->Word(), state_->word_selection, state_->selected_block,
                                           [mode](OfficeRun& r) {
                                             if (r.is_deletion || r.hidden) return;
                                             bool word_start = true;
                                             for (char& ch : r.text) {
                                               const auto u = static_cast<unsigned char>(ch);
                                               if (u < 128U) {
                                                 if (mode == "upper") {
                                                   ch = static_cast<char>(std::toupper(u));
                                                 } else if (mode == "lower") {
                                                   ch = static_cast<char>(std::tolower(u));
                                                 } else if (mode == "title") {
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
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertImage(Bytes encoded_bytes, std::string filename,
                                          std::string caption, std::string content_type) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  auto& media = state_->doc->Media();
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
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

bool OfficeController::ResizeImageBlock(std::size_t block_index, double width_percent) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Image) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[block_index].image_width_percent = std::clamp(width_percent, 25.0, 100.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetImageBlockCaption(std::size_t block_index, std::string caption) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Image) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[block_index].image_caption = std::move(caption);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetImageBlockWrapMode(std::size_t block_index, ImageWrapMode mode) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Image) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[block_index].image_wrap = mode;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertVideo(std::string title, std::string source_path, std::string duration) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  DocumentBlock blk;
  blk.kind = BlockKind::Video;
  blk.video.title = title.empty() ? "Embedded Video" : std::move(title);
  blk.video.source_path = std::move(source_path);
  blk.video.duration_text = duration.empty() ? "01:30" : std::move(duration);
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

std::size_t OfficeController::InsertChart(ChartKind kind, std::string title,
                                          std::vector<std::string> categories, std::vector<double> values) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  DocumentBlock blk;
  blk.kind = BlockKind::Chart;
  blk.chart.kind = kind;
  blk.chart.title = title.empty() ? "Quarterly Performance" : std::move(title);
  blk.chart.categories = categories.empty() ? std::vector<std::string>{"Q1", "Q2", "Q3", "Q4"} : std::move(categories);
  blk.chart.values = values.empty() ? std::vector<double>{42.0, 68.0, 59.0, 94.0} : std::move(values);
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

bool OfficeController::SetWordChartKind(std::size_t block_index, ChartKind kind) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Chart) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[block_index].chart.kind = kind;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ResizeChartBlock(std::size_t block_index, double height_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Chart) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[block_index].chart.height_pt = std::clamp(height_pt, 100.0, 480.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditChartBlockData(std::size_t block_index, std::string title, ChartKind kind,
                                          std::vector<std::string> categories,
                                          std::vector<double> values) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::Chart) return false;
  state_->PushUndoAndDetach();
  auto& ch = state_->doc->Word()->blocks[block_index].chart;
  if (!title.empty()) ch.title = std::move(title);
  ch.kind = kind;
  if (!values.empty()) {
    ch.categories = std::move(categories);
    ch.values = std::move(values);
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ReplaceTextBoxRange(std::size_t block_index, std::size_t utf16_start, std::size_t utf16_end,
                                           std::string_view replacement) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  const auto& cur = state_->doc->Word()->blocks;
  if (block_index >= cur.size() || cur[block_index].kind != BlockKind::TextBox) return false;
  const std::size_t u16_s = std::min(utf16_start, utf16_end);
  const std::size_t u16_e = std::max(utf16_start, utf16_end);
  if (u16_s == u16_e && replacement.empty()) return false;

  std::vector<std::string_view> lines;
  std::size_t lp = 0;
  while (lp <= replacement.size()) {
    const std::size_t nl = replacement.find('\n', lp);
    std::string_view seg = (nl == std::string_view::npos) ? replacement.substr(lp) : replacement.substr(lp, nl - lp);
    if (!seg.empty() && seg.back() == '\r') seg.remove_suffix(1);
    lines.push_back(seg);
    if (nl == std::string_view::npos) break;
    lp = nl + 1;
  }

  state_->PushUndoAndDetach();
  auto& paras = state_->doc->Word()->blocks[block_index].textbox_paragraphs;
  if (paras.empty()) paras.emplace_back();

  auto locate = [&](std::size_t off) -> std::pair<std::size_t, std::size_t> {
    std::size_t cursor = 0;
    for (std::size_t pi = 0; pi < paras.size(); ++pi) {
      const std::size_t plen = Utf8ToUtf16Len(paras[pi].PlainText());
      if (off <= cursor + plen || pi + 1 == paras.size()) {
        return {pi, std::min(off > cursor ? off - cursor : 0, plen)};
      }
      cursor += plen + 1;
    }
    return {paras.size() - 1, 0};
  };

  const auto [ps, so] = locate(u16_s);
  const auto [pe, eo] = locate(u16_e);
  const std::string s_plain = paras[ps].PlainText();
  const std::size_t b_start = Utf16OffsetToUtf8Byte(s_plain, so);

  std::vector<OfficeRun> prefix_runs;
  OfficeRun caret_style = paras[ps].runs.empty() ? OfficeRun{} : paras[ps].runs.front();
  {
    std::size_t pos = 0;
    for (const auto& r : paras[ps].runs) {
      if (r.is_deletion || r.hidden) { prefix_runs.push_back(r); continue; }
      const std::size_t r_end = pos + r.text.size();
      if (r_end <= b_start) { caret_style = r; prefix_runs.push_back(r); }
      else if (pos < b_start) { caret_style = r; OfficeRun l = r; l.text = r.text.substr(0, b_start - pos); prefix_runs.push_back(std::move(l)); }
      pos = r_end;
    }
  }
  if (state_->pending_typing_style.has_value()) caret_style = *state_->pending_typing_style;
  caret_style.text.clear();

  std::vector<OfficeRun> suffix_runs;
  {
    const std::string e_plain = paras[pe].PlainText();
    const std::size_t b_end = Utf16OffsetToUtf8Byte(e_plain, eo);
    std::size_t pos = 0;
    for (const auto& r : paras[pe].runs) {
      if (r.is_deletion || r.hidden) continue;
      const std::size_t r_end = pos + r.text.size();
      if (pos >= b_end) suffix_runs.push_back(r);
      else if (r_end > b_end) { OfficeRun rr = r; rr.text = r.text.substr(b_end - pos); suffix_runs.push_back(std::move(rr)); }
      pos = r_end;
    }
  }

  if (pe > ps) {
    paras.erase(paras.begin() + static_cast<std::ptrdiff_t>(ps + 1),
                paras.begin() + static_cast<std::ptrdiff_t>(pe + 1));
  }
  if (lines.size() <= 1) {
    const std::string_view ins = lines.empty() ? std::string_view{} : lines.front();
    std::vector<OfficeRun> merged = std::move(prefix_runs);
    if (!ins.empty()) { OfficeRun nr = caret_style; nr.text = std::string(ins); merged.push_back(std::move(nr)); }
    for (auto& sr : suffix_runs) merged.push_back(std::move(sr));
    paras[ps].runs = std::move(merged);
    CoalesceRuns(paras[ps].runs);
  } else {
    std::vector<OfficeRun> first_runs = std::move(prefix_runs);
    if (!lines.front().empty()) { OfficeRun nr = caret_style; nr.text = std::string(lines.front()); first_runs.push_back(std::move(nr)); }
    paras[ps].runs = std::move(first_runs);
    CoalesceRuns(paras[ps].runs);
    for (std::size_t li = 1; li < lines.size(); ++li) {
      OfficeParagraph np;
      if (!lines[li].empty()) { OfficeRun nr = caret_style; nr.text = std::string(lines[li]); np.runs.push_back(std::move(nr)); }
      if (li + 1 == lines.size()) { for (auto& sr : suffix_runs) np.runs.push_back(std::move(sr)); }
      CoalesceRuns(np.runs);
      paras.insert(paras.begin() + static_cast<std::ptrdiff_t>(ps + li), std::move(np));
    }
  }
  const std::size_t final_u16 = u16_s + Utf8ToUtf16Len(replacement);
  state_->selected_block = block_index;
  state_->word_selection = WordSelection{block_index, final_u16, final_u16, block_index, final_u16, block_index, final_u16};
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertHyperlink(std::string label, std::string url) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  DocumentBlock blk;
  blk.kind = BlockKind::Paragraph;
  blk.paragraph.runs.push_back(OfficeRun{
      .text = label.empty() ? url : std::move(label),
      .underline = true,
      .color_rgb = "0969DA",
      .hyperlink = std::move(url),
  });
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

std::size_t OfficeController::InsertHorizontalRule() const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  DocumentBlock blk{.kind = BlockKind::HorizontalRule};
  auto& blocks = state_->doc->Word()->blocks;
  const std::size_t pos = std::min(state_->selected_block + 1, blocks.size());
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(blk));
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

bool OfficeController::SetSelectedParagraphFontSize(double size_pt) const {
  const double clamped = std::clamp(size_pt, 5.0, 96.0);
  return ApplyWordCharStyle(*state_, *this, [clamped](OfficeRun& r) { r.font_size_pt = clamped; });
}

bool OfficeController::SetSelectedParagraphShading(std::string shading_rgb) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->blocks[state_->selected_block].paragraph.shading_rgb = std::move(shading_rgb);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphQuoteStyle() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedParagraphCodeStyle() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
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
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedParagraphChecklist() const {
  if (!state_->doc || !state_->doc->Word()) return false;
  auto& cur = state_->doc->Word()->blocks;
  if (state_->selected_block >= cur.size() || cur[state_->selected_block].kind != BlockKind::Paragraph) return false;
  state_->PushUndoAndDetach();
  auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
  if (p.list && p.list->marker == "[ ]") {
    p.list->marker = "[x]";
  } else if (p.list && p.list->marker == "[x]") {
    p.list.reset();
  } else {
    p.list = ListInfo{.is_ordered = false, .level = 0, .marker = "[ ]"};
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::CopyFormatFromSelection() const {
  if (!state_->doc) return false;
  if (const WordDocument* w = state_->doc->Word()) {
    if (state_->selected_block >= w->blocks.size()) return false;
    const auto& blk = w->blocks[state_->selected_block];
    if (blk.kind != BlockKind::Paragraph && blk.kind != BlockKind::Table) return false;
    const OfficeRun r = ActiveWordRunStyle();
    const bool is_para = (blk.kind == BlockKind::Paragraph);
    state_->copied_format = {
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
    };
    state_->NotifyUiChanged();
    return true;
  }
  if (const Workbook* wb = state_->doc->WorkbookData()) {
    if (state_->active_sheet >= wb->sheets.size()) return false;
    const OfficeCell* c = wb->sheets[state_->active_sheet].CellAt(
        state_->active_cell.anchor_row, state_->active_cell.anchor_col);
    state_->copied_format = {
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
    state_->NotifyUiChanged();
    return true;
  }
  return false;
}

bool OfficeController::ApplyCopiedFormatToSelection() const {
  if (!state_->doc || !state_->copied_format.valid) return false;
  const auto& f = state_->copied_format;
  if (state_->doc->Word()) {
    auto& cur = state_->doc->Word()->blocks;
    if (state_->selected_block >= cur.size()) return false;
    if (cur[state_->selected_block].kind != BlockKind::Paragraph && cur[state_->selected_block].kind != BlockKind::Table) {
      return false;
    }
    state_->PushUndoAndDetach();
    if (cur[state_->selected_block].kind == BlockKind::Paragraph && !state_->word_selection.HasRange()) {
      auto& p = state_->doc->Word()->blocks[state_->selected_block].paragraph;
      p.shading_rgb = f.shading_rgb;
      p.align = f.align;
      p.line_spacing = f.line_spacing;
    }
    const bool ok = MutateSelectedWordBlocks(*state_->doc->Word(), state_->word_selection, state_->selected_block,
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
    if (!ok) { state_->RollbackUndoDetach(); return false; }
    state_->dirty = true;
    state_->NotifyDocChanged();
    return true;
  }
  if (state_->doc->WorkbookData()) {
    if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
    state_->PushUndoAndDetach();
    auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
    const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
    const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
    const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
    const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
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
    state_->dirty = true;
    state_->NotifyDocChanged();
    return true;
  }
  return false;
}

bool OfficeController::HasCopiedFormat() const {
  (void)state_->ObserveUi();
  return state_->copied_format.valid;
}

bool OfficeController::SetWordPageSize(double width_pt, double height_pt) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  if (w.sections.empty()) w.sections.emplace_back();
  w.sections.front().width_pt = std::clamp(width_pt, 360.0, 1400.0);
  w.sections.front().height_pt = std::clamp(height_pt, 480.0, 2000.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetWordWatermark(std::string watermark_text) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->watermark_text = std::move(watermark_text);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetWordPageColor(std::string page_color_rgb) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->page_color_rgb = std::move(page_color_rgb);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetWordHeaderFooter(std::string header_text, std::string footer_text,
                                           bool show_page_numbers) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  w.header_text = std::move(header_text);
  w.footer_text = std::move(footer_text);
  w.show_page_numbers = show_page_numbers;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

HeaderFooterEditTarget OfficeController::WordHeaderFooterEditMode() const {
  (void)state_->ObserveUi();
  return state_->hf_edit_target;
}

void OfficeController::SetWordHeaderFooterEditMode(HeaderFooterEditTarget target) const {
  if (state_->hf_edit_target != target) {
    state_->hf_edit_target = target;
    state_->NotifyUiChanged();
  }
}

bool OfficeController::SetWordHeaderFooterOptions(bool different_first_page, bool different_odd_even,
                                                  PageNumberFormat page_num_format, ParagraphAlign header_align,
                                                  ParagraphAlign footer_align, ParagraphAlign page_num_align) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  w.different_first_page = different_first_page;
  w.different_odd_even = different_odd_even;
  w.page_number_format = page_num_format;
  w.header_align = header_align;
  w.footer_align = footer_align;
  w.page_number_align = page_num_align;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetWordVariantHeaderFooter(std::string_view variant, std::string header_text,
                                                  std::string footer_text) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  if (variant == "first") {
    w.first_page_header_text = std::move(header_text);
    w.first_page_footer_text = std::move(footer_text);
  } else if (variant == "even") {
    w.even_page_header_text = std::move(header_text);
    w.even_page_footer_text = std::move(footer_text);
  } else {
    w.header_text = std::move(header_text);
    w.footer_text = std::move(footer_text);
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetWordColumns(std::uint32_t columns) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  state_->PushUndoAndDetach();
  state_->doc->Word()->columns = std::clamp<std::uint32_t>(columns, 1, 3);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertFootnote(std::string text) const {
  if (!state_->doc || !state_->doc->Word() || text.empty()) return 0;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  const std::size_t num = w.footnotes.size() + 1;
  Footnote fn;
  fn.id = std::to_string(num);
  fn.anchor_block = std::min(state_->selected_block, w.blocks.empty() ? 0 : w.blocks.size() - 1);
  OfficeParagraph fp;
  fp.runs.push_back(OfficeRun{.text = std::move(text)});
  fn.paragraphs.push_back(std::move(fp));
  w.footnotes.push_back(std::move(fn));
  // Append superscript reference marker [N] into active paragraph
  if (state_->selected_block < w.blocks.size() && w.blocks[state_->selected_block].kind == BlockKind::Paragraph) {
    w.blocks[state_->selected_block].paragraph.runs.push_back(OfficeRun{
        .text = "[" + std::to_string(num) + "]",
        .superscript = true,
        .color_rgb = "2B579A",
    });
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return num;
}

bool OfficeController::EditFootnote(std::size_t footnote_index, std::string text) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (footnote_index >= state_->doc->Word()->footnotes.size()) return false;
  state_->PushUndoAndDetach();
  auto& fn = state_->doc->Word()->footnotes[footnote_index];
  fn.paragraphs.clear();
  OfficeParagraph fp;
  fp.runs.push_back(OfficeRun{.text = std::move(text)});
  fn.paragraphs.push_back(std::move(fp));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteFootnote(std::size_t footnote_index) const {
  if (!state_->doc || !state_->doc->Word()) return false;
  if (footnote_index >= state_->doc->Word()->footnotes.size()) return false;
  state_->PushUndoAndDetach();
  auto& fns = state_->doc->Word()->footnotes;
  fns.erase(fns.begin() + static_cast<std::ptrdiff_t>(footnote_index));
  for (std::size_t i = 0; i < fns.size(); ++i) fns[i].id = std::to_string(i + 1);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::InsertSectionBreak(bool next_page, bool landscape, std::uint32_t columns) const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  state_->PushUndoAndDetach();
  auto& w = *state_->doc->Word();
  if (w.sections.empty()) w.sections.emplace_back();
  PageSetup next_sec = w.sections.back();
  if (next_sec.landscape != landscape) {
    std::swap(next_sec.width_pt, next_sec.height_pt);
    next_sec.landscape = landscape;
  }
  next_sec.columns = std::clamp<std::uint32_t>(columns, 1, 3);
  w.sections.push_back(next_sec);
  const std::size_t sec_idx = w.sections.size() - 1;
  DocumentBlock sb;
  sb.kind = BlockKind::SectionBreak;
  sb.section_index = sec_idx;
  sb.section_continuous = !next_page;
  const std::size_t pos = std::min(state_->selected_block + 1, w.blocks.size());
  w.blocks.insert(w.blocks.begin() + static_cast<std::ptrdiff_t>(pos), std::move(sb));
  state_->selected_block = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

} // namespace huxerui::office
