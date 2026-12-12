#include <huxerui/office/view.h>
#include "internal/controller_access.h"

#include <huxerui/huxerui.h>

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdio>
#include <limits>
#include <unordered_map>

namespace huxerui::office {

namespace {

std::string FormatWithCommas(double val, int decimals) {
  char buf[96];
  std::snprintf(buf, sizeof(buf), "%.*f", decimals, std::fabs(val));
  std::string s(buf);
  const std::size_t dot = s.find('.');
  const std::size_t int_end = (dot == std::string::npos) ? s.size() : dot;
  std::string out;
  if (val < 0.0) out.push_back('-');
  for (std::size_t i = 0; i < int_end; ++i) {
    if (i > 0 && ((int_end - i) % 3 == 0)) out.push_back(',');
    out.push_back(s[i]);
  }
  if (dot != std::string::npos) out.append(s.substr(dot));
  return out;
}

std::size_t ReplaceSubstringInPlace(std::string& text, std::string_view needle,
                                    std::string_view repl, bool case_sensitive) {
  if (needle.empty()) return 0;
  std::size_t count = 0;
  std::string hay_lower;
  std::string ndl_lower;
  if (!case_sensitive) {
    hay_lower.resize(text.size());
    std::transform(text.begin(), text.end(), hay_lower.begin(),
                   [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    ndl_lower.resize(needle.size());
    std::transform(needle.begin(), needle.end(), ndl_lower.begin(),
                   [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  }
  std::string out;
  std::size_t pos = 0;
  while (pos < text.size()) {
    const std::size_t hit = case_sensitive ? text.find(needle, pos) : hay_lower.find(ndl_lower, pos);
    if (hit == std::string::npos) {
      out.append(text, pos, std::string::npos);
      break;
    }
    out.append(text, pos, hit - pos);
    out.append(repl);
    pos = hit + needle.size();
    ++count;
  }
  if (count > 0) text = std::move(out);
  return count;
}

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

std::size_t Utf8CharLen(unsigned char lead) noexcept {
  if ((lead & 0x80U) == 0U) return 1;
  if ((lead & 0xE0U) == 0xC0U) return 2;
  if ((lead & 0xF0U) == 0xE0U) return 3;
  if ((lead & 0xF8U) == 0xF0U) return 4;
  return 1;
}

std::size_t Utf8ToUtf16Len(std::string_view utf8) noexcept {
  std::size_t u16 = 0;
  std::size_t i = 0;
  while (i < utf8.size()) {
    const std::size_t len = std::min(Utf8CharLen(static_cast<unsigned char>(utf8[i])), utf8.size() - i);
    u16 += (len == 4) ? 2 : 1;
    i += len;
  }
  return u16;
}

std::size_t Utf16OffsetToUtf8Byte(std::string_view utf8, std::size_t target_u16) noexcept {
  std::size_t u16 = 0;
  std::size_t i = 0;
  while (i < utf8.size() && u16 < target_u16) {
    const std::size_t len = std::min(Utf8CharLen(static_cast<unsigned char>(utf8[i])), utf8.size() - i);
    const std::size_t step_u16 = (len == 4) ? 2 : 1;
    if (u16 + step_u16 > target_u16) break;
    u16 += step_u16;
    i += len;
  }
  return i;
}

bool SameRunStyle(const OfficeRun& a, const OfficeRun& b) noexcept {
  return a.bold == b.bold && a.italic == b.italic && a.underline == b.underline &&
         a.strikethrough == b.strikethrough && a.superscript == b.superscript &&
         a.subscript == b.subscript && a.monospace == b.monospace && a.hidden == b.hidden &&
         a.font_family == b.font_family && a.font_size_pt == b.font_size_pt &&
         a.color_rgb == b.color_rgb && a.highlight == b.highlight &&
         a.hyperlink == b.hyperlink && a.is_insertion == b.is_insertion &&
         a.is_deletion == b.is_deletion && a.revision_author == b.revision_author;
}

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
  bool show_ruler = true;
  bool track_changes_recording = false;
  std::size_t selected_block = 0;
  std::size_t selected_table_row = 0;
  std::size_t selected_table_col = 0;
  WordSelection word_selection{};
  std::size_t word_active_page = 1;
  std::size_t word_page_count = 1;
  bool typing_caret_mode = false;
  std::optional<OfficeRun> pending_typing_style;
  std::vector<std::vector<OfficeRun>> rich_clipboard_lines;
  std::string rich_clipboard_plain;

  std::size_t active_sheet = 0;
  CellSelection active_cell{1, 1, 1, 1};
  bool show_grid_lines = true;
  bool show_formula_bar = true;
  bool show_formulas = false;
  bool formula_pick_active = false;
  std::string formula_draft;

  std::size_t active_slide = 0;
  std::optional<std::size_t> selected_slide_element;
  std::vector<std::size_t> selected_slide_elements;
  bool show_speaker_notes = true;
  bool is_presenting = false;
  bool slide_sorter_mode = false;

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

huxerui::print::PrintableDocument OfficeController::BuildPrintableDocument() const {
  if (!state_->doc) {
    return huxerui::print::PrintableDocument{
        .paginate = [](print::PageGeometry) {
          return print::PrintResult<std::vector<print::PagePainter>>::Failure(
              {print::PrintErrorCode::InvalidDocument, "No document loaded."});
        }};
  }
  return ::huxerui::office::BuildPrintableDocument(*state_->doc, state_->active_sheet);
}

huxerui::print::PrintOptions OfficeController::DefaultPrintOptions() const {
  if (!state_->doc) return {};
  return ::huxerui::office::DefaultPrintOptions(*state_->doc, state_->display_name);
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

bool OfficeController::ReplaceCurrentSearchMatch(std::string_view replacement) const {
  if (!state_->doc || state_->search_query.empty() || state_->search_matches.empty()) return false;
  const std::size_t idx = std::min(state_->active_match, state_->search_matches.size() - 1);
  const SearchMatch match = state_->search_matches[idx];
  const std::string query = state_->search_query;
  const bool cs = state_->search_opts.case_sensitive;

  auto replace_first_in_runs = [&](std::vector<OfficeRun>& runs) -> bool {
    std::string plain;
    for (const auto& r : runs) {
      if (!r.is_deletion && !r.hidden) plain += r.text;
    }
    std::string hay = plain;
    std::string needle = query;
    if (!cs) {
      for (char& c : hay) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
      for (char& c : needle) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    }
    const std::size_t found = hay.find(needle);
    if (found == std::string::npos) return false;
    std::string updated = plain.substr(0, found) + std::string(replacement) + plain.substr(found + query.size());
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
        if (ReplaceSubstringInPlace(cell->raw_value, query, replacement, cs) > 0) {
          cell->formatted_value = cell->raw_value;
          sh.RecalculateFormulas();
          changed = true;
        }
      }
    }
  } else if (Presentation* pr = state_->doc->PresentationData()) {
    if (match.slide_index < pr->slides.size()) {
      auto& sl = pr->slides[match.slide_index];
      if (ReplaceSubstringInPlace(sl.title, query, replacement, cs) > 0) {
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
  if (WordDocument* w = state_->doc->Word()) {
    for (auto& blk : w->blocks) {
      if (blk.kind == BlockKind::Paragraph) {
        for (auto& r : blk.paragraph.runs) {
          replaced += ReplaceSubstringInPlace(r.text, find_text, replacement, options.case_sensitive);
        }
      } else if (blk.kind == BlockKind::Table) {
        for (auto& row : blk.table.rows) {
          for (auto& cell : row.cells) {
            for (auto& p : cell.paragraphs) {
              for (auto& r : p.runs) {
                replaced += ReplaceSubstringInPlace(r.text, find_text, replacement, options.case_sensitive);
              }
            }
          }
        }
      }
    }
  } else if (Workbook* wb = state_->doc->WorkbookData()) {
    for (auto& sh : wb->sheets) {
      bool sheet_changed = false;
      for (auto& row : sh.rows) {
        for (auto& cell : row.cells) {
          if (!cell.formula.empty()) continue;
          const std::size_t n = ReplaceSubstringInPlace(cell.raw_value, find_text, replacement, options.case_sensitive);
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
      replaced += ReplaceSubstringInPlace(sl.title, find_text, replacement, options.case_sensitive);
      for (auto& el : sl.elements) {
        for (auto& p : el.paragraphs) {
          for (auto& r : p.runs) {
            replaced += ReplaceSubstringInPlace(r.text, find_text, replacement, options.case_sensitive);
          }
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

void OfficeController::MoveCellSelection(int d_row, int d_col) const {
  const auto r = static_cast<std::uint32_t>(
      std::max<int>(1, static_cast<int>(state_->active_cell.anchor_row) + d_row));
  const auto c = static_cast<std::uint32_t>(
      std::max<int>(1, static_cast<int>(state_->active_cell.anchor_col) + d_col));
  SelectCell(r, c);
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

bool OfficeController::ShowFormulaBar() const { (void)state_->ObserveUi(); return state_->show_formula_bar; }
void OfficeController::SetShowFormulaBar(bool show) const {
  if (state_->show_formula_bar != show) { state_->show_formula_bar = show; state_->NotifyUiChanged(); }
}

bool OfficeController::IsTopRowFrozen() const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  const auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return false;
  return sheets[state_->active_sheet].frozen_rows > 0;
}

bool OfficeController::ToggleFreezeTopRow() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  ws.frozen_rows = (ws.frozen_rows > 0) ? 0 : 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::IsFirstColumnFrozen() const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  const auto& sheets = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= sheets.size()) return false;
  return sheets[state_->active_sheet].frozen_cols > 0;
}

bool OfficeController::ToggleFreezeFirstColumn() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  ws.frozen_cols = (ws.frozen_cols > 0) ? 0 : 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

namespace {

OfficeCell* EnsureSheetCell(Worksheet& ws, std::uint32_t r, std::uint32_t c) {
  if (OfficeCell* existing = ws.MutableCellAt(r, c)) return existing;
  ws.SetCellInput(r, c, " ");
  if (OfficeCell* created = ws.MutableCellAt(r, c)) {
    created->raw_value.clear();
    created->formatted_value.clear();
    created->type = CellValueType::Empty;
    return created;
  }
  return nullptr;
}

std::string ShiftFormulaReferences(std::string_view formula, int dr, int dc) {
  std::string out;
  out.reserve(formula.size() + 8);
  bool in_quotes = false;
  std::size_t i = 0;
  while (i < formula.size()) {
    const char ch = formula[i];
    if (ch == '"') {
      in_quotes = !in_quotes;
      out.push_back(ch);
      ++i;
      continue;
    }
    if (in_quotes) {
      out.push_back(ch);
      ++i;
      continue;
    }
    const bool prev_ident = (i > 0 && (std::isalnum(static_cast<unsigned char>(formula[i - 1])) || formula[i - 1] == '_'));
    if (!prev_ident && (ch == '$' || std::isalpha(static_cast<unsigned char>(ch)))) {
      std::size_t p = i;
      bool abs_col = false;
      if (p < formula.size() && formula[p] == '$') { abs_col = true; ++p; }
      const std::size_t col_start = p;
      while (p < formula.size() && std::isalpha(static_cast<unsigned char>(formula[p]))) ++p;
      const std::size_t col_len = p - col_start;
      bool abs_row = false;
      if (col_len >= 1 && col_len <= 3) {
        if (p < formula.size() && formula[p] == '$') { abs_row = true; ++p; }
        const std::size_t row_start = p;
        while (p < formula.size() && std::isdigit(static_cast<unsigned char>(formula[p]))) ++p;
        const std::size_t row_len = p - row_start;
        const bool next_ident = (p < formula.size() &&
                                 (std::isalnum(static_cast<unsigned char>(formula[p])) || formula[p] == '_' || formula[p] == '('));
        if (row_len >= 1 && !next_ident) {
          std::uint32_t col = 0;
          for (std::size_t k = col_start; k < col_start + col_len; ++k) {
            const char uc = static_cast<char>(std::toupper(static_cast<unsigned char>(formula[k])));
            col = col * 26U + static_cast<std::uint32_t>(uc - 'A' + 1);
          }
          std::uint32_t row = 0;
          for (std::size_t k = row_start; k < row_start + row_len; ++k) {
            row = row * 10U + static_cast<std::uint32_t>(formula[k] - '0');
          }
          if (col >= 1 && row >= 1) {
            const std::uint32_t new_col = abs_col ? col : static_cast<std::uint32_t>(std::max<int>(1, static_cast<int>(col) + dc));
            const std::uint32_t new_row = abs_row ? row : static_cast<std::uint32_t>(std::max<int>(1, static_cast<int>(row) + dr));
            if (abs_col) out.push_back('$');
            out += CellAddress::ColumnToLetters(new_col);
            if (abs_row) out.push_back('$');
            out += std::to_string(new_row);
            i = p;
            continue;
          }
        }
      }
    }
    out.push_back(ch);
    ++i;
  }
  return out;
}

bool SplitTrailingInteger(std::string_view text, std::string& prefix, std::int64_t& num) {
  if (text.empty()) return false;
  std::size_t p = text.size();
  while (p > 0 && std::isdigit(static_cast<unsigned char>(text[p - 1]))) --p;
  if (p == text.size() || p == 0) return false;
  prefix = std::string(text.substr(0, p));
  try {
    num = std::stoll(std::string(text.substr(p)));
    return true;
  } catch (...) {
    return false;
  }
}

void CopyCellStyle(OfficeCell& dst, const OfficeCell& src) {
  dst.bold = src.bold;
  dst.italic = src.italic;
  dst.underline = src.underline;
  dst.font_family = src.font_family;
  dst.font_size_pt = src.font_size_pt;
  dst.fill_rgb = src.fill_rgb;
  dst.text_rgb = src.text_rgb;
  dst.align = src.align;
  dst.vertical_align = src.vertical_align;
  dst.wrap_text = src.wrap_text;
  dst.border_top = src.border_top;
  dst.border_bottom = src.border_bottom;
  dst.border_left = src.border_left;
  dst.border_right = src.border_right;
  dst.border_rgb = src.border_rgb;
}

} // namespace

bool OfficeController::AutoFillRange(std::uint32_t src_r0, std::uint32_t src_c0,
                                     std::uint32_t src_r1, std::uint32_t src_c1,
                                     std::uint32_t dst_r0, std::uint32_t dst_c0,
                                     std::uint32_t dst_r1, std::uint32_t dst_c1) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  if (src_r0 > src_r1) std::swap(src_r0, src_r1);
  if (src_c0 > src_c1) std::swap(src_c0, src_c1);
  if (dst_r0 > dst_r1) std::swap(dst_r0, dst_r1);
  if (dst_c0 > dst_c1) std::swap(dst_c0, dst_c1);
  if (src_r0 == dst_r0 && src_r1 == dst_r1 && src_c0 == dst_c0 && src_c1 == dst_c1) return false;

  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t src_h = src_r1 - src_r0 + 1;
  const std::uint32_t src_w = src_c1 - src_c0 + 1;

  // Snapshot source cells before mutating
  std::vector<std::vector<std::optional<OfficeCell>>> src(src_h, std::vector<std::optional<OfficeCell>>(src_w));
  for (std::uint32_t dr = 0; dr < src_h; ++dr) {
    for (std::uint32_t dc = 0; dc < src_w; ++dc) {
      if (const OfficeCell* c = ws.CellAt(src_r0 + dr, src_c0 + dc)) src[dr][dc] = *c;
    }
  }

  const bool vertical_fill = (dst_r1 > src_r1 || dst_r0 < src_r0);
  for (std::uint32_t r = dst_r0; r <= dst_r1; ++r) {
    for (std::uint32_t c = dst_c0; c <= dst_c1; ++c) {
      if (r >= src_r0 && r <= src_r1 && c >= src_c0 && c <= src_c1) continue;

      if (vertical_fill) {
        const std::uint32_t sc_off = (c >= src_c0 && c <= src_c1) ? (c - src_c0) : 0;
        const int step_idx = static_cast<int>(r) - static_cast<int>(src_r0);
        const std::uint32_t sr_off = static_cast<std::uint32_t>(((step_idx % static_cast<int>(src_h)) + static_cast<int>(src_h)) % static_cast<int>(src_h));
        const auto& tmpl = src[sr_off][sc_off];
        if (!tmpl) continue;

        if (!tmpl->formula.empty()) {
          const int dr_shift = static_cast<int>(r) - static_cast<int>(src_r0 + sr_off);
          const int dc_shift = static_cast<int>(c) - static_cast<int>(src_c0 + sc_off);
          ws.SetCellInput(r, c, "=" + ShiftFormulaReferences(tmpl->formula, dr_shift, dc_shift));
        } else if (src_h >= 2 && src[0][sc_off] && src[src_h - 1][sc_off] &&
                   src[0][sc_off]->numeric_value && src[src_h - 1][sc_off]->numeric_value) {
          const double v0 = *src[0][sc_off]->numeric_value;
          const double v1 = *src[src_h - 1][sc_off]->numeric_value;
          const double step = (v1 - v0) / static_cast<double>(src_h - 1);
          const double val = v0 + step * static_cast<double>(step_idx);
          char buf[64];
          std::snprintf(buf, sizeof(buf), "%.12g", val);
          ws.SetCellInput(r, c, buf);
        } else {
          std::string pref;
          std::int64_t base_n = 0;
          if (src_h == 1 && SplitTrailingInteger(tmpl->DisplayText(), pref, base_n)) {
            ws.SetCellInput(r, c, pref + std::to_string(base_n + step_idx));
          } else {
            ws.SetCellInput(r, c, tmpl->FormulaBarText());
          }
        }
        if (OfficeCell* dst_cell = ws.MutableCellAt(r, c)) CopyCellStyle(*dst_cell, *tmpl);
      } else {
        const std::uint32_t sr_off = (r >= src_r0 && r <= src_r1) ? (r - src_r0) : 0;
        const int step_idx = static_cast<int>(c) - static_cast<int>(src_c0);
        const std::uint32_t sc_off = static_cast<std::uint32_t>(((step_idx % static_cast<int>(src_w)) + static_cast<int>(src_w)) % static_cast<int>(src_w));
        const auto& tmpl = src[sr_off][sc_off];
        if (!tmpl) continue;

        if (!tmpl->formula.empty()) {
          const int dr_shift = static_cast<int>(r) - static_cast<int>(src_r0 + sr_off);
          const int dc_shift = static_cast<int>(c) - static_cast<int>(src_c0 + sc_off);
          ws.SetCellInput(r, c, "=" + ShiftFormulaReferences(tmpl->formula, dr_shift, dc_shift));
        } else if (src_w >= 2 && src[sr_off][0] && src[sr_off][src_w - 1] &&
                   src[sr_off][0]->numeric_value && src[sr_off][src_w - 1]->numeric_value) {
          const double v0 = *src[sr_off][0]->numeric_value;
          const double v1 = *src[sr_off][src_w - 1]->numeric_value;
          const double step = (v1 - v0) / static_cast<double>(src_w - 1);
          const double val = v0 + step * static_cast<double>(step_idx);
          char buf[64];
          std::snprintf(buf, sizeof(buf), "%.12g", val);
          ws.SetCellInput(r, c, buf);
        } else {
          std::string pref;
          std::int64_t base_n = 0;
          if (src_w == 1 && SplitTrailingInteger(tmpl->DisplayText(), pref, base_n)) {
            ws.SetCellInput(r, c, pref + std::to_string(base_n + step_idx));
          } else {
            ws.SetCellInput(r, c, tmpl->FormulaBarText());
          }
        }
        if (OfficeCell* dst_cell = ws.MutableCellAt(r, c)) CopyCellStyle(*dst_cell, *tmpl);
      }
    }
  }

  ws.RecalculateFormulas();
  state_->active_cell = CellSelection{dst_r0, dst_c0, dst_r1, dst_c1};
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ResizeSheetColumn(std::uint32_t col, double width_pt) const {
  if (col == 0 || !state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  ws.col_widths_pt[col] = std::clamp(width_pt, 36.0, 480.0);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ResizeSheetRow(std::uint32_t row, double height_pt) const {
  if (row == 0 || !state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const double clamped = std::clamp(height_pt, 18.0, 240.0);
  auto it = std::lower_bound(ws.rows.begin(), ws.rows.end(), row,
                             [](const SheetRow& sr, std::uint32_t idx) { return sr.row_index < idx; });
  if (it != ws.rows.end() && it->row_index == row) {
    it->height_pt = clamped;
  } else {
    SheetRow sr;
    sr.row_index = row;
    sr.height_pt = clamped;
    ws.rows.insert(it, std::move(sr));
    ws.max_row = std::max(ws.max_row, row);
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AutoFitSheetColumn(std::uint32_t col) const {
  if (col == 0 || !state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  const auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  double max_px = 64.0;
  for (const auto& sr : ws.rows) {
    for (const auto& cell : sr.cells) {
      if (cell.col != col) continue;
      const std::string_view txt = cell.DisplayText();
      // Count UTF-8 characters roughly (CJK glyphs count ~14px, ASCII ~7.5px)
      double est = 20.0;
      for (std::size_t i = 0; i < txt.size();) {
        const unsigned char b = static_cast<unsigned char>(txt[i]);
        if (b < 0x80U) { est += 7.5; ++i; }
        else if ((b & 0xE0U) == 0xC0U) { est += 11.0; i += 2; }
        else if ((b & 0xF0U) == 0xE0U) { est += 14.0; i += 3; }
        else { est += 14.0; i += 4; }
      }
      if (cell.bold) est *= 1.08;
      max_px = std::max(max_px, est);
    }
  }
  return ResizeSheetColumn(col, std::clamp(max_px, 56.0, 340.0));
}

bool OfficeController::IsActiveSelectionMerged() const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  const auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (const auto& mr : ws.merged_ranges) {
    if (mr.start_row <= r1 && mr.end_row >= r0 && mr.start_col <= c1 && mr.end_col >= c0) return true;
  }
  return false;
}

bool OfficeController::ToggleMergeAndCenterSelection() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);

  const auto& cur_ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  bool overlaps = false;
  for (const auto& mr : cur_ws.merged_ranges) {
    if (mr.start_row <= r1 && mr.end_row >= r0 && mr.start_col <= c1 && mr.end_col >= c0) {
      overlaps = true;
      break;
    }
  }
  if (!overlaps && r0 == r1 && c0 == c1) return false;

  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  if (overlaps) {
    std::vector<MergedRange> kept;
    for (const auto& mr : ws.merged_ranges) {
      if (!(mr.start_row <= r1 && mr.end_row >= r0 && mr.start_col <= c1 && mr.end_col >= c0)) {
        kept.push_back(mr);
      }
    }
    ws.merged_ranges = std::move(kept);
  } else {
    // Preserve top-left (or first non-empty) value in top-left cell and clear subordinate cells
    std::string preserved;
    if (const OfficeCell* tl = ws.CellAt(r0, c0); tl && !tl->FormulaBarText().empty()) {
      preserved = tl->FormulaBarText();
    }
    for (std::uint32_t r = r0; r <= r1; ++r) {
      for (std::uint32_t c = c0; c <= c1; ++c) {
        if (r == r0 && c == c0) continue;
        if (preserved.empty()) {
          if (const OfficeCell* sub = ws.CellAt(r, c); sub && !sub->FormulaBarText().empty()) {
            preserved = sub->FormulaBarText();
          }
        }
        ws.SetCellInput(r, c, "");
      }
    }
    if (!preserved.empty()) ws.SetCellInput(r0, c0, preserved);
    if (OfficeCell* anchor = EnsureSheetCell(ws, r0, c0)) {
      anchor->align = ParagraphAlign::Center;
      anchor->vertical_align = TableVerticalAlign::Center;
    }
    ws.merged_ranges.push_back(MergedRange{
        .ref = CellAddress::Format(r0, c0) + ":" + CellAddress::Format(r1, c1),
        .start_row = r0,
        .start_col = c0,
        .end_row = r1,
        .end_col = c1,
    });
    ws.RecalculateFormulas();
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveCellBorders(std::string_view preset, std::string border_rgb) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);

  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      OfficeCell* cell = (preset == "none") ? ws.MutableCellAt(r, c) : EnsureSheetCell(ws, r, c);
      if (!cell) continue;
      if (preset == "all") {
        cell->border_top = cell->border_bottom = cell->border_left = cell->border_right = true;
        if (!border_rgb.empty()) cell->border_rgb = border_rgb;
      } else if (preset == "outer") {
        if (r == r0) cell->border_top = true;
        if (r == r1) cell->border_bottom = true;
        if (c == c0) cell->border_left = true;
        if (c == c1) cell->border_right = true;
        if (!border_rgb.empty()) cell->border_rgb = border_rgb;
      } else if (preset == "bottom") {
        if (r == r1) cell->border_bottom = true;
        if (!border_rgb.empty()) cell->border_rgb = border_rgb;
      } else {
        cell->border_top = cell->border_bottom = cell->border_left = cell->border_right = false;
        cell->border_rgb.clear();
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveCellVerticalAlign(TableVerticalAlign valign) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = EnsureSheetCell(ws, r, c)) cell->vertical_align = valign;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AdjustActiveCellDecimals(int delta) const {
  if (delta == 0 || !state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  bool any_changed = false;
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      OfficeCell* cell = ws.MutableCellAt(r, c);
      if (!cell || !cell->numeric_value.has_value()) continue;
      const double v = *cell->numeric_value;
      const std::string& disp = cell->formatted_value.empty() ? cell->raw_value : cell->formatted_value;
      const bool is_pct = (!cell->number_format.empty() && cell->number_format.find('%') != std::string::npos) ||
                          (!disp.empty() && disp.back() == '%');
      const bool is_usd = (!cell->number_format.empty() && cell->number_format.find('$') != std::string::npos) ||
                          (!disp.empty() && disp.front() == '$');
      const bool is_cny = (!cell->number_format.empty() && cell->number_format.find("\xC2\xA5") != std::string::npos) ||
                          (disp.size() >= 2 && disp[0] == '\xC2' && disp[1] == '\xA5');
      const bool use_comma = is_usd || is_cny || (cell->number_format.find(',') != std::string::npos) ||
                             (disp.find(',') != std::string::npos);

      int cur_dec = 0;
      if (const std::size_t dot = disp.find('.'); dot != std::string::npos) {
        std::size_t p = dot + 1;
        while (p < disp.size() && std::isdigit(static_cast<unsigned char>(disp[p]))) { ++cur_dec; ++p; }
      }
      const int next_dec = std::clamp(cur_dec + delta, 0, 6);
      if (is_pct) {
        char buf[64];
        const double pv = std::fabs(v) <= 1.5 ? (v * 100.0) : v;
        std::snprintf(buf, sizeof(buf), "%.*f%%", next_dec, pv);
        cell->formatted_value = buf;
        cell->number_format = (next_dec == 0) ? "0%" : ("0." + std::string(static_cast<std::size_t>(next_dec), '0') + "%");
      } else {
        std::string num_str;
        if (use_comma) {
          num_str = FormatWithCommas(v, next_dec);
        } else {
          char buf[64];
          std::snprintf(buf, sizeof(buf), "%.*f", next_dec, v);
          num_str = buf;
        }
        const std::string dec_pat = (next_dec == 0) ? "" : ("." + std::string(static_cast<std::size_t>(next_dec), '0'));
        if (is_usd) {
          cell->formatted_value = "$" + num_str;
          cell->number_format = "$#,##0" + dec_pat;
        } else if (is_cny) {
          cell->formatted_value = "\xC2\xA5" + num_str;
          cell->number_format = "\xC2\xA5#,##0" + dec_pat;
        } else if (use_comma) {
          cell->formatted_value = num_str;
          cell->number_format = "#,##0" + dec_pat;
        } else {
          cell->formatted_value = num_str;
          cell->number_format = "0" + dec_pat;
        }
      }
      any_changed = true;
    }
  }
  if (!any_changed) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::IsAutoFilterEnabled() const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  return !state_->doc->WorkbookData()->sheets[state_->active_sheet].auto_filter_ref.empty();
}

bool OfficeController::ToggleAutoFilter() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  if (ws.auto_filter_ref.empty()) {
    const std::uint32_t last_c = std::max<std::uint32_t>(ws.max_col, 1U);
    const std::uint32_t last_r = std::max<std::uint32_t>(ws.max_row, 1U);
    ws.auto_filter_ref = "A1:" + CellAddress::Format(last_r, last_c);
  } else {
    ws.auto_filter_ref.clear();
    ws.active_column_filters.clear();
    for (auto& sr : ws.rows) sr.hidden = false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ApplyColumnFilter(std::uint32_t col, std::vector<std::string> allowed_values) const {
  if (col == 0 || !state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  if (ws.auto_filter_ref.empty()) {
    ws.auto_filter_ref = "A1:" + CellAddress::Format(std::max<std::uint32_t>(ws.max_row, 1U),
                                                     std::max<std::uint32_t>(ws.max_col, col));
  }
  if (allowed_values.empty()) {
    ws.active_column_filters.erase(col);
  } else {
    ws.active_column_filters[col] = std::move(allowed_values);
  }
  // Re-evaluate row visibility across all active column filters (Row 1 header stays visible)
  for (auto& sr : ws.rows) {
    if (sr.row_index <= 1) {
      sr.hidden = false;
      continue;
    }
    bool visible = true;
    for (const auto& [fcol, allowed] : ws.active_column_filters) {
      std::string val;
      for (const auto& cell : sr.cells) {
        if (cell.col == fcol) {
          val = std::string(cell.DisplayText());
          break;
        }
      }
      if (std::find(allowed.begin(), allowed.end(), val) == allowed.end()) {
        visible = false;
        break;
      }
    }
    sr.hidden = !visible;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::vector<std::string> OfficeController::DistinctColumnValues(std::uint32_t col) const {
  (void)state_->ObserveDoc();
  (void)state_->ObserveUi();
  std::vector<std::string> vals;
  if (col == 0 || !state_->doc || !state_->doc->WorkbookData()) return vals;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return vals;
  const auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  std::unordered_set<std::string> seen;
  for (const auto& sr : ws.rows) {
    if (sr.row_index <= 1) continue;
    std::string txt;
    for (const auto& cell : sr.cells) {
      if (cell.col == col) { txt = std::string(cell.DisplayText()); break; }
    }
    if (!txt.empty() && seen.insert(txt).second) vals.push_back(std::move(txt));
  }
  std::sort(vals.begin(), vals.end());
  return vals;
}

bool OfficeController::AddConditionalFormatRule(ConditionalRuleKind kind, double threshold,
                                                std::string fill_rgb, std::string text_rgb) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  if (fill_rgb.empty()) {
    if (kind == ConditionalRuleKind::DataBar) fill_rgb = "63C384";
    else if (kind == ConditionalRuleKind::GreaterThan) fill_rgb = "C6EFCE";
    else fill_rgb = "FFC7CE";
  }
  if (text_rgb.empty()) {
    if (kind == ConditionalRuleKind::GreaterThan) text_rgb = "006100";
    else if (kind == ConditionalRuleKind::LessThan) text_rgb = "9C0006";
  }
  ws.conditional_rules.push_back(ConditionalRule{
      .kind = kind,
      .start_row = r0,
      .start_col = c0,
      .end_row = r1,
      .end_col = c1,
      .threshold = threshold,
      .fill_rgb = std::move(fill_rgb),
      .text_rgb = std::move(text_rgb),
  });
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ClearConditionalFormatRules() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  if (state_->doc->WorkbookData()->sheets[state_->active_sheet].conditional_rules.empty()) return false;
  state_->PushUndoAndDetach();
  state_->doc->WorkbookData()->sheets[state_->active_sheet].conditional_rules.clear();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveSheetTabColor(std::string rgb) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->WorkbookData()->sheets[state_->active_sheet].tab_color_rgb = std::move(rgb);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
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

bool OfficeController::ToggleActiveCellBold() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const OfficeCell* anchor = ws.CellAt(r0, c0);
  const bool next = !(anchor && anchor->bold);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) cell->bold = next;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleActiveCellItalic() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const OfficeCell* anchor = ws.CellAt(r0, c0);
  const bool next = !(anchor && anchor->italic);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) cell->italic = next;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveCellFillColor(std::string fill_rgb) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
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
        cell->fill_rgb = fill_rgb;
      } else if (!fill_rgb.empty()) {
        ws.SetCellInput(r, c, " ");
        if (OfficeCell* created = ws.MutableCellAt(r, c)) {
          created->raw_value.clear();
          created->formatted_value.clear();
          created->fill_rgb = fill_rgb;
        }
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveCellTextColor(std::string text_rgb) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) cell->text_rgb = text_rgb;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveCellAlign(ParagraphAlign align) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) cell->align = align;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleActiveCellWrapText() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const OfficeCell* anchor = ws.CellAt(r0, c0);
  const bool next = !(anchor && anchor->wrap_text);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    double needed_h = 0.0;
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) {
        cell->wrap_text = next;
        if (next) {
          const double col_w = ws.col_widths_pt.count(c) ? ws.col_widths_pt.at(c) : 112.0;
          const double chars_per_line = std::max(6.0, (col_w - 12.0) / 7.2);
          const double lines = std::ceil(static_cast<double>(std::max<std::size_t>(1, cell->DisplayText().size())) / chars_per_line);
          if (lines > 1.0) {
            needed_h = std::max(needed_h, std::min(160.0, 10.0 + lines * 18.0));
          }
        }
      }
    }
    if (needed_h > 26.0) {
      for (auto& sr : ws.rows) {
        if (sr.row_index == r) {
          sr.height_pt = std::max(sr.height_pt.value_or(26.0), needed_h);
          break;
        }
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ApplyActiveCellStylePreset(std::string_view preset) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      OfficeCell* cell = ws.MutableCellAt(r, c);
      if (!cell) continue;
      if (preset == "good") {
        cell->fill_rgb = "C6EFCE";
        cell->text_rgb = "006100";
        cell->bold = false;
      } else if (preset == "bad") {
        cell->fill_rgb = "FFC7CE";
        cell->text_rgb = "9C0006";
        cell->bold = false;
      } else if (preset == "neutral") {
        cell->fill_rgb = "FFEB9C";
        cell->text_rgb = "9C6500";
        cell->bold = false;
      } else if (preset == "accent") {
        cell->fill_rgb = "D9E1F2";
        cell->text_rgb = "1F4E78";
        cell->bold = true;
      } else if (preset == "total") {
        cell->fill_rgb = "E8F2EC";
        cell->text_rgb = "1B5E20";
        cell->bold = true;
      } else if (preset == "heading") {
        cell->fill_rgb = "217346";
        cell->text_rgb = "FFFFFF";
        cell->bold = true;
      } else {
        cell->fill_rgb.clear();
        cell->text_rgb.clear();
        cell->bold = false;
        cell->italic = false;
        cell->underline = false;
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::FormatActiveCellNumber(std::string_view preset) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      OfficeCell* cell = ws.MutableCellAt(r, c);
      if (!cell || !cell->numeric_value.has_value()) continue;
      const double v = *cell->numeric_value;
      if (preset == "currency") {
        cell->number_format = "$#,##0.00";
        cell->formatted_value = "$" + FormatWithCommas(v, 2);
      } else if (preset == "cny") {
        cell->number_format = "¥#,##0.00";
        cell->formatted_value = "¥" + FormatWithCommas(v, 2);
      } else if (preset == "percent") {
        cell->number_format = "0.0%";
        char buf[64];
        std::snprintf(buf, sizeof(buf), "%.1f%%", std::fabs(v) <= 1.5 ? (v * 100.0) : v);
        cell->formatted_value = buf;
      } else if (preset == "comma") {
        cell->number_format = "#,##0";
        cell->formatted_value = FormatWithCommas(v, 0);
      } else if (preset == "fixed2") {
        cell->number_format = "0.00";
        char buf[64];
        std::snprintf(buf, sizeof(buf), "%.2f", v);
        cell->formatted_value = buf;
      } else {
        cell->number_format = "General";
        char buf[64];
        std::snprintf(buf, sizeof(buf), "%.15g", v);
        cell->formatted_value = buf;
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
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

bool OfficeController::DeleteRowAtSelection() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t target = state_->active_cell.anchor_row;
  ws.rows.erase(std::remove_if(ws.rows.begin(), ws.rows.end(),
                               [target](const SheetRow& r) { return r.row_index == target; }),
                ws.rows.end());
  for (auto& r : ws.rows) {
    if (r.row_index > target) {
      --r.row_index;
      for (auto& cell : r.cells) {
        cell.row = r.row_index;
        cell.ref = CellAddress::Format(cell.row, cell.col);
      }
    }
  }
  if (ws.max_row > 0) --ws.max_row;
  ws.RecalculateFormulas();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::InsertColumnAtSelection() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t target = state_->active_cell.anchor_col;
  for (auto& r : ws.rows) {
    for (auto& cell : r.cells) {
      if (cell.col >= target) {
        ++cell.col;
        cell.ref = CellAddress::Format(cell.row, cell.col);
      }
    }
  }
  ++ws.max_col;
  ws.RecalculateFormulas();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SortActiveSheetByColumn(bool ascending) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t sort_col = state_->active_cell.anchor_col;

  std::vector<SheetRow> header_rows;
  std::vector<SheetRow> data_rows;
  for (auto& r : ws.rows) {
    if (r.row_index <= 1) header_rows.push_back(std::move(r));
    else data_rows.push_back(std::move(r));
  }
  auto cell_of = [sort_col](const SheetRow& r) -> const OfficeCell* {
    for (const auto& c : r.cells) if (c.col == sort_col) return &c;
    return nullptr;
  };
  std::stable_sort(data_rows.begin(), data_rows.end(), [&](const SheetRow& a, const SheetRow& b) {
    const OfficeCell* ca = cell_of(a);
    const OfficeCell* cb = cell_of(b);
    if (!ca && !cb) return false;
    if (!ca) return false;
    if (!cb) return true;
    if (ca->numeric_value.has_value() && cb->numeric_value.has_value()) {
      return ascending ? (*ca->numeric_value < *cb->numeric_value)
                       : (*ca->numeric_value > *cb->numeric_value);
    }
    return ascending ? (ca->DisplayText() < cb->DisplayText())
                     : (ca->DisplayText() > cb->DisplayText());
  });
  ws.rows.clear();
  for (auto& hr : header_rows) ws.rows.push_back(std::move(hr));
  std::uint32_t next_row = 2;
  for (auto& dr : data_rows) {
    dr.row_index = next_row++;
    for (auto& c : dr.cells) {
      c.row = dr.row_index;
      c.ref = CellAddress::Format(c.row, c.col);
    }
    ws.rows.push_back(std::move(dr));
  }
  ws.RecalculateFormulas(state_->doc->WorkbookData());
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SortActiveSheetMultiColumn(std::uint32_t primary_col, bool primary_asc,
                                                  std::uint32_t secondary_col, bool secondary_asc) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  if (primary_col == 0) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  std::vector<SheetRow> header_rows;
  std::vector<SheetRow> data_rows;
  for (auto& r : ws.rows) {
    if (r.row_index <= 1) header_rows.push_back(std::move(r));
    else data_rows.push_back(std::move(r));
  }
  auto cmp_col = [](const SheetRow& a, const SheetRow& b, std::uint32_t col, bool asc) -> int {
    const OfficeCell* ca = nullptr;
    const OfficeCell* cb = nullptr;
    for (const auto& c : a.cells) if (c.col == col) { ca = &c; break; }
    for (const auto& c : b.cells) if (c.col == col) { cb = &c; break; }
    if (!ca && !cb) return 0;
    if (!ca) return 1;
    if (!cb) return -1;
    if (ca->numeric_value.has_value() && cb->numeric_value.has_value()) {
      if (*ca->numeric_value < *cb->numeric_value) return asc ? -1 : 1;
      if (*ca->numeric_value > *cb->numeric_value) return asc ? 1 : -1;
      return 0;
    }
    const std::string_view sa = ca->DisplayText();
    const std::string_view sb = cb->DisplayText();
    if (sa < sb) return asc ? -1 : 1;
    if (sa > sb) return asc ? 1 : -1;
    return 0;
  };
  std::stable_sort(data_rows.begin(), data_rows.end(), [&](const SheetRow& a, const SheetRow& b) {
    const int p = cmp_col(a, b, primary_col, primary_asc);
    if (p != 0) return p < 0;
    if (secondary_col > 0 && secondary_col != primary_col) {
      return cmp_col(a, b, secondary_col, secondary_asc) < 0;
    }
    return false;
  });
  ws.rows.clear();
  for (auto& hr : header_rows) ws.rows.push_back(std::move(hr));
  std::uint32_t next_row = 2;
  for (auto& dr : data_rows) {
    dr.row_index = next_row++;
    for (auto& c : dr.cells) {
      c.row = dr.row_index;
      c.ref = CellAddress::Format(c.row, c.col);
    }
    ws.rows.push_back(std::move(dr));
  }
  ws.RecalculateFormulas(state_->doc->WorkbookData());
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::HideActiveRow() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    bool found = false;
    for (auto& sr : ws.rows) {
      if (sr.row_index == r) { sr.hidden = true; found = true; break; }
    }
    if (!found) {
      ws.rows.push_back(SheetRow{.row_index = r, .hidden = true});
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::UnhideAllRows() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  for (auto& sr : ws.rows) sr.hidden = false;
  ws.active_column_filters.clear();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::HideActiveColumn() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t c = c0; c <= c1; ++c) {
    if (std::find(ws.hidden_cols.begin(), ws.hidden_cols.end(), c) == ws.hidden_cols.end()) {
      ws.hidden_cols.push_back(c);
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::UnhideAllColumns() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  if (state_->doc->WorkbookData()->sheets[state_->active_sheet].hidden_cols.empty()) return false;
  state_->PushUndoAndDetach();
  state_->doc->WorkbookData()->sheets[state_->active_sheet].hidden_cols.clear();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

void OfficeController::SetFormulaEditingDraft(bool active, std::string draft) const {
  const bool changed = (state_->formula_pick_active != active || state_->formula_draft != draft);
  state_->formula_pick_active = active;
  state_->formula_draft = std::move(draft);
  if (changed) state_->NotifyUiChanged();
}

bool OfficeController::IsFormulaReferencePickActive() const {
  if (!state_->formula_pick_active) return false;
  const std::string& d = state_->formula_draft;
  if (d.empty() || d.front() != '=') return false;
  const char last = d.back();
  return last == '=' || last == '(' || last == ',' || last == '+' || last == '-' ||
         last == '*' || last == '/' || last == ':' || last == '^' || last == '&';
}

std::string OfficeController::ActiveFormulaDraft() const {
  (void)state_->ObserveUi();
  return state_->formula_draft;
}

bool OfficeController::AppendFormulaReference(std::string_view ref) const {
  if (!IsFormulaReferencePickActive() || ref.empty()) return false;
  state_->formula_draft.append(ref);
  state_->NotifyUiChanged();
  return true;
}

bool OfficeController::ClearActiveCell() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  if (r0 == r1 && c0 == c1) {
    return CommitFormulaBar({});
  }
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (ws.CellAt(r, c) != nullptr) {
        ws.SetCellInput(r, c, {});
      }
    }
  }
  ws.RecalculateFormulas();
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AutoSumActiveCell() const {
  return InsertFunctionAtActiveCell("SUM");
}

bool OfficeController::InsertFunctionAtActiveCell(std::string_view fn_name) const {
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
  const std::string formula = "=" + std::string(fn_name) + "(" + CellAddress::Format(top, c) + ":" +
                              CellAddress::Format(r - 1, c) + ")";
  return EditCell(r, c, formula);
}

std::size_t OfficeController::ActiveSlideIndex() const { (void)state_->ObserveUi(); return state_->active_slide; }
void OfficeController::SetActiveSlide(std::size_t slide_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return;
  if (slide_index >= state_->doc->PresentationData()->slides.size()) return;
  if (state_->active_slide != slide_index) {
    state_->active_slide = slide_index;
    state_->selected_slide_element.reset();
    state_->NotifyUiChanged();
  }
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

std::size_t OfficeController::DuplicateActiveSlide() const {
  if (!state_->doc || !state_->doc->PresentationData()) return 0;
  const auto& cur_slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= cur_slides.size()) return 0;
  state_->PushUndoAndDetach();
  auto& slides = state_->doc->PresentationData()->slides;
  Slide copy = slides[state_->active_slide];
  const std::size_t insert_pos = state_->active_slide + 1;
  slides.insert(slides.begin() + static_cast<std::ptrdiff_t>(insert_pos), std::move(copy));
  for (std::size_t i = 0; i < slides.size(); ++i) slides[i].index = static_cast<std::uint32_t>(i + 1);
  state_->active_slide = insert_pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return insert_pos;
}

bool OfficeController::SetActiveSlideLayout(std::string layout_name) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].layout_name = std::move(layout_name);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddTextBoxToActiveSlide(std::string text) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  SlideElement el;
  el.kind = SlideElementKind::TextBox;
  el.id = std::to_string(sl.elements.size() + 10);
  el.name = "TextBox " + el.id;
  const double shift = static_cast<double>(sl.elements.size() % 5) * 18.0;
  el.x_pt = 96.0 + shift;
  el.y_pt = 320.0 + shift * 0.5;
  el.width_pt = 340.0;
  el.height_pt = 76.0;
  OfficeParagraph p;
  p.runs.push_back(OfficeRun{.text = std::move(text)});
  el.paragraphs.push_back(std::move(p));
  sl.elements.push_back(std::move(el));
  state_->selected_slide_element = sl.elements.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddTableToActiveSlide(std::size_t rows, std::size_t cols) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  rows = std::clamp<std::size_t>(rows, 1, 10);
  cols = std::clamp<std::size_t>(cols, 1, 8);
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  OfficeTable tbl;
  for (std::size_t r = 0; r < rows; ++r) {
    OfficeTableRow row;
    row.is_header_row = (r == 0);
    for (std::size_t c = 0; c < cols; ++c) {
      OfficeTableCell cell;
      cell.is_header = (r == 0);
      OfficeParagraph p;
      p.runs.push_back(OfficeRun{
          .text = (r == 0) ? ("Header " + std::to_string(c + 1)) : ("Item " + std::to_string(r) + "." + std::to_string(c + 1)),
          .bold = (r == 0),
      });
      cell.paragraphs.push_back(std::move(p));
      row.cells.push_back(std::move(cell));
    }
    tbl.rows.push_back(std::move(row));
  }
  SlideElement el;
  el.kind = SlideElementKind::Table;
  el.id = std::to_string(sl.elements.size() + 20);
  el.name = "Table " + el.id;
  el.x_pt = 72.0;
  el.y_pt = 210.0;
  el.width_pt = 520.0;
  el.height_pt = std::clamp(static_cast<double>(rows) * 34.0 + 14.0, 96.0, 260.0);
  el.table = std::move(tbl);
  sl.elements.push_back(std::move(el));
  state_->selected_slide_element = sl.elements.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideTableCell(std::size_t element_index, std::size_t row, std::size_t col,
                                                std::string text) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& cur_slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= cur_slides.size()) return false;
  const auto& cur_els = cur_slides[state_->active_slide].elements;
  if (element_index >= cur_els.size() || !cur_els[element_index].table) return false;
  const auto& cur_tbl = *cur_els[element_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;
  if (cur_tbl.rows[row].cells[col].PlainText() == text) return false;
  state_->PushUndoAndDetach();
  auto& cell = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table->rows[row].cells[col];
  if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();
  cell.paragraphs.resize(1);
  OfficeRun base = cell.paragraphs[0].runs.empty() ? OfficeRun{} : cell.paragraphs[0].runs.front();
  base.text = std::move(text);
  cell.paragraphs[0].runs = {std::move(base)};
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::string OfficeController::PresentationTheme() const {
  (void)state_->ObserveDoc();
  if (!state_->doc || !state_->doc->PresentationData()) return "wps_coral";
  return state_->doc->PresentationData()->theme_id.empty() ? "wps_coral"
                                                           : state_->doc->PresentationData()->theme_id;
}

bool OfficeController::SetPresentationTheme(std::string theme_id) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->theme_id = std::move(theme_id);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::IsPresenting() const { (void)state_->ObserveMeta(); return state_->is_presenting; }
void OfficeController::SetPresenting(bool presenting) const {
  if (state_->is_presenting != presenting) { state_->is_presenting = presenting; state_->NotifyMetaChanged(); }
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

std::size_t OfficeController::InsertTableOfContents() const {
  if (!state_->doc || !state_->doc->Word()) return 0;
  const auto outline = state_->doc->Word()->BuildOutline();
  if (outline.empty()) return 0;
  state_->PushUndoAndDetach();
  auto& blocks = state_->doc->Word()->blocks;
  // Insert TOC right after title heading (if block 0 is H1), otherwise at top
  std::size_t insert_at = (!blocks.empty() && blocks[0].kind == BlockKind::Paragraph &&
                           blocks[0].paragraph.heading_level == 1)
                              ? 1
                              : 0;
  std::vector<DocumentBlock> toc_blocks;
  {
    OfficeParagraph hdr;
    hdr.heading_level = 2;
    hdr.style_id = "Heading2";
    hdr.runs.push_back(OfficeRun{.text = "Table of Contents", .bold = true});
    toc_blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(hdr)});
  }
  for (const auto& item : outline) {
    OfficeParagraph entry;
    entry.indent_left_pt = static_cast<double>(item.level > 1 ? (item.level - 1) * 18 : 0);
    entry.runs.push_back(OfficeRun{
        .text = item.title,
        .bold = (item.level == 1),
        .color_rgb = "2B579A",
    });
    toc_blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(entry)});
  }
  toc_blocks.push_back(DocumentBlock{.kind = BlockKind::HorizontalRule});
  blocks.insert(blocks.begin() + static_cast<std::ptrdiff_t>(insert_at),
                std::make_move_iterator(toc_blocks.begin()),
                std::make_move_iterator(toc_blocks.end()));
  state_->selected_block = insert_at;
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return insert_at;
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

std::size_t OfficeController::InsertImage(huxerui::Bytes encoded_bytes, std::string filename,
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

bool OfficeController::ShowFormulas() const { (void)state_->ObserveUi(); return state_->show_formulas; }
void OfficeController::SetShowFormulas(bool show) const {
  if (state_->show_formulas != show) { state_->show_formulas = show; state_->NotifyUiChanged(); }
}

bool OfficeController::ToggleActiveCellUnderline() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const OfficeCell* anchor = ws.CellAt(r0, c0);
  const bool next = !(anchor && anchor->underline);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) cell->underline = next;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveCellFontFamily(std::string family) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) cell->font_family = family;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveCellFontSize(double size_pt) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  const double clamped = std::clamp(size_pt, 8.0, 36.0);
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  for (std::uint32_t r = r0; r <= r1; ++r) {
    for (std::uint32_t c = c0; c <= c1; ++c) {
      if (OfficeCell* cell = ws.MutableCellAt(r, c)) cell->font_size_pt = clamped;
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::DuplicateActiveSheet() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return 0;
  auto& cur = state_->doc->WorkbookData()->sheets;
  if (state_->active_sheet >= cur.size()) return 0;
  state_->PushUndoAndDetach();
  auto& sheets = state_->doc->WorkbookData()->sheets;
  Worksheet copy = sheets[state_->active_sheet];
  copy.name += " (2)";
  const std::size_t pos = state_->active_sheet + 1;
  sheets.insert(sheets.begin() + static_cast<std::ptrdiff_t>(pos), std::move(copy));
  state_->active_sheet = pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return pos;
}

bool OfficeController::DeleteActiveSheet() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->doc->WorkbookData()->sheets.size() <= 1) return false;
  state_->PushUndoAndDetach();
  auto& sheets = state_->doc->WorkbookData()->sheets;
  sheets.erase(sheets.begin() + static_cast<std::ptrdiff_t>(state_->active_sheet));
  if (state_->active_sheet >= sheets.size()) state_->active_sheet = sheets.size() - 1;
  state_->active_cell = {1, 1, 1, 1};
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteColumnAtSelection() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  const std::uint32_t target_col = state_->active_cell.anchor_col;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  for (auto& row : ws.rows) {
    std::vector<OfficeCell> kept;
    kept.reserve(row.cells.size());
    for (auto& cell : row.cells) {
      if (cell.col == target_col) continue;
      if (cell.col > target_col) {
        --cell.col;
        cell.ref = CellAddress::Format(cell.row, cell.col);
      }
      kept.push_back(std::move(cell));
    }
    row.cells = std::move(kept);
  }
  if (ws.max_col > 1) --ws.max_col;
  ws.RecalculateFormulas();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::size_t OfficeController::RemoveDuplicateRows() const {
  if (!state_->doc || !state_->doc->WorkbookData()) return 0;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return 0;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  std::unordered_set<std::string> seen;
  std::vector<SheetRow> kept;
  kept.reserve(ws.rows.size());
  std::size_t removed = 0;
  std::uint32_t next_row = 1;
  for (auto& row : ws.rows) {
    if (row.row_index == 1) {
      kept.push_back(std::move(row));
      next_row = 2;
      continue;
    }
    std::string sig;
    for (const auto& cell : row.cells) {
      sig += std::to_string(cell.col);
      sig.push_back('=');
      sig += cell.DisplayText();
      sig.push_back('\x1F');
    }
    if (!seen.insert(sig).second) {
      ++removed;
      continue;
    }
    row.row_index = next_row++;
    for (auto& cell : row.cells) {
      cell.row = row.row_index;
      cell.ref = CellAddress::Format(cell.row, cell.col);
    }
    kept.push_back(std::move(row));
  }
  if (removed == 0) {
    state_->RollbackUndoDetach();
    return 0;
  }
  ws.rows = std::move(kept);
  ws.max_row = std::max<std::uint32_t>(1, next_row - 1);
  ws.RecalculateFormulas();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return removed;
}

bool OfficeController::InsertChartFromSelection(ChartKind kind) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  state_->PushUndoAndDetach();
  auto& ws = state_->doc->WorkbookData()->sheets[state_->active_sheet];
  OfficeChart chart;
  chart.kind = kind;
  chart.title = ws.name + " Chart";
  const std::uint32_t r0 = std::min(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t r1 = std::max(state_->active_cell.anchor_row, state_->active_cell.end_row);
  const std::uint32_t c0 = std::min(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const std::uint32_t c1 = std::max(state_->active_cell.anchor_col, state_->active_cell.end_col);
  const bool multi = (r1 > r0 || c1 > c0);
  const std::uint32_t scan_r0 = multi ? r0 : 2;
  const std::uint32_t scan_r1 = multi ? std::min(r1, r0 + 11) : std::min<std::uint32_t>(ws.max_row, 8);
  const std::uint32_t val_col = (multi && c1 > c0) ? c1 : (c0 == 1 ? 2 : c0);
  const std::uint32_t label_col = (val_col > 1) ? 1 : val_col;
  chart.source_range = CellAddress::Format(scan_r0, label_col) + ":" + CellAddress::Format(scan_r1, val_col);
  const std::size_t existing = ws.charts.size();
  chart.anchor_x_pt = 420.0 + static_cast<double>(existing % 3) * 28.0;
  chart.anchor_y_pt = 56.0 + static_cast<double>(existing % 4) * 28.0;
  chart.width_pt = 340.0;
  chart.height_pt = 210.0;
  for (std::uint32_t r = scan_r0; r <= scan_r1; ++r) {
    const OfficeCell* vc = ws.CellAt(r, val_col);
    if (!vc || !vc->numeric_value.has_value()) continue;
    const OfficeCell* lc = ws.CellAt(r, label_col);
    chart.categories.push_back((lc && !lc->DisplayText().empty()) ? std::string(lc->DisplayText())
                                                                  : ("R" + std::to_string(r)));
    chart.values.push_back(*vc->numeric_value);
  }
  if (chart.values.empty()) {
    chart.categories = {"APAC", "EMEA", "Americas"};
    chart.values = {156000.0, 112000.0, 248500.0};
  }
  ws.charts.push_back(std::move(chart));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RemoveSheetChart(std::size_t chart_index) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  if (chart_index >= state_->doc->WorkbookData()->sheets[state_->active_sheet].charts.size()) return false;
  state_->PushUndoAndDetach();
  auto& charts = state_->doc->WorkbookData()->sheets[state_->active_sheet].charts;
  charts.erase(charts.begin() + static_cast<std::ptrdiff_t>(chart_index));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MoveSheetChart(std::size_t chart_index, double x_pt, double y_pt) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  auto& charts = state_->doc->WorkbookData()->sheets[state_->active_sheet].charts;
  if (chart_index >= charts.size()) return false;
  state_->PushUndoAndDetach();
  auto& ch = state_->doc->WorkbookData()->sheets[state_->active_sheet].charts[chart_index];
  ch.anchor_x_pt = std::max(56.0, x_pt);
  ch.anchor_y_pt = std::max(32.0, y_pt);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSheetChartKind(std::size_t chart_index, ChartKind kind) const {
  if (!state_->doc || !state_->doc->WorkbookData()) return false;
  if (state_->active_sheet >= state_->doc->WorkbookData()->sheets.size()) return false;
  if (chart_index >= state_->doc->WorkbookData()->sheets[state_->active_sheet].charts.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->WorkbookData()->sheets[state_->active_sheet].charts[chart_index].kind = kind;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::InsertSlideTableRow(std::size_t element_index, std::size_t row_index, bool below) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  if (!slides[state_->active_slide].elements[element_index].table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = *state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table;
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

bool OfficeController::DeleteSlideTableRow(std::size_t element_index, std::size_t row_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[state_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->rows.size() <= 1 || row_index >= tbl_opt->rows.size()) return false;
  state_->PushUndoAndDetach();
  auto& rows = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table->rows;
  rows.erase(rows.begin() + static_cast<std::ptrdiff_t>(row_index));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::InsertSlideTableColumn(std::size_t element_index, std::size_t col_index, bool right) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  if (!slides[state_->active_slide].elements[element_index].table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = *state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table;
  for (auto& r : tbl.rows) {
    const std::size_t pos = std::min(r.cells.size(), right ? (col_index + 1) : col_index);
    r.cells.insert(r.cells.begin() + static_cast<std::ptrdiff_t>(pos),
                   OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = r.is_header_row ? "Col" : ""}}}},
                                   .is_header = r.is_header_row});
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteSlideTableColumn(std::size_t element_index, std::size_t col_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[state_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->ColCount() <= 1) return false;
  state_->PushUndoAndDetach();
  auto& tbl = *state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table;
  for (auto& r : tbl.rows) {
    if (r.cells.size() > 1 && col_index < r.cells.size()) {
      r.cells.erase(r.cells.begin() + static_cast<std::ptrdiff_t>(col_index));
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddImageToActiveSlide(huxerui::Bytes encoded_bytes, std::string filename,
                                             std::string caption, std::string content_type) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& media = state_->doc->Media();
  const std::string id = "slide_img_" + std::to_string(media.size() + 1);
  MediaAsset asset;
  asset.id = id;
  asset.filename = filename.empty() ? (id + ".png") : std::move(filename);
  asset.part_path = "ppt/media/" + asset.filename;
  asset.content_type = content_type.empty() ? "image/png" : std::move(content_type);
  asset.alt_text = caption.empty() ? asset.filename : caption;
  asset.byte_size = encoded_bytes.size();
  asset.bytes = std::move(encoded_bytes);
  media.push_back(std::move(asset));

  SlideElement el;
  el.kind = SlideElementKind::Picture;
  el.name = asset.alt_text;
  el.x_pt = 520.0;
  el.y_pt = 150.0;
  el.width_pt = 340.0;
  el.height_pt = 220.0;
  el.image_id = id;
  el.alt_text = std::move(caption);
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.push_back(std::move(el));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddVideoToActiveSlide(std::string title, std::string source_path, std::string duration) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  SlideElement el;
  el.kind = SlideElementKind::Video;
  el.name = title.empty() ? "Slide Video" : title;
  el.x_pt = 500.0;
  el.y_pt = 160.0;
  el.width_pt = 360.0;
  el.height_pt = 210.0;
  el.video = OfficeVideo{
      .title = title.empty() ? "Slide Video" : std::move(title),
      .source_path = std::move(source_path),
      .duration_text = duration.empty() ? "02:15" : std::move(duration),
  };
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.push_back(std::move(el));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddChartToActiveSlide(ChartKind kind, std::string title) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  SlideElement el;
  el.kind = SlideElementKind::Chart;
  el.name = title.empty() ? "Slide Chart" : title;
  el.x_pt = 480.0;
  el.y_pt = 150.0;
  el.width_pt = 400.0;
  el.height_pt = 250.0;
  el.chart = OfficeChart{
      .kind = kind,
      .title = title.empty() ? "Quarterly Growth" : std::move(title),
      .categories = {"Q1", "Q2", "Q3", "Q4"},
      .values = {34.0, 58.0, 74.0, 96.0},
      .height_pt = 175.0,
  };
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.push_back(std::move(el));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSlideChartKind(std::size_t element_index, ChartKind kind) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  if (!slides[state_->active_slide].elements[element_index].chart) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].chart->kind = kind;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RemoveSlideElement(std::size_t element_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.erase(els.begin() + static_cast<std::ptrdiff_t>(element_index));
  if (state_->selected_slide_element) {
    if (*state_->selected_slide_element == element_index) state_->selected_slide_element.reset();
    else if (*state_->selected_slide_element > element_index) *state_->selected_slide_element -= 1;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> OfficeController::SelectedSlideElementIndex() const {
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->PresentationData()) return std::nullopt;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || !state_->selected_slide_element) return std::nullopt;
  if (*state_->selected_slide_element >= slides[state_->active_slide].elements.size()) return std::nullopt;
  return state_->selected_slide_element;
}

void OfficeController::SelectSlideElement(std::optional<std::size_t> element_index) const {
  if (element_index && state_->doc && state_->doc->PresentationData()) {
    const auto& slides = state_->doc->PresentationData()->slides;
    if (state_->active_slide >= slides.size() || *element_index >= slides[state_->active_slide].elements.size()) {
      element_index.reset();
    }
  }
  std::vector<std::size_t> next_multi;
  if (element_index) next_multi.push_back(*element_index);
  if (state_->selected_slide_element != element_index || state_->selected_slide_elements != next_multi) {
    state_->selected_slide_element = element_index;
    state_->selected_slide_elements = std::move(next_multi);
    state_->NotifyUiChanged();
  }
}

std::vector<std::size_t> OfficeController::SelectedSlideElements() const {
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->PresentationData()) return {};
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return {};
  const std::size_t cnt = slides[state_->active_slide].elements.size();
  std::vector<std::size_t> out;
  for (std::size_t idx : state_->selected_slide_elements) {
    if (idx < cnt) out.push_back(idx);
  }
  if (out.empty() && state_->selected_slide_element && *state_->selected_slide_element < cnt) {
    out.push_back(*state_->selected_slide_element);
  }
  return out;
}

void OfficeController::SetSelectedSlideElements(std::vector<std::size_t> indices) const {
  std::vector<std::size_t> clean;
  if (state_->doc && state_->doc->PresentationData()) {
    const auto& slides = state_->doc->PresentationData()->slides;
    if (state_->active_slide < slides.size()) {
      const std::size_t cnt = slides[state_->active_slide].elements.size();
      for (std::size_t idx : indices) {
        if (idx < cnt && std::find(clean.begin(), clean.end(), idx) == clean.end()) {
          clean.push_back(idx);
        }
      }
    }
  }
  const std::optional<std::size_t> primary = clean.empty() ? std::nullopt : std::optional<std::size_t>(clean.back());
  if (state_->selected_slide_elements != clean || state_->selected_slide_element != primary) {
    state_->selected_slide_elements = std::move(clean);
    state_->selected_slide_element = primary;
    state_->NotifyUiChanged();
  }
}

bool OfficeController::MoveSlideElementsBy(const std::vector<std::size_t>& indices,
                                           double dx_pt, double dy_pt) const {
  if (indices.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return false;
  state_->PushUndoAndDetach();
  const auto& pres = *state_->doc->PresentationData();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  bool any = false;
  for (std::size_t idx : indices) {
    if (idx >= els.size()) continue;
    auto& el = els[idx];
    if (el.width_pt <= 1.0) el.width_pt = 320.0;
    if (el.height_pt <= 1.0) el.height_pt = 80.0;
    el.x_pt = std::clamp(el.x_pt + dx_pt, -el.width_pt * 0.5, pres.slide_width_pt - 24.0);
    el.y_pt = std::clamp(el.y_pt + dy_pt, -el.height_pt * 0.5, pres.slide_height_pt - 24.0);
    any = true;
  }
  if (!any) return false;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RemoveSelectedSlideElements() const {
  std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  std::sort(sel.begin(), sel.end(), std::greater<std::size_t>());
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx < els.size()) {
      els.erase(els.begin() + static_cast<std::ptrdiff_t>(idx));
    }
  }
  state_->selected_slide_element.reset();
  state_->selected_slide_elements.clear();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AlignSelectedSlideElements(std::string_view mode) const {
  std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  const auto& pres = *state_->doc->PresentationData();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  auto ensure_dims = [](SlideElement& el) {
    if (el.width_pt <= 1.0) el.width_pt = 320.0;
    if (el.height_pt <= 1.0) el.height_pt = 80.0;
  };
  for (std::size_t idx : sel) ensure_dims(els[idx]);

  if (sel.size() == 1) {
    auto& el = els[sel[0]];
    if (mode == "left") el.x_pt = 48.0;
    else if (mode == "center") el.x_pt = (pres.slide_width_pt - el.width_pt) * 0.5;
    else if (mode == "right") el.x_pt = pres.slide_width_pt - el.width_pt - 48.0;
    else if (mode == "top") el.y_pt = 36.0;
    else if (mode == "middle") el.y_pt = (pres.slide_height_pt - el.height_pt) * 0.5;
    else if (mode == "bottom") el.y_pt = pres.slide_height_pt - el.height_pt - 36.0;
  } else {
    double min_x = els[sel[0]].x_pt;
    double max_r = els[sel[0]].x_pt + els[sel[0]].width_pt;
    double min_y = els[sel[0]].y_pt;
    double max_b = els[sel[0]].y_pt + els[sel[0]].height_pt;
    for (std::size_t idx : sel) {
      min_x = std::min(min_x, els[idx].x_pt);
      max_r = std::max(max_r, els[idx].x_pt + els[idx].width_pt);
      min_y = std::min(min_y, els[idx].y_pt);
      max_b = std::max(max_b, els[idx].y_pt + els[idx].height_pt);
    }
    const double mid_x = (min_x + max_r) * 0.5;
    const double mid_y = (min_y + max_b) * 0.5;

    if (mode == "left") {
      for (std::size_t idx : sel) els[idx].x_pt = min_x;
    } else if (mode == "center") {
      for (std::size_t idx : sel) els[idx].x_pt = mid_x - els[idx].width_pt * 0.5;
    } else if (mode == "right") {
      for (std::size_t idx : sel) els[idx].x_pt = max_r - els[idx].width_pt;
    } else if (mode == "top") {
      for (std::size_t idx : sel) els[idx].y_pt = min_y;
    } else if (mode == "middle") {
      for (std::size_t idx : sel) els[idx].y_pt = mid_y - els[idx].height_pt * 0.5;
    } else if (mode == "bottom") {
      for (std::size_t idx : sel) els[idx].y_pt = max_b - els[idx].height_pt;
    } else if (mode == "distribute_h" && sel.size() >= 3) {
      std::sort(sel.begin(), sel.end(), [&](std::size_t a, std::size_t b) { return els[a].x_pt < els[b].x_pt; });
      double total_w = 0.0;
      for (std::size_t idx : sel) total_w += els[idx].width_pt;
      const double span = (els[sel.back()].x_pt + els[sel.back()].width_pt) - els[sel.front()].x_pt;
      const double gap = (span - total_w) / static_cast<double>(sel.size() - 1);
      double cur_x = els[sel.front()].x_pt;
      for (std::size_t idx : sel) {
        els[idx].x_pt = cur_x;
        cur_x += els[idx].width_pt + gap;
      }
    } else if (mode == "distribute_v" && sel.size() >= 3) {
      std::sort(sel.begin(), sel.end(), [&](std::size_t a, std::size_t b) { return els[a].y_pt < els[b].y_pt; });
      double total_h = 0.0;
      for (std::size_t idx : sel) total_h += els[idx].height_pt;
      const double span = (els[sel.back()].y_pt + els[sel.back()].height_pt) - els[sel.front()].y_pt;
      const double gap = (span - total_h) / static_cast<double>(sel.size() - 1);
      double cur_y = els[sel.front()].y_pt;
      for (std::size_t idx : sel) {
        els[idx].y_pt = cur_y;
        cur_y += els[idx].height_pt + gap;
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RotateSlideElement(std::size_t element_index, double rotation_deg) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  double deg = std::fmod(rotation_deg, 360.0);
  if (deg < 0.0) deg += 360.0;
  state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].rotation_deg = deg;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MoveResizeSlideElement(std::size_t element_index, double x_pt, double y_pt,
                                              double width_pt, double height_pt) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  const auto& pres = *state_->doc->PresentationData();
  auto& el = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index];
  el.width_pt = std::clamp(width_pt, 48.0, std::max(48.0, pres.slide_width_pt));
  el.height_pt = std::clamp(height_pt, 28.0, std::max(28.0, pres.slide_height_pt));
  el.x_pt = std::clamp(x_pt, -el.width_pt * 0.5, pres.slide_width_pt - 24.0);
  el.y_pt = std::clamp(y_pt, -el.height_pt * 0.5, pres.slide_height_pt - 24.0);
  state_->selected_slide_element = element_index;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ReorderSlideElementZ(std::size_t element_index, bool to_front) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return false;
  const std::size_t n = slides[state_->active_slide].elements.size();
  if (element_index >= n || n <= 1) return false;
  const std::size_t target = to_front ? (n - 1) : 0;
  if (element_index == target) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  SlideElement item = std::move(els[element_index]);
  els.erase(els.begin() + static_cast<std::ptrdiff_t>(element_index));
  els.insert(els.begin() + static_cast<std::ptrdiff_t>(target), std::move(item));
  state_->selected_slide_element = target;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DuplicateSlideElement(std::size_t element_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& pres = *state_->doc->PresentationData();
  auto& els = pres.slides[state_->active_slide].elements;
  SlideElement copy = els[element_index];
  if (copy.width_pt <= 1.0 || copy.height_pt <= 1.0) {
    copy.x_pt = 96.0;
    copy.y_pt = 160.0;
    copy.width_pt = 320.0;
    copy.height_pt = 90.0;
  }
  copy.x_pt = std::min(pres.slide_width_pt - 48.0, copy.x_pt + 22.0);
  copy.y_pt = std::min(pres.slide_height_pt - 36.0, copy.y_pt + 22.0);
  copy.id = std::to_string(els.size() + 50);
  els.push_back(std::move(copy));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddShapeToActiveSlide(SlideShapeKind kind, std::string text,
                                             std::string fill_rgb, std::string stroke_rgb) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  const double shift = static_cast<double>(sl.elements.size() % 6) * 20.0;
  SlideElement el;
  el.kind = SlideElementKind::Shape;
  el.shape_kind = kind;
  el.id = std::to_string(sl.elements.size() + 80);
  el.x_pt = 140.0 + shift;
  el.y_pt = 220.0 + shift * 0.6;
  switch (kind) {
    case SlideShapeKind::Rectangle:
      el.name = "Rectangle";
      el.width_pt = 210.0;
      el.height_pt = 110.0;
      el.fill_rgb = fill_rgb.empty() ? "EBF3FE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "2B579A" : std::move(stroke_rgb);
      el.text_rgb = "1E3A5F";
      if (text.empty()) text = "Process Step";
      break;
    case SlideShapeKind::RoundedRect:
      el.name = "Rounded Rectangle";
      el.width_pt = 230.0;
      el.height_pt = 104.0;
      el.fill_rgb = fill_rgb.empty() ? "FFF4EE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "D24726" : std::move(stroke_rgb);
      el.text_rgb = "7C2D12";
      if (text.empty()) text = "Highlight Card";
      break;
    case SlideShapeKind::Ellipse:
      el.name = "Ellipse";
      el.width_pt = 156.0;
      el.height_pt = 156.0;
      el.fill_rgb = fill_rgb.empty() ? "E8F5EE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "217346" : std::move(stroke_rgb);
      el.text_rgb = "14532D";
      if (text.empty()) text = "Core Node";
      break;
    case SlideShapeKind::ArrowRight:
      el.name = "Right Arrow";
      el.width_pt = 190.0;
      el.height_pt = 76.0;
      el.fill_rgb = fill_rgb.empty() ? "2B579A" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "1E3A5F" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "Next";
      break;
    case SlideShapeKind::Badge:
    default:
      el.name = "Badge";
      el.width_pt = 160.0;
      el.height_pt = 44.0;
      el.fill_rgb = fill_rgb.empty() ? "D24726" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "B8391B" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "KEY MILESTONE";
      break;
  }
  el.align = ParagraphAlign::Center;
  el.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = std::move(text), .bold = true}}});
  sl.elements.push_back(std::move(el));
  state_->selected_slide_element = sl.elements.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditSlideElementText(std::size_t element_index, std::string text) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  auto& el = sl.elements[element_index];
  if (el.kind == SlideElementKind::Title) {
    sl.title = text;
  }
  const bool was_bold = !el.paragraphs.empty() && !el.paragraphs.front().runs.empty() && el.paragraphs.front().runs.front().bold;
  el.paragraphs.clear();
  std::size_t p = 0;
  while (p <= text.size()) {
    const std::size_t nl = text.find('\n', p);
    std::string line = (nl == std::string::npos) ? text.substr(p) : text.substr(p, nl - p);
    if (!line.empty() && line.back() == '\r') line.pop_back();
    el.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = std::move(line), .bold = was_bold}}});
    if (nl == std::string::npos) break;
    p = nl + 1;
  }
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::StyleSlideElement(std::size_t element_index,
                                         std::optional<std::string> fill_rgb,
                                         std::optional<std::string> stroke_rgb,
                                         std::optional<std::string> text_rgb,
                                         std::optional<double> font_size_pt,
                                         std::optional<ParagraphAlign> align) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& el = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index];
  if (fill_rgb.has_value()) el.fill_rgb = std::move(*fill_rgb);
  if (stroke_rgb.has_value()) el.stroke_rgb = std::move(*stroke_rgb);
  if (text_rgb.has_value()) el.text_rgb = std::move(*text_rgb);
  if (font_size_pt.has_value()) el.font_size_pt = std::clamp(*font_size_pt, 8.0, 72.0);
  if (align.has_value()) el.align = *align;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MoveSlideTo(std::size_t from_index, std::size_t to_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const std::size_t n = state_->doc->PresentationData()->slides.size();
  if (from_index >= n || to_index >= n || from_index == to_index) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->MoveSlide(from_index, to_index)) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->active_slide = to_index;
  state_->selected_slide_element.reset();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveSlideTransition(std::string transition) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].transition = std::move(transition);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveSlideBackground(std::string background_rgb) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].background_rgb = std::move(background_rgb);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetPresentationAspectRatio(bool widescreen_16_9) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  state_->PushUndoAndDetach();
  auto& p = *state_->doc->PresentationData();
  p.slide_width_pt = widescreen_16_9 ? 960.0 : 720.0;
  p.slide_height_pt = 540.0;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SlideSorterMode() const { (void)state_->ObserveUi(); return state_->slide_sorter_mode; }
void OfficeController::SetSlideSorterMode(bool enabled) const {
  if (state_->slide_sorter_mode != enabled) { state_->slide_sorter_mode = enabled; state_->NotifyUiChanged(); }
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

} // namespace huxerui::office
