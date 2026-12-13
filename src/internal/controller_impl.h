#pragma once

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

namespace detail {

inline std::string FormatWithCommas(double val, int decimals) {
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

inline std::size_t ReplaceSubstringInPlace(std::string& text, std::string_view needle,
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

inline std::size_t Utf8CharLen(unsigned char lead) noexcept {
  if ((lead & 0x80U) == 0U) return 1;
  if ((lead & 0xE0U) == 0xC0U) return 2;
  if ((lead & 0xF0U) == 0xE0U) return 3;
  if ((lead & 0xF8U) == 0xF0U) return 4;
  return 1;
}

inline std::size_t Utf8ToUtf16Len(std::string_view utf8) noexcept {
  std::size_t u16 = 0;
  std::size_t i = 0;
  while (i < utf8.size()) {
    const std::size_t len = std::min(Utf8CharLen(static_cast<unsigned char>(utf8[i])), utf8.size() - i);
    u16 += (len == 4) ? 2 : 1;
    i += len;
  }
  return u16;
}

inline std::size_t Utf16OffsetToUtf8Byte(std::string_view utf8, std::size_t target_u16) noexcept {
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

inline bool SameRunStyle(const OfficeRun& a, const OfficeRun& b) noexcept {
  return a.bold == b.bold && a.italic == b.italic && a.underline == b.underline &&
         a.strikethrough == b.strikethrough && a.superscript == b.superscript &&
         a.subscript == b.subscript && a.monospace == b.monospace && a.hidden == b.hidden &&
         a.font_family == b.font_family && a.font_size_pt == b.font_size_pt &&
         a.color_rgb == b.color_rgb && a.highlight == b.highlight &&
         a.hyperlink == b.hyperlink && a.is_insertion == b.is_insertion &&
         a.is_deletion == b.is_deletion && a.revision_author == b.revision_author;
}

inline void CoalesceRuns(std::vector<OfficeRun>& runs) {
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

inline OfficeRun SampleRunAtParagraphOffset(const OfficeParagraph& p, std::size_t u16_probe) {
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

inline OfficeRun SampleRunInTableCell(const OfficeTableCell& cell, std::size_t u16_offset) {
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

inline OfficeRun SampleRunAtWordSelection(const OfficeParagraph& p, const WordSelection& sel, std::size_t block_idx) {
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

inline void ApplyDeltaEditPreservingRuns(OfficeParagraph& p, std::string_view new_text) {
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

inline std::vector<OfficeRun> ExtractRunsUtf16Slice(const OfficeParagraph& p, std::size_t u16_s, std::size_t u16_e) {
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

} // namespace detail

using namespace detail;

struct internal::ControllerImpl {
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
  bool show_formatting_marks = false;
  bool track_changes_recording = false;
  std::size_t selected_block = 0;
  std::size_t selected_table_row = 0;
  std::size_t selected_table_col = 0;
  WordSelection word_selection{};
  std::size_t word_active_page = 1;
  std::size_t word_page_count = 1;
  HeaderFooterEditTarget hf_edit_target = HeaderFooterEditTarget::None;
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
  bool presenter_view_mode = false;
  bool slide_sorter_mode = false;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  WordPageViewMode word_page_view = WordPageViewMode::SinglePage;
  bool backstage_open = false;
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

  void NotifyUiChanged() {
    ++plain_ui_rev;
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
    PublishNavigation();
  }

  void NotifyDocChanged(bool content_changed = true, std::optional<std::size_t> focus_match = std::nullopt) {
    InvalidateDocCaches();
    if (content_changed && !search_query.empty()) {
      RefreshSearch();
      if (focus_match && !search_matches.empty()) {
        active_match = std::min(*focus_match, search_matches.size() - 1);
        ApplySearchFocus();
      }
    }
    ++plain_doc_rev;
    ++plain_ui_rev;
    if (doc_rev_state.has_value()) {
      *doc_rev_state = DocRev{plain_doc_rev};
    }
    if (ui_rev_state.has_value()) {
      *ui_rev_state = UiRev{plain_ui_rev};
    }
    PublishNavigation();
    if (content_changed) Emit<OfficeEvents::DocumentChanged>();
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
      if (!m.block_index) return;
      selected_block = *m.block_index;
      selected_table_row = selected_table_col = 0;
      word_selection = WordSelection{selected_block, 0, 0, selected_block, 0, selected_block, 0};
      pending_typing_style.reset();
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

} // namespace huxerui::office
