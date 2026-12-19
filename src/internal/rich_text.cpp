#include "internal/rich_text.h"
#include "internal/text_util.h"

#include <algorithm>

namespace huxerui::office::internal {

namespace {

bool SameRunStyle(const OfficeRun& a, const OfficeRun& b) noexcept {
  return a.bold == b.bold && a.italic == b.italic && a.underline == b.underline &&
         a.strikethrough == b.strikethrough && a.superscript == b.superscript &&
         a.subscript == b.subscript && a.monospace == b.monospace && a.hidden == b.hidden &&
         a.font_family == b.font_family && a.font_size_pt == b.font_size_pt &&
         a.east_asia_font == b.east_asia_font && a.char_spacing_pt == b.char_spacing_pt &&
         a.char_scale_percent == b.char_scale_percent && a.revision_date == b.revision_date &&
         a.page_field == b.page_field && a.footnote_ref_id == b.footnote_ref_id &&
         a.endnote_ref_id == b.endnote_ref_id && a.color_rgb == b.color_rgb && a.highlight == b.highlight &&
         a.hyperlink == b.hyperlink && a.is_insertion == b.is_insertion &&
         a.is_deletion == b.is_deletion && a.revision_author == b.revision_author &&
         a.merge_field == b.merge_field && a.dynamic_field == b.dynamic_field;
}

} // namespace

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

void ReplaceRunMatches(std::vector<OfficeRun>& runs, std::span<const std::pair<std::size_t, std::size_t>> matches,
                       std::string_view replacement) {
  if (runs.empty() || matches.empty()) return;
  auto match = matches.begin();
  std::size_t offset = 0;
  std::size_t cursor = 0;
  for (auto& run : runs) {
    const auto text = std::move(run.text);
    run.text.clear();
    const auto end = offset + text.size();
    // A cross-run replacement inherits the first matched character's style.
    while (match != matches.end() &&
           (match->first < end || (match->first == end && match->second == end))) {
      if (cursor < match->first) run.text.append(text, cursor - offset, match->first - cursor);
      run.text += replacement;
      cursor = match->second;
      ++match;
    }
    if (cursor < end) {
      run.text.append(text, cursor - offset);
      cursor = end;
    }
    offset = end;
  }
  CoalesceRuns(runs);
}

void MutateRunRange(OfficeParagraph& p, std::size_t u16_start, std::size_t u16_end, bool has_range,
                    const std::function<void(OfficeRun&)>& fn) {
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

RunPrefix BuildRunPrefix(const OfficeParagraph& paragraph, std::size_t byte_offset, ParagraphBreakStyle style_mode,
                         const std::optional<OfficeRun>& pending_style) {
  RunPrefix prefix;
  const OfficeRun* style = paragraph.runs.empty() ? nullptr : &paragraph.runs.front();
  if (style_mode != ParagraphBreakStyle::Default) {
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

void ReplaceNestedRange(std::vector<OfficeParagraph>& paragraphs, ParagraphBreakStyle style_mode, std::size_t start,
                        std::size_t end, std::string_view replacement, const std::optional<OfficeRun>& pending_style,
                        std::span<const std::vector<OfficeRun>> rich) {
  if (paragraphs.empty()) paragraphs.emplace_back();
  const auto [first, from] = LocateParagraph(paragraphs, start);
  const auto [last, to] = LocateParagraph(paragraphs, end);
  const auto byte_offset = Utf16OffsetToUtf8Byte(paragraphs[first].PlainText(), from);
  auto [prefix, caret_style] = BuildRunPrefix(paragraphs[first], byte_offset, style_mode, pending_style);
  if (start != end && !pending_style &&
      (style_mode == ParagraphBreakStyle::Inherit || style_mode == ParagraphBreakStyle::SoftBreak)) {
    caret_style = SampleRunAtParagraphOffset(paragraphs[first], from);
    caret_style.text.clear();
  }
  auto suffix = BuildRunSuffix(paragraphs[last], to);
  const auto lines = style_mode == ParagraphBreakStyle::SoftBreak
                         ? std::vector<std::string_view>{replacement} : SplitWordLines(replacement);

  const auto count = rich.empty() ? lines.size() : rich.size();
  OfficeParagraph next;
  if (style_mode == ParagraphBreakStyle::Inherit) {
    next = paragraphs[first];
    next.runs.clear();
  } else if (style_mode == ParagraphBreakStyle::Alignment) {
    next.align = paragraphs[first].align;
  }
  paragraphs.erase(paragraphs.begin() + static_cast<std::ptrdiff_t>(first + 1),
                   paragraphs.begin() + static_cast<std::ptrdiff_t>(last + 1));
  paragraphs.insert(paragraphs.begin() + static_cast<std::ptrdiff_t>(first + 1), count - 1, next);
  paragraphs[first].runs = std::move(prefix);
  for (std::size_t i = 0; i < count; ++i) {
    auto& paragraph = paragraphs[first + i];
    if (!rich.empty()) {
      paragraph.runs.insert(paragraph.runs.end(), rich[i].begin(), rich[i].end());
    } else if (!lines[i].empty() || (style_mode == ParagraphBreakStyle::Inherit && paragraph.runs.empty())) {
      paragraph.runs.push_back(caret_style);
      paragraph.runs.back().text = lines[i];
    }
    if (i + 1 == count) {
      for (auto& run : suffix) paragraph.runs.push_back(std::move(run));
    }
    CoalesceRuns(paragraph.runs);
  }
}

} // namespace huxerui::office::internal
