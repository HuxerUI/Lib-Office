#include "internal/rich_text.h"
#include "internal/text_util.h"

#include <algorithm>
#include <iterator>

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
    if (r.text.empty() && !r.page_field) continue;
    if (!r.page_field && !out.empty() && SameRunStyle(out.back(), r)) {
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

namespace {

struct TextDelta {
  std::size_t from;
  std::size_t to;
  std::string_view inserted;
};

TextDelta FindTextDelta(std::string_view old_text, std::string_view new_text, std::optional<TextRange> target = {}) {
  // A known selection distinguishes identical text on opposite sides of a style boundary.
  if (target && target->IsValid()) {
    const auto from = static_cast<std::size_t>(target->start);
    const auto to = static_cast<std::size_t>(target->end);
    const auto prefix = old_text.substr(0, Utf16OffsetToUtf8Byte(old_text, from));
    const auto suffix = old_text.substr(Utf16OffsetToUtf8Byte(old_text, to));
    if (new_text.size() >= prefix.size() + suffix.size() && new_text.starts_with(prefix) && new_text.ends_with(suffix)) {
      return {from, to, new_text.substr(prefix.size(), new_text.size() - prefix.size() - suffix.size())};
    }
  }

  // Find longest valid UTF-8 common prefix.
  std::size_t pref = 0;
  while (pref < old_text.size() && pref < new_text.size()) {
    const std::size_t len = Utf8CharLen(static_cast<unsigned char>(old_text[pref]));
    if (pref + len > old_text.size() || pref + len > new_text.size()) break;
    if (old_text.substr(pref, len) != new_text.substr(pref, len)) break;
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
    if (olen != nlen || old_text.substr(ob, olen) != new_text.substr(nb, nlen)) break;
    old_suf = ob;
    new_suf = nb;
  }

  return {Utf8ToUtf16Len(old_text.substr(0, pref)), Utf8ToUtf16Len(old_text.substr(0, old_suf)),
          new_text.substr(pref, new_suf - pref)};
}

} // namespace

void ApplyDeltaEditPreservingRuns(OfficeParagraph& p, std::string_view new_text) {
  const auto old = p.PlainText();
  if (old == new_text && !p.runs.empty()) return;
  const auto [from, to, inserted] = FindTextDelta(old, new_text);
  ReplaceRunRange(p, from, p, to, ResolveRunStyle(p.runs, from, from != to),
                  std::span(&inserted, 1), ParagraphBreakStyle::SoftBreak);
}

void ApplyDeltaEditPreservingRuns(std::vector<OfficeParagraph>& paragraphs, std::string_view new_text,
                                  ParagraphBreakStyle mode, std::optional<TextEditHint> hint) {
  std::string old;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i) old += '\n';
    old += paragraphs[i].PlainText();
  }
  if (old == new_text && !paragraphs.empty()) return;
  // DeleteSurrounding can remove two disjoint ranges. Keep the selection's original runs in place.
  if (hint && old.size() > new_text.size()) {
    const auto before = hint->target;
    const auto after = hint->selection_after;
    if (before.IsValid() && after.IsValid() && after.Length() == before.Length() && after.start <= before.start) {
      const auto removed = static_cast<TextOffset>(Utf8ToUtf16Len(old)) -
                           static_cast<TextOffset>(Utf8ToUtf16Len(new_text));
      const auto end = after.end + removed;
      const auto left = Utf16OffsetToUtf8Byte(new_text, after.start);
      const auto right = Utf16OffsetToUtf8Byte(new_text, after.end);
      const auto start = Utf16OffsetToUtf8Byte(old, before.start);
      const auto stop = Utf16OffsetToUtf8Byte(old, before.end);
      if (end >= before.end && old.starts_with(new_text.substr(0, left)) && old.ends_with(new_text.substr(right)) &&
          std::string_view(old).substr(start, stop - start) == new_text.substr(left, right - left)) {
        if (end > before.end) ReplaceNestedRange(paragraphs, mode, before.end, end, {}, {});
        if (before.start > after.start) ReplaceNestedRange(paragraphs, mode, after.start, before.start, {}, {});
        return;
      }
    }
  }
  const auto [from, to, inserted] = FindTextDelta(old, new_text, hint ? std::optional{hint->target} : std::nullopt);
  ReplaceNestedRange(paragraphs, mode, from, to, inserted, {});
}

void SetNotesText(std::vector<OfficeParagraph>& notes, std::string_view text, std::optional<TextEditHint> hint) {
  if (text.empty()) notes.clear();
  else ApplyDeltaEditPreservingRuns(notes, text, ParagraphBreakStyle::Inherit, hint);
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

namespace {

// Offsets count visible UTF-16 units. Preserve hidden text and revisions on their original side of the edit.
void PartitionRuns(const OfficeParagraph& paragraph, std::size_t from, std::size_t to,
                   std::vector<OfficeRun>* prefix, std::vector<OfficeRun>* suffix,
                   const std::function<void(OfficeRun&)>& change = {}) {
  std::size_t pos = 0;
  for (const auto& run : paragraph.runs) {
    if (run.is_deletion || run.hidden || run.page_field) {
      auto* side = prefix && (pos <= from || !suffix) ? prefix : suffix;
      side->push_back(run);
      continue;
    }
    const auto end = pos + Utf8ToUtf16Len(run.text);
    const auto cut = [&](std::size_t offset) {
      if (offset <= pos) return std::size_t{0};
      return offset >= end ? run.text.size() : Utf16OffsetToUtf8Byte(run.text, offset - pos);
    };
    const auto left = cut(from);
    const auto right = from == to ? left : cut(to);
    if (prefix && left) prefix->emplace_back(run).text.resize(left);
    if (change && left < right) {
      auto& selected = prefix->emplace_back(run);
      selected.text = run.text.substr(left, right - left);
      change(selected);
    }
    if (suffix && right < run.text.size()) suffix->emplace_back(run).text.erase(0, right);
    pos = end;
  }
}

} // namespace

void MutateRunRange(OfficeParagraph& p, std::size_t u16_start, std::size_t u16_end, bool has_range,
                    const std::function<void(OfficeRun&)>& fn) {
  if (p.runs.empty()) p.runs.emplace_back();
  if (!has_range || !VisibleRunLength(p.runs)) {
    for (auto& run : p.runs) {
      if (!run.is_deletion && !run.hidden) fn(run);
    }
  } else if (u16_start < u16_end) {
    std::vector<OfficeRun> edited;
    PartitionRuns(p, u16_start, u16_end, &edited, &edited, fn);
    p.runs = std::move(edited);
  } else {
    return;
  }
  CoalesceRuns(p.runs);
}

OfficeRun ResolveRunStyle(std::span<const OfficeRun> runs, std::size_t offset, bool has_range,
                          const std::optional<OfficeRun>& pending) {
  if (!has_range && pending) return *pending;
  // At a boundary a caret follows its left neighbour, while replacement starts on the right.
  if (!has_range && offset) --offset;
  const OfficeRun* fallback = nullptr;
  for (const auto& run : runs) {
    if (run.is_deletion || run.hidden || run.page_field) continue;
    if (!fallback || !run.text.empty()) fallback = &run;
    const auto length = Utf8ToUtf16Len(run.text);
    if (offset < length) return run;
    offset -= length;
  }
  return fallback ? *fallback : OfficeRun{};
}

std::size_t VisibleRunLength(std::span<const OfficeRun> runs) {
  std::size_t length = 0;
  for (const auto& run : runs) {
    if (!run.hidden && !run.is_deletion) length += Utf8ToUtf16Len(run.text);
  }
  return length;
}

namespace {

OfficeParagraph FollowingParagraph(const OfficeParagraph& first, ParagraphBreakStyle mode, OfficeRun& style) {
  auto next = first;
  next.runs.clear();
  next.bookmarks.clear();
  next.image_ids.clear();
  next.math_expressions.clear();
  next.page_break_before = false;
  if (mode == ParagraphBreakStyle::Word && first.heading_level) {
    next.heading_level = 0;
    next.style_id = "Normal";
    next.style_name.clear();
    next.keep_with_next = false;
    style.bold = false;
    style.font_size_pt.reset();
  }
  return next;
}

OfficeRun EmptyRunStyle(OfficeRun style) {
  style.text.clear();
  style.hyperlink.clear();
  style.is_insertion = false;
  style.is_deletion = false;
  style.revision_author.clear();
  style.revision_date.clear();
  style.page_field.reset();
  style.footnote_ref_id.clear();
  style.endnote_ref_id.clear();
  style.merge_field.clear();
  style.dynamic_field.clear();
  return style;
}

} // namespace

std::vector<OfficeParagraph> ReplaceRunRange(OfficeParagraph& first, std::size_t from, const OfficeParagraph& last,
                                              std::size_t to, OfficeRun style, std::span<const std::string_view> lines,
                                              ParagraphBreakStyle mode, std::span<const std::vector<OfficeRun>> rich) {
  std::vector<OfficeRun> prefix, suffix;
  if (&first == &last) {
    PartitionRuns(first, from, to, &prefix, &suffix);
  } else {
    PartitionRuns(first, from, from, &prefix, nullptr);
    PartitionRuns(last, to, to, nullptr, &suffix);
  }
  style.text.clear();
  const auto count = rich.empty() ? lines.size() : rich.size();
  std::vector<OfficeParagraph> following;
  first.runs = std::move(prefix);
  for (std::size_t i = 0; i < count; ++i) {
    if (i == 1) following.resize(count - 1, FollowingParagraph(first, mode, style));
    auto& runs = i == 0 ? first.runs : following[i - 1].runs;
    if (!rich.empty()) {
      runs.insert(runs.end(), rich[i].begin(), rich[i].end());
    } else if (!lines[i].empty()) {
      runs.push_back(style);
      runs.back().text = lines[i];
    }
    if (i + 1 == count) {
      for (auto& run : suffix) runs.push_back(std::move(run));
    }
    CoalesceRuns(runs);
    // Keep a typing style even when all visible text was removed under change tracking.
    if (runs.size() == 1 && runs.front().text.empty() && !runs.front().page_field) {
      if (rich.empty() || rich[i].empty()) runs.front() = EmptyRunStyle(style);
    } else if (std::none_of(runs.begin(), runs.end(), [](const auto& run) { return !run.hidden && !run.is_deletion; })) {
      runs.push_back(EmptyRunStyle(style));
    }
  }
  return following;
}

OfficeRun NestedRunStyle(const std::vector<OfficeParagraph>& paragraphs, std::size_t start, std::size_t end,
                         const std::optional<OfficeRun>& pending) {
  if (paragraphs.empty()) return ResolveRunStyle({}, 0, start != end, pending);
  const auto [first, from] = LocateParagraph(paragraphs, start);
  const auto [last, to] = LocateParagraph(paragraphs, end);
  return ResolveRangeStyle(first, from, last, to, pending,
                           [&](std::size_t i) -> const auto& { return paragraphs[i]; });
}

std::pair<std::size_t, std::size_t> LocateParagraph(const std::vector<OfficeParagraph>& paragraphs,
                                                   std::size_t utf16_offset) {
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    const auto length = VisibleRunLength(paragraphs[i].runs);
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
  auto caret_style = ResolveRangeStyle(first, from, last, to, pending_style,
                                       [&](std::size_t i) -> const auto& { return paragraphs[i]; });
  const auto lines = style_mode == ParagraphBreakStyle::SoftBreak
                         ? std::vector<std::string_view>{replacement} : SplitWordLines(replacement);

  auto following = ReplaceRunRange(paragraphs[first], from, paragraphs[last], to, std::move(caret_style),
                                   lines, style_mode, rich);
  auto at = paragraphs.erase(paragraphs.begin() + static_cast<std::ptrdiff_t>(first + 1),
                             paragraphs.begin() + static_cast<std::ptrdiff_t>(last + 1));
  paragraphs.insert(at, std::make_move_iterator(following.begin()), std::make_move_iterator(following.end()));
}

} // namespace huxerui::office::internal
