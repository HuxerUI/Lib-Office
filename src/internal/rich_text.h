#pragma once

#include <huxerui/office/model.h>
#include <huxerui/text.h>

#include <functional>
#include <span>
#include <utility>

namespace huxerui::office::internal {

enum class ParagraphBreakStyle { Word, Inherit, SoftBreak };

struct TextEditHint {
  TextRange target;
  TextRange selection_after;
};

void CoalesceRuns(std::vector<OfficeRun>& runs);

void ApplyDeltaEditPreservingRuns(OfficeParagraph& p, std::string_view new_text);

void ApplyDeltaEditPreservingRuns(std::vector<OfficeParagraph>& paragraphs, std::string_view new_text,
                                  ParagraphBreakStyle mode, std::optional<TextEditHint> hint = {});

void SetNotesText(std::vector<OfficeParagraph>& notes, std::string_view text, std::optional<TextEditHint> hint = {});

// Ordered, non-overlapping byte ranges in the concatenated run text.
void ReplaceRunMatches(std::vector<OfficeRun>& runs, std::span<const std::pair<std::size_t, std::size_t>> matches,
                       std::string_view replacement);

void MutateRunRange(OfficeParagraph& p, std::size_t u16_start, std::size_t u16_end, bool has_range,
                    const std::function<void(OfficeRun&)>& fn);

OfficeRun ResolveRunStyle(std::span<const OfficeRun> runs, std::size_t offset, bool has_range,
                          const std::optional<OfficeRun>& pending = {});

std::size_t VisibleRunLength(std::span<const OfficeRun> runs);

// Paragraph separators carry no character style. Prefer the first selected character, even after a break.
template <class ParagraphAt>
OfficeRun ResolveRangeStyle(std::size_t first, std::size_t from, std::size_t last, std::size_t to,
                            const std::optional<OfficeRun>& pending, ParagraphAt paragraph_at) {
  const auto& runs = paragraph_at(first).runs;
  if (first != last && from >= VisibleRunLength(runs)) {
    for (auto i = first + 1; i <= last && (i < last || to > 0); ++i) {
      const auto& next = paragraph_at(i).runs;
      if (VisibleRunLength(next)) return ResolveRunStyle(next, 0, true);
    }
  }
  return ResolveRunStyle(runs, from, first != last || from != to, pending);
}

// Replace the first paragraph in place and return any paragraphs created by line breaks.
std::vector<OfficeParagraph> ReplaceRunRange(OfficeParagraph& first, std::size_t from, const OfficeParagraph& last,
                                              std::size_t to, OfficeRun style, std::span<const std::string_view> lines,
                                              ParagraphBreakStyle mode,
                                              std::span<const std::vector<OfficeRun>> rich = {});

OfficeRun NestedRunStyle(const std::vector<OfficeParagraph>& paragraphs, std::size_t start, std::size_t end,
                         const std::optional<OfficeRun>& pending = {});

std::pair<std::size_t, std::size_t> LocateParagraph(const std::vector<OfficeParagraph>& paragraphs,
                                                    std::size_t utf16_offset);

// Offsets refer to visible UTF-16 text, counting one separator between paragraphs.
void ReplaceNestedRange(std::vector<OfficeParagraph>& paragraphs, ParagraphBreakStyle style_mode,
                        std::size_t start, std::size_t end, std::string_view replacement,
                        const std::optional<OfficeRun>& pending_style,
                        std::span<const std::vector<OfficeRun>> rich = {});

} // namespace huxerui::office::internal
