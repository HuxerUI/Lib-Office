#pragma once

#include <huxerui/office/model.h>

#include <functional>
#include <span>
#include <utility>

namespace huxerui::office::internal {

enum class ParagraphBreakStyle { Default, Alignment, Inherit, SoftBreak };

struct RunPrefix {
  std::vector<OfficeRun> runs;
  OfficeRun caret_style;
};

void CoalesceRuns(std::vector<OfficeRun>& runs);

void ApplyDeltaEditPreservingRuns(OfficeParagraph& p, std::string_view new_text);

// Ordered, non-overlapping byte ranges in the concatenated run text.
void ReplaceRunMatches(std::vector<OfficeRun>& runs, std::span<const std::pair<std::size_t, std::size_t>> matches,
                       std::string_view replacement);

void MutateRunRange(OfficeParagraph& p, std::size_t u16_start, std::size_t u16_end, bool has_range,
                    const std::function<void(OfficeRun&)>& fn);

OfficeRun SampleRunAtParagraphOffset(const OfficeParagraph& p, std::size_t u16_probe);

RunPrefix BuildRunPrefix(const OfficeParagraph& paragraph, std::size_t byte_offset, ParagraphBreakStyle style_mode,
                         const std::optional<OfficeRun>& pending_style);

std::vector<OfficeRun> BuildRunSuffix(const OfficeParagraph& paragraph, std::size_t utf16_offset);

std::pair<std::size_t, std::size_t> LocateParagraph(const std::vector<OfficeParagraph>& paragraphs,
                                                    std::size_t utf16_offset);

// Offsets refer to visible UTF-16 text, counting one separator between paragraphs.
void ReplaceNestedRange(std::vector<OfficeParagraph>& paragraphs, ParagraphBreakStyle style_mode,
                        std::size_t start, std::size_t end, std::string_view replacement,
                        const std::optional<OfficeRun>& pending_style,
                        std::span<const std::vector<OfficeRun>> rich = {});

} // namespace huxerui::office::internal
