#pragma once

#include <huxerui/office/types.h>

#include <cstddef>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

namespace huxerui::office {
struct OfficeCell;
}

namespace huxerui::office::internal {

/// Keeps typed values consistent with edited literal text.
void UpdateCellLiteral(OfficeCell& cell, std::string_view input);

/// Finds all non-overlapping byte [start, end) matches of query in text according to options.
/// Supports case sensitivity, whole-word boundaries, wildcard ('*'/'?'), and ECMAScript regex.
std::vector<std::pair<std::size_t, std::size_t>> FindQuerySpans(std::string_view text, std::string_view query,
                                                                const SearchOptions& options);

/// Returns whether query matches anywhere in text under options.
bool MatchesQuery(std::string_view text, std::string_view query, const SearchOptions& options);

/// Replaces the first match of query in text; returns true if modified.
bool ReplaceFirstMatch(std::string& text, std::string_view query, std::string_view replacement,
                       const SearchOptions& options);

/// Replaces all non-overlapping matches of query in text; returns replacement count.
std::size_t ReplaceAllMatches(std::string& text, std::string_view query, std::string_view replacement,
                              const SearchOptions& options);

} // namespace huxerui::office::internal
