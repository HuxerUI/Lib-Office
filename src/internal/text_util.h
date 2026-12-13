#pragma once

#include <huxerui/office/types.h>

#include <cstddef>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

namespace huxerui::office::internal {

std::string ToLowerAscii(std::string_view s);

std::size_t Utf8CharLen(unsigned char lead) noexcept;

std::size_t Utf8ToUtf16Len(std::string_view utf8) noexcept;

/// An offset inside a surrogate pair maps to the start of that code point.
std::size_t Utf16OffsetToUtf8Byte(std::string_view utf8, std::size_t target_u16) noexcept;

/// Splits Word edits at paragraph breaks, retaining empty and trailing paragraphs.
std::vector<std::string_view> SplitWordLines(std::string_view text);

/// Counts inserted UTF-16 units with one separator between adjacent Word paragraphs.
std::size_t WordReplacementUtf16Length(std::string_view text);

std::string SafeFirstUtf8CodePoint(std::string_view s, std::string_view fallback);

void SafeTruncateUtf8(std::string& s, std::size_t max_bytes);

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
