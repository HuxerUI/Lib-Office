#pragma once

#include <huxerui/office/model.h>
#include <huxerui/office/types.h>

#include <array>
#include <cstddef>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

namespace huxerui::office::internal {

std::string ToLowerAscii(std::string_view s);

std::size_t Utf8CharLen(unsigned char lead) noexcept;

std::vector<std::size_t> Utf8CodepointStarts(std::string_view s);
std::size_t Utf8CodepointCount(std::string_view s);
std::string Utf8CodepointSubstr(std::string_view s, std::size_t cp_start, std::size_t cp_len);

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

enum class RegexStatus { Ok, NoMatch, InvalidPattern };

/// Tests whether pattern matches anywhere in UTF-8 text (PCRE2 with ReDoS limits).
RegexStatus RegexMatch(std::string_view text, std::string_view pattern, bool case_insensitive, bool& matched);

/// Extracts matches or capturing groups from UTF-8 text via PCRE2.
/// return_mode: 0 = first match, 1 = all matches, 2 = capturing groups of first match.
RegexStatus RegexExtract(std::string_view text, std::string_view pattern, int return_mode, bool case_insensitive,
                         std::vector<std::string>& out);

/// Replaces regex matches in UTF-8 text via PCRE2 (occurrence: 0 = all, >0 = Nth, <0 = Nth from end).
RegexStatus RegexReplace(std::string_view text, std::string_view pattern, std::string_view replacement, int occurrence,
                         bool case_insensitive, std::string& out);

/// Formats a 1-based counter according to an OOXML w:numFmt value (decimal, roman, letter, chineseCounting, circled, etc.).
std::string FormatListNumber(std::size_t value, std::string_view fmt);

/// Tracks per-numId 9-level numbering counters and resolves OOXML w:lvlText templates (%1..%9).
struct ListCounterTracker {
  struct SeriesState {
    std::array<std::size_t, 9> counters{};
    std::array<bool, 9> initialized{};
    std::array<std::string, 9> formats{};
  };
  std::unordered_map<std::string, SeriesState> series;

  void ResetAnonymous();
  std::string NextMarker(const ListInfo& info);
};

} // namespace huxerui::office::internal
