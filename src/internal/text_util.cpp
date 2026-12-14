#include "internal/text_util.h"

#ifndef PCRE2_STATIC
#define PCRE2_STATIC
#endif
#define PCRE2_CODE_UNIT_WIDTH 8
#include <pcre2.h>

#include <algorithm>
#include <cctype>

namespace huxerui::office::internal {
namespace {

template <class Fn>
void ForEachWordLine(std::string_view text, Fn visit) {
  for (;;) {
    const auto newline = text.find('\n');
    auto line = text.substr(0, newline);
    if (!line.empty() && line.back() == '\r') line.remove_suffix(1);
    visit(line, newline != std::string_view::npos);
    if (newline == std::string_view::npos) return;
    text.remove_prefix(newline + 1);
  }
}

bool IsWordByte(unsigned char c) {
  return std::isalnum(c) != 0 || c == '_' || c >= 0x80;
}

bool HasWordBoundaries(std::string_view text, std::size_t s, std::size_t e) {
  if (s > 0 && IsWordByte(static_cast<unsigned char>(text[s - 1]))) return false;
  if (e < text.size() && IsWordByte(static_cast<unsigned char>(text[e]))) return false;
  return true;
}

std::string WildcardToRegex(std::string_view pat) {
  std::string out;
  out.reserve(pat.size() * 2);
  for (char c : pat) {
    switch (c) {
      case '*': out += ".*"; break;
      case '?': out += '.'; break;
      case '\\':
      case '^':
      case '$':
      case '.':
      case '|':
      case '+':
      case '(':
      case ')':
      case '[':
      case ']':
      case '{':
      case '}':
        out.push_back('\\');
        out.push_back(c);
        break;
      default:
        out.push_back(c);
        break;
    }
  }
  return out;
}

} // namespace

std::string ToLowerAscii(std::string_view s) {
  std::string out;
  out.reserve(s.size());
  for (unsigned char c : s) {
    out.push_back((c >= 'A' && c <= 'Z') ? static_cast<char>(c - 'A' + 'a') : static_cast<char>(c));
  }
  return out;
}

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

std::vector<std::string_view> SplitWordLines(std::string_view text) {
  std::vector<std::string_view> lines;
  ForEachWordLine(text, [&](std::string_view line, bool) { lines.push_back(line); });
  return lines;
}

std::size_t WordReplacementUtf16Length(std::string_view text) {
  if (text.find('\r') == std::string_view::npos) return Utf8ToUtf16Len(text);
  std::size_t length = 0;
  ForEachWordLine(text, [&](std::string_view line, bool has_break) {
    length += Utf8ToUtf16Len(line);
    if (has_break) ++length;
  });
  return length;
}

std::string SafeFirstUtf8CodePoint(std::string_view s, std::string_view fallback) {
  if (s.empty()) return std::string(fallback);
  return std::string(s.substr(0, Utf8CharLen(static_cast<unsigned char>(s.front()))));
}

void SafeTruncateUtf8(std::string& s, std::size_t max_bytes) {
  if (s.size() <= max_bytes) return;
  std::size_t cut = max_bytes;
  while (cut > 0 && (static_cast<unsigned char>(s[cut]) & 0xC0U) == 0x80U) {
    --cut;
  }
  s.resize(cut);
}

std::vector<std::pair<std::size_t, std::size_t>> FindQuerySpans(std::string_view text, std::string_view query,
                                                                const SearchOptions& options) {
  std::vector<std::pair<std::size_t, std::size_t>> out;
  if (query.empty()) return out;

  if (options.use_regex || options.use_wildcards) {
    const std::string pattern = options.use_regex ? std::string(query) : WildcardToRegex(query);
    uint32_t compile_opts = PCRE2_UTF | PCRE2_UCP;
    if (!options.case_sensitive) compile_opts |= PCRE2_CASELESS;
    int errcode = 0;
    PCRE2_SIZE erroffset = 0;
    pcre2_code* re = pcre2_compile(reinterpret_cast<PCRE2_SPTR>(pattern.data()), pattern.size(),
                                   compile_opts, &errcode, &erroffset, nullptr);
    if (!re) return {};

    pcre2_match_data* mdata = pcre2_match_data_create_from_pattern(re, nullptr);
    pcre2_match_context* mctx = pcre2_match_context_create(nullptr);
    if (!mdata || !mctx) {
      if (mctx) pcre2_match_context_free(mctx);
      if (mdata) pcre2_match_data_free(mdata);
      pcre2_code_free(re);
      return {};
    }
    // Bounded match & recursion limits guarantee ReDoS immunity on adversarial patterns
    pcre2_set_match_limit(mctx, 50000);
    pcre2_set_depth_limit(mctx, 500);

    PCRE2_SIZE offset = 0;
    const auto* subject = reinterpret_cast<PCRE2_SPTR>(text.data());
    while (offset <= text.size() && out.size() < 10000) {
      const int rc = pcre2_match(re, subject, text.size(), offset, 0, mdata, mctx);
      if (rc < 0) break;
      const PCRE2_SIZE* ovec = pcre2_get_ovector_pointer(mdata);
      const std::size_t s = static_cast<std::size_t>(ovec[0]);
      const std::size_t e = static_cast<std::size_t>(ovec[1]);
      if (e > s) {
        if (!options.whole_word || HasWordBoundaries(text, s, e)) {
          out.emplace_back(s, e);
        }
        offset = e;
      } else {
        // Advance past zero-width match by one UTF-8 codepoint
        if (offset >= text.size()) break;
        offset += Utf8CharLen(static_cast<unsigned char>(text[offset]));
      }
    }

    pcre2_match_context_free(mctx);
    pcre2_match_data_free(mdata);
    pcre2_code_free(re);
    return out;
  }

  std::string hay;
  std::string needle;
  std::string_view hv = text;
  std::string_view nv = query;
  if (!options.case_sensitive) {
    hay.resize(text.size());
    std::transform(text.begin(), text.end(), hay.begin(),
                   [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    needle.resize(query.size());
    std::transform(query.begin(), query.end(), needle.begin(),
                   [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    hv = hay;
    nv = needle;
  }
  std::size_t pos = 0;
  while (pos <= hv.size()) {
    const std::size_t found = hv.find(nv, pos);
    if (found == std::string_view::npos) break;
    const std::size_t end = found + nv.size();
    if (!options.whole_word || HasWordBoundaries(text, found, end)) {
      out.emplace_back(found, end);
      pos = end;
    } else {
      pos = found + 1;
    }
  }
  return out;
}

bool MatchesQuery(std::string_view text, std::string_view query, const SearchOptions& options) {
  return !FindQuerySpans(text, query, options).empty();
}

bool ReplaceFirstMatch(std::string& text, std::string_view query, std::string_view replacement,
                       const SearchOptions& options) {
  const auto spans = FindQuerySpans(text, query, options);
  if (spans.empty()) return false;
  text.replace(spans.front().first, spans.front().second - spans.front().first, replacement);
  return true;
}

std::size_t ReplaceAllMatches(std::string& text, std::string_view query, std::string_view replacement,
                              const SearchOptions& options) {
  const auto spans = FindQuerySpans(text, query, options);
  if (spans.empty()) return 0;
  std::string out;
  out.reserve(text.size());
  std::size_t cursor = 0;
  for (const auto& [s, e] : spans) {
    out.append(text, cursor, s - cursor);
    out.append(replacement);
    cursor = e;
  }
  out.append(text, cursor, text.size() - cursor);
  text = std::move(out);
  return spans.size();
}

} // namespace huxerui::office::internal
