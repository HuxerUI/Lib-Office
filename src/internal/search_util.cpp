#include "internal/search_util.h"

#include <algorithm>
#include <cctype>
#include <regex>

namespace huxerui::office::internal {
namespace {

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

std::vector<std::pair<std::size_t, std::size_t>> FindQuerySpans(std::string_view text, std::string_view query,
                                                                const SearchOptions& options) {
  std::vector<std::pair<std::size_t, std::size_t>> out;
  if (query.empty()) return out;

  if (options.use_regex || options.use_wildcards) {
    try {
      const std::string pattern = options.use_regex ? std::string(query) : WildcardToRegex(query);
      auto flags = std::regex::ECMAScript;
      if (!options.case_sensitive) flags |= std::regex::icase;
      std::regex re(pattern, flags);
      const std::string s(text);
      auto it = std::sregex_iterator(s.begin(), s.end(), re);
      auto end = std::sregex_iterator();
      for (; it != end; ++it) {
        const std::size_t pos = static_cast<std::size_t>(it->position());
        const std::size_t len = static_cast<std::size_t>(it->length());
        if (len == 0) continue;
        if (options.whole_word && !HasWordBoundaries(text, pos, pos + len)) continue;
        out.emplace_back(pos, pos + len);
        if (out.size() >= 10000) break;
      }
    } catch (...) {
      return {};
    }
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
