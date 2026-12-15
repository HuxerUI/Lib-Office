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

std::vector<std::size_t> Utf8CodepointStarts(std::string_view s) {
  std::vector<std::size_t> offsets;
  offsets.reserve(s.size());
  for (std::size_t i = 0; i < s.size();) {
    offsets.push_back(i);
    const std::size_t len = Utf8CharLen(static_cast<unsigned char>(s[i]));
    i = std::min(s.size(), i + len);
  }
  return offsets;
}

std::size_t Utf8CodepointCount(std::string_view s) {
  std::size_t n = 0;
  for (unsigned char b : s) {
    if ((b & 0xC0U) != 0x80U) ++n;
  }
  return n;
}

std::string Utf8CodepointSubstr(std::string_view s, std::size_t cp_start, std::size_t cp_len) {
  const auto starts = Utf8CodepointStarts(s);
  if (cp_start >= starts.size() || cp_len == 0) return {};
  const std::size_t b0 = starts[cp_start];
  const std::size_t end_cp = (cp_len >= starts.size() - cp_start) ? starts.size() : (cp_start + cp_len);
  const std::size_t b1 = (end_cp >= starts.size()) ? s.size() : starts[end_cp];
  return std::string(s.substr(b0, b1 - b0));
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

namespace {

std::string FormatRoman(std::size_t v, bool upper) {
  if (v == 0 || v > 3999) return std::to_string(v);
  static constexpr std::pair<std::size_t, const char*> kTbl[] = {
      {1000, "M"}, {900, "CM"}, {500, "D"}, {400, "CD"}, {100, "C"}, {90, "XC"},
      {50, "L"},   {40, "XL"},  {10, "X"},  {9, "IX"},   {5, "V"},   {4, "IV"}, {1, "I"},
  };
  std::string r;
  for (const auto& [num, sym] : kTbl) {
    while (v >= num) {
      r += sym;
      v -= num;
    }
  }
  if (!upper) {
    for (char& ch : r) ch = static_cast<char>(std::tolower(static_cast<unsigned char>(ch)));
  }
  return r;
}

std::string FormatLetters(std::size_t v, bool upper) {
  if (v == 0) return "0";
  std::string r;
  const char base = upper ? 'A' : 'a';
  while (v > 0) {
    --v;
    r.push_back(static_cast<char>(base + static_cast<char>(v % 26)));
    v /= 26;
  }
  std::reverse(r.begin(), r.end());
  return r;
}

std::string FormatChinese(std::size_t v, bool legal) {
  if (v == 0) return legal ? "\xE9\x9B\xB6" : "\xE3\x80\x87";
  if (v > 9999) return std::to_string(v);
  static constexpr const char* kSimp[10] = {
      "\xE9\x9B\xB6", "\xE4\xB8\x80", "\xE4\xBA\x8C", "\xE4\xB8\x89", "\xE5\x9B\x9B",
      "\xE4\xBA\x94", "\xE5\x85\xAD", "\xE4\xB8\x83", "\xE5\x85\xAB", "\xE4\xB9\x9D"};
  static constexpr const char* kLegal[10] = {
      "\xE9\x9B\xB6", "\xE5\xA3\xB9", "\xE8\xB4\xB0", "\xE5\x8F\x81", "\xE8\x82\x86",
      "\xE4\xBC\x8D", "\xE9\x99\x86", "\xE6\x9F\x92", "\xE6\x8D\x8C", "\xE7\x8E\x96"};
  static constexpr const char* kUnitSimp[4] = {"", "\xE5\x8D\x81", "\xE7\x99\xBE", "\xE5\x8D\x83"};
  static constexpr const char* kUnitLegal[4] = {"", "\xE6\x8B\xBE", "\xE4\xBD\xB0", "\xE4\xBB\x9F"};
  const auto* dig = legal ? kLegal : kSimp;
  const auto* unit = legal ? kUnitLegal : kUnitSimp;
  if (!legal && v >= 10 && v < 20) {
    return std::string(unit[1]) + (v > 10 ? dig[v % 10] : "");
  }
  std::size_t d[4] = {(v / 1000) % 10, (v / 100) % 10, (v / 10) % 10, v % 10};
  std::string out;
  bool need_zero = false;
  for (int i = 0; i < 4; ++i) {
    if (d[i] == 0) {
      if (!out.empty()) need_zero = true;
      continue;
    }
    if (need_zero) {
      out += dig[0];
      need_zero = false;
    }
    out += dig[d[i]];
    out += unit[3 - i];
  }
  return out;
}

} // namespace

std::string FormatListNumber(std::size_t value, std::string_view fmt) {
  if (fmt == "upperRoman") return FormatRoman(value, true);
  if (fmt == "lowerRoman") return FormatRoman(value, false);
  if (fmt == "upperLetter") return FormatLetters(value, true);
  if (fmt == "lowerLetter") return FormatLetters(value, false);
  if (fmt == "decimalZero") return (value < 10 ? "0" : "") + std::to_string(value);
  if (fmt == "chineseCounting" || fmt == "chineseCountingThousand" ||
      fmt == "japaneseCounting" || fmt == "ideographTraditional" || fmt == "ideographDigital") {
    return FormatChinese(value, false);
  }
  if (fmt == "chineseLegalSimplified" || fmt == "chineseLegalTraditional") {
    return FormatChinese(value, true);
  }
  if (fmt == "decimalEnclosedCircle" || fmt == "decimalEnclosedCircleChinese") {
    if (value >= 1 && value <= 20) {
      // U+2460..U+2473 (①..⑳)
      const std::uint32_t cp = 0x2460U + static_cast<std::uint32_t>(value - 1);
      std::string s;
      s.push_back(static_cast<char>(0xE0U | ((cp >> 12) & 0x0FU)));
      s.push_back(static_cast<char>(0x80U | ((cp >> 6) & 0x3FU)));
      s.push_back(static_cast<char>(0x80U | (cp & 0x3FU)));
      return s;
    }
  }
  return std::to_string(value);
}

void ListCounterTracker::ResetAnonymous() {
  series.erase("__anon_ordered__");
}

std::string ListCounterTracker::NextMarker(const ListInfo& info) {
  if (info.marker == "[ ]" || info.marker == "\xE2\x98\x90") return "\xE2\x98\x90";
  if (info.marker == "[x]" || info.marker == "\xE2\x98\x91") return "\xE2\x98\x91";
  const std::size_t lvl = std::min<std::size_t>(info.level, 8);
  if (!info.is_ordered) {
    static constexpr std::array<const char*, 4> kBullets = {
        "\xE2\x80\xA2", "\xE2\x97\xA6", "\xE2\x96\xAA", "\xE2\x80\x93"};
    if (!info.level_text.empty() && info.level_text.find('%') == std::string::npos) {
      return info.level_text;
    }
    return kBullets[lvl % 4];
  }
  const std::string key = info.num_id.empty() ? std::string("__anon_ordered__") : info.num_id;
  auto& st = series[key];
  if (!st.initialized[lvl]) {
    st.counters[lvl] = std::max<std::uint32_t>(1, info.start);
    st.initialized[lvl] = true;
  } else {
    st.counters[lvl] += 1;
  }
  for (std::size_t k = lvl + 1; k < 9; ++k) {
    st.counters[k] = 0;
    st.initialized[k] = false;
  }
  st.formats[lvl] = info.format.empty() ? std::string("decimal") : info.format;

  std::string tpl = info.level_text;
  if (tpl.empty()) {
    if (lvl == 0) {
      tpl = "%1.";
    } else {
      for (std::size_t k = 0; k <= lvl; ++k) {
        if (k > 0) tpl.push_back('.');
        tpl.push_back('%');
        tpl.push_back(static_cast<char>('1' + k));
      }
      tpl.push_back('.');
    }
  }

  std::string out;
  out.reserve(tpl.size() + 12);
  for (std::size_t i = 0; i < tpl.size(); ++i) {
    if (tpl[i] == '%' && i + 1 < tpl.size() && tpl[i + 1] >= '1' && tpl[i + 1] <= '9') {
      const std::size_t ref_lvl = static_cast<std::size_t>(tpl[i + 1] - '1');
      const std::size_t val = st.counters[ref_lvl] > 0 ? st.counters[ref_lvl] : 1;
      const std::string_view f = !st.formats[ref_lvl].empty()
                                     ? std::string_view(st.formats[ref_lvl])
                                     : (info.format.empty() ? std::string_view("decimal")
                                                            : std::string_view(info.format));
      out += FormatListNumber(val, f);
      ++i;
    } else {
      out.push_back(tpl[i]);
    }
  }
  return out;
}

namespace {

struct Pcre2Handle {
  pcre2_code* re = nullptr;
  pcre2_match_data* mdata = nullptr;
  pcre2_match_context* mctx = nullptr;

  ~Pcre2Handle() {
    if (mctx) pcre2_match_context_free(mctx);
    if (mdata) pcre2_match_data_free(mdata);
    if (re) pcre2_code_free(re);
  }
};

bool CompilePcre2(std::string_view pattern, bool case_insensitive, Pcre2Handle& h) {
  uint32_t opts = PCRE2_UTF | PCRE2_UCP;
  if (case_insensitive) opts |= PCRE2_CASELESS;
  int errcode = 0;
  PCRE2_SIZE erroffset = 0;
  h.re = pcre2_compile(reinterpret_cast<PCRE2_SPTR>(pattern.data()), pattern.size(), opts, &errcode, &erroffset,
                       nullptr);
  if (!h.re) return false;
  h.mdata = pcre2_match_data_create_from_pattern(h.re, nullptr);
  h.mctx = pcre2_match_context_create(nullptr);
  if (!h.mdata || !h.mctx) return false;
  pcre2_set_match_limit(h.mctx, 50000);
  pcre2_set_depth_limit(h.mctx, 500);
  return true;
}

std::string ExpandRegexReplacement(std::string_view text, std::string_view repl,
                                   const std::vector<std::pair<std::size_t, std::size_t>>& groups) {
  std::string out;
  out.reserve(repl.size());
  for (std::size_t i = 0; i < repl.size(); ++i) {
    if ((repl[i] == '$' || repl[i] == '\\') && i + 1 < repl.size()) {
      const char nxt = repl[i + 1];
      if (repl[i] == '$' && nxt == '$') {
        out.push_back('$');
        ++i;
        continue;
      }
      if (repl[i] == '\\' && nxt == '\\') {
        out.push_back('\\');
        ++i;
        continue;
      }
      if (nxt >= '0' && nxt <= '9') {
        const std::size_t gidx = static_cast<std::size_t>(nxt - '0');
        if (gidx < groups.size() && groups[gidx].first <= groups[gidx].second && groups[gidx].second <= text.size()) {
          out.append(text.substr(groups[gidx].first, groups[gidx].second - groups[gidx].first));
        }
        ++i;
        continue;
      }
    }
    out.push_back(repl[i]);
  }
  return out;
}

} // namespace

RegexStatus RegexMatch(std::string_view text, std::string_view pattern, bool case_insensitive, bool& matched) {
  matched = false;
  Pcre2Handle h;
  if (!CompilePcre2(pattern, case_insensitive, h)) return RegexStatus::InvalidPattern;
  const int rc = pcre2_match(h.re, reinterpret_cast<PCRE2_SPTR>(text.data()), text.size(), 0, 0, h.mdata, h.mctx);
  if (rc >= 0) {
    matched = true;
    return RegexStatus::Ok;
  }
  if (rc == PCRE2_ERROR_NOMATCH) {
    matched = false;
    return RegexStatus::Ok;
  }
  return RegexStatus::InvalidPattern;
}

RegexStatus RegexExtract(std::string_view text, std::string_view pattern, int return_mode, bool case_insensitive,
                         std::vector<std::string>& out) {
  out.clear();
  if (return_mode < 0 || return_mode > 2) return RegexStatus::InvalidPattern;
  Pcre2Handle h;
  if (!CompilePcre2(pattern, case_insensitive, h)) return RegexStatus::InvalidPattern;

  const auto* subject = reinterpret_cast<PCRE2_SPTR>(text.data());
  if (return_mode == 0 || return_mode == 2) {
    const int rc = pcre2_match(h.re, subject, text.size(), 0, 0, h.mdata, h.mctx);
    if (rc == PCRE2_ERROR_NOMATCH) return RegexStatus::NoMatch;
    if (rc < 0) return RegexStatus::InvalidPattern;
    const PCRE2_SIZE* ovec = pcre2_get_ovector_pointer(h.mdata);
    if (return_mode == 0 || rc <= 1) {
      out.emplace_back(text.substr(static_cast<std::size_t>(ovec[0]),
                                   static_cast<std::size_t>(ovec[1] - ovec[0])));
      return RegexStatus::Ok;
    }
    for (int g = 1; g < rc; ++g) {
      const PCRE2_SIZE gs = ovec[2 * g];
      const PCRE2_SIZE ge = ovec[2 * g + 1];
      if (gs == PCRE2_UNSET || ge == PCRE2_UNSET || ge < gs || ge > text.size()) {
        out.emplace_back();
      } else {
        out.emplace_back(text.substr(static_cast<std::size_t>(gs), static_cast<std::size_t>(ge - gs)));
      }
    }
    return RegexStatus::Ok;
  }

  // return_mode == 1: extract all non-overlapping matches
  PCRE2_SIZE offset = 0;
  while (offset <= text.size() && out.size() < 256) {
    const int rc = pcre2_match(h.re, subject, text.size(), offset, 0, h.mdata, h.mctx);
    if (rc == PCRE2_ERROR_NOMATCH) break;
    if (rc < 0) return RegexStatus::InvalidPattern;
    const PCRE2_SIZE* ovec = pcre2_get_ovector_pointer(h.mdata);
    const std::size_t s = static_cast<std::size_t>(ovec[0]);
    const std::size_t e = static_cast<std::size_t>(ovec[1]);
    out.emplace_back(text.substr(s, e - s));
    if (e > s) {
      offset = e;
    } else {
      if (offset >= text.size()) break;
      offset += Utf8CharLen(static_cast<unsigned char>(text[offset]));
    }
  }
  return out.empty() ? RegexStatus::NoMatch : RegexStatus::Ok;
}

RegexStatus RegexReplace(std::string_view text, std::string_view pattern, std::string_view replacement, int occurrence,
                         bool case_insensitive, std::string& out) {
  out.clear();
  Pcre2Handle h;
  if (!CompilePcre2(pattern, case_insensitive, h)) return RegexStatus::InvalidPattern;

  struct MatchRecord {
    std::size_t start = 0;
    std::size_t end = 0;
    std::vector<std::pair<std::size_t, std::size_t>> groups;
  };
  std::vector<MatchRecord> matches;
  const auto* subject = reinterpret_cast<PCRE2_SPTR>(text.data());
  PCRE2_SIZE offset = 0;
  while (offset <= text.size() && matches.size() < 10000) {
    const int rc = pcre2_match(h.re, subject, text.size(), offset, 0, h.mdata, h.mctx);
    if (rc == PCRE2_ERROR_NOMATCH) break;
    if (rc < 0) return RegexStatus::InvalidPattern;
    const PCRE2_SIZE* ovec = pcre2_get_ovector_pointer(h.mdata);
    MatchRecord rec;
    rec.start = static_cast<std::size_t>(ovec[0]);
    rec.end = static_cast<std::size_t>(ovec[1]);
    rec.groups.reserve(static_cast<std::size_t>(rc));
    for (int g = 0; g < rc; ++g) {
      const PCRE2_SIZE gs = ovec[2 * g];
      const PCRE2_SIZE ge = ovec[2 * g + 1];
      if (gs == PCRE2_UNSET || ge == PCRE2_UNSET || ge < gs || ge > text.size()) {
        rec.groups.emplace_back(std::size_t{1}, std::size_t{0});
      } else {
        rec.groups.emplace_back(static_cast<std::size_t>(gs), static_cast<std::size_t>(ge));
      }
    }
    const std::size_t s = rec.start;
    const std::size_t e = rec.end;
    matches.push_back(std::move(rec));
    if (e > s) {
      offset = e;
    } else {
      if (offset >= text.size()) break;
      offset += Utf8CharLen(static_cast<unsigned char>(text[offset]));
    }
  }

  if (matches.empty()) {
    out.assign(text);
    return RegexStatus::Ok;
  }

  std::optional<std::size_t> only_idx;
  if (occurrence > 0) {
    const std::size_t idx = static_cast<std::size_t>(occurrence - 1);
    if (idx >= matches.size()) {
      out.assign(text);
      return RegexStatus::Ok;
    }
    only_idx = idx;
  } else if (occurrence < 0) {
    const std::size_t from_end = static_cast<std::size_t>(-occurrence);
    if (from_end > matches.size()) {
      out.assign(text);
      return RegexStatus::Ok;
    }
    only_idx = matches.size() - from_end;
  }

  out.reserve(text.size());
  std::size_t cursor = 0;
  for (std::size_t i = 0; i < matches.size(); ++i) {
    if (only_idx.has_value() && *only_idx != i) continue;
    const auto& m = matches[i];
    if (m.start >= cursor) {
      out.append(text.substr(cursor, m.start - cursor));
      out.append(ExpandRegexReplacement(text, replacement, m.groups));
      cursor = m.end;
    }
  }
  if (cursor < text.size()) {
    out.append(text.substr(cursor));
  }
  return RegexStatus::Ok;
}

} // namespace huxerui::office::internal
