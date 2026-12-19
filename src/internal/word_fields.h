#pragma once

#include <huxerui/office/word/model.h>

#include <algorithm>

namespace huxerui::office::internal {

inline OfficeParagraph PageNumberParagraph(PageNumberFormat format, ParagraphAlign align) {
  OfficeParagraph p;
  p.style_id = "PageNumber";
  p.align = align;
  p.line_spacing = 1.0;
  auto literal = [&](std::string text) { p.runs.push_back(OfficeRun{.text = std::move(text), .font_size_pt = 9.0}); };
  if (format == PageNumberFormat::PageOfTotal) literal("Page ");
  if (format == PageNumberFormat::ChinesePageOf) literal("第 ");
  p.runs.push_back(OfficeRun{.font_size_pt = 9.0, .page_field = PageField::Current});
  if (format == PageNumberFormat::SimpleNumber || format == PageNumberFormat::RomanLower) return p;
  literal(format == PageNumberFormat::PageOfTotal ? " of " :
          format == PageNumberFormat::ChinesePageOf ? " 页 共 " : " / ");
  p.runs.push_back(OfficeRun{.font_size_pt = 9.0, .page_field = PageField::Total});
  if (format == PageNumberFormat::ChinesePageOf) literal(" 页");
  return p;
}

inline std::optional<PageNumberFormat> PageNumberPreset(const OfficeParagraph& p, PageNumberFormat current) {
  for (auto format : {current, PageNumberFormat::SimpleNumber, PageNumberFormat::SlashTotal,
                      PageNumberFormat::PageOfTotal, PageNumberFormat::ChinesePageOf}) {
    const auto preset = PageNumberParagraph(format, p.align);
    if (p.runs.size() != preset.runs.size()) continue;
    if (std::equal(p.runs.begin(), p.runs.end(), preset.runs.begin(), [](const auto& a, const auto& b) {
          return a.page_field == b.page_field && a.text == b.text;
        })) return format;
  }
  return std::nullopt;
}

inline std::string PageFieldText(PageField field, std::size_t page, std::size_t count, PageNumberFormat format) {
  if (field == PageField::Total) return std::to_string(count);
  if (format != PageNumberFormat::RomanLower) return std::to_string(page);
  constexpr std::pair<std::size_t, const char*> digits[] = {
      {1000, "m"}, {900, "cm"}, {500, "d"}, {400, "cd"}, {100, "c"}, {90, "xc"},
      {50, "l"}, {40, "xl"}, {10, "x"}, {9, "ix"}, {5, "v"}, {4, "iv"}, {1, "i"},
  };
  std::string result;
  for (const auto& [value, digit] : digits) {
    while (page >= value) {
      result += digit;
      page -= value;
    }
  }
  return result;
}

inline auto& RunningTextValue(auto& word, bool footer, HeaderFooterVariant kind) {
  if (kind == HeaderFooterVariant::First) return footer ? word.first_page_footer_text : word.first_page_header_text;
  if (kind == HeaderFooterVariant::Even) return footer ? word.even_page_footer_text : word.even_page_header_text;
  return footer ? word.footer_text : word.header_text;
}

// Resolve the same field positions and variants on screen and in the saved package.
inline std::vector<OfficeParagraph> RunningParagraphs(const WordDocument& word, bool footer, HeaderFooterVariant kind) {
  const bool first = kind == HeaderFooterVariant::First;
  const auto& text = RunningTextValue(word, footer, kind);
  std::vector<OfficeParagraph> paragraphs;
  bool has_fields = false;
  for (const auto& part : word.headers_footers) {
    if (part.kind != kind) continue;
    if (part.is_footer == footer) paragraphs = part.paragraphs;
    for (const auto& p : part.paragraphs) {
      for (const auto& r : p.runs) has_fields |= r.page_field.has_value();
    }
  }
  if (paragraphs.empty() && !text.empty()) {
    OfficeParagraph p;
    p.align = footer ? word.footer_align : word.header_align;
    p.line_spacing = 1.0;
    p.runs.push_back(OfficeRun{.text = text, .font_size_pt = 9.0});
    paragraphs.push_back(std::move(p));
  }
  if (!word.show_page_numbers) {
    for (auto& p : paragraphs) std::erase_if(p.runs, [](const auto& r) { return r.page_field.has_value(); });
  } else if (footer && !has_fields && (!first || !text.empty())) {
    paragraphs.push_back(PageNumberParagraph(word.page_number_format, word.page_number_align));
  }
  return paragraphs;
}

} // namespace huxerui::office::internal
