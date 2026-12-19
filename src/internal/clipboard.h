#pragma once

#include <huxerui/office/model.h>
#include <huxerui/office/spreadsheet/model.h>

#include <memory>

namespace huxerui::office::internal {

struct OfficeClipboard {
  std::vector<std::vector<OfficeRun>> rich_lines;
  std::string plain;

  struct CopiedSheetRange {
    std::uint32_t src_row = 1;
    std::uint32_t src_col = 1;
    std::uint32_t row_count = 0;
    std::uint32_t col_count = 0;
    std::vector<std::vector<std::optional<OfficeCell>>> cells;
    std::string plain_tsv;
    bool has_rich_text = false;

    bool Matches(std::string_view text) const {
      return row_count && col_count && (text.empty() || text == plain_tsv);
    }
  };

  std::shared_ptr<CopiedSheetRange> sheet_range = std::make_shared<CopiedSheetRange>();

  struct CopiedFormat {
    bool valid = false;
    bool bold = false;
    bool italic = false;
    bool underline = false;
    bool strikethrough = false;
    std::string font_family;
    std::optional<double> font_size_pt;
    std::string color_rgb;
    std::string highlight;
    std::string shading_rgb;
    ParagraphAlign align = ParagraphAlign::Default;
    double line_spacing = 1.15;
    ParagraphLineHeight line_height;
  } format;

  bool MatchesRichText(std::string_view text) const {
    return !rich_lines.empty() && (text.empty() || text == plain);
  }
};

} // namespace huxerui::office::internal
