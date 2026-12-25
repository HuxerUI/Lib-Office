#include <huxerui/office/print.h>

#include "core/document_text.h"
#include "render/paint.h"
#include "render/para_layout.h"
#include "core/text_util.h"
#include "output/print_area.h"
#include "view/view_surfaces.h"

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <memory>
#include <string>
#include <vector>

namespace huxerui::office {

namespace {

Font MakePrintFont(const std::string& family, float size_pt, bool bold, bool italic) {
  Font f = family.empty() ? Font::System(size_pt) : Font::Named(family, size_pt);
  if (bold) {
    f = f.WithWeight(FontWeight::Bold);
  }
  if (italic) {
    f = f.WithSlant(FontSlant::Italic);
  }
  return f;
}

// Pagination runs before a platform PaintContext exists. Paint the same line breaks used here.
std::vector<std::string> PrintLines(std::string_view text, float max_width, float font_size) {
  std::vector<std::string> lines;
  std::size_t first = 0;
  const float safe_w = std::max(40.0F, max_width);
  float line_w = 0.0F;
  std::size_t i = 0;
  while (i < text.size()) {
    const unsigned char c = static_cast<unsigned char>(text[i]);
    if (c == '\n') {
      lines.emplace_back(text.substr(first, i - first));
      line_w = 0.0F;
      first = ++i;
      continue;
    }
    std::size_t len = 1;
    float glyph_w = font_size * 0.56F;
    if ((c & 0x80U) != 0U) {
      if ((c & 0xE0U) == 0xC0U) len = 2;
      else if ((c & 0xF0U) == 0xE0U) len = 3;
      else if ((c & 0xF8U) == 0xF0U) len = 4;
      glyph_w = font_size * 1.02F;
    }
    if (line_w + glyph_w > safe_w && line_w > 0.0F) {
      lines.emplace_back(text.substr(first, i - first));
      first = i;
      line_w = glyph_w;
    } else {
      line_w += glyph_w;
    }
    i += std::min(len, text.size() - i);
  }
  lines.emplace_back(text.substr(first));
  return lines;
}

struct WordPrintCommand {
  std::size_t block_index = 0;
  float y = 0.0F;
  float height = 0.0F;
  std::size_t row = 0;
  float advance = 0.0F;
  std::vector<std::vector<std::string>> columns;
};

struct WordPrintPage {
  std::vector<WordPrintCommand> items;
};

print::PrintResult<std::vector<print::PagePainter>> PaginateWord(
    std::shared_ptr<const OfficeDocument> doc, const print::PageGeometry& geom, const std::string& toc_title) {
  const auto* word = doc->AsWord();
  if (!word) {
    return print::PrintResult<std::vector<print::PagePainter>>::Failure(
        {print::PrintErrorCode::InvalidDocument, "Document has no Word payload."});
  }

  const Rect area = geom.printable_area;
  const bool has_any_header =
      !word->header_text.empty() || !word->first_page_header_text.empty() || !word->even_page_header_text.empty();
  const bool has_any_footer = !word->footer_text.empty() || !word->first_page_footer_text.empty() ||
                              !word->even_page_footer_text.empty() || word->show_page_numbers;
  const float header_h = has_any_header ? 22.0F : 0.0F;
  const float footer_h = has_any_footer ? 22.0F : 0.0F;
  const float body_top = area.y + header_h;
  const float body_bottom = area.y + area.height - footer_h;
  const float body_w = std::max(80.0F, area.width);

  std::vector<WordPrintPage> pages;
  pages.emplace_back();
  float cursor_y = body_top;
  const float capacity = body_bottom - body_top;
  if (!std::isfinite(capacity) || capacity < 1.0F) {
    return print::PrintResult<std::vector<print::PagePainter>>::Failure(
        {print::PrintErrorCode::InvalidSettings, "Word page has no printable body."});
  }
  auto new_page = [&]() {
    if (!pages.back().items.empty()) pages.emplace_back();
    cursor_y = body_top;
  };
  auto flow = [&](std::size_t block, std::size_t row, std::vector<std::vector<std::string>> columns,
                  float advance, float padding, float min_height, bool keep, bool widow) {
    std::size_t count = 1;
    for (const auto& column : columns) count = std::max(count, column.size());
    std::size_t first = 0;
    while (first < count) {
      auto height = [&](std::size_t n) {
        const auto h = padding + static_cast<float>(n) * advance;
        return first == 0 && n == count ? std::max(h, std::min(min_height, capacity)) : h;
      };
      const auto n = internal::FitWordLines(count - first, body_bottom - cursor_y, capacity,
                                             pages.back().items.empty(), keep, widow, height);
      if (!n) {
        new_page();
        continue;
      }
      WordPrintCommand item{block, cursor_y, height(n), row, advance};
      for (auto& column : columns) {
        auto& lines = item.columns.emplace_back();
        for (auto i = first; i < std::min(first + n, column.size()); ++i) lines.push_back(std::move(column[i]));
      }
      cursor_y += item.height;
      pages.back().items.push_back(std::move(item));
      first += n;
      if (first < count) new_page();
    }
  };

  internal::ListCounterTracker print_list_tracker;
  for (std::size_t bi = 0; bi < word->blocks.size(); ++bi) {
    const auto& blk = word->blocks[bi];
    if (blk.kind == BlockKind::PageBreak) {
      if (!pages.back().items.empty()) {
        pages.emplace_back();
        cursor_y = body_top;
      }
      continue;
    }

    float item_h = 18.0F;
    if (blk.kind == BlockKind::Paragraph) {
      float fsz = 11.0F;
      if (blk.paragraph.heading_level == 1) fsz = 20.0F;
      else if (blk.paragraph.heading_level == 2) fsz = 15.0F;
      else if (blk.paragraph.heading_level == 3) fsz = 12.5F;
      else if (!blk.paragraph.runs.empty() && blk.paragraph.runs.front().font_size_pt.value_or(0.0) > 0.0) {
        fsz = static_cast<float>(*blk.paragraph.runs.front().font_size_pt);
      }
      const float indent = static_cast<float>(std::max(0.0, blk.paragraph.indent_left_pt));
      const auto height = blk.paragraph.line_height;
      const float points = static_cast<float>(height.points);
      const float advance = height.rule == LineHeightRule::Exact ? std::max(0.1F, points)
          : height.rule == LineHeightRule::AtLeast ? std::max(fsz * 1.15F, points)
          : fsz * std::max(1.15F, static_cast<float>(blk.paragraph.line_spacing));
      const auto& para = blk.paragraph;
      if (para.page_break_before) new_page();
      auto text = para.PlainText();
      if (para.list) text.insert(0, print_list_tracker.NextMarker(*para.list) + " ");
      else print_list_tracker.ResetAnonymous();
      flow(bi, 0, {PrintLines(text, body_w - indent, fsz)}, advance,
           para.heading_level > 0 ? 14.0F : 10.0F, 0.0F, para.keep_lines_together, para.widow_control);
      continue;
    } else if (blk.kind == BlockKind::Table) {
      const auto cols = std::max<std::size_t>(1, blk.table.ColCount());
      const float col_w = body_w / static_cast<float>(cols);
      std::size_t hdr_count = 0;
      while (hdr_count < blk.table.rows.size() && blk.table.rows[hdr_count].is_header_row) ++hdr_count;
      auto emit_row_cells = [&](std::size_t r) {
        std::vector<std::vector<std::string>> cells;
        for (const auto& cell : blk.table.rows[r].cells) {
          cells.push_back(PrintLines(cell.PlainText(), col_w - 10.0F, 9.5F));
        }
        return cells;
      };
      for (std::size_t ri = 0; ri < blk.table.rows.size(); ++ri) {
        const auto& row = blk.table.rows[ri];
        const std::size_t pages_before = pages.size();
        auto cells = emit_row_cells(ri);
        // Check if this non-header row will break onto a fresh page so we can repeat header rows first
        if (ri >= hdr_count && hdr_count > 0) {
          std::size_t line_cnt = 1;
          for (const auto& col_lines : cells) line_cnt = std::max(line_cnt, col_lines.size());
          const float needed_h = std::max(12.0F + static_cast<float>(line_cnt) * (9.5F * 1.2F),
                                          static_cast<float>(row.min_height_pt));
          if (cursor_y + needed_h > body_bottom && !pages.back().items.empty()) {
            new_page();
            for (std::size_t hi = 0; hi < hdr_count; ++hi) {
              flow(bi, hi, emit_row_cells(hi), 9.5F * 1.2F, 12.0F,
                   static_cast<float>(blk.table.rows[hi].min_height_pt), true, false);
            }
          }
        }
        flow(bi, ri, std::move(cells), 9.5F * 1.2F, 12.0F, static_cast<float>(row.min_height_pt), row.cant_split, false);
        (void)pages_before;
      }
      continue;
    } else if (blk.kind == BlockKind::HorizontalRule) {
      item_h = 14.0F;
    } else if (blk.kind == BlockKind::Image || blk.kind == BlockKind::Chart || blk.kind == BlockKind::Video) {
      item_h = 90.0F;
    } else if (blk.kind == BlockKind::Toc) {
      item_h = 34.0F + static_cast<float>(blk.toc.entries.size()) * 16.0F;
    }

    if (cursor_y + item_h > body_bottom && !pages.back().items.empty()) {
      pages.emplace_back();
      cursor_y = body_top;
    }
    pages.back().items.push_back(WordPrintCommand{bi, cursor_y, item_h});
    cursor_y += item_h;
  }

  const std::size_t total_pages = pages.size();
  std::vector<print::PagePainter> painters;
  painters.reserve(total_pages);

  for (std::size_t pi = 0; pi < total_pages; ++pi) {
    painters.push_back([doc, geom, toc_title, page = std::move(pages[pi]), pi, total_pages](PaintContext& p) {
      const auto* w = doc->AsWord();
      if (!w) return;
      const Rect a = geom.printable_area;
      const Color page_bg = w->page_color_rgb.empty() ? Color::White() : internal::ParseHexColor(w->page_color_rgb, Color::White());
      p.DrawRect({0.0F, 0.0F, geom.paper_size.width, geom.paper_size.height}, page_bg);

      if (!w->watermark_text.empty()) {
        p.DrawText({a.x, a.y + a.height * 0.42F, a.width, 54.0F}, w->watermark_text,
                   TextStyle{Font::System(40.0F).WithWeight(FontWeight::Bold), Color::Rgb(160, 174, 192, 0.20F)},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }

      const bool is_first_pg = (pi == 0 && w->different_first_page);
      const bool is_even_pg = (!is_first_pg && ((pi + 1) % 2 == 0) && w->different_odd_even);
      const std::string& active_hdr = is_first_pg ? w->first_page_header_text
                                                  : (is_even_pg ? w->even_page_header_text : w->header_text);
      if (!active_hdr.empty()) {
        p.DrawText({a.x, a.y, a.width, 16.0F}, active_hdr,
                   TextStyle{Font::System(8.5F), Color::Rgb(110, 120, 134)},
                   TextLayoutOptions{.align = internal::ToTextAlign(w->header_align)});
        p.DrawLine({a.x, a.y + 18.0F}, {a.x + a.width, a.y + 18.0F}, Color::Rgb(220, 226, 234),
                   StrokeStyle{.width = 0.6F});
      }

      for (const auto& cmd : page.items) {
        const auto& blk = w->blocks[cmd.block_index];
        if (blk.kind == BlockKind::Paragraph) {
          const auto& para = blk.paragraph;
          const float indent = static_cast<float>(std::max(0.0, para.indent_left_pt));
          float fsz = 11.0F;
          bool bold = false;
          bool italic = false;
          std::string fam;
          Color fg = Color::Rgb(28, 33, 41);
          if (para.heading_level == 1) {
            fsz = 20.0F;
            bold = true;
          } else if (para.heading_level == 2) {
            fsz = 15.0F;
            bold = true;
          } else if (para.heading_level == 3) {
            fsz = 12.5F;
            bold = true;
          }
          if (!para.runs.empty()) {
            const auto& r0 = para.runs.front();
            if (r0.font_size_pt.value_or(0.0) > 0.0 && para.heading_level == 0) fsz = static_cast<float>(*r0.font_size_pt);
            bold = bold || r0.bold;
            italic = r0.italic;
            fam = r0.font_family;
            if (!r0.color_rgb.empty()) fg = internal::ParseHexColor(r0.color_rgb, fg);
          }

          if (!para.shading_rgb.empty()) {
            p.DrawRect({a.x + indent, cmd.y, std::max(0.0F, a.width - indent), std::max(0.0F, cmd.height - 4.0F)},
                       internal::ParseHexColor(para.shading_rgb, Color::Rgb(244, 247, 252)), CornerRadii{2.0F});
          }

          if (para.runs.size() > 1 && cmd.columns.front().size() == 1) {
            std::vector<TextSpan> spans;
            for (const auto& run : para.runs) {
              if (run.hidden || run.text.empty()) continue;
              const float rsz = (run.font_size_pt.value_or(0.0) > 0.0 && para.heading_level == 0)
                                    ? static_cast<float>(*run.font_size_pt)
                                    : fsz;
              TextSpanStyle sst;
              sst.font = MakePrintFont(run.font_family.empty() ? fam : run.font_family,
                                       (run.superscript || run.subscript) ? std::max(6.5F, rsz * 0.72F) : rsz,
                                       bold || run.bold, run.italic);
              sst.foreground = !run.color_rgb.empty() ? internal::ParseHexColor(run.color_rgb, fg) : fg;
              if (run.is_deletion) sst.foreground = Color::Rgb(185, 28, 28);
              if (!run.highlight.empty()) {
                sst.background = TextSpanBackground::Solid(internal::ParseHexColor(run.highlight, Color::Rgb(255, 245, 157)));
              }
              TextDecoration deco = TextDecoration::None;
              if (run.underline || !run.hyperlink.empty() || run.is_insertion) deco = deco | TextDecoration::Underline;
              if (run.strikethrough || run.is_deletion) deco = deco | TextDecoration::StrikeThrough;
              if (deco != TextDecoration::None) sst.decoration = deco;
              spans.push_back(TextSpan(run.text).Style(std::move(sst)));
            }
            if (!spans.empty()) {
              p.DrawText({a.x + indent, cmd.y + 2.0F, std::max(40.0F, a.width - indent), cmd.height},
                         AttributedText(std::move(spans)), TextStyle{MakePrintFont(fam, fsz, bold, italic), fg},
                         TextLayoutOptions{.align = internal::ToTextAlign(para.align), .wrap = TextWrap::Word});
            }
          } else {
            for (std::size_t i = 0; i < cmd.columns.front().size(); ++i) {
              p.DrawText({a.x + indent, cmd.y + 2.0F + static_cast<float>(i) * cmd.advance,
                          std::max(40.0F, a.width - indent), cmd.advance + 2.0F},
                         cmd.columns.front()[i], TextStyle{MakePrintFont(fam, fsz, bold, italic), fg},
                         TextLayoutOptions{.align = internal::ToTextAlign(para.align), .wrap = TextWrap::NoWrap});
            }
          }
        } else if (blk.kind == BlockKind::Table) {
          const auto& tbl = blk.table;
          const std::size_t cols = std::max<std::size_t>(1, tbl.ColCount());
          const float col_w = a.width / static_cast<float>(cols);
          const auto ri = cmd.row;
          const auto& row = tbl.rows[ri];
          const bool is_hdr = row.is_header_row;
          const bool banded = tbl.banded_rows && !is_hdr && (ri % 2 == 0);
          for (std::size_t ci = 0; ci < cols; ++ci) {
            const Rect cell_rect{a.x + static_cast<float>(ci) * col_w, cmd.y, col_w, cmd.height};
            Color fill = is_hdr ? Color::Rgb(236, 242, 250) : (banded ? Color::Rgb(248, 250, 252) : Color::White());
            ParagraphAlign align = ParagraphAlign::Left;
            if (ci < row.cells.size()) {
              if (!row.cells[ci].background_rgb.empty()) fill = internal::ParseHexColor(row.cells[ci].background_rgb, fill);
              align = row.cells[ci].align;
            }
            p.DrawRect(cell_rect, fill);
            if (tbl.show_borders) {
              p.DrawBorder(cell_rect, Color::Rgb(200, 208, 220), StrokeStyle{.width = 0.6F});
            }
            if (ci >= cmd.columns.size()) continue;
            for (std::size_t i = 0; i < cmd.columns[ci].size(); ++i) {
              p.DrawText({cell_rect.x + 5.0F, cmd.y + 4.0F + static_cast<float>(i) * cmd.advance,
                          std::max(10.0F, col_w - 10.0F), cmd.advance + 2.0F},
                         cmd.columns[ci][i],
                         TextStyle{Font::System(9.5F).WithWeight(is_hdr ? FontWeight::Bold : FontWeight::Regular),
                                   is_hdr ? Color::Rgb(30, 62, 118) : Color::Rgb(30, 36, 46)},
                         TextLayoutOptions{.align = internal::ToTextAlign(align), .wrap = TextWrap::NoWrap});
            }
          }
        } else if (blk.kind == BlockKind::HorizontalRule) {
          p.DrawLine({a.x, cmd.y + 7.0F}, {a.x + a.width, cmd.y + 7.0F}, Color::Rgb(196, 204, 216),
                     StrokeStyle{.width = 0.8F});
        } else if (blk.kind == BlockKind::Chart) {
          p.DrawBorder({a.x, cmd.y + 4.0F, a.width, std::max(0.0F, cmd.height - 10.0F)}, Color::Rgb(200, 208, 220),
                       StrokeStyle{.width = 0.8F}, CornerRadii{4.0F});
          p.DrawText({a.x + 12.0F, cmd.y + 12.0F, std::max(0.0F, a.width - 24.0F), 20.0F}, blk.chart.title,
                     TextStyle{Font::System(11.0F).WithWeight(FontWeight::Bold), Color::Rgb(30, 36, 46)});
        } else if (blk.kind == BlockKind::Toc) {
          p.DrawText({a.x, cmd.y + 2.0F, a.width, 18.0F},
                     blk.toc.title.empty() ? toc_title : blk.toc.title,
                     TextStyle{Font::System(12.0F).WithWeight(FontWeight::Bold), Color::Rgb(30, 56, 108)});
          float ey = cmd.y + 24.0F;
          for (const auto& e : blk.toc.entries) {
            const float ind = static_cast<float>(e.level > 1 ? (e.level - 1) * 14 : 0);
            p.DrawText({a.x + ind, ey, std::max(0.0F, a.width - ind - 36.0F), 14.0F}, e.title,
                       TextStyle{Font::System(9.5F), Color::Rgb(42, 52, 66)});
            if (blk.toc.show_page_numbers) {
              p.DrawText({a.x + a.width - 32.0F, ey, 32.0F, 14.0F}, std::to_string(e.page_number),
                         TextStyle{Font::System(9.5F), Color::Rgb(82, 92, 108)},
                         TextLayoutOptions{.align = TextAlign::Trailing});
            }
            ey += 16.0F;
          }
        }
      }

      float notes_bottom_y = a.y + a.height - 26.0F;
      if (!w->footnotes.empty()) {
        std::vector<const Footnote*> pg_fns;
        for (const auto& fn : w->footnotes) {
          bool on_this_page = false;
          for (const auto& cmd : page.items) {
            if (cmd.block_index == fn.anchor_block) {
              on_this_page = true;
              break;
            }
          }
          if (on_this_page) pg_fns.push_back(&fn);
        }
        if (!pg_fns.empty()) {
          const float fn_h = static_cast<float>(pg_fns.size()) * 13.0F + 10.0F;
          float fy = std::max(a.y + 40.0F, notes_bottom_y - fn_h);
          p.DrawLine({a.x, fy}, {a.x + a.width * 0.35F, fy}, Color::Rgb(164, 174, 188), StrokeStyle{.width = 0.8F});
          fy += 4.0F;
          for (std::size_t fi = 0; fi < pg_fns.size(); ++fi) {
            const Footnote* fn = pg_fns[fi];
            const std::string line = "[" + (fn->id.empty() ? std::to_string(fi + 1) : fn->id) + "] " + fn->PlainText();
            p.DrawText({a.x, fy, a.width, 13.0F}, line, TextStyle{Font::System(8.5F), Color::Rgb(86, 96, 110)});
            fy += 13.0F;
          }
          notes_bottom_y -= (fn_h + 6.0F);
        }
      }

      if (pi + 1 == total_pages && !w->endnotes.empty()) {
        float ey = notes_bottom_y - static_cast<float>(w->endnotes.size()) * 13.0F - 16.0F;
        if (ey < a.y + 40.0F) ey = a.y + 40.0F;
        p.DrawLine({a.x, ey}, {a.x + a.width * 0.35F, ey}, Color::Rgb(164, 174, 188), StrokeStyle{.width = 0.8F});
        ey += 4.0F;
        for (std::size_t ei = 0; ei < w->endnotes.size(); ++ei) {
          const std::string line = "[" + (w->endnotes[ei].id.empty() ? std::to_string(ei + 1) : w->endnotes[ei].id) +
                                   "] " + w->endnotes[ei].PlainText();
          p.DrawText({a.x, ey, a.width, 13.0F}, line, TextStyle{Font::System(8.5F), Color::Rgb(86, 96, 110)});
          ey += 13.0F;
        }
      }

      const std::string& active_ftr = is_first_pg ? w->first_page_footer_text
                                                  : (is_even_pg ? w->even_page_footer_text : w->footer_text);
      if (!active_ftr.empty() || w->show_page_numbers) {
        const float fy = a.y + a.height - 16.0F;
        p.DrawLine({a.x, fy - 4.0F}, {a.x + a.width, fy - 4.0F}, Color::Rgb(220, 226, 234),
                   StrokeStyle{.width = 0.6F});
        if (!active_ftr.empty()) {
          p.DrawText({a.x, fy, a.width, 14.0F}, active_ftr,
                     TextStyle{Font::System(8.5F), Color::Rgb(110, 120, 134)},
                     TextLayoutOptions{.align = internal::ToTextAlign(w->footer_align)});
        }
        if (w->show_page_numbers) {
          std::string pn;
          switch (w->page_number_format) {
            case PageNumberFormat::SimpleNumber: pn = std::to_string(pi + 1); break;
            case PageNumberFormat::PageOfTotal:
              pn = "Page " + std::to_string(pi + 1) + " of " + std::to_string(total_pages); break;
            case PageNumberFormat::ChinesePageOf:
              pn = "\xE7\xAC\xAC " + std::to_string(pi + 1) + " \xE9\xA1\xB5 \xE5\x85\xB1 " +
                   std::to_string(total_pages) + " \xE9\xA1\xB5"; break;
            case PageNumberFormat::RomanLower:
              pn = internal::FormatListNumber(pi + 1, "lowerRoman"); break;
            case PageNumberFormat::SlashTotal:
            default: pn = std::to_string(pi + 1) + " / " + std::to_string(total_pages); break;
          }
          p.DrawText({a.x, fy, a.width, 14.0F}, pn,
                     TextStyle{Font::System(8.5F), Color::Rgb(110, 120, 134)},
                     TextLayoutOptions{.align = internal::ToTextAlign(w->page_number_align)});
        }
      }
    });
  }
  return print::PrintResult<std::vector<print::PagePainter>>::Success(std::move(painters));
}

print::PrintResult<std::vector<print::PagePainter>> PaginateWorkbook(
    std::shared_ptr<const OfficeDocument> doc, std::size_t sheet_idx, const print::PageGeometry& geom) {
  const auto* wb = doc->AsWorkbook();
  if (!wb || wb->sheets.empty()) {
    return print::PrintResult<std::vector<print::PagePainter>>::Failure(
        {print::PrintErrorCode::InvalidDocument, "Workbook has no worksheets."});
  }
  const std::size_t idx = std::min(sheet_idx, wb->sheets.size() - 1);
  const auto& sheet = wb->sheets[idx];
  CellRange range{{1, 1}, {sheet.max_row ? sheet.max_row : 1U, sheet.max_col ? sheet.max_col : 6U}};
  if (!sheet.print_area_ref.empty()) {
    const auto area = internal::PrintAreaRange(sheet.print_area_ref);
    if (!area) {
      return print::PrintResult<std::vector<print::PagePainter>>::Failure(
          {print::PrintErrorCode::InvalidDocument, "Invalid worksheet print area."});
    }
    range = *area;
  } else {
    for (const auto& item : wb->defined_names) {
      if (item.name == internal::kPrintAreaName && item.local_sheet_id == idx) {
        return print::PrintResult<std::vector<print::PagePainter>>::Failure(
            {print::PrintErrorCode::Unsupported, "Set a single rectangular print area before printing this sheet."});
      }
    }
  }

  const Rect a = geom.printable_area;
  constexpr float header_h = 24.0F;
  constexpr float footer_h = 18.0F;
  constexpr float row_h = 19.0F;
  constexpr float row_hdr_w = 36.0F;
  constexpr float min_col_w = 40.0F;
  const float body_h = a.height - header_h - footer_h - row_h;
  if (!std::isfinite(a.width) || !std::isfinite(body_h) || a.width <= row_hdr_w || body_h < row_h) {
    return print::PrintResult<std::vector<print::PagePainter>>::Failure(
        {print::PrintErrorCode::InvalidSettings, "Printable area is too small for the worksheet grid."});
  }
  std::uint32_t title_r0 = 0, title_r1 = 0, title_c0 = 0, title_c1 = 0;
  if (!sheet.print_title_rows.empty()) {
    std::string cleaned;
    for (char ch : sheet.print_title_rows) if (ch != '$' && ch != ' ') cleaned.push_back(ch);
    const std::size_t col = cleaned.find(':');
    try {
      title_r0 = static_cast<std::uint32_t>(std::stoul(col == std::string::npos ? cleaned : cleaned.substr(0, col)));
      title_r1 = static_cast<std::uint32_t>(std::stoul(col == std::string::npos ? cleaned : cleaned.substr(col + 1)));
      if (title_r0 > title_r1) std::swap(title_r0, title_r1);
    } catch (...) {
      title_r0 = title_r1 = 0;
    }
  }
  if (!sheet.print_title_cols.empty()) {
    std::string cleaned;
    for (char ch : sheet.print_title_cols) if (ch != '$' && ch != ' ') cleaned.push_back(ch);
    const std::size_t col = cleaned.find(':');
    auto ca = CellAddress::Parse((col == std::string::npos ? cleaned : cleaned.substr(0, col)) + "1");
    auto cb = CellAddress::Parse((col == std::string::npos ? cleaned : cleaned.substr(col + 1)) + "1");
    if (ca && cb) {
      title_c0 = std::min(ca->col, cb->col);
      title_c1 = std::max(ca->col, cb->col);
    }
  }
  const auto raw_rows_per_page = static_cast<std::uint32_t>(std::min(body_h / row_h, 1'048'576.0F));
  const std::uint32_t title_row_cnt = (title_r0 > 0 && title_r1 >= title_r0) ? (title_r1 - title_r0 + 1) : 0U;
  const std::uint32_t rows_per_page = (title_row_cnt > 0 && raw_rows_per_page > title_row_cnt)
                                          ? (raw_rows_per_page - title_row_cnt)
                                          : std::max<std::uint32_t>(1U, raw_rows_per_page);
  const auto cols_per_page = static_cast<std::uint32_t>(std::clamp((a.width - row_hdr_w) / min_col_w, 1.0F, 12.0F));
  const auto pages_down = 1 + (range.end.row - range.start.row) / rows_per_page;
  const auto pages_across = 1 + (range.end.col - range.start.col) / cols_per_page;
  const std::uint64_t count = static_cast<std::uint64_t>(pages_down) * pages_across;
  // Lib-Print materializes one painter per page. Reject oversized grids before allocating them.
  if (count > 100'000) {
    return print::PrintResult<std::vector<print::PagePainter>>::Failure(
        {print::PrintErrorCode::InvalidPageRange, "Worksheet exceeds 100,000 pages. Select a smaller print area."});
  }
  const auto total_pages = static_cast<std::size_t>(count);
  std::vector<print::PagePainter> painters;
  painters.reserve(total_pages);

  for (std::size_t pi = 0; pi < total_pages; ++pi) {
    const auto r_begin = range.start.row + static_cast<std::uint32_t>(pi % pages_down) * rows_per_page;
    const auto c_begin = range.start.col + static_cast<std::uint32_t>(pi / pages_down) * cols_per_page;
    const auto r_end = std::min(range.end.row, r_begin + rows_per_page - 1);
    const auto c_end = std::min(range.end.col, c_begin + cols_per_page - 1);
    std::vector<std::uint32_t> page_rows;
    if (title_r0 > 0 && title_r1 >= title_r0 && r_begin > title_r1) {
      for (std::uint32_t tr = title_r0; tr <= title_r1 && tr <= range.end.row; ++tr) page_rows.push_back(tr);
    }
    for (std::uint32_t r = r_begin; r <= r_end; ++r) page_rows.push_back(r);
    std::vector<std::uint32_t> page_cols;
    if (title_c0 > 0 && title_c1 >= title_c0 && c_begin > title_c1) {
      for (std::uint32_t tc = title_c0; tc <= title_c1 && tc <= range.end.col; ++tc) page_cols.push_back(tc);
    }
    for (std::uint32_t c = c_begin; c <= c_end; ++c) page_cols.push_back(c);

    painters.push_back([doc, idx, geom, page_rows = std::move(page_rows), page_cols = std::move(page_cols), pi, total_pages](PaintContext& p) {
      const auto& sh = doc->AsWorkbook()->sheets[idx];
      const Rect area = geom.printable_area;
      p.DrawRect({0.0F, 0.0F, geom.paper_size.width, geom.paper_size.height}, Color::White());
      p.DrawText({area.x, area.y, area.width, 18.0F}, sh.name,
                 TextStyle{Font::System(11.0F).WithWeight(FontWeight::Bold), Color::Rgb(33, 115, 70)});

      const float col_w = (area.width - row_hdr_w) / static_cast<float>(std::max<std::size_t>(1, page_cols.size()));
      float y = area.y + header_h;

      // Column headers
      p.DrawRect({area.x, y, area.width, row_h}, Color::Rgb(242, 245, 248));
      p.DrawBorder({area.x, y, row_hdr_w, row_h}, Color::Rgb(204, 211, 220), StrokeStyle{.width = 0.5F});
      for (std::size_t ci = 0; ci < page_cols.size(); ++ci) {
        const Rect cr{area.x + row_hdr_w + static_cast<float>(ci) * col_w, y, col_w, row_h};
        p.DrawBorder(cr, Color::Rgb(204, 211, 220), StrokeStyle{.width = 0.5F});
        p.DrawText(cr, CellAddress::ColumnToLetters(page_cols[ci]),
                   TextStyle{Font::System(8.5F).WithWeight(FontWeight::Bold), Color::Rgb(74, 83, 94)},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
      y += row_h;

      for (const std::uint32_t r : page_rows) {
        const Rect rh{area.x, y, row_hdr_w, row_h};
        p.DrawRect(rh, Color::Rgb(247, 249, 251));
        p.DrawBorder(rh, Color::Rgb(210, 216, 224), StrokeStyle{.width = 0.5F});
        p.DrawText(rh, std::to_string(r), TextStyle{Font::System(8.0F), Color::Rgb(96, 106, 118)},
                   TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});

        for (std::size_t ci = 0; ci < page_cols.size(); ++ci) {
          const std::uint32_t c = page_cols[ci];
          const Rect cr{area.x + row_hdr_w + static_cast<float>(ci) * col_w, y, col_w, row_h};
          const OfficeCell* cell = sh.CellAt(r, c);
          if (cell && !cell->fill_rgb.empty()) {
            p.DrawRect(cr, internal::ParseHexColor(cell->fill_rgb, Color::White()));
          }
          p.DrawBorder(cr, Color::Rgb(214, 220, 228), StrokeStyle{.width = 0.5F});
          if (cell) {
            const std::string txt(cell->DisplayText());
            if (!txt.empty()) {
              const Color fg = cell->text_rgb.empty() ? Color::Rgb(28, 33, 41)
                                                      : internal::ParseHexColor(cell->text_rgb, Color::Rgb(28, 33, 41));
              const bool num_right = (cell->type == CellValueType::Number || cell->numeric_value.has_value());
              const TextAlign al = (cell->align != ParagraphAlign::Default)
                                       ? internal::ToTextAlign(cell->align)
                                       : (num_right ? TextAlign::Trailing : TextAlign::Leading);
              p.DrawText({cr.x + 3.0F, cr.y + 1.0F, std::max(4.0F, cr.width - 6.0F), cr.height - 2.0F},
                         txt, TextStyle{MakePrintFont(cell->font_family, 8.5F, cell->bold, cell->italic), fg},
                         TextLayoutOptions{.align = al, .vertical_align = TextVerticalAlign::Center});
            }
          }
        }
        y += row_h;
      }

      p.DrawText({area.x, area.y + area.height - 14.0F, area.width, 14.0F},
                 std::to_string(pi + 1) + " / " + std::to_string(total_pages),
                 TextStyle{Font::System(8.5F), Color::Rgb(110, 120, 134)},
                 TextLayoutOptions{.align = TextAlign::Trailing});
    });
  }
  return print::PrintResult<std::vector<print::PagePainter>>::Success(std::move(painters));
}

print::PrintResult<std::vector<print::PagePainter>> PaginatePresentation(
    std::shared_ptr<const OfficeDocument> doc, const print::PageGeometry& geom, const internal::SlidePaintLabels& labels) {
  const auto* pres = doc->AsPresentation();
  if (!pres || pres->slides.empty()) {
    return print::PrintResult<std::vector<print::PagePainter>>::Failure(
        {print::PrintErrorCode::InvalidDocument, "Presentation has no slides."});
  }
  const Rect area = geom.printable_area;
  if (!std::isfinite(area.width) || !std::isfinite(area.height) || area.width <= 0.0F || area.height <= 0.0F) {
    return print::PrintResult<std::vector<print::PagePainter>>::Failure(
        {print::PrintErrorCode::InvalidDocument, "Printable area is empty."});
  }
  // Lay out at slide size so a small print area does not trigger thumbnail detail limits.
  const double raw_sw = std::isfinite(pres->slide_width_pt) ? pres->slide_width_pt : 960.0;
  const double raw_sh = std::isfinite(pres->slide_height_pt) ? pres->slide_height_pt : 540.0;
  const Rect stage{0, 0,
                   static_cast<float>(std::max(100.0, raw_sw)),
                   static_cast<float>(std::max(100.0, raw_sh))};
  const float scale = std::min(area.width / stage.width, area.height / stage.height);
  const Transform2D fit{
      .m11 = scale, .m22 = scale,
      .translate_x = area.x + (area.width - stage.width * scale) * 0.5F,
      .translate_y = area.y + (area.height - stage.height * scale) * 0.5F,
  };

  std::vector<print::PagePainter> painters;
  painters.reserve(pres->slides.size());
  for (std::size_t i = 0; i < pres->slides.size(); ++i) {
    painters.push_back([doc, paper = geom.paper_size, stage, fit, i, labels](PaintContext& paint) {
      const auto& presentation = *doc->AsPresentation();
      paint.DrawRect({0.0F, 0.0F, paper.width, paper.height}, Color::White());
      paint.PushTransform(fit);
      internal::PaintSlideContent(labels, paint, *doc, presentation.slides[i], presentation, stage);
      paint.PopTransform();
    });
  }
  return print::PrintResult<std::vector<print::PagePainter>>::Success(std::move(painters));
}

} // namespace

print::PrintableDocument BuildPrintableDocument(const OfficeDocument& doc,
                                                         std::size_t active_sheet_index) {
  namespace strings = huxerui_office::strings;
  auto snapshot = std::make_shared<OfficeDocument>(doc);
  std::string toc_title;
  internal::SlidePaintLabels labels;
  if (doc.AsWord()) {
    toc_title = internal::DocumentText(strings::toc_title, "Table of Contents");
  } else if (doc.AsPresentation()) {
    labels.image = internal::DocumentText(strings::btn_picture, "Image");
    labels.series = internal::DocumentText(StringVariant::Format(strings::chart_series_fmt, "{0}"), "Series {0}");
  }
  return print::PrintableDocument{
      .paginate = [snapshot, active_sheet_index, toc_title, labels](print::PageGeometry geom) {
        switch (snapshot->Format()) {
          case DocumentFormat::Docx: return PaginateWord(snapshot, geom, toc_title);
          case DocumentFormat::Xlsx: return PaginateWorkbook(snapshot, active_sheet_index, geom);
          case DocumentFormat::Pptx: return PaginatePresentation(snapshot, geom, labels);
          default:
            return print::PrintResult<std::vector<print::PagePainter>>::Failure(
                {print::PrintErrorCode::InvalidDocument, "Unsupported or empty Office document."});
        }
      },
  };
}

print::PrintOptions DefaultPrintOptions(const OfficeDocument& doc, std::string display_name) {
  print::PrintOptions opts;
  opts.title = !display_name.empty() ? std::move(display_name) : doc.Metadata().title;
  opts.scaling = print::Scaling::Fit;
  if (const auto* w = doc.AsWord(); w && !w->sections.empty()) {
    const auto& sec = w->sections.front();
    const float short_e = static_cast<float>(std::min(sec.width_pt, sec.height_pt));
    const float long_e = static_cast<float>(std::max(sec.width_pt, sec.height_pt));
    if (short_e > 100.0F && long_e > 100.0F) {
      opts.settings.paper_size = Size{short_e, long_e};
    }
    opts.settings.orientation = sec.landscape ? print::Orientation::Landscape : print::Orientation::Portrait;
    opts.settings.margins = print::Margins{
        .top = static_cast<float>(std::max(18.0, sec.margin_top_pt)),
        .right = static_cast<float>(std::max(18.0, sec.margin_right_pt)),
        .bottom = static_cast<float>(std::max(18.0, sec.margin_bottom_pt)),
        .left = static_cast<float>(std::max(18.0, sec.margin_left_pt)),
    };
  } else if (doc.Format() == DocumentFormat::Pptx) {
    opts.settings.orientation = print::Orientation::Landscape;
    opts.settings.margins = print::Margins{24.0F, 24.0F, 24.0F, 24.0F};
  } else {
    opts.settings.orientation = print::Orientation::Portrait;
    opts.settings.margins = print::Margins{36.0F, 36.0F, 36.0F, 36.0F};
  }
  return opts;
}

} // namespace huxerui::office
