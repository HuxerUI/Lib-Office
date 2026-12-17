#include <app_resources.h>
#include <huxerui/file_drop.h>
#include <huxerui/huxerui.h>
#include <huxerui/office.h>
#include <huxerui/print.h>

#include <algorithm>
#include <array>
#include <cctype>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <deque>
#include <filesystem>
#include <memory>
#include <optional>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace {

// Zero-dependency uncompressed PNG encoder to embed a crisp architectural diagram image in demo docs
std::vector<std::byte> BuildArchitectureDiagramPng() {
  constexpr std::uint32_t kW = 360;
  constexpr std::uint32_t kH = 144;
  std::vector<std::uint8_t> rgba(kW * kH * 4, 255);
  auto fill_rect = [&](std::uint32_t x0, std::uint32_t y0, std::uint32_t w, std::uint32_t h,
                       std::uint8_t r, std::uint8_t g, std::uint8_t b) {
    const std::uint32_t x1 = std::min(kW, x0 + w);
    const std::uint32_t y1 = std::min(kH, y0 + h);
    for (std::uint32_t y = y0; y < y1; ++y) {
      for (std::uint32_t x = x0; x < x1; ++x) {
        const std::size_t off = (static_cast<std::size_t>(y) * kW + x) * 4;
        rgba[off] = r; rgba[off + 1] = g; rgba[off + 2] = b; rgba[off + 3] = 255;
      }
    }
  };
  auto stroke_rect = [&](std::uint32_t x0, std::uint32_t y0, std::uint32_t w, std::uint32_t h,
                         std::uint8_t r, std::uint8_t g, std::uint8_t b) {
    fill_rect(x0, y0, w, 1, r, g, b);
    fill_rect(x0, y0 + h - 1, w, 1, r, g, b);
    fill_rect(x0, y0, 1, h, r, g, b);
    fill_rect(x0 + w - 1, y0, 1, h, r, g, b);
  };
  // Clean paper canvas + subtle frame
  fill_rect(0, 0, kW, kH, 248, 250, 252);
  stroke_rect(0, 0, kW, kH, 217, 223, 232);
  // 4 pipeline stage cards: OPC/Crypto -> Core Model & DAG -> MicroTeX & HarfBuzz -> 6-Platform Views & PDF
  const std::uint8_t cols[4][3] = {{47, 84, 150}, {33, 115, 70}, {183, 71, 42}, {51, 65, 85}};
  const std::uint8_t fills[4][3] = {{233, 241, 252}, {232, 244, 238}, {253, 238, 234}, {238, 242, 247}};
  for (std::uint32_t i = 0; i < 4; ++i) {
    const std::uint32_t bx = 14 + i * 86;
    fill_rect(bx, 22, 74, 98, fills[i][0], fills[i][1], fills[i][2]);
    fill_rect(bx, 22, 74, 18, cols[i][0], cols[i][1], cols[i][2]);
    stroke_rect(bx, 22, 74, 98, cols[i][0], cols[i][1], cols[i][2]);
    // Clean schematic content lines inside each module box
    fill_rect(bx + 10, 52, 54, 6, cols[i][0], cols[i][1], cols[i][2]);
    fill_rect(bx + 10, 66, 42, 5, 130, 142, 158);
    fill_rect(bx + 10, 78, 50, 5, 130, 142, 158);
    fill_rect(bx + 10, 90, 36, 5, 130, 142, 158);
    fill_rect(bx + 10, 102, 46, 5, 160, 170, 184);
    if (i < 3) {
      // Connector arrow to next stage
      fill_rect(bx + 74, 70, 10, 2, 100, 116, 139);
      fill_rect(bx + 81, 67, 2, 8, 100, 116, 139);
      fill_rect(bx + 83, 69, 2, 4, 100, 116, 139);
    }
  }
  // Bottom unified bus bar
  fill_rect(14, 128, kW - 28, 8, 47, 84, 150);

  // Raw PNG scanlines (filter byte 0 + RGBA)
  std::vector<std::uint8_t> raw;
  raw.reserve(kH * (1 + kW * 4));
  for (std::uint32_t y = 0; y < kH; ++y) {
    raw.push_back(0);
    const std::size_t row_off = static_cast<std::size_t>(y) * kW * 4;
    raw.insert(raw.end(), rgba.begin() + static_cast<std::ptrdiff_t>(row_off),
               rgba.begin() + static_cast<std::ptrdiff_t>(row_off + kW * 4));
  }
  // Wrap in uncompressed zlib stream (RFC 1950 + stored DEFLATE blocks)
  std::vector<std::uint8_t> zstream;
  zstream.push_back(0x78);
  zstream.push_back(0x01);
  std::size_t pos = 0;
  while (pos < raw.size()) {
    const std::uint16_t chunk = static_cast<std::uint16_t>(std::min<std::size_t>(65535, raw.size() - pos));
    const bool last = (pos + chunk == raw.size());
    zstream.push_back(last ? 0x01 : 0x00);
    zstream.push_back(static_cast<std::uint8_t>(chunk & 0xFF));
    zstream.push_back(static_cast<std::uint8_t>((chunk >> 8) & 0xFF));
    const std::uint16_t nchunk = static_cast<std::uint16_t>(~chunk);
    zstream.push_back(static_cast<std::uint8_t>(nchunk & 0xFF));
    zstream.push_back(static_cast<std::uint8_t>((nchunk >> 8) & 0xFF));
    zstream.insert(zstream.end(), raw.begin() + static_cast<std::ptrdiff_t>(pos),
                   raw.begin() + static_cast<std::ptrdiff_t>(pos + chunk));
    pos += chunk;
  }
  std::uint32_t s1 = 1, s2 = 0;
  for (std::uint8_t b : raw) {
    s1 = (s1 + b) % 65521;
    s2 = (s2 + s1) % 65521;
  }
  const std::uint32_t adler = (s2 << 16) | s1;
  for (int sh = 24; sh >= 0; sh -= 8) zstream.push_back(static_cast<std::uint8_t>((adler >> sh) & 0xFF));

  auto crc32 = [](const std::uint8_t* data, std::size_t len) -> std::uint32_t {
    std::uint32_t c = 0xFFFFFFFFU;
    for (std::size_t i = 0; i < len; ++i) {
      c ^= data[i];
      for (int k = 0; k < 8; ++k) c = (c & 1U) ? (0xEDB88320U ^ (c >> 1)) : (c >> 1);
    }
    return c ^ 0xFFFFFFFFU;
  };
  std::vector<std::uint8_t> png = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A};
  auto push_u32 = [&](std::vector<std::uint8_t>& out, std::uint32_t v) {
    out.push_back(static_cast<std::uint8_t>((v >> 24) & 0xFF));
    out.push_back(static_cast<std::uint8_t>((v >> 16) & 0xFF));
    out.push_back(static_cast<std::uint8_t>((v >> 8) & 0xFF));
    out.push_back(static_cast<std::uint8_t>(v & 0xFF));
  };
  auto push_chunk = [&](const char type[4], const std::vector<std::uint8_t>& payload) {
    push_u32(png, static_cast<std::uint32_t>(payload.size()));
    const std::size_t crc_start = png.size();
    png.insert(png.end(), type, type + 4);
    png.insert(png.end(), payload.begin(), payload.end());
    push_u32(png, crc32(png.data() + crc_start, png.size() - crc_start));
  };
  std::vector<std::uint8_t> ihdr;
  push_u32(ihdr, kW);
  push_u32(ihdr, kH);
  ihdr.insert(ihdr.end(), {8, 6, 0, 0, 0}); // 8-bit RGBA
  push_chunk("IHDR", ihdr);
  push_chunk("IDAT", zstream);
  push_chunk("IEND", {});

  std::vector<std::byte> out(png.size());
  for (std::size_t i = 0; i < png.size(); ++i) out[i] = static_cast<std::byte>(png[i]);
  return out;
}

OfficeDocument BuildDemoWordDoc(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreateWord(res.GetString(app::strings::demo_word_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_word_creator);
  doc.Metadata().company = res.GetString(app::strings::demo_word_company);

  auto& w = *doc.AsWord();
  // Style the main document title as a clean Word "Title" (not Heading1) so it doesn't repeat inside TOC
  if (!w.blocks.empty() && w.blocks[0].kind == BlockKind::Paragraph) {
    w.blocks[0].paragraph.heading_level = 0;
    w.blocks[0].paragraph.style_id = "Title";
    w.blocks[0].paragraph.space_after_pt = 10.0;
    for (auto& r : w.blocks[0].paragraph.runs) {
      r.font_size_pt = 22.0;
      r.bold = true;
      r.color_rgb = "1F3864";
    }
  }
  w.header_text = res.GetString(app::strings::demo_word_header);
  w.footer_text = res.GetString(app::strings::demo_word_footer);
  w.first_page_footer_text = res.GetString(app::strings::demo_word_first_footer);
  w.different_first_page = true;
  w.show_page_numbers = true;
  w.page_number_format = PageNumberFormat::PageOfTotal;
  w.page_number_align = ParagraphAlign::Right;

  // Subtitle + rich intro with highlight, hyperlink, and footnote reference #1
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_1)},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_2),
                        .bold = true, .highlight = "yellow"},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_3)},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_4),
                        .underline = true, .color_rgb = "0563C1", .hyperlink = "https://huxerui.dev"},
              OfficeRun{.text = "1", .superscript = true, .footnote_ref_id = "1"},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_5)},
          },
          .line_spacing = 1.25,
          .space_after_pt = 8.0}});

  // Executive callout TextBox + Quote Block
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::TextBox,
      .textbox_paragraphs = {
          OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_callout_title),
                                             .bold = true, .font_size_pt = 11.5, .color_rgb = "1E3A5F"}}},
          OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_callout_body),
                                             .font_size_pt = 10.0, .color_rgb = "334155"}}},
      }});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_quote), .italic = true, .color_rgb = "475569"}},
          .style_id = "Quote",
          .line_spacing = 1.25,
          .space_before_pt = 6.0,
          .space_after_pt = 8.0,
          .shading_rgb = "F8FAFC"}});

  // Section 1: Architecture, Embedded Diagram, Multi-level numbering & checklists
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h1)}},
          .heading_level = 1,
          .space_before_pt = 12.0,
          .space_after_pt = 4.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h1_overview)}},
          .line_spacing = 1.22,
          .space_after_pt = 6.0}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h1_1)}},
          .heading_level = 2,
          .space_before_pt = 8.0,
          .space_after_pt = 3.0}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_1_lead), .bold = true},
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_1_body)},
          },
          .list = ListInfo{.is_ordered = true, .level = 0, .num_id = "2", .marker = "1."}}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_sub_1)}},
          .list = ListInfo{.is_ordered = true, .level = 1, .num_id = "2", .marker = "1.1."}}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_2_lead), .bold = true},
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_2_body)},
          },
          .list = ListInfo{.is_ordered = true, .level = 0, .num_id = "2", .marker = "2."}}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_sub_2)}},
          .list = ListInfo{.is_ordered = true, .level = 1, .num_id = "2", .marker = "2.1."}}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_3_lead), .bold = true},
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_3_body)},
          },
          .list = ListInfo{.is_ordered = true, .level = 0, .num_id = "2", .marker = "3."}}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_sub_3)}},
          .list = ListInfo{.is_ordered = true, .level = 1, .num_id = "2", .marker = "3.1."}}});

  // 1.2 Embedded Architecture Diagram Image
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h1_2)}},
          .heading_level = 2,
          .space_before_pt = 8.0,
          .space_after_pt = 4.0}});
  const std::size_t img_anchor_idx = w.blocks.size() - 1;

  // 1.3 Release Verification Checklist (5 interactive checkboxes)
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h1_3)}},
          .heading_level = 2,
          .space_before_pt = 8.0,
          .space_after_pt = 3.0}});
  auto add_check = [&](std::string text, bool checked) {
    w.blocks.push_back(DocumentBlock{
        .kind = BlockKind::Paragraph,
        .paragraph = OfficeParagraph{
            .runs = {OfficeRun{.text = std::move(text)}},
            .list = ListInfo{.is_ordered = false, .level = 0,
                             .marker = checked ? "[x]" : "[ ]"}}});
  };
  add_check(res.GetString(app::strings::demo_word_chk_1), true);
  add_check(res.GetString(app::strings::demo_word_chk_2), true);
  add_check(res.GetString(app::strings::demo_word_chk_3), true);
  add_check(res.GetString(app::strings::demo_word_chk_4), true);
  add_check(res.GetString(app::strings::demo_word_chk_5), false);

  // Section 2: Native MicroTeX 2D Equations + Three-Line Academic Benchmark Table
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h2)}},
          .heading_level = 1,
          .space_before_pt = 12.0,
          .space_after_pt = 4.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_math_intro)}}}});
  const std::size_t eq1_anchor_idx = w.blocks.size() - 1;

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_math_note)},
              OfficeRun{.text = "2", .superscript = true, .footnote_ref_id = "2"},
          },
          .space_after_pt = 6.0}});
  const std::size_t fn2_block_idx = w.blocks.size() - 1;

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h2_1)}},
          .heading_level = 2,
          .space_before_pt = 8.0,
          .space_after_pt = 3.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_math_extra)}}}});
  const std::size_t eq3_anchor_idx = w.blocks.size() - 1;

  // 2.2 Three-Line Academic Benchmark Table
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h2_2)}},
          .heading_level = 2,
          .space_before_pt = 8.0,
          .space_after_pt = 4.0}});
  {
    OfficeTable bench;
    bench.border_preset = TableBorderPreset::ThreeLine;
    bench.col_widths_pt = {152.0, 68.0, 64.0, 68.0, 74.0};
    bench.cell_margins = TableCellMargins{.left = 5.0, .right = 5.0, .top = 4.0, .bottom = 4.0};
    auto bcell = [](std::string txt, bool bold, ParagraphAlign al = ParagraphAlign::Left) {
      return OfficeTableCell{
          .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(txt), .bold = bold}}, .align = al}},
          .vertical_align = TableVerticalAlign::Center};
    };
    OfficeTableRow bh{.is_header_row = true};
    bh.cells = {
        bcell(res.GetString(app::strings::demo_word_bench_col1), true),
        bcell(res.GetString(app::strings::demo_word_bench_col2), true, ParagraphAlign::Right),
        bcell(res.GetString(app::strings::demo_word_bench_col3), true, ParagraphAlign::Right),
        bcell(res.GetString(app::strings::demo_word_bench_col4), true, ParagraphAlign::Right),
        bcell(res.GetString(app::strings::demo_word_bench_col5), true, ParagraphAlign::Right),
    };
    bench.rows.push_back(std::move(bh));
    const char* brows[5][5] = {
        {"100-Page Technical Spec (DOCX)", "28 ms", "60 fps", "42 MB", "19 ms"},
        {"100,000-Row Ledger (XLSX)", "115 ms", "60 fps", "64 MB", "82 ms"},
        {"50-Slide Media Keynote (PPTX)", "41 ms", "60 fps", "55 MB", "34 ms"},
        {"Vector PDF 1.7 + CJK Subset", "—", "—", "38 MB", "62 ms"},
        {"Agile AES-256 Decrypt (10 MB)", "36 ms", "—", "29 MB", "39 ms"},
    };
    for (const auto& rdata : brows) {
      OfficeTableRow br;
      br.cells = {bcell(rdata[0], false), bcell(rdata[1], false, ParagraphAlign::Right),
                  bcell(rdata[2], false, ParagraphAlign::Right), bcell(rdata[3], false, ParagraphAlign::Right),
                  bcell(rdata[4], false, ParagraphAlign::Right)};
      bench.rows.push_back(std::move(br));
    }
    w.blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(bench)});
  }

  // Section 3: Styled Complex Matrix Table + C++20 Code Block
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h3_matrix)}},
          .heading_level = 1,
          .space_before_pt = 12.0,
          .space_after_pt = 4.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_matrix_intro)}},
          .space_after_pt = 6.0}});

  OfficeTable tbl;
  tbl.border_color_rgb = "D0D7DE";
  tbl.col_widths_pt = {58.0, 114.0, 74.0, 180.0};
  tbl.cell_margins = TableCellMargins{.left = 6.0, .right = 6.0, .top = 4.5, .bottom = 4.5};
  OfficeTableRow hdr{.is_header_row = true};
  auto make_hdr_cell = [](std::string text) {
    return OfficeTableCell{
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(text), .bold = true, .color_rgb = "FFFFFF"}}}},
        .is_header = true,
        .background_rgb = "2F5496",
        .vertical_align = TableVerticalAlign::Center};
  };
  hdr.cells.push_back(make_hdr_cell(res.GetString(app::strings::demo_word_col_category)));
  hdr.cells.push_back(make_hdr_cell(res.GetString(app::strings::demo_word_col_component)));
  hdr.cells.push_back(make_hdr_cell(res.GetString(app::strings::demo_word_col_module)));
  hdr.cells.push_back(make_hdr_cell(res.GetString(app::strings::demo_word_col_capabilities)));
  tbl.rows.push_back(std::move(hdr));

  auto add_matrix_row = [&](std::string cat, std::uint32_t cat_span, bool cat_cont,
                            std::string comp, std::string mod, std::string cap,
                            std::string bg, std::string mod_rgb) {
    OfficeTableRow r;
    OfficeTableCell c0;
    c0.row_span = cat_span;
    c0.is_merged_continuation = cat_cont;
    c0.background_rgb = "F2F5FA";
    c0.vertical_align = TableVerticalAlign::Center;
    if (!cat_cont) {
      c0.paragraphs.push_back(OfficeParagraph{
          .runs = {OfficeRun{.text = std::move(cat), .bold = true, .color_rgb = "1F3864"}}});
    }
    r.cells.push_back(std::move(c0));
    r.cells.push_back(OfficeTableCell{
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(comp), .bold = true}}}},
        .background_rgb = bg});
    r.cells.push_back(OfficeTableCell{
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(mod), .bold = true, .color_rgb = std::move(mod_rgb)}}}},
        .background_rgb = bg});
    r.cells.push_back(OfficeTableCell{
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(cap)}}}},
        .background_rgb = bg});
    tbl.rows.push_back(std::move(r));
  };
  add_matrix_row(res.GetString(app::strings::demo_word_cat_canvas), 3, false,
                 "WordCanvasView", res.GetString(app::strings::demo_word_mod_writer),
                 res.GetString(app::strings::demo_word_cap_writer), "FFFFFF", "2B579A");
  add_matrix_row({}, 1, true,
                 "SpreadsheetGridView", res.GetString(app::strings::demo_word_mod_sheet),
                 res.GetString(app::strings::demo_word_cap_sheet), "F9FAFB", "217346");
  add_matrix_row({}, 1, true,
                 "SlideStageView", res.GetString(app::strings::demo_word_mod_slide),
                 res.GetString(app::strings::demo_word_cap_slide), "FFFFFF", "B7472A");
  add_matrix_row(res.GetString(app::strings::demo_word_cat_engine), 2, false,
                 "OfficeExporter / Crypto", res.GetString(app::strings::demo_word_mod_export),
                 res.GetString(app::strings::demo_word_cap_export), "F9FAFB", "475569");
  add_matrix_row({}, 1, true,
                 "OfficePackage / Reader", res.GetString(app::strings::demo_word_mod_pkg),
                 res.GetString(app::strings::demo_word_cap_pkg), "FFFFFF", "1E3A5F");
  add_matrix_row(res.GetString(app::strings::demo_word_cat_ai), 1, false,
                 "OfficeExporter::Llm", res.GetString(app::strings::demo_word_mod_rag),
                 res.GetString(app::strings::demo_word_cap_rag), "F9FAFB", "0F766E");
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});

  // 3.1 C++20 SDK Code Block
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h3_1)}},
          .heading_level = 2,
          .space_before_pt = 10.0,
          .space_after_pt = 3.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_code_intro)}},
          .space_after_pt = 4.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{
              .text =
                  "auto doc = OfficeDocument::Open(\"Financials.xlsx\");\n"
                  "doc->AsWorkbook()->RecalculateFormulas();\n"
                  "auto pdf = OfficeExporter::ToPdfBytes(*doc, {.pdf_password = \"secret\", .aes256 = true});\n"
                  "auto chunks = OfficeExporter::BuildLlmChunks(*doc, {.max_chars = 1200});",
              .monospace = true,
              .font_family = "Consolas",
              .font_size_pt = 9.5,
              .color_rgb = "1E293B"}},
          .style_id = "Code",
          .line_spacing = 1.25,
          .space_before_pt = 4.0,
          .space_after_pt = 8.0,
          .shading_rgb = "F1F4F8"}});

  // Section 4: Embedded Dual-Axis Combo Chart + Streaming Memory Comparison Chart + Vector Callout
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h4_chart)}},
          .heading_level = 1,
          .space_before_pt = 12.0,
          .space_after_pt = 4.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_chart_intro)}},
          .space_after_pt = 6.0}});

  OfficeChart wch;
  wch.kind = ChartKind::Combo;
  wch.title = res.GetString(app::strings::demo_word_chart_title);
  wch.categories = {"Q1", "Q2", "Q3", "Q4"};
  wch.series_name = "Throughput (docs/s)";
  wch.values = {420.0, 680.0, 940.0, 1280.0};
  wch.accent_rgb = "2563EB";
  wch.primary_axis_title = "docs/s";
  wch.secondary_axis_title = "P99 (ms)";
  wch.show_data_labels = true;
  wch.show_trendline = true;
  wch.show_legend = true;
  wch.width_pt = 420.0;
  wch.height_pt = 210.0;
  wch.extra_series.push_back(ChartSeries{
      .name = "P99 Latency (ms)",
      .values = {18.5, 14.2, 9.8, 6.4},
      .color_rgb = "EA580C",
      .kind_override = ChartKind::Line,
      .secondary_axis = true});
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Chart, .chart = std::move(wch)});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Shape,
      .shape = WordShape{
          .preset = "roundRect",
          .width_pt = 420.0,
          .height_pt = 40.0,
          .fill_rgb = "EFF6FF",
          .stroke_rgb = "2B579A",
          .text = res.GetString(app::strings::demo_word_shape_callout),
          .text_rgb = "1E3A8A"}});

  // 4.1 Memory Comparison Chart
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h4_1)}},
          .heading_level = 2,
          .space_before_pt = 10.0,
          .space_after_pt = 3.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_chart2_intro)}},
          .space_after_pt = 6.0}});
  OfficeChart mem_ch;
  mem_ch.kind = ChartKind::Bar;
  mem_ch.title = res.GetString(app::strings::demo_word_chart2_title);
  mem_ch.categories = {"10k Rows", "50k Rows", "100k Rows", "250k Rows"};
  mem_ch.series_name = "Streaming Reader (MB)";
  mem_ch.values = {18.0, 26.0, 34.0, 48.0};
  mem_ch.accent_rgb = "217346";
  mem_ch.show_data_labels = true;
  mem_ch.show_legend = true;
  mem_ch.width_pt = 420.0;
  mem_ch.height_pt = 195.0;
  mem_ch.extra_series.push_back(ChartSeries{
      .name = "Traditional Full DOM (MB)",
      .values = {92.0, 410.0, 860.0, 2150.0},
      .color_rgb = "B7472A"});
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Chart, .chart = std::move(mem_ch)});

  // Section 5: Security, Encryption & Compliance
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h5_sec)}},
          .heading_level = 1,
          .space_before_pt = 12.0,
          .space_after_pt = 4.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_sec_body)},
              OfficeRun{.text = "3", .superscript = true, .footnote_ref_id = "3"},
          },
          .line_spacing = 1.22,
          .space_after_pt = 6.0}});
  const std::size_t fn3_block_idx = w.blocks.size() - 1;
  {
    OfficeTable sec_tbl;
    sec_tbl.border_color_rgb = "D0D7DE";
    sec_tbl.col_widths_pt = {130.0, 210.0, 86.0};
    sec_tbl.cell_margins = TableCellMargins{.left = 6.0, .right = 6.0, .top = 4.0, .bottom = 4.0};
    OfficeTableRow sh{.is_header_row = true};
    sh.cells = {make_hdr_cell(res.GetString(app::strings::demo_word_sec_col1)),
                make_hdr_cell(res.GetString(app::strings::demo_word_sec_col2)),
                make_hdr_cell(res.GetString(app::strings::demo_word_sec_col3))};
    sec_tbl.rows.push_back(std::move(sh));
    const char* srows[4][3] = {
        {"ECMA-376 Agile Crypto", "AES-256-CBC + SHA-512 (100k iter) + HMAC-SHA512", "Verified"},
        {"ISO 32000-2 PDF Crypto", "PDF 1.7 V=5 R=6 AES-256 + mbedTLS CSPRNG", "Verified"},
        {"OpenType / CJK Shaping", "HarfBuzz glyph shaping + TrueType font subsetting", "Verified"},
        {"Commercial License Audit", "MIT / Apache-2.0 / BSD / Zlib only (Zero GPL)", "Passed"},
    };
    for (int i = 0; i < 4; ++i) {
      const std::string bg = (i % 2 == 0) ? "FFFFFF" : "F9FAFB";
      OfficeTableRow sr;
      sr.cells = {
          OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = srows[i][0], .bold = true}}}}, .background_rgb = bg},
          OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = srows[i][1]}}}}, .background_rgb = bg},
          OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = srows[i][2], .bold = true, .color_rgb = "217346"}}}}, .background_rgb = bg},
      };
      sec_tbl.rows.push_back(std::move(sr));
    }
    w.blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(sec_tbl)});
  }
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::HorizontalRule});

  // Section 6: Interactive Form Controls (SDT) + Tracked Changes + Threaded Review Comments
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h6_review)}},
          .heading_level = 1,
          .space_before_pt = 10.0,
          .space_after_pt = 4.0}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::ContentControl,
      .content_control = WordContentControl{
          .kind = ContentControlKind::CheckBox,
          .tag = "release_signoff",
          .alias = res.GetString(app::strings::demo_word_cc_signoff),
          .value = res.GetString(app::strings::demo_word_cc_signoff),
          .checked = true}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::ContentControl,
      .content_control = WordContentControl{
          .kind = ContentControlKind::DropDownList,
          .tag = "deploy_tier",
          .alias = res.GetString(app::strings::demo_word_cc_tier),
          .value = "Enterprise",
          .options = {"Enterprise", "Professional", "Standard"}}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::ContentControl,
      .content_control = WordContentControl{
          .kind = ContentControlKind::DatePicker,
          .tag = "ga_date",
          .alias = res.GetString(app::strings::demo_word_cc_date),
          .value = "2026-12-31"}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::ContentControl,
      .content_control = WordContentControl{
          .kind = ContentControlKind::PlainText,
          .tag = "approver",
          .alias = res.GetString(app::strings::demo_word_cc_owner),
          .value = res.GetString(app::strings::demo_word_comment_author)}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h3)}},
          .heading_level = 2,
          .space_before_pt = 8.0,
          .space_after_pt = 3.0}});

  const std::string rev_old = res.GetString(app::strings::demo_word_rev_old);
  const std::string rev_new = res.GetString(app::strings::demo_word_rev_new);
  const std::string author_del = res.GetString(app::strings::demo_word_rev_author_del);
  const std::string author_ins = res.GetString(app::strings::demo_word_rev_author_ins);
  const std::size_t rev_block_num = w.blocks.size() + 1;

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_rev_prefix)},
              OfficeRun{.text = rev_old, .is_deletion = true, .revision_author = author_del},
              OfficeRun{.text = " "},
              OfficeRun{.text = rev_new, .is_insertion = true, .revision_author = author_ins},
              OfficeRun{.text = res.GetString(app::strings::demo_word_rev_suffix)},
          }}});
  w.tracked_changes.push_back(
      TrackedChange{TrackedChange::Kind::Deletion, "1", author_del, "2026-12-01", rev_old,
                    "docx:block=" + std::to_string(rev_block_num)});
  w.tracked_changes.push_back(
      TrackedChange{TrackedChange::Kind::Insertion, "2", author_ins, "2026-12-02", rev_new,
                    "docx:block=" + std::to_string(rev_block_num)});
  w.comments.push_back(OfficeComment{
      .id = "1",
      .author = res.GetString(app::strings::demo_word_comment_author),
      .text = res.GetString(app::strings::demo_word_comment_text),
      .anchor = "docx:block=" + std::to_string(rev_block_num),
      .replies = {res.GetString(app::strings::demo_word_comment_reply)}});

  // 6.2 Risk & Rollback Plan + 2nd Threaded Comment
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h6_2)}},
          .heading_level = 2,
          .space_before_pt = 8.0,
          .space_after_pt = 3.0}});
  const std::size_t risk_block_num = w.blocks.size() + 1;
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_risk_body)}},
          .line_spacing = 1.22,
          .space_after_pt = 8.0}});
  w.comments.push_back(OfficeComment{
      .id = "2",
      .author = res.GetString(app::strings::demo_word_comment2_author),
      .text = res.GetString(app::strings::demo_word_comment2_text),
      .anchor = "docx:block=" + std::to_string(risk_block_num),
      .replies = {res.GetString(app::strings::demo_word_comment2_reply)}});

  // Section 7: Cross-Platform Deployment & Endnotes
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h7_deploy)}},
          .heading_level = 1,
          .space_before_pt = 12.0,
          .space_after_pt = 4.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_deploy_1)}},
          .line_spacing = 1.22,
          .space_after_pt = 5.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_deploy_2)}},
          .line_spacing = 1.22,
          .space_after_pt = 8.0}});

  // Footnotes & Endnotes
  w.footnotes.push_back(Footnote{
      .id = "1",
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_fn_1)}}}},
      .anchor_block = 1});
  w.footnotes.push_back(Footnote{
      .id = "2",
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_fn_2)}}}},
      .anchor_block = fn2_block_idx});
  w.footnotes.push_back(Footnote{
      .id = "3",
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_fn_3)}}}},
      .anchor_block = fn3_block_idx});
  w.endnotes.push_back(Footnote{
      .id = "i",
      .is_endnote = true,
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_en_1)}}}},
      .anchor_block = w.blocks.size() - 2});
  w.endnotes.push_back(Footnote{
      .id = "ii",
      .is_endnote = true,
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_en_2)}}}},
      .anchor_block = w.blocks.size() - 1});

  // Two-column Appendix section (4 rich paragraphs filling both columns cleanly)
  PageSetup col2_sec = w.sections.empty() ? PageSetup{} : w.sections.front();
  col2_sec.columns = 2;
  col2_sec.column_spacing_pt = 24.0;
  col2_sec.column_separator = true;
  w.sections.push_back(col2_sec);
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::SectionBreak, .section_index = w.sections.size() - 1});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_appendix_h)}},
          .heading_level = 1,
          .space_after_pt = 5.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_appendix_1)}},
          .line_spacing = 1.22,
          .space_after_pt = 6.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_appendix_2)}},
          .line_spacing = 1.22,
          .space_after_pt = 6.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_appendix_3)}},
          .line_spacing = 1.22,
          .space_after_pt = 6.0}});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_appendix_4)}},
          .line_spacing = 1.22}});

  // Use a temporary controller to insert live MicroTeX equations, embedded PNG diagram & clickable TOC
  // (Insert from bottom to top so earlier indices remain exact!)
  OfficeController tmp;
  tmp.Load(std::move(doc));
  tmp.Word().SelectBlock(eq3_anchor_idx);
  tmp.Word().InsertEquation(
      R"(\mathcal{C}(\Delta G) = \mathcal{O}\!\left(|V_{\mathrm{dirty}}| + |E_{\mathrm{dirty}}|\log |V_{\mathrm{dirty}}|\right),\quad \int_{-\infty}^{\infty} e^{-x^2}\,dx = \sqrt{\pi})");
  tmp.Word().SelectBlock(eq1_anchor_idx);
  tmp.Word().InsertEquation(
      R"(R_{\mathrm{eff}} = \frac{1}{N}\sum_{i=1}^{N}\left(1 - \frac{t_i}{T_{\max}}\right)\sqrt{\frac{\mu_i^2 + \sigma_i^2}{2}})");
  tmp.Word().InsertEquation(
      R"(f(x) = \frac{1}{\sigma\sqrt{2\pi}}\,e^{-\frac{(x-\mu)^2}{2\sigma^2}})");
  tmp.Word().SelectBlock(img_anchor_idx);
  tmp.Word().InsertImage(BuildArchitectureDiagramPng(), "architecture_pipeline.png",
                         res.GetString(app::strings::demo_word_img_caption));
  tmp.Word().SelectBlock(0);
  tmp.Word().InsertTableOfContents(res.GetString(app::strings::demo_word_toc_title), 2, true);
  OfficeDocument out = *tmp.Document();
  // Re-sync footnote, comment & tracked-change block anchors to final post-TOC/post-insert block indices!
  if (auto* ow = out.AsWord()) {
    const std::string risk_prefix = res.GetString(app::strings::demo_word_risk_body);
    for (std::size_t bi = 0; bi < ow->blocks.size(); ++bi) {
      if (ow->blocks[bi].kind != BlockKind::Paragraph) continue;
      bool has_rev = false;
      for (const auto& r : ow->blocks[bi].paragraph.runs) {
        if (r.is_deletion || r.is_insertion) has_rev = true;
        if (!r.footnote_ref_id.empty()) {
          for (auto& fn : ow->footnotes) {
            if (fn.id == r.footnote_ref_id) fn.anchor_block = bi;
          }
        }
      }
      if (has_rev) {
        const std::string anchor = "docx:block=" + std::to_string(bi + 1);
        for (auto& tc : ow->tracked_changes) tc.locator = anchor;
        if (!ow->comments.empty()) ow->comments[0].anchor = anchor;
      } else if (ow->blocks[bi].paragraph.PlainText() == risk_prefix && ow->comments.size() >= 2) {
        ow->comments[1].anchor = "docx:block=" + std::to_string(bi + 1);
      }
    }
  }
  return out;
}

OfficeDocument BuildDemoWorkbook(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreateWorkbook(res.GetString(app::strings::demo_sheet_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_sheet_creator);
  auto& wb = *doc.AsWorkbook();

  const std::string pnl_name = res.GetString(app::strings::demo_sheet_tab_pnl);
  const std::string ledger_name = res.GetString(app::strings::demo_sheet_tab_ledger);

  // ---- Sheet 1: Executive Summary (10 Regions/Segments, Structured Table, Formulas, Sparklines, CF, Validation, Comments, 3 Charts) ----
  auto& s1 = wb.sheets[0];
  s1.name = res.GetString(app::strings::demo_sheet_tab_revenue);
  s1.tab_color_rgb = "217346";
  auto set_row_h = [](Worksheet& sh, std::uint32_t row_idx, double h_pt) {
    for (auto& sr : sh.rows) {
      if (sr.row_index == row_idx) { sr.height_pt = h_pt; return; }
    }
  };
  s1.frozen_rows = 3;
  s1.col_widths_pt[1] = 162.0;
  s1.col_widths_pt[2] = 94.0;
  s1.col_widths_pt[3] = 94.0;
  s1.col_widths_pt[4] = 94.0;
  s1.col_widths_pt[5] = 98.0;
  s1.col_widths_pt[6] = 108.0;
  s1.col_widths_pt[7] = 88.0;
  s1.col_widths_pt[8] = 88.0;
  s1.col_widths_pt[9] = 104.0;
  s1.col_widths_pt[10] = 100.0;

  // Banner row (merged A1:J1) + subtitle row (A2:J2)
  s1.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_banner));
  s1.merged_ranges.push_back(MergedRange{.start_row = 1, .start_col = 1, .end_row = 1, .end_col = 10});
  if (OfficeCell* b = s1.MutableCellAt(1, 1)) {
    b->bold = true;
    b->font_size_pt = 13.0;
    b->fill_rgb = "1E3A5F";
    b->text_rgb = "FFFFFF";
    b->align = ParagraphAlign::Left;
  }
  s1.SetCellInput(2, 1, res.GetString(app::strings::demo_sheet_subtitle));
  s1.merged_ranges.push_back(MergedRange{.start_row = 2, .start_col = 1, .end_row = 2, .end_col = 10});
  if (OfficeCell* sb = s1.MutableCellAt(2, 1)) {
    sb->italic = true;
    sb->font_size_pt = 9.5;
    sb->fill_rgb = "F1F5F9";
    sb->text_rgb = "475569";
  }
  set_row_h(s1, 1, 28.0);
  set_row_h(s1, 2, 20.0);

  // Row 3: Structured Table Header
  s1.SetCellInput(3, 1, res.GetString(app::strings::demo_sheet_col_region));
  s1.SetCellInput(3, 2, res.GetString(app::strings::demo_sheet_col_q1));
  s1.SetCellInput(3, 3, res.GetString(app::strings::demo_sheet_col_q2));
  s1.SetCellInput(3, 4, res.GetString(app::strings::demo_sheet_col_q3));
  s1.SetCellInput(3, 5, res.GetString(app::strings::demo_sheet_col_q4));
  s1.SetCellInput(3, 6, res.GetString(app::strings::demo_sheet_col_fy));
  s1.SetCellInput(3, 7, res.GetString(app::strings::demo_sheet_col_growth));
  s1.SetCellInput(3, 8, res.GetString(app::strings::demo_sheet_col_margin));
  s1.SetCellInput(3, 9, res.GetString(app::strings::demo_sheet_col_trend));
  s1.SetCellInput(3, 10, res.GetString(app::strings::demo_sheet_col_status_hdr));

  struct RegionRow {
    std::string name;
    const char* q1;
    const char* q2;
    const char* q3;
    const char* q4;
    const char* margin;
    const char* status;
  };
  const RegionRow regions[10] = {
      {res.GetString(app::strings::demo_sheet_row_apac), "148000", "162500", "178000", "212000", "0.712", "Exceeding"},
      {res.GetString(app::strings::demo_sheet_row_apac_jp), "92000", "98500", "104000", "118500", "0.684", "On Track"},
      {res.GetString(app::strings::demo_sheet_row_apac_sea), "56000", "63500", "72000", "86500", "0.658", "Exceeding"},
      {res.GetString(app::strings::demo_sheet_row_emea), "124000", "131000", "138500", "156000", "0.695", "On Track"},
      {res.GetString(app::strings::demo_sheet_row_emea_n), "64000", "67500", "71000", "79500", "0.708", "On Track"},
      {res.GetString(app::strings::demo_sheet_row_americas), "218000", "234000", "252000", "294500", "0.742", "Exceeding"},
      {res.GetString(app::strings::demo_sheet_row_americas_ca), "52000", "55500", "58000", "63500", "0.665", "Watch"},
      {res.GetString(app::strings::demo_sheet_row_latam), "44000", "49500", "54500", "64000", "0.618", "On Track"},
      {res.GetString(app::strings::demo_sheet_row_cloud), "165000", "189000", "216000", "258000", "0.815", "Exceeding"},
      {res.GetString(app::strings::demo_sheet_row_oem), "78000", "82000", "89500", "104000", "0.848", "Exceeding"},
  };
  for (std::uint32_t i = 0; i < 10; ++i) {
    const std::uint32_t r = 4 + i;
    const std::string rs = std::to_string(r);
    s1.SetCellInput(r, 1, regions[i].name);
    s1.SetCellInput(r, 2, regions[i].q1);
    s1.SetCellInput(r, 3, regions[i].q2);
    s1.SetCellInput(r, 4, regions[i].q3);
    s1.SetCellInput(r, 5, regions[i].q4);
    s1.SetCellInput(r, 6, "=SUM(B" + rs + ":E" + rs + ")");
    s1.SetCellInput(r, 7, "=(E" + rs + "-B" + rs + ")/B" + rs);
    s1.SetCellInput(r, 8, regions[i].margin);
    s1.SetCellInput(r, 10, regions[i].status);
    SparklineGroup sg;
    sg.kind = (i % 2 == 0) ? SparklineKind::Line : SparklineKind::Column;
    sg.data_range = "B" + rs + ":E" + rs;
    sg.target_cell = "I" + rs;
    sg.color_rgb = (i % 2 == 0) ? "2B579A" : "217346";
    sg.show_markers = true;
    s1.sparklines.push_back(std::move(sg));
  }

  // Summary Rows 14..17: Total, Average, Max, Min
  s1.SetCellInput(14, 1, res.GetString(app::strings::demo_sheet_row_total));
  s1.SetCellInput(14, 2, "=SUM(B4:B13)");
  s1.SetCellInput(14, 3, "=SUM(C4:C13)");
  s1.SetCellInput(14, 4, "=SUM(D4:D13)");
  s1.SetCellInput(14, 5, "=SUM(E4:E13)");
  s1.SetCellInput(14, 6, "=SUM(F4:F13)");
  s1.SetCellInput(14, 7, "=(E14-B14)/B14");
  s1.SetCellInput(14, 8, "=AVERAGE(H4:H13)");
  SparklineGroup total_sg;
  total_sg.kind = SparklineKind::Line;
  total_sg.data_range = "B14:E14";
  total_sg.target_cell = "I14";
  total_sg.color_rgb = "0F766E";
  total_sg.show_markers = true;
  s1.sparklines.push_back(std::move(total_sg));

  auto add_stat_row = [&](std::uint32_t row, std::string lbl, const char* fn) {
    s1.SetCellInput(row, 1, std::move(lbl));
    for (std::uint32_t c = 2; c <= 8; ++c) {
      const std::string col = CellAddress::ColumnToLetters(c);
      s1.SetCellInput(row, c, std::string("=") + fn + "(" + col + "4:" + col + "13)");
    }
    if (OfficeCell* lb = s1.MutableCellAt(row, 1)) { lb->bold = true; lb->text_rgb = "475569"; }
  };
  add_stat_row(15, res.GetString(app::strings::demo_sheet_row_average), "AVERAGE");
  add_stat_row(16, res.GetString(app::strings::demo_sheet_row_max), "MAX");
  add_stat_row(17, res.GetString(app::strings::demo_sheet_row_min), "MIN");

  // Structured SheetTable over A3:J14
  SheetTable stbl;
  stbl.name = "RegionalRevenue";
  stbl.display_name = "RegionalRevenue";
  stbl.range = CellRange{{3, 1}, {14, 10}};
  stbl.columns = {res.GetString(app::strings::demo_sheet_col_region),
                  res.GetString(app::strings::demo_sheet_col_q1),
                  res.GetString(app::strings::demo_sheet_col_q2),
                  res.GetString(app::strings::demo_sheet_col_q3),
                  res.GetString(app::strings::demo_sheet_col_q4),
                  res.GetString(app::strings::demo_sheet_col_fy),
                  res.GetString(app::strings::demo_sheet_col_growth),
                  res.GetString(app::strings::demo_sheet_col_margin),
                  res.GetString(app::strings::demo_sheet_col_trend),
                  res.GetString(app::strings::demo_sheet_col_status_hdr)};
  stbl.style_name = "TableStyleMedium9";
  stbl.accent_rgb = "217346";
  stbl.header = true;
  stbl.totals = true;
  stbl.banded_rows = true;
  s1.tables.push_back(std::move(stbl));
  s1.auto_filter_ref = "A3:J14";

  // Number formats & cell comments
  for (std::uint32_t r = 4; r <= 17; ++r) {
    for (std::uint32_t c = 2; c <= 6; ++c) {
      if (OfficeCell* cell = s1.MutableCellAt(r, c)) cell->number_format = "$#,##0";
    }
    if (OfficeCell* gc = s1.MutableCellAt(r, 7)) gc->number_format = "0.0%";
    if (OfficeCell* mc = s1.MutableCellAt(r, 8)) mc->number_format = "0.0%";
  }
  if (OfficeCell* c = s1.MutableCellAt(4, 5)) c->comment = "APAC Greater China Q4 includes enterprise cloud expansion (+$34k).";
  if (OfficeCell* c = s1.MutableCellAt(9, 6)) c->comment = "US Enterprise leads FY revenue share across direct enterprise accounts.";
  if (OfficeCell* c = s1.MutableCellAt(12, 8)) c->comment = "Global Cloud SaaS gross margin crossed 81.5% on Arm64 inference optimization.";
  if (OfficeCell* c = s1.MutableCellAt(13, 8)) c->comment = "OEM & SDK Licensing delivers highest unit margin at 84.8%.";

  // Conditional Formatting: DataBar on FY Total, ColorScale on Growth %, IconSet on Q4, AboveAverage on Margin
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::DataBar, .start_row = 4, .start_col = 6, .end_row = 13, .end_col = 6,
      .fill_rgb = "217346"});
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::ColorScale, .start_row = 4, .start_col = 7, .end_row = 13, .end_col = 7});
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::IconSet, .start_row = 4, .start_col = 5, .end_row = 13, .end_col = 5});
  s1.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::AboveAverage, .start_row = 4, .start_col = 8, .end_row = 13, .end_col = 8,
      .fill_rgb = "E8F5E9", .text_rgb = "1B5E20", .bold = true});

  // Data Validation dropdown on Status column
  DataValidationRule status_dv;
  status_dv.start_row = 4; status_dv.end_row = 13; status_dv.start_col = 10; status_dv.end_col = 10;
  status_dv.kind = ValidationKind::List;
  status_dv.allowed_values = {"Exceeding", "On Track", "Watch", "At Risk"};
  status_dv.input_title = "Target Status";
  status_dv.input_prompt = "Select regional execution status";
  s1.validations.push_back(std::move(status_dv));

  // Executive KPI summary block (Rows 19..25) using live XLOOKUP, COUNTIF, STDEV & cross-sheet formulas
  s1.SetCellInput(19, 1, res.GetString(app::strings::demo_sheet_kpi_title));
  s1.merged_ranges.push_back(MergedRange{.start_row = 19, .start_col = 1, .end_row = 19, .end_col = 3});
  if (OfficeCell* kh = s1.MutableCellAt(19, 1)) {
    kh->bold = true; kh->fill_rgb = "E8F2EC"; kh->text_rgb = "1B5E20";
  }
  s1.SetCellInput(20, 1, res.GetString(app::strings::demo_sheet_kpi_top));
  s1.SetCellInput(20, 2, "=XLOOKUP(MAX(F4:F13),F4:F13,A4:A13)");
  s1.SetCellInput(20, 3, "=MAX(F4:F13)");
  if (OfficeCell* kc = s1.MutableCellAt(20, 3)) { kc->number_format = "$#,##0"; kc->bold = true; }
  s1.SetCellInput(21, 1, res.GetString(app::strings::demo_sheet_kpi_exceed));
  s1.SetCellInput(21, 2, "=COUNTIF(J4:J13,\"Exceeding\")");
  s1.SetCellInput(22, 1, res.GetString(app::strings::demo_sheet_kpi_margin));
  s1.SetCellInput(22, 2, "=AVERAGE(H4:H13)");
  if (OfficeCell* mc = s1.MutableCellAt(22, 2)) { mc->number_format = "0.0%"; mc->bold = true; }
  s1.SetCellInput(23, 1, res.GetString(app::strings::demo_sheet_kpi_ledger));
  s1.SetCellInput(23, 2, "=SUM('" + ledger_name + "'!D2:D5001)");
  if (OfficeCell* lc = s1.MutableCellAt(23, 2)) { lc->number_format = "$#,##0"; lc->bold = true; lc->text_rgb = "2B579A"; }
  s1.SetCellInput(24, 1, res.GetString(app::strings::demo_sheet_kpi_netinc));
  s1.SetCellInput(24, 2, "='" + pnl_name + "'!N17");
  if (OfficeCell* nc = s1.MutableCellAt(24, 2)) { nc->number_format = "$#,##0"; nc->bold = true; nc->text_rgb = "217346"; }
  s1.SetCellInput(25, 1, res.GetString(app::strings::demo_sheet_kpi_stdev));
  s1.SetCellInput(25, 2, "=ROUND(STDEV(F4:F13),0)");
  if (OfficeCell* sc = s1.MutableCellAt(25, 2)) { sc->number_format = "$#,##0"; }

  // 3 Floating Charts on Sheet 1 positioned cleanly to the right of KPIs & below the table
  OfficeChart combo;
  combo.kind = ChartKind::Combo;
  combo.title = res.GetString(app::strings::demo_sheet_chart_combo);
  combo.categories = {"Q1", "Q2", "Q3", "Q4"};
  combo.series_name = "Revenue ($K)";
  combo.values = {1041.0, 1133.0, 1233.5, 1436.5};
  combo.accent_rgb = "217346";
  combo.primary_axis_title = "$K";
  combo.secondary_axis_title = "%";
  combo.show_trendline = true;
  combo.show_legend = true;
  combo.anchor_x_pt = 24.0;
  combo.anchor_y_pt = 500.0;
  combo.width_pt = 340.0;
  combo.height_pt = 205.0;
  combo.extra_series.push_back(ChartSeries{
      .name = "Gross Margin %",
      .values = {67.4, 69.2, 71.1, 73.8},
      .color_rgb = "D24726",
      .kind_override = ChartKind::Line,
      .secondary_axis = true});
  s1.charts.push_back(std::move(combo));

  OfficeChart donut;
  donut.kind = ChartKind::Doughnut;
  donut.title = res.GetString(app::strings::demo_sheet_chart_mix);
  donut.categories = {"APAC", "EMEA", "Americas", "Cloud SaaS", "OEM"};
  donut.series_name = "FY Total";
  donut.values = {1391500.0, 831500.0, 1439500.0, 828000.0, 353500.0};
  donut.accent_rgb = "2B579A";
  donut.show_data_labels = true;
  donut.show_legend = true;
  donut.anchor_x_pt = 382.0;
  donut.anchor_y_pt = 500.0;
  donut.width_pt = 300.0;
  donut.height_pt = 205.0;
  s1.charts.push_back(std::move(donut));

  OfficeChart radar;
  radar.kind = ChartKind::Radar;
  radar.title = res.GetString(app::strings::demo_sheet_chart_radar);
  radar.categories = {"China", "US", "EMEA", "Cloud", "OEM", "SEA"};
  radar.series_name = "Quota %";
  radar.values = {118.0, 122.0, 104.0, 131.0, 114.0, 109.0};
  radar.accent_rgb = "0F766E";
  radar.show_data_labels = true;
  radar.show_legend = false;
  radar.anchor_x_pt = 700.0;
  radar.anchor_y_pt = 500.0;
  radar.width_pt = 280.0;
  radar.height_pt = 205.0;
  s1.charts.push_back(std::move(radar));

  // ---- Sheet 2 (NEW): 12-Month Consolidated Profit & Loss Statement ----
  const std::size_t pnl_idx = doc.AddWorksheet(pnl_name).value();
  auto& sp = wb.sheets[pnl_idx];
  sp.tab_color_rgb = "2B579A";
  sp.frozen_rows = 3;
  sp.frozen_cols = 1;
  sp.col_widths_pt[1] = 178.0;
  for (std::uint32_t c = 2; c <= 13; ++c) sp.col_widths_pt[c] = 68.0;
  sp.col_widths_pt[14] = 88.0;
  sp.col_widths_pt[15] = 74.0;

  sp.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_pnl_banner));
  sp.merged_ranges.push_back(MergedRange{.start_row = 1, .start_col = 1, .end_row = 1, .end_col = 15});
  if (OfficeCell* pb = sp.MutableCellAt(1, 1)) {
    pb->bold = true; pb->font_size_pt = 12.5; pb->fill_rgb = "2B579A"; pb->text_rgb = "FFFFFF";
  }
  set_row_h(sp, 1, 26.0);
  const char* months[14] = {"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "FY Total", "% Rev"};
  sp.SetCellInput(3, 1, "Line Item ($K)");
  for (std::uint32_t i = 0; i < 14; ++i) sp.SetCellInput(3, 2 + i, months[i]);
  for (std::uint32_t c = 1; c <= 15; ++c) {
    if (OfficeCell* h = sp.MutableCellAt(3, c)) {
      h->bold = true; h->fill_rgb = "E8EEF7"; h->text_rgb = "1F3864";
      h->border_bottom_style = CellBorderStyle::Medium;
    }
  }
  auto set_monthly = [&](std::uint32_t r, const char* label, double base, double step) {
    sp.SetCellInput(r, 1, label);
    for (std::uint32_t m = 0; m < 12; ++m) {
      const double val = std::round(base + step * static_cast<double>(m) + ((m % 3 == 2) ? step * 1.4 : 0.0));
      sp.SetCellInput(r, 2 + m, std::to_string(static_cast<int>(val)));
    }
    const std::string rs = std::to_string(r);
    sp.SetCellInput(r, 14, "=SUM(B" + rs + ":M" + rs + ")");
    sp.SetCellInput(r, 15, "=N" + rs + "/N$7");
  };
  set_monthly(4, "Cloud Subscriptions", 190.0, 14.0);
  set_monthly(5, "Enterprise Licenses", 115.0, 6.5);
  set_monthly(6, "Professional Services", 42.0, 2.2);
  sp.SetCellInput(7, 1, "Total Revenue");
  for (std::uint32_t c = 2; c <= 14; ++c) {
    const std::string col = CellAddress::ColumnToLetters(c);
    sp.SetCellInput(7, c, "=SUM(" + col + "4:" + col + "6)");
  }
  sp.SetCellInput(7, 15, "=N7/N$7");
  set_monthly(8, "Cost of Revenue (COGS)", 98.0, 4.8);
  sp.SetCellInput(9, 1, "Gross Profit");
  sp.SetCellInput(10, 1, "Gross Margin %");
  for (std::uint32_t c = 2; c <= 14; ++c) {
    const std::string col = CellAddress::ColumnToLetters(c);
    sp.SetCellInput(9, c, "=" + col + "7-" + col + "8");
    sp.SetCellInput(10, c, "=" + col + "9/" + col + "7");
  }
  sp.SetCellInput(9, 15, "=N9/N$7");
  set_monthly(11, "R&D Engineering", 72.0, 2.5);
  set_monthly(12, "Sales & Marketing", 64.0, 3.1);
  set_monthly(13, "General & Admin", 31.0, 0.9);
  sp.SetCellInput(14, 1, "Total Operating Expenses");
  sp.SetCellInput(15, 1, "Operating Income (EBITDA)");
  sp.SetCellInput(16, 1, "Income Tax (20%)");
  sp.SetCellInput(17, 1, "Net Income");
  sp.SetCellInput(18, 1, "Net Margin %");
  for (std::uint32_t c = 2; c <= 14; ++c) {
    const std::string col = CellAddress::ColumnToLetters(c);
    sp.SetCellInput(14, c, "=SUM(" + col + "11:" + col + "13)");
    sp.SetCellInput(15, c, "=" + col + "9-" + col + "14");
    sp.SetCellInput(16, c, "=ROUND(" + col + "15*0.2,1)");
    sp.SetCellInput(17, c, "=" + col + "15-" + col + "16");
    sp.SetCellInput(18, c, "=" + col + "17/" + col + "7");
  }
  sp.SetCellInput(14, 15, "=N14/N$7");
  sp.SetCellInput(15, 15, "=N15/N$7");
  sp.SetCellInput(17, 15, "=N17/N$7");
  for (std::uint32_t r = 4; r <= 18; ++r) {
    const bool is_pct = (r == 10 || r == 18);
    const bool is_tot = (r == 7 || r == 9 || r == 14 || r == 15 || r == 17);
    for (std::uint32_t c = 1; c <= 15; ++c) {
      if (OfficeCell* cell = sp.MutableCellAt(r, c)) {
        if (is_tot) {
          cell->bold = true;
          cell->fill_rgb = (r == 17) ? "E8F2EC" : "F8FAFC";
          cell->border_top_style = CellBorderStyle::Thin;
          cell->border_bottom_style = (r == 17) ? CellBorderStyle::Double : CellBorderStyle::Thin;
        }
        if (c >= 2 && c <= 14) cell->number_format = is_pct ? "0.0%" : "$#,##0";
        else if (c == 15 && !is_pct) cell->number_format = "0.0%";
      }
    }
  }
  sp.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::ColorScale, .start_row = 17, .start_col = 2, .end_row = 17, .end_col = 13});
  OfficeChart pnl_ch;
  pnl_ch.kind = ChartKind::Line;
  pnl_ch.title = res.GetString(app::strings::demo_sheet_pnl_chart);
  pnl_ch.categories = {"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"};
  pnl_ch.series_name = "Total Revenue ($K)";
  pnl_ch.values = {347, 370, 424, 415, 438, 492, 483, 506, 560, 551, 574, 629};
  pnl_ch.accent_rgb = "2B579A";
  pnl_ch.show_legend = true;
  pnl_ch.anchor_x_pt = 24.0;
  pnl_ch.anchor_y_pt = 420.0;
  pnl_ch.width_pt = 560.0;
  pnl_ch.height_pt = 215.0;
  pnl_ch.extra_series.push_back(ChartSeries{
      .name = "Net Income ($K)",
      .values = {66, 76, 106, 97, 108, 138, 129, 139, 169, 160, 171, 201},
      .color_rgb = "217346"});
  sp.charts.push_back(std::move(pnl_ch));

  // ---- Sheet 3: Dynamic Arrays, Modern Excel 365 Formulas & 12-Month Loan Amortization ----
  const std::size_t arr_idx = doc.AddWorksheet(res.GetString(app::strings::demo_sheet_tab_arrays)).value();
  auto& s2 = wb.sheets[arr_idx];
  s2.tab_color_rgb = "7C3AED";
  s2.frozen_rows = 1;
  s2.col_widths_pt[1] = 148.0;
  s2.col_widths_pt[2] = 94.0;
  s2.col_widths_pt[3] = 84.0;
  s2.col_widths_pt[4] = 84.0;
  s2.col_widths_pt[5] = 84.0;
  s2.col_widths_pt[6] = 100.0;
  s2.col_widths_pt[7] = 104.0;
  s2.SetCellInput(1, 1, "Initiative");
  s2.SetCellInput(1, 2, "CapEx ($K)");
  s2.SetCellInput(1, 3, "Y1 CF");
  s2.SetCellInput(1, 4, "Y2 CF");
  s2.SetCellInput(1, 5, "Y3 CF");
  s2.SetCellInput(1, 6, "LET ROI %");
  s2.SetCellInput(1, 7, "NPV @ 10%");
  for (std::uint32_t c = 1; c <= 7; ++c) {
    if (OfficeCell* h = s2.MutableCellAt(1, c)) {
      h->bold = true; h->fill_rgb = "1E3A5F"; h->text_rgb = "FFFFFF";
    }
  }
  const char* projs[10][5] = {
      {"Vector PDF 1.7", "120", "65", "90", "130"},
      {"Cloud Sync Engine", "200", "80", "140", "210"},
      {"AI RAG Copilot", "150", "95", "160", "240"},
      {"Mobile Touch SDK", "90", "40", "70", "95"},
      {"HarfBuzz CJK Core", "85", "48", "72", "92"},
      {"Agile Crypto Vault", "110", "55", "88", "118"},
      {"WASM Browser Suite", "175", "72", "128", "195"},
      {"Pivot BI Engine", "130", "64", "105", "148"},
      {"Real-Time CRDT", "240", "85", "165", "270"},
      {"Plugin Marketplace", "95", "45", "78", "115"},
  };
  for (std::uint32_t i = 0; i < 10; ++i) {
    const std::uint32_t r = 2 + i;
    const std::string rs = std::to_string(r);
    for (std::uint32_t c = 0; c < 5; ++c) s2.SetCellInput(r, c + 1, projs[i][c]);
    s2.SetCellInput(r, 6, "=LET(cf,SUM(C" + rs + ":E" + rs + "),ROUND((cf-B" + rs + ")/B" + rs + "*100,1))");
    s2.SetCellInput(r, 7, "=ROUND(NPV(0.1,C" + rs + ":E" + rs + ")-B" + rs + ",1)");
  }
  s2.conditional_rules.push_back(ConditionalRule{
      .kind = ConditionalRuleKind::DataBar, .start_row = 2, .start_col = 7, .end_row = 11, .end_col = 7, .fill_rgb = "7C3AED"});
  s2.SetCellInput(13, 1, "CORREL(CapEx, Y3)");
  s2.SetCellInput(13, 2, "=ROUND(CORREL(B2:B11,E2:E11),3)");
  s2.SetCellInput(13, 4, "Monthly PMT ($500K @ 6%, 5yr)");
  s2.SetCellInput(13, 6, "=ROUND(ABS(PMT(0.06/12,60,500000)),2)");
  if (OfficeCell* pm = s2.MutableCellAt(13, 6)) { pm->number_format = "$#,##0.00"; pm->bold = true; }
  s2.SetCellInput(15, 1, "SEQUENCE(6,1,2026)");
  s2.SetCellInput(16, 1, "=SEQUENCE(6,1,2026,1)");
  s2.SetCellInput(15, 3, "TRANSPOSE(SEQUENCE(2,3))");
  s2.SetCellInput(16, 3, "=TRANSPOSE(SEQUENCE(2,3))");
  s2.SetCellInput(15, 6, "FILTER(CapEx >= 130)");
  s2.SetCellInput(16, 6, "=FILTER(A2:B11,B2:B11>=130)");

  // ---- Sheet 4: 5,000-Row Virtualized Ledger (added before Pivot so Pivot can reference it cleanly) ----
  const std::size_t big_idx = doc.AddWorksheet(ledger_name).value();
  auto& big = wb.sheets[big_idx];
  big.tab_color_rgb = "D97706";
  big.frozen_rows = 1;
  big.auto_filter_ref = "A1:F5001";
  big.max_row = 5001;
  big.max_col = 6;
  big.rows.reserve(5001);
  big.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_col_order_id));
  big.SetCellInput(1, 2, res.GetString(app::strings::demo_sheet_col_account));
  big.SetCellInput(1, 3, res.GetString(app::strings::demo_sheet_col_dept));
  big.SetCellInput(1, 4, res.GetString(app::strings::demo_sheet_col_amount));
  big.SetCellInput(1, 5, res.GetString(app::strings::demo_sheet_col_quarter));
  big.SetCellInput(1, 6, res.GetString(app::strings::demo_sheet_col_status));
  for (std::uint32_t c = 1; c <= 6; ++c) {
    if (OfficeCell* h = big.MutableCellAt(1, c)) {
      h->bold = true; h->fill_rgb = "E8F2EC"; h->text_rgb = "1B5E20";
    }
  }

  const std::string depts[5] = {
      res.GetString(app::strings::demo_sheet_dept_0),
      res.GetString(app::strings::demo_sheet_dept_1),
      res.GetString(app::strings::demo_sheet_dept_2),
      res.GetString(app::strings::demo_sheet_dept_3),
      res.GetString(app::strings::demo_sheet_dept_4),
  };
  const std::string statuses[3] = {
      res.GetString(app::strings::demo_sheet_status_0),
      res.GetString(app::strings::demo_sheet_status_1),
      res.GetString(app::strings::demo_sheet_status_2),
  };
  for (std::uint32_t r = 2; r <= 5001; ++r) {
    SheetRow sr;
    sr.row_index = r;
    sr.cells.reserve(6);
    sr.cells.push_back(OfficeCell{.row = r, .col = 1, .ref = CellAddress::Format(r, 1), .type = CellValueType::String,
                                  .raw_value = "INV-" + std::to_string(100000 + r),
                                  .formatted_value = "INV-" + std::to_string(100000 + r)});
    sr.cells.push_back(OfficeCell{.row = r, .col = 2, .ref = CellAddress::Format(r, 2), .type = CellValueType::String,
                                  .raw_value = "ACC-" + std::to_string(1000 + (r % 250)),
                                  .formatted_value = "ACC-" + std::to_string(1000 + (r % 250))});
    const std::string& dept = depts[r % 5];
    sr.cells.push_back(OfficeCell{.row = r, .col = 3, .ref = CellAddress::Format(r, 3), .type = CellValueType::String,
                                  .raw_value = dept, .formatted_value = dept});
    const double amt = 1250.0 + static_cast<double>((r * 37) % 9800);
    const std::string amt_s = std::to_string(static_cast<int>(amt));
    sr.cells.push_back(OfficeCell{.row = r, .col = 4, .ref = CellAddress::Format(r, 4), .type = CellValueType::Number,
                                  .raw_value = amt_s, .formatted_value = "$" + amt_s, .numeric_value = amt,
                                  .number_format = "$#,##0"});
    const std::string q = "Q" + std::to_string(1 + (r % 4));
    sr.cells.push_back(OfficeCell{.row = r, .col = 5, .ref = CellAddress::Format(r, 5), .type = CellValueType::String,
                                  .raw_value = q, .formatted_value = q});
    const std::string& st = statuses[r % 3];
    sr.cells.push_back(OfficeCell{.row = r, .col = 6, .ref = CellAddress::Format(r, 6), .type = CellValueType::String,
                                  .raw_value = st, .formatted_value = st});
    big.rows.push_back(std::move(sr));
  }

  wb.RecalculateFormulas();

  // ---- Sheet 5: Live Materialized PivotTable Analysis ----
  OfficeController tmp;
  tmp.Load(std::move(doc));
  PivotTable pt;
  pt.name = "DeptQuarterPivot";
  pt.source_sheet_index = big_idx;
  pt.source_range = "A1:F1001";
  pt.target_row = 2;
  pt.target_col = 1;
  pt.row_fields = {res.GetString(app::strings::demo_sheet_col_dept)};
  pt.col_fields = {res.GetString(app::strings::demo_sheet_col_quarter)};
  pt.value_fields = {PivotValueField{
      .field_name = res.GetString(app::strings::demo_sheet_col_amount),
      .aggregation = PivotAggregation::Sum,
      .display_name = "Sum of Amount"}};
  pt.show_grand_totals = true;
  if (tmp.Spreadsheet().CreatePivotTable(std::move(pt), /*on_new_sheet=*/true).has_value()) {
    tmp.Spreadsheet().RenameActiveSheet(res.GetString(app::strings::demo_sheet_tab_pivot));
    tmp.Spreadsheet().SetActiveSheetTabColor("0F766E");
    tmp.Spreadsheet().SetActiveSheet(0);
  }
  return *tmp.Document();
}

OfficeDocument BuildDemoDeck(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreatePresentation(res.GetString(app::strings::demo_deck_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_deck_creator);

  auto& pres = *doc.AsPresentation();
  pres.theme = SlideTheme::OfficeBlue;
  pres.master.accent_rgb = "2563EB";
  pres.master.logo_text = "ClearOffice";
  pres.master.footer_text = res.GetString(app::strings::demo_deck_footer);
  pres.master.show_slide_number = true;
  pres.master.layouts = {
      SlideLayoutTemplate{.name = "Hero Cover", .kind = SlideLayout::TitleSlide, .background_rgb = "0F172A"},
      SlideLayoutTemplate{.name = "Title & Content", .kind = SlideLayout::TitleAndContent, .background_rgb = "FFFFFF"},
      SlideLayoutTemplate{.name = "Two Column", .kind = SlideLayout::TwoColumn, .background_rgb = "F8FAFC"},
  };

  auto make_box = [](std::string name, SlideShapeKind sk, double x, double y, double w, double h,
                     std::string text, std::string fill, std::string text_rgb, double font_pt,
                     bool bold = false, ParagraphAlign align = ParagraphAlign::Center,
                     std::string stroke = {}, std::string grad_end = {}, double grad_deg = 135.0) {
    SlideElement el;
    el.kind = SlideElementKind::Shape;
    el.shape_kind = sk;
    el.name = std::move(name);
    el.x_pt = x; el.y_pt = y; el.width_pt = w; el.height_pt = h;
    el.fill_rgb = std::move(fill);
    el.gradient_end_rgb = std::move(grad_end);
    el.gradient_angle_deg = grad_deg;
    el.stroke_rgb = std::move(stroke);
    el.text_rgb = std::move(text_rgb);
    el.font_size_pt = font_pt;
    el.align = align;
    el.has_shadow = !el.fill_rgb.empty();
    if (!text.empty()) {
      el.paragraphs.push_back(OfficeParagraph{
          .runs = {OfficeRun{.text = std::move(text), .bold = bold}},
          .align = align});
    }
    return el;
  };

  // ---- Slide 1: Hero Cover with Angled Gradient Backdrop & Badge ----
  auto& s1 = pres.slides[0];
  s1.background_rgb = "0F172A";
  s1.elements.clear();
  {
    SlideElement bg_panel = make_box("CoverBackdrop", SlideShapeKind::Rectangle, 0.0, 0.0, 960.0, 540.0,
                                     {}, "0F172A", "FFFFFF", 14.0, false, ParagraphAlign::Left, {}, "1E3A8A", 135.0);
    bg_panel.has_shadow = false;
    s1.elements.push_back(std::move(bg_panel));
    s1.elements.push_back(make_box("AccentStripe", SlideShapeKind::Rectangle, 64.0, 118.0, 6.0, 260.0,
                                   {}, "38BDF8", "FFFFFF", 12.0, false, ParagraphAlign::Left, {}, "2563EB", 90.0));
    s1.elements.push_back(make_box("EditionBadge", SlideShapeKind::RoundedRect, 88.0, 118.0, 224.0, 32.0,
                                   res.GetString(app::strings::demo_deck_badge),
                                   "1D4ED8", "E0F2FE", 11.5, true, ParagraphAlign::Center, "60A5FA"));
    SlideElement title;
    title.kind = SlideElementKind::Title;
    title.name = "HeroTitle";
    title.x_pt = 88.0; title.y_pt = 166.0; title.width_pt = 760.0; title.height_pt = 74.0;
    title.font_size_pt = 42.0;
    title.text_rgb = "FFFFFF";
    title.paragraphs.push_back(OfficeParagraph{
        .runs = {OfficeRun{.text = res.GetString(app::strings::demo_deck_title), .bold = true, .color_rgb = "FFFFFF"}}});
    s1.elements.push_back(std::move(title));
    SlideElement sub;
    sub.kind = SlideElementKind::Subtitle;
    sub.name = "HeroSubtitle";
    sub.x_pt = 88.0; sub.y_pt = 252.0; sub.width_pt = 660.0; sub.height_pt = 96.0;
    sub.font_size_pt = 18.5;
    sub.text_rgb = "CBD5E1";
    sub.paragraphs.push_back(OfficeParagraph{
        .runs = {OfficeRun{.text = res.GetString(app::strings::demo_deck_slide1_body), .color_rgb = "CBD5E1"}}});
    s1.elements.push_back(std::move(sub));
    s1.elements.push_back(make_box("DecoOrb", SlideShapeKind::Ellipse, 790.0, 290.0, 120.0, 120.0,
                                   "C++20", "2563EB", "FFFFFF", 20.0, true, ParagraphAlign::Center,
                                   "93C5FD", "06B6D4", 45.0));
    s1.elements.push_back(make_box("CoverMetrics", SlideShapeKind::RoundedRect, 88.0, 424.0, 784.0, 52.0,
                                   "6 Platforms   ·   Zero GPL / AGPL   ·   120+ Excel Formulas   ·   MicroTeX & HarfBuzz PDF   ·   60 FPS Native",
                                   "1E293B", "E2E8F0", 12.5, true, ParagraphAlign::Center, "334155"));
  }
  doc.SetSlideNotes(0, res.GetString(app::strings::demo_deck_slide1_notes));

  // Build Slides 2..10 via temporary controller so SmartArt & Snapping Connectors compute exact geometry
  OfficeController tmp;
  tmp.Load(std::move(doc));
  auto ppt = tmp.Presentation();

  // ---- Slide 2 (NEW): Keynote Agenda & 4 Strategic Pillars ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_agenda_title),
               res.GetString(app::strings::demo_deck_agenda_sub));
  ppt.SetTransition(SlideTransitionEffect::Fade);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_agenda_notes));
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& s_ag = p->slides.back();
    s_ag.background_rgb = "FFFFFF";
    struct Pillar { const char* num; const char* body; const char* fill; const char* stroke; };
    const Pillar pillars[4] = {
        {"01", "Native C++20 Core\n60 fps Skia/Metal views\nConstant-memory streaming", "EFF6FF", "2B579A"},
        {"02", "Strict OOXML Fidelity\nDOCX · XLSX · PPTX\nLossless round-trip save", "ECFDF5", "217346"},
        {"03", "Enterprise Security\nECMA-376 Agile AES-256\nPDF 1.7 V=5 R=6 Crypto", "FFF7ED", "B7472A"},
        {"04", "AI & RAG Ready\nStructured Markdown/JSON\nHeading-aware LLM chunks", "F5F3FF", "6D28D9"},
    };
    for (int i = 0; i < 4; ++i) {
      const double px = 56.0 + static_cast<double>(i) * 216.0;
      s_ag.elements.push_back(make_box("PillarBadge" + std::to_string(i + 1), SlideShapeKind::RoundedRect,
                                       px, 186.0, 52.0, 32.0, pillars[i].num, pillars[i].stroke, "FFFFFF",
                                       13.0, true, ParagraphAlign::Center, pillars[i].stroke));
      s_ag.elements.push_back(make_box("PillarCard" + std::to_string(i + 1), SlideShapeKind::RoundedRect,
                                       px, 228.0, 200.0, 178.0, pillars[i].body, pillars[i].fill, "1E293B",
                                       13.5, false, ParagraphAlign::Left, pillars[i].stroke));
    }
    s_ag.elements.push_back(make_box("AgendaBar", SlideShapeKind::RoundedRect, 56.0, 428.0, 848.0, 48.0,
                                     "v2.6 Release Scope: Full Desktop + Mobile + WebAssembly Office Suite with Zero Commercial Licensing Risk",
                                     "1E3A5F", "FFFFFF", 13.0, true, ParagraphAlign::Center, "1E3A5F"));
  }

  // ---- Slide 3: Editable SmartArt Process Pipeline + Click-Step Animations ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_slide2_title),
               res.GetString(app::strings::demo_deck_slide2_sub));
  ppt.SetTransition(SlideTransitionEffect::Fade);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_slide2_notes));
  if (auto sa_idx = ppt.AddSmartArt(SmartArtLayout::Process,
                                    {"1. OOXML / CFBF", "2. Core Model & DAG",
                                     "3. MicroTeX & HarfBuzz", "4. 6-Platform Views"})) {
    ppt.SetElementBounds(*sa_idx, {60.0, 178.0, 840.0, 170.0});
    ppt.SelectElement(*sa_idx);
    ppt.SetSelectedElementAnimation(EntranceAnimation::Fade);
  }
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& s2 = p->slides.back();
    SlideElement notes_card = make_box("EngineHighlights", SlideShapeKind::RoundedRect, 60.0, 372.0, 840.0, 114.0,
                                       res.GetString(app::strings::demo_deck_slide2_body),
                                       "F1F5F9", "1E293B", 13.0, false, ParagraphAlign::Left, "CBD5E1");
    notes_card.entrance_animation = EntranceAnimation::FlyIn;
    notes_card.animation_trigger = AnimationTrigger::AfterPrevious;
    s2.elements.push_back(std::move(notes_card));
  }

  // ---- Slide 4: Morph Stage 1 (KPI Cards using PowerPoint "!!" naming) ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_slide3_title),
               res.GetString(app::strings::demo_deck_slide3_sub));
  ppt.SetTransition(SlideTransitionEffect::Push);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_slide3_notes));
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& s3 = p->slides.back();
    s3.background_rgb = "F8FAFC";
    s3.elements.push_back(make_box("!!kpi_1", SlideShapeKind::RoundedRect, 72.0, 210.0, 248.0, 170.0,
                                   "6 Platforms\nmacOS · Win · Linux · Mobile · WASM",
                                   "1E3A5F", "FFFFFF", 16.0, true, ParagraphAlign::Center, "1E3A5F", "2B579A", 135.0));
    s3.elements.push_back(make_box("!!kpi_2", SlideShapeKind::RoundedRect, 356.0, 210.0, 248.0, 170.0,
                                   "0 GPL / AGPL\n100% Commercial Friendly",
                                   "1B5E3A", "FFFFFF", 16.0, true, ParagraphAlign::Center, "1B5E3A", "217346", 135.0));
    s3.elements.push_back(make_box("!!kpi_3", SlideShapeKind::RoundedRect, 640.0, 210.0, 248.0, 170.0,
                                   "100,000+ Rows\nConstant-Memory Streaming",
                                   "9A3412", "FFFFFF", 16.0, true, ParagraphAlign::Center, "9A3412", "C2410C", 135.0));
    s3.elements.push_back(make_box("!!orb", SlideShapeKind::Ellipse, 444.0, 416.0, 72.0, 72.0,
                                   "60fps", "334155", "FFFFFF", 14.0, true, ParagraphAlign::Center, "475569"));
  }

  // ---- Slide 5: Morph Stage 2 (Smooth Morph from Slide 4 + Dual-Axis Combo Chart) ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_slide4_title), "");
  ppt.SetTransition(SlideTransitionEffect::Morph);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_slide4_notes));
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& s4 = p->slides.back();
    s4.background_rgb = "FFFFFF";
    if (s4.elements.size() > 1) s4.elements.resize(1);
    s4.elements.push_back(make_box("!!kpi_1", SlideShapeKind::RoundedRect, 56.0, 134.0, 220.0, 84.0,
                                   "6 Platforms  ·  Native",
                                   "1E3A5F", "FFFFFF", 13.5, true, ParagraphAlign::Center, "1E3A5F", "2B579A", 90.0));
    s4.elements.push_back(make_box("!!kpi_2", SlideShapeKind::RoundedRect, 56.0, 236.0, 220.0, 84.0,
                                   "0 GPL  ·  Enterprise Safe",
                                   "1B5E3A", "FFFFFF", 13.5, true, ParagraphAlign::Center, "1B5E3A", "217346", 90.0));
    s4.elements.push_back(make_box("!!kpi_3", SlideShapeKind::RoundedRect, 56.0, 338.0, 220.0, 84.0,
                                   "100k+ Rows  ·  Live DAG",
                                   "9A3412", "FFFFFF", 13.5, true, ParagraphAlign::Center, "9A3412", "C2410C", 90.0));
    s4.elements.push_back(make_box("!!orb", SlideShapeKind::Ellipse, 130.0, 440.0, 56.0, 56.0,
                                   "60fps", "334155", "FFFFFF", 12.0, true, ParagraphAlign::Center, "475569"));

    OfficeChart ch;
    ch.kind = ChartKind::Combo;
    ch.title = res.GetString(app::strings::demo_word_chart_title);
    ch.categories = {"Q1", "Q2", "Q3", "Q4"};
    ch.series_name = "Throughput (docs/s)";
    ch.values = {420.0, 680.0, 940.0, 1280.0};
    ch.accent_rgb = "2563EB";
    ch.primary_axis_title = "docs/s";
    ch.secondary_axis_title = "P99 (ms)";
    ch.show_data_labels = true;
    ch.show_trendline = true;
    ch.show_legend = true;
    ch.extra_series.push_back(ChartSeries{
        .name = "P99 Latency (ms)",
        .values = {18.5, 14.2, 9.8, 6.4},
        .color_rgb = "EA580C",
        .kind_override = ChartKind::Line,
        .secondary_axis = true});
    SlideElement cel;
    cel.kind = SlideElementKind::Chart;
    cel.name = "PerfComboChart";
    cel.x_pt = 304.0; cel.y_pt = 132.0; cel.width_pt = 600.0; cel.height_pt = 340.0;
    cel.chart = std::move(ch);
    s4.elements.push_back(std::move(cel));
  }

  // ---- Slide 6 (NEW): Three-App Suite Deep Dive ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_deep_title),
               res.GetString(app::strings::demo_deck_deep_sub));
  ppt.SetTransition(SlideTransitionEffect::Fade);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_deep_notes));
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& sd = p->slides.back();
    sd.background_rgb = "F8FAFC";
    struct AppCol { const char* hdr; const char* bullets; const char* accent; const char* tint; };
    const AppCol cols[3] = {
        {"Word  (DOCX)", "• Live A4 / Letter pagination\n• Centimeter horizontal & vertical rulers\n• Native MicroTeX 2D equations\n• SDT controls, TOC, footnotes & endnotes\n• Tracked changes & threaded comments", "2B579A", "FFFFFF"},
        {"Spreadsheets  (XLSX)", "• 100k+ virtualized 60fps grid\n• 120+ formulas + LET / LAMBDA / XLOOKUP\n• Dynamic array spill & live PivotTables\n• Sparklines, DataBars, ColorScales & CF\n• AutoFilter, Freeze Panes & Formula Tracer", "217346", "FFFFFF"},
        {"Presentation  (PPTX)", "• 16:9 stage with slide master themes\n• PowerPoint !! Morph smooth transitions\n• Editable SmartArt & snapping connectors\n• Embedded charts, tables & cross-slide audio\n• Presenter View & click-step animations", "B7472A", "FFFFFF"},
    };
    for (int i = 0; i < 3; ++i) {
      const double cx = 56.0 + static_cast<double>(i) * 292.0;
      sd.elements.push_back(make_box("AppHdr" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     cx, 180.0, 272.0, 44.0, cols[i].hdr, cols[i].accent, "FFFFFF",
                                     15.0, true, ParagraphAlign::Center, cols[i].accent));
      sd.elements.push_back(make_box("AppBody" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     cx, 232.0, 272.0, 240.0, cols[i].bullets, cols[i].tint, "1E293B",
                                     12.5, false, ParagraphAlign::Left, "CBD5E1"));
    }
  }

  // ---- Slide 7: Live Snapping Connectors + Styled Comparison Table ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_slide5_title),
               res.GetString(app::strings::demo_deck_slide5_sub));
  ppt.SetTransition(SlideTransitionEffect::Wipe);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_slide5_notes));
  std::size_t n1 = 0, n2 = 0, n3 = 0;
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& s5 = p->slides.back();
    n1 = s5.elements.size();
    s5.elements.push_back(make_box("NodePackage", SlideShapeKind::RoundedRect, 64.0, 186.0, 260.0, 68.0,
                                   "OPC / ZIP / Agile AES-256",
                                   "E8EEF7", "1F3864", 13.5, true, ParagraphAlign::Center, "2B579A"));
    n2 = s5.elements.size();
    s5.elements.push_back(make_box("NodeModel", SlideShapeKind::RoundedRect, 64.0, 294.0, 260.0, 68.0,
                                   "Unified Model + Formula DAG",
                                   "E8F2EC", "1B5E3A", 13.5, true, ParagraphAlign::Center, "217346"));
    n3 = s5.elements.size();
    s5.elements.push_back(make_box("NodeRender", SlideShapeKind::RoundedRect, 64.0, 402.0, 260.0, 68.0,
                                   "60fps Views + HarfBuzz PDF",
                                   "FDF0EB", "9A3412", 13.5, true, ParagraphAlign::Center, "B7472A"));

    OfficeTable ptbl;
    OfficeTableRow th{.is_header_row = true};
    auto pcell = [](std::string txt, bool bold, std::string bg, std::string fg) {
      return OfficeTableCell{
          .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(txt), .bold = bold, .color_rgb = std::move(fg)}}}},
          .background_rgb = std::move(bg)};
    };
    th.cells = {pcell("Capability", true, "2F5496", "FFFFFF"),
                pcell("DOCX", true, "2F5496", "FFFFFF"),
                pcell("XLSX", true, "2F5496", "FFFFFF"),
                pcell("PPTX", true, "2F5496", "FFFFFF")};
    ptbl.rows.push_back(std::move(th));
    auto add_tr = [&](const char* cap, const char* a, const char* b, const char* c, const char* bg) {
      OfficeTableRow r;
      r.cells = {pcell(cap, true, bg, "1E293B"), pcell(a, false, bg, "334155"),
                 pcell(b, false, bg, "334155"), pcell(c, false, bg, "334155")};
      ptbl.rows.push_back(std::move(r));
    };
    add_tr("Round-Trip Save", "Full", "Full", "Full", "FFFFFF");
    add_tr("Vector PDF + CJK", "HarfBuzz", "HarfBuzz", "HarfBuzz", "F8FAFC");
    add_tr("Agile Encryption", "AES-256", "AES-256", "AES-256", "FFFFFF");
    add_tr("Live Charts", "Combo/Radar", "Combo/Spark", "Combo/Donut", "F8FAFC");
    add_tr("AI / RAG Export", "MD / JSON", "MD / JSON", "MD / JSON", "FFFFFF");
    add_tr("Dark / EyeCare UI", "Full Theme", "Full Theme", "Full Theme", "F8FAFC");
    SlideElement tel;
    tel.kind = SlideElementKind::Table;
    tel.name = "CapabilityTable";
    tel.x_pt = 380.0; tel.y_pt = 186.0; tel.width_pt = 520.0; tel.height_pt = 284.0;
    tel.table = std::move(ptbl);
    s5.elements.push_back(std::move(tel));
  }
  ppt.ConnectElements(n1, n2, 2, 0);
  ppt.ConnectElements(n2, n3, 2, 0);

  // ---- Slide 8 (NEW): Security, Encryption & Zero-GPL Compliance ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_sec_title),
               res.GetString(app::strings::demo_deck_sec_sub));
  ppt.SetTransition(SlideTransitionEffect::Fade);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_sec_notes));
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& ss = p->slides.back();
    ss.background_rgb = "FFFFFF";
    ss.elements.push_back(make_box("SecCard1", SlideShapeKind::RoundedRect, 56.0, 182.0, 270.0, 118.0,
                                   "ECMA-376 Agile Crypto\nAES-256-CBC · SHA-512 (100k)\nHMAC-SHA512 DataIntegrity",
                                   "1E3A5F", "FFFFFF", 13.0, true, ParagraphAlign::Center, "1E3A5F"));
    ss.elements.push_back(make_box("SecCard2", SlideShapeKind::RoundedRect, 344.0, 182.0, 270.0, 118.0,
                                   "PDF 1.7 V=5 R=6\nAES-256 Encryption\nmbedTLS CTR-DRBG CSPRNG",
                                   "1B5E3A", "FFFFFF", 13.0, true, ParagraphAlign::Center, "1B5E3A"));
    ss.elements.push_back(make_box("SecCard3", SlideShapeKind::RoundedRect, 632.0, 182.0, 270.0, 118.0,
                                   "100% Zero-GPL Stack\nMIT / Apache-2.0 / BSD / Zlib\nSafe for Closed-Source Apps",
                                   "9A3412", "FFFFFF", 13.0, true, ParagraphAlign::Center, "9A3412"));
    ss.elements.push_back(make_box("SecBanner", SlideShapeKind::RoundedRect, 56.0, 326.0, 846.0, 146.0,
                                   "Verified Security & Portability Controls:\n"
                                   "• Constant-time HMAC verification rejects tampered CFBF EncryptedPackage payloads before parsing\n"
                                   "• Worksheet & workbook password protection with ECMA-376 SHA-512 spin-count hashing\n"
                                   "• Zero subprocesses, zero LibreOffice/JVM runtime, zero network exfiltration — 100% offline capable",
                                   "F8FAFC", "1E293B", 13.0, false, ParagraphAlign::Left, "CBD5E1"));
  }

  // ---- Slide 9: Doughnut + Radar Charts + Cross-Slide Audio + Review Comment ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_slide6_title), "");
  ppt.SetTransition(SlideTransitionEffect::Zoom);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_slide6_notes));
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& s6 = p->slides.back();
    if (s6.elements.size() > 1) s6.elements.resize(1);

    OfficeChart donut;
    donut.kind = ChartKind::Doughnut;
    donut.title = "Suite Test Coverage";
    donut.categories = {"Word", "Excel", "PPT", "PDF & Crypto"};
    donut.values = {32.0, 34.0, 22.0, 12.0};
    donut.accent_rgb = "2563EB";
    donut.show_data_labels = true;
    donut.show_legend = true;
    SlideElement d_el;
    d_el.kind = SlideElementKind::Chart;
    d_el.name = "CoverageDonut";
    d_el.x_pt = 56.0; d_el.y_pt = 132.0; d_el.width_pt = 400.0; d_el.height_pt = 320.0;
    d_el.chart = std::move(donut);
    s6.elements.push_back(std::move(d_el));

    OfficeChart radar;
    radar.kind = ChartKind::Radar;
    radar.title = "Enterprise Readiness Radar";
    radar.categories = {"Word", "Excel", "PPT", "PDF", "Crypto", "Perf"};
    radar.series_name = "v2.6";
    radar.values = {95.0, 96.0, 94.0, 95.0, 98.0, 97.0};
    radar.accent_rgb = "0F766E";
    radar.show_data_labels = true;
    radar.show_legend = false;
    SlideElement r_el;
    r_el.kind = SlideElementKind::Chart;
    r_el.name = "ReadinessRadar";
    r_el.x_pt = 488.0; r_el.y_pt = 132.0; r_el.width_pt = 416.0; r_el.height_pt = 320.0;
    r_el.chart = std::move(radar);
    s6.elements.push_back(std::move(r_el));

    OfficeAudio bg_audio;
    bg_audio.title = "Keynote Ambient Track";
    bg_audio.duration_text = "02:30";
    bg_audio.loop = true;
    bg_audio.play_across_slides = true;
    SlideElement a_el;
    a_el.kind = SlideElementKind::Audio;
    a_el.name = "KeynoteAudio";
    a_el.x_pt = 760.0; a_el.y_pt = 458.0; a_el.width_pt = 144.0; a_el.height_pt = 36.0;
    a_el.audio = std::move(bg_audio);
    s6.elements.push_back(std::move(a_el));

    s6.comments.push_back(OfficeComment{
        .id = "1",
        .author = res.GetString(app::strings::demo_word_comment_author),
        .text = "Ready for customer keynote — Morph transition (Slide 4 -> 5) and live charts verified."});
  }

  // ---- Slide 10 (NEW): 2026-2027 Product Roadmap & Closing CTA ----
  ppt.AddSlide(res.GetString(app::strings::demo_deck_road_title),
               res.GetString(app::strings::demo_deck_road_sub));
  ppt.SetTransition(SlideTransitionEffect::Fade);
  ppt.EditActiveSlideNotes(res.GetString(app::strings::demo_deck_road_notes));
  {
    auto* p = const_cast<Presentation*>(tmp.Document()->AsPresentation());
    auto& sr = p->slides.back();
    sr.background_rgb = "0F172A";
    if (!sr.elements.empty()) sr.elements[0].text_rgb = "FFFFFF";
    if (sr.elements.size() > 1) sr.elements[1].text_rgb = "CBD5E1";
    struct Milestone { const char* q; const char* body; const char* col; };
    const Milestone ms[4] = {
        {"Q2 2026  ·  DONE", "v2.5 Core Engine\nHarfBuzz · MicroTeX\nAgile AES-256 Crypto", "217346"},
        {"Q3 2026  ·  DONE", "v2.6 Suite Polish\nMorph · PivotTables\nOffice/WPS UI Parity", "2B579A"},
        {"Q4 2026  ·  NEXT", "v2.7 Enterprise SDK\nFormulas 200+ · VBA AST\nDigital Signatures", "D97706"},
        {"Q1 2027  ·  PLAN", "v3.0 Collaboration\nCRDT Live Co-Editing\nCloud Plugin Ecosystem", "7C3AED"},
    };
    for (int i = 0; i < 4; ++i) {
      const double mx = 56.0 + static_cast<double>(i) * 216.0;
      sr.elements.push_back(make_box("RoadHdr" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     mx, 194.0, 200.0, 36.0, ms[i].q, ms[i].col, "FFFFFF",
                                     12.0, true, ParagraphAlign::Center, ms[i].col));
      sr.elements.push_back(make_box("RoadBody" + std::to_string(i), SlideShapeKind::RoundedRect,
                                     mx, 238.0, 200.0, 152.0, ms[i].body, "1E293B", "E2E8F0",
                                     13.0, false, ParagraphAlign::Left, "334155"));
    }
    sr.elements.push_back(make_box("ClosingCTA", SlideShapeKind::RoundedRect, 56.0, 418.0, 848.0, 56.0,
                                   "Thank You  —  Explore Spec.docx · Financials.xlsx · Roadmap.pptx Live in ClearOffice",
                                   "2563EB", "FFFFFF", 14.5, true, ParagraphAlign::Center, "3B82F6", "1D4ED8", 90.0));
  }

  ppt.SetActiveSlide(0);
  return *tmp.Document();
}

const std::vector<std::string> kOfficeExtensions{"docx", "docm", "xlsx", "xlsm", "pptx", "pptm", "csv", "tsv", "md", "markdown"};

File RecoveryDraftFileForFormat(DocumentFormat fmt) {
  std::error_code ec;
  const char* ext = (fmt == DocumentFormat::Xlsx) ? "xlsx" : (fmt == DocumentFormat::Pptx ? "pptx" : "docx");
  auto p = std::filesystem::temp_directory_path(ec) / (std::string("clear_office_recovery.") + ext);
  return File(p.string());
}

std::optional<std::pair<DocumentFormat, File>> FindExistingRecoveryDraft() {
  for (const DocumentFormat f : {DocumentFormat::Docx, DocumentFormat::Xlsx, DocumentFormat::Pptx}) {
    File draft = RecoveryDraftFileForFormat(f);
    if (OfficeController::HasRecoveryDraft(draft)) return std::make_pair(f, std::move(draft));
  }
  return std::nullopt;
}

struct ShellPalette {
  Color accent;
  Color chrome_bg;
  Color active_tab_bg;
  Color inactive_tab_bg;
  Color shell_bg;
  Color surface;
  Color border;
  Color ink;
  Color ink_secondary;
  Color ink_muted;
  Color chip_active_bg;
  Color chip_active_border;
};

ShellPalette ResolveShellPalette(OfficeThemeMode mode, DocumentFormat fmt) {
  const Color accent = (fmt == DocumentFormat::Xlsx)
                           ? Color::Rgb(33, 115, 70)
                           : (fmt == DocumentFormat::Pptx ? Color::Rgb(210, 71, 38)
                                                          : Color::Rgb(43, 87, 154));
  if (mode == OfficeThemeMode::Dark) {
    return ShellPalette{
        .accent = (fmt == DocumentFormat::Xlsx)
                      ? Color::Rgb(52, 211, 153)
                      : (fmt == DocumentFormat::Pptx ? Color::Rgb(251, 146, 60) : Color::Rgb(96, 165, 250)),
        .chrome_bg = Color::Rgb(26, 32, 44),
        .active_tab_bg = Color::Rgb(42, 51, 68),
        .inactive_tab_bg = Color::Rgb(20, 25, 34),
        .shell_bg = Color::Rgb(17, 22, 31),
        .surface = Color::Rgb(34, 41, 55),
        .border = Color::Rgb(54, 64, 84),
        .ink = Color::Rgb(236, 241, 248),
        .ink_secondary = Color::Rgb(176, 188, 206),
        .ink_muted = Color::Rgb(132, 145, 166),
        .chip_active_bg = Color::Rgb(45, 55, 72),
        .chip_active_border = Color::Rgb(74, 89, 114),
    };
  }
  if (mode == OfficeThemeMode::EyeCare) {
    return ShellPalette{
        .accent = accent,
        .chrome_bg = Color::Rgb(216, 232, 218),
        .active_tab_bg = Color::Rgb(243, 249, 242),
        .inactive_tab_bg = Color::Rgb(201, 221, 204),
        .shell_bg = Color::Rgb(224, 236, 225),
        .surface = Color::Rgb(243, 249, 242),
        .border = Color::Rgb(178, 200, 181),
        .ink = Color::Rgb(28, 44, 32),
        .ink_secondary = Color::Rgb(62, 84, 68),
        .ink_muted = Color::Rgb(102, 124, 108),
        .chip_active_bg = Color::Rgb(243, 249, 242),
        .chip_active_border = Color::Rgb(166, 192, 170),
    };
  }
  return ShellPalette{
      .accent = accent,
      .chrome_bg = (fmt == DocumentFormat::Xlsx)
                       ? Color::Rgb(238, 244, 240)
                       : (fmt == DocumentFormat::Pptx ? Color::Rgb(247, 240, 238) : Color::Rgb(239, 243, 249)),
      .active_tab_bg = Color::White(),
      .inactive_tab_bg = (fmt == DocumentFormat::Xlsx)
                             ? Color::Rgb(224, 234, 228)
                             : (fmt == DocumentFormat::Pptx ? Color::Rgb(237, 226, 223) : Color::Rgb(225, 232, 241)),
      .shell_bg = Color::Rgb(234, 237, 242),
      .surface = Color::White(),
      .border = Color::Rgb(203, 210, 219),
      .ink = Color::Rgb(28, 33, 41),
      .ink_secondary = Color::Rgb(74, 83, 94),
      .ink_muted = Color::Rgb(124, 134, 148),
      .chip_active_bg = Color::White(),
      .chip_active_border = Color::Rgb(203, 210, 219),
  };
}

struct DocumentTab {
  OfficeController controller;
  std::optional<File> source;

  bool operator==(const DocumentTab&) const = default;
};

using DocumentTabs = std::vector<DocumentTab>;

struct OpenQueue {
  std::deque<FileReference> files;
  State<bool> pending{false};
  std::optional<WindowHandle> window;

  void Add(FileReference file) {
    files.push_back(std::move(file));
    pending = true;
  }
};

std::string ExtensionFromMimeType(std::string_view mime) {
  const auto semi = mime.find(';');
  if (semi != std::string_view::npos) mime = mime.substr(0, semi);
  while (!mime.empty() && std::isspace(static_cast<unsigned char>(mime.front()))) mime.remove_prefix(1);
  while (!mime.empty() && std::isspace(static_cast<unsigned char>(mime.back()))) mime.remove_suffix(1);
  std::string lower(mime);
  std::ranges::transform(lower, lower.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  if (lower == "application/vnd.openxmlformats-officedocument.wordprocessingml.document") return "docx";
  if (lower == "application/vnd.ms-word.document.macroenabled.12") return "docm";
  if (lower == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") return "xlsx";
  if (lower == "application/vnd.ms-excel.sheet.macroenabled.12") return "xlsm";
  if (lower == "application/vnd.openxmlformats-officedocument.presentationml.presentation") return "pptx";
  if (lower == "application/vnd.ms-powerpoint.presentation.macroenabled.12") return "pptm";
  if (lower == "text/csv" || lower == "text/comma-separated-values" || lower == "application/csv") return "csv";
  if (lower == "text/tab-separated-values") return "tsv";
  if (lower == "text/markdown" || lower == "text/x-markdown") return "md";
  return {};
}

std::string ResolveOfficeExtension(const FileReference& file) {
  const auto name = file.Name();
  if (const auto dot = name.rfind('.'); dot != std::string::npos && dot + 1 < name.size()) {
    std::string ext = name.substr(dot + 1);
    std::ranges::transform(ext, ext.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    if (std::ranges::find(kOfficeExtensions, ext) != kOfficeExtensions.end()) return ext;
  }
  if (const auto mime = file.ContentType(); mime && !mime->empty()) {
    return ExtensionFromMimeType(*mime);
  }
  return {};
}

bool IsOfficeFile(const FileReference& file) {
  if (file.Type() != FileType::File) return false;
  return !ResolveOfficeExtension(file).empty();
}

void InstallFileActivation(ApplicationContext& context) {
  auto queue = std::make_shared<OpenQueue>();
  context.Provide(queue);
  auto activate = [queue](const ApplicationActivation& activation) {
    const auto* opened = std::get_if<FileActivation>(&activation);
    if (!opened) return;
    const auto previous_size = queue->files.size();
    for (const auto& file : opened->files) {
      if (IsOfficeFile(file)) queue->Add(file);
    }
    if (queue->files.size() != previous_size && queue->window) queue->window->Activate();
  };
  const auto& startup = UseApplication().StartupActivation();
  if (startup) activate(*startup);
  context.OnActivation(activate);
}

StringResource OfficeErrorText(OfficeErrorCode code) {
  switch (code) {
    case OfficeErrorCode::InvalidArgument: return app::strings::error_argument;
    case OfficeErrorCode::FileNotFound: return app::strings::error_missing;
    case OfficeErrorCode::IoError: return app::strings::error_io;
    case OfficeErrorCode::InvalidArchive: return app::strings::error_archive;
    case OfficeErrorCode::UnsupportedCompression: return app::strings::error_compression;
    case OfficeErrorCode::EncryptedDocument: return app::strings::error_encrypted;
    case OfficeErrorCode::LegacyBinaryFormat: return app::strings::error_legacy;
    case OfficeErrorCode::UnsupportedFormat: return app::strings::error_format;
    case OfficeErrorCode::InvalidXml: return app::strings::error_xml;
    case OfficeErrorCode::MissingRequiredPart: return app::strings::error_part;
    case OfficeErrorCode::LimitExceeded: return app::strings::error_limit;
    case OfficeErrorCode::SerializationError: return app::strings::error_serialize;
  }
  return app::strings::error_io;
}

struct StatusToast {
  StringResource label;
  std::optional<StringVariant> first, second;
  bool operator==(const StatusToast&) const = default;
};

std::string UseStatusText(const std::optional<StatusToast>& toast) {
  if (!toast) return {};
  if (!toast->first) return UseString(toast->label);
  const auto first = UseString(*toast->first);
  if (!toast->second) return UseString(toast->label, first);
  return UseString(toast->label, first, UseString(*toast->second));
}

StatusToast PrintFailure(print::PrintErrorCode code) {
  using print::PrintErrorCode;
  const auto failed = app::strings::toast_print_failed;
  switch (code) {
    case PrintErrorCode::Unsupported: return {failed, app::strings::error_print_unsupported};
    case PrintErrorCode::Unavailable: return {app::strings::toast_print_unavailable};
    case PrintErrorCode::Busy: return {failed, app::strings::error_print_busy};
    case PrintErrorCode::InvalidSettings: return {failed, app::strings::error_print_settings};
    case PrintErrorCode::InvalidPageRange: return {failed, app::strings::error_print_range};
    case PrintErrorCode::ReadFailed: return {failed, app::strings::error_print_read};
    case PrintErrorCode::UnsupportedFormat: return {failed, app::strings::error_format};
    case PrintErrorCode::InvalidDocument: return {failed, app::strings::error_print_document};
    case PrintErrorCode::RenderFailed: return {failed, app::strings::error_print_render};
    case PrintErrorCode::Cancelled: return {app::strings::toast_print_cancelled};
    case PrintErrorCode::PlatformFailure: return {failed, app::strings::error_print_system};
  }
  return {failed, app::strings::error_print_system};
}

struct PendingUnlock {
  FileReference file;
  std::optional<File> source;
  std::string name;
  bool wrong_password = false;

  bool operator==(const PendingUnlock& other) const {
    return name == other.name && wrong_password == other.wrong_password && source == other.source;
  }
};

Task<void> OpenPendingFiles(std::shared_ptr<OpenQueue> queue, OfficeController session_anchor,
                            State<DocumentTabs> tabs,
                            State<std::size_t> active_tab, State<std::optional<StatusToast>> status,
                            State<std::optional<PendingUnlock>> pending_unlock) {
  std::optional<StatusToast> first_error;
  while (!queue->files.empty()) {
    FileReference file = std::move(queue->files.front());
    queue->files.pop_front();
    const auto source = file.AsFile();
    const std::string name = file.Name();
    if (source) {
      const DocumentTabs& list = tabs;
      const auto existing = std::ranges::find(list, source, &DocumentTab::source);
      if (existing != list.end()) {
        active_tab = static_cast<std::size_t>(existing - list.begin());
        status = StatusToast{app::strings::toast_opened, name};
        continue;
      }
    }

    status = StatusToast{app::strings::toast_opening, name};
    const std::string lower_ext = ResolveOfficeExtension(file);
    OfficeResult<OfficeDocument> loaded = OfficeResult<OfficeDocument>::Failure(
        {OfficeErrorCode::UnsupportedFormat, "Unsupported format", {}, std::nullopt});
    if (lower_ext == "csv" || lower_ext == "tsv") {
      loaded = co_await OfficeDocument::OpenCsvAsync(file);
    } else if (lower_ext == "md" || lower_ext == "markdown") {
      auto raw = co_await file.ReadBytesAsync();
      if (!raw.Succeeded()) {
        loaded = OfficeResult<OfficeDocument>::Failure(
            {OfficeErrorCode::IoError, raw.Error().message, {}, raw.Error()});
      } else {
        std::string stem = name;
        if (const auto dot = stem.find_last_of('.'); dot != std::string::npos) stem = stem.substr(0, dot);
        const std::string_view sv(reinterpret_cast<const char*>(raw.Value().data()), raw.Value().size());
        loaded = OfficeDocument::CreateWordFromMarkdown(sv, MarkdownImportOptions{.title = std::move(stem)});
      }
    } else {
      loaded = co_await OfficeDocument::OpenAsync(file);
    }
    if (!loaded.Succeeded()) {
      if (loaded.Error().code == OfficeErrorCode::EncryptedDocument) {
        pending_unlock = PendingUnlock{std::move(file), source, name, false};
        status = std::optional<StatusToast>{};
        break;
      }
      if (!first_error) {
        first_error = StatusToast{app::strings::toast_open_failed, name, OfficeErrorText(loaded.Error().code)};
      }
      continue;
    }

    OfficeController controller = session_anchor.CreateSession();
    controller.Load(std::move(loaded.Value()), name);
    const std::string rec_path = source ? source->Path() : name;
    controller.RecordRecentDocument(name, rec_path, controller.Format());
    tabs.Update([&](DocumentTabs& list) {
      for (const auto& t : list) t.controller.RecordRecentDocument(name, rec_path, controller.Format());
      list.push_back({std::move(controller), source});
    });
    active_tab = tabs->size() - 1;
    status = StatusToast{app::strings::toast_opened, name};
  }
  if (first_error) status = std::move(first_error);
  queue->pending = !queue->files.empty();
}

ImageResource BadgeForFormat(DocumentFormat fmt) {
  if (fmt == DocumentFormat::Xlsx) return app::images::doc_sheet;
  if (fmt == DocumentFormat::Pptx) return app::images::doc_slide;
  return app::images::doc_word;
}

View TitleActionChip(ImageResource icon, StringVariant label, bool active, const ShellPalette& pal,
                     std::function<void()> on_click) {
  const Color fg = active ? pal.accent : pal.ink_secondary;
  return Row {
    Image(std::move(icon))
        .Fit(ImageFit::Contain)
        .Tint(fg)
        .With(Frame{.width = 13.5F, .height = 13.5F}),
    Text(std::move(label)).Style(TextStyle{
        Font::System(11.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
        fg}),
  }.With(
      Frame{.height = 24.0F},
      Spacing(5.0F),
      Padding(EdgeInsets::Symmetric(7.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.chip_active_bg : Color::Transparent()),
      Border(active ? pal.chip_active_border : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

constexpr float kTitleTabHeight = 31.0F;
constexpr float kTitleTabGap = 4.0F;
constexpr float kDocumentTabWidth = 192.0F;
constexpr float kOpenButtonWidth = 28.0F;

View TitleTab(ImageResource icon, StringVariant title, bool active, bool dirty, const ShellPalette& pal,
              std::function<void()> on_click = {}, std::function<void()> on_close = {}) {
  Views items;
  items.Add(Image(std::move(icon))
                .Fit(ImageFit::Contain)
                .With(Frame{.width = 16.0F, .height = 16.0F}));
  items.Add(Text(std::move(title))
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{
                    Font::System(12.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                    active ? pal.ink : pal.ink_secondary})
                .With(Grow(on_click ? 1.0F : 0.0F)));
  if (dirty) {
    items.Add(Row {}.With(
        Frame{.width = 6.0F, .height = 6.0F},
        Background(pal.accent),
        CornerRadius(3.0F)));
  }
  if (on_close) {
    items.Add(
        Row {
          Text("×").Style(TextStyle{Font::System(12.0F), pal.ink_muted}),
        }.With(
            Frame{.width = 18.0F, .height = 18.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick(std::move(on_close)));
  }

  View tab = Row { std::move(items) }.With(
      Frame{.height = kTitleTabHeight},
      Spacing(6.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.active_tab_bg : pal.inactive_tab_bg),
      CornerRadius(6.0F));
  if (!on_click) return tab;
  return std::move(tab)
      .With(Frame{.width = kDocumentTabWidth}, PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

ThemeDefinition MakeAppPopupTheme() {
  PopupStyle style = PopupStyle::Default();
  style.motion = PresentationMotion{
      .initial_scale = 0.94F,
      .slide_distance = 6.0F,
      .enter = TweenSpec{.duration = 0.17, .easing = Easing::EaseOut},
      .exit = TweenSpec{.duration = 0.13, .easing = Easing::EaseIn},
  };
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

ThemeDefinition MakeAppDrawerTheme(const ShellPalette& pal) {
  DrawerStyle style = DrawerStyle::Default();
  style.background = pal.surface;
  style.scrim = Color::Rgb(15, 23, 42, 0.40F);
  style.preferred_width = 292.0F;
  style.minimum_width = 248.0F;
  style.minimum_content_width = 10000.0F;
  style.modal_content_reveal = 48.0F;
  style.corner_radius = 16.0F;
  style.motion = DrawerMotion{
      .open = TweenSpec{.duration = 0.28, .easing = Easing::EaseOut},
      .close = TweenSpec{.duration = 0.20, .easing = Easing::EaseIn},
  };
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

Indication AppTouchRipple(const ShellPalette& pal) {
  return Indication{
      .hover = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.05F}},
      .press = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.10F}},
      .ripple = RippleEffect{.color = Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.14F}},
  };
}

[[huxerui::composable]]
View CompactTopActionsBar(OfficeController current, std::string cur_doc_name, ShellPalette pal,
                          DocumentTabs tabs_snap, std::size_t safe_idx, State<std::size_t> active_tab,
                          State<bool> show_search, State<bool> show_word_outline, State<bool> show_inspector,
                          std::function<void(std::size_t)> request_close_tab,
                          std::function<void(DocumentFormat)> create_blank_tab,
                          std::function<void()> open_file_in_new_tab,
                          std::function<void()> save_as_current,
                          std::function<void()> export_pdf_current,
                          std::function<void()> print_current,
                          std::string lbl_new_word, std::string lbl_new_sheet,
                          std::string lbl_new_slide, std::string lbl_open_file,
                          std::string lbl_save_as, std::string lbl_print,
                          std::string lbl_outline, std::string lbl_inspector) {
  auto popup = UsePopup();
  auto doc_switcher_anchor = UseViewHandle();
  auto more_anchor = UseViewHandle();
  auto scene = UseSceneTransition();
  const DocumentFormat fmt = current.Format();
  const bool can_undo = current.CanUndo();
  const bool can_redo = current.CanRedo();

  auto icon_btn = [&](std::string key, ImageResource icon, bool active, bool enabled, std::function<void()> on_tap,
                      std::optional<ViewHandle> anchor = std::nullopt) {
    const Color fg = !enabled ? Color{pal.ink_secondary.red, pal.ink_secondary.green, pal.ink_secondary.blue, 0.30F}
                              : (active ? pal.accent : pal.ink_secondary);
    View btn = Row {
      Image(std::move(icon)).Fit(ImageFit::Contain).Tint(fg).With(Frame{.width = 18.0F, .height = 18.0F}),
    }.Key(std::move(key))
        .With(
            Frame{.width = 36.0F, .height = 36.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(active ? pal.chip_active_bg : Color::Transparent()),
            CornerRadius(10.0F),
            AppTouchRipple(pal),
            PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default));
    if (anchor.has_value()) {
      btn = std::move(btn).With(*anchor);
    }
    if (enabled && on_tap) {
      btn = std::move(btn).OnClick(std::move(on_tap));
    }
    return btn;
  };

  auto show_file_and_more_menu = [popup, more_anchor, scene, pal, current, fmt, show_word_outline, show_inspector,
                                  create_blank_tab, open_file_in_new_tab, save_as_current, export_pdf_current,
                                  print_current, lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file,
                                  lbl_save_as, lbl_print, lbl_outline, lbl_inspector] {
    popup.Show(
        more_anchor,
        [scene, pal, current, fmt, show_word_outline, show_inspector, create_blank_tab, open_file_in_new_tab,
         save_as_current, export_pdf_current, print_current, lbl_new_word, lbl_new_sheet, lbl_new_slide,
         lbl_open_file, lbl_save_as, lbl_print, lbl_outline, lbl_inspector](PopupContext ctx) -> View {
          auto row_item = [&](ImageResource icon, std::string text, std::function<void()> act, bool tint_icon = true) {
            Image img = Image(std::move(icon)).Fit(ImageFit::Contain);
            if (tint_icon) {
              img = std::move(img).Tint(pal.ink_secondary);
            }
            return Row {
              std::move(img).With(Frame{.width = tint_icon ? 17.0F : 19.0F, .height = tint_icon ? 17.0F : 19.0F}),
              Text(std::move(text)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
                  .Style(TextStyle{Font::System(13.0F), pal.ink}).With(Grow()),
            }.With(
                Frame{.height = 40.0F},
                Spacing(10.0F),
                Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                CrossAlign(CrossAxisAlignment::Center),
                CornerRadius(8.0F),
                AppTouchRipple(pal),
                PointerCursor(PointerCursorKind::Hand))
                .OnClick([ctx, fn = std::move(act)] {
                  ctx.Dismiss();
                  fn();
                });
          };
          Views items;
          items.Add(row_item(app::images::file_open, lbl_open_file, open_file_in_new_tab, true));
          items.Add(row_item(app::images::file_save, lbl_save_as, save_as_current, true));
          items.Add(row_item(app::images::file_save, "PDF", export_pdf_current, true));
          items.Add(row_item(app::images::print, lbl_print, print_current, true));
          items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
          if (fmt == DocumentFormat::Docx) {
            items.Add(row_item(app::images::outline, lbl_outline, [show_word_outline] { show_word_outline = true; }, true));
          }
          items.Add(row_item(app::images::inspector, lbl_inspector, [show_inspector] { show_inspector = true; }, true));
          if (fmt == DocumentFormat::Pptx) {
            items.Add(row_item(app::images::doc_slide, "Present", [current, scene] {
              scene.Run(TransitionSpec{ScaleFadeTransition{.incoming_scale = 0.96F}, TweenSpec{.duration = 0.22}},
                        [current] { current.Presentation().SetPresenting(true); });
            }, false));
          }
          items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
          items.Add(row_item(app::images::doc_word, lbl_new_word, [create_blank_tab] { create_blank_tab(DocumentFormat::Docx); }, false));
          items.Add(row_item(app::images::doc_sheet, lbl_new_sheet, [create_blank_tab] { create_blank_tab(DocumentFormat::Xlsx); }, false));
          items.Add(row_item(app::images::doc_slide, lbl_new_slide, [create_blank_tab] { create_blank_tab(DocumentFormat::Pptx); }, false));
          return ScrollView(Column { std::move(items) }.With(
                                Spacing(2.0F),
                                Padding(6.0F),
                                CrossAlign(CrossAxisAlignment::Stretch)))
              .Key("clear.mobile.more_popup")
              .With(
                  PreventFocusChange{},
                  Frame{.width = 236.0F, .max_height = 380.0F},
                  Background(pal.surface),
                  Border(pal.border, 1.0F),
                  CornerRadius(12.0F),
                  Shadow{.color = Color::Rgb(15, 23, 42, 0.20F), .blur_radius = 20.0F},
                  ScrollBar());
        },
        PopupOptions{
            .placement = {AnchorSide::Below, AnchorAlignment::End},
            .gap = 6.0F,
            .viewport_margin = 8.0F,
            .dismiss_on_outside_press = true,
            .dismiss_on_cancel = true,
        });
  };

  return Row {
    Row {
      Image(BadgeForFormat(fmt)).Fit(ImageFit::Contain).With(Frame{.width = 20.0F, .height = 20.0F}),
      Text(std::move(cur_doc_name))
          .LineLimit(1)
          .Overflow(TextOverflow::Ellipsis)
          .Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Grow()),
      Text("▾").Style(TextStyle{Font::System(12.0F), pal.ink_muted}),
    }.Key("clear.mobile.doc_switcher")
        .With(
            doc_switcher_anchor,
            Grow(),
            Frame{.height = 38.0F},
            Spacing(7.0F),
            Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
            CornerRadius(10.0F),
            CrossAlign(CrossAxisAlignment::Center),
            AppTouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
        .OnClick([popup, doc_switcher_anchor, scene, pal, tabs_snap = std::move(tabs_snap), safe_idx, active_tab,
                  request_close_tab = std::move(request_close_tab),
                  create_blank_tab = std::move(create_blank_tab),
                  open_file_in_new_tab = std::move(open_file_in_new_tab),
                  lbl_new_word = std::move(lbl_new_word), lbl_new_sheet = std::move(lbl_new_sheet),
                  lbl_new_slide = std::move(lbl_new_slide), lbl_open_file = std::move(lbl_open_file)] {
          popup.Show(
              doc_switcher_anchor,
              [scene, pal, tabs_snap, safe_idx, active_tab, request_close_tab, create_blank_tab,
               open_file_in_new_tab, lbl_new_word, lbl_new_sheet, lbl_new_slide,
               lbl_open_file](PopupContext ctx) -> View {
                Views items;
                for (std::size_t ti = 0; ti < tabs_snap.size(); ++ti) {
                  const OfficeController& tc = tabs_snap[ti].controller;
                  const bool is_cur = (ti == safe_idx);
                  Views row_items;
                  row_items.Add(Image(BadgeForFormat(tc.Format())).Fit(ImageFit::Contain).With(Frame{.width = 18.0F, .height = 18.0F}));
                  row_items.Add(Text(tc.DisplayName())
                                    .LineLimit(1)
                                    .Overflow(TextOverflow::Ellipsis)
                                    .Style(TextStyle{Font::System(13.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                                                     is_cur ? pal.accent : pal.ink})
                                    .With(Grow()));
                  if (tabs_snap.size() > 1) {
                    row_items.Add(
                        Row {
                          Text("×").Style(TextStyle{Font::System(14.0F), pal.ink_secondary}),
                        }.With(Frame{.width = 28.0F, .height = 28.0F},
                               MainAlign(MainAxisAlignment::Center),
                               CrossAlign(CrossAxisAlignment::Center),
                               CornerRadius(7.0F),
                               AppTouchRipple(pal),
                               PointerCursor(PointerCursorKind::Hand))
                            .OnClick([ctx, request_close_tab, ti] {
                              ctx.Dismiss();
                              request_close_tab(ti);
                            }));
                  }
                  items.Add(
                      Row { std::move(row_items) }.With(
                          Frame{.height = 40.0F},
                          Spacing(10.0F),
                          Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                          Background(is_cur ? pal.chrome_bg : Color::Transparent()),
                          CornerRadius(8.0F),
                          CrossAlign(CrossAxisAlignment::Center),
                          AppTouchRipple(pal),
                          PointerCursor(PointerCursorKind::Hand))
                          .OnClick([ctx, scene, active_tab, ti] {
                            ctx.Dismiss();
                            scene.Run(TransitionSpec{FadeTransition{}, TweenSpec{.duration = 0.18}},
                                      [active_tab, ti] { active_tab = ti; });
                          }));
                }
                items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
                auto action_row = [&](ImageResource icon, std::string text, std::function<void()> act, bool tint_icon = false) {
                  Image img = Image(std::move(icon)).Fit(ImageFit::Contain);
                  if (tint_icon) {
                    img = std::move(img).Tint(pal.ink_secondary);
                  }
                  return Row {
                    std::move(img).With(Frame{.width = tint_icon ? 17.0F : 19.0F, .height = tint_icon ? 17.0F : 19.0F}),
                    Text(std::move(text)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
                        .Style(TextStyle{Font::System(13.0F), pal.ink}).With(Grow()),
                  }.With(
                      Frame{.height = 40.0F},
                      Spacing(10.0F),
                      Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                      CrossAlign(CrossAxisAlignment::Center),
                      CornerRadius(8.0F),
                      AppTouchRipple(pal),
                      PointerCursor(PointerCursorKind::Hand))
                      .OnClick([ctx, fn = std::move(act)] {
                        ctx.Dismiss();
                        fn();
                      });
                };
                items.Add(action_row(app::images::doc_word, lbl_new_word, [create_blank_tab] { create_blank_tab(DocumentFormat::Docx); }, false));
                items.Add(action_row(app::images::doc_sheet, lbl_new_sheet, [create_blank_tab] { create_blank_tab(DocumentFormat::Xlsx); }, false));
                items.Add(action_row(app::images::doc_slide, lbl_new_slide, [create_blank_tab] { create_blank_tab(DocumentFormat::Pptx); }, false));
                items.Add(action_row(app::images::add, lbl_open_file, open_file_in_new_tab, true));
                return ScrollView(Column { std::move(items) }.With(
                                      Spacing(2.0F),
                                      Padding(6.0F),
                                      CrossAlign(CrossAxisAlignment::Stretch)))
                    .Key("clear.mobile.doc_switcher_popup")
                    .With(
                        PreventFocusChange{},
                        Frame{.width = 256.0F, .max_height = 360.0F},
                        Background(pal.surface),
                        Border(pal.border, 1.0F),
                        CornerRadius(12.0F),
                        Shadow{.color = Color::Rgb(15, 23, 42, 0.20F), .blur_radius = 20.0F},
                        ScrollBar());
              },
              PopupOptions{
                  .placement = {AnchorSide::Below, AnchorAlignment::Start},
                  .gap = 6.0F,
                  .viewport_margin = 8.0F,
                  .dismiss_on_outside_press = true,
                  .dismiss_on_cancel = true,
              });
        }),
    icon_btn("clear.mobile.undo", app::images::undo, false, can_undo, [current] { current.Undo(); }),
    icon_btn("clear.mobile.redo", app::images::redo, false, can_redo, [current] { current.Redo(); }),
    icon_btn("clear.mobile.search", app::images::search, show_search, true, [show_search] { show_search = !show_search; }),
    icon_btn("clear.mobile.more", app::images::more, show_inspector, true, show_file_and_more_menu, more_anchor),
  }.With(PreventFocusChange{}, Grow(), Spacing(2.0F), Padding(EdgeInsets{.right = 2.0F}), CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
View ClearOfficeAppRoot() {
  auto session_anchor = UseOfficeController();
  auto doc_tabs = UseState<DocumentTabs>({});
  auto open_queue = UseService<OpenQueue>();
  auto resources = UseService<Resources>();
  auto file_picker = UseService<FilePicker>();
  auto tasks = UseTaskScope();
  auto owner_win = UseWindow();
  const std::string localized_app_name = UseString(app::strings::app_name);
  Lifecycle([owner_win, localized_app_name] {
    if (!localized_app_name.empty()) owner_win.SetTitle(localized_app_name);
  }, owner_win, localized_app_name);
  std::shared_ptr<print::PrintService> print_service;
  try {
    print_service = UseService<print::PrintService>();
  } catch (...) {
  }

  if (doc_tabs->empty() && !open_queue->pending) {
    OfficeController w_ctrl = session_anchor.CreateSession();
    w_ctrl.Load(BuildDemoWordDoc(*resources), resources->GetString(app::strings::tab_word_file));
    OfficeController x_ctrl = session_anchor.CreateSession();
    x_ctrl.Load(BuildDemoWorkbook(*resources), resources->GetString(app::strings::tab_sheet_file));
    OfficeController p_ctrl = session_anchor.CreateSession();
    p_ctrl.Load(BuildDemoDeck(*resources), resources->GetString(app::strings::tab_slide_file));
    doc_tabs = DocumentTabs{{std::move(w_ctrl)}, {std::move(x_ctrl)}, {std::move(p_ctrl)}};
  }

  auto active_tab = UseState<std::size_t>(0);
  auto show_word_outline = UseState(false);
  auto show_inspector = UseState(false);
  auto show_search = UseState(false);
  auto status_toast = UseState(std::optional<StatusToast>{});
  auto pending_unlock = UseState(std::optional<PendingUnlock>{});
  auto unlock_pw = UseState(TextEditingValue::FromText(""));
  auto pending_close_tab = UseState(std::optional<std::size_t>{});
  auto recovery_checked = UseState(false);
  auto recovery_draft = UseState(std::optional<std::pair<DocumentFormat, File>>{});
  auto recovery_tasks = UseState(std::make_shared<std::array<std::optional<TaskHandle>, 4>>());
  auto recovery_gens = UseState(std::make_shared<std::array<std::uint64_t, 4>>());
  auto tab_menu_popup = UsePopup();
  auto add_tab_anchor = UseViewHandle();
  auto toast_handle = UseToast();
  const ViewportClass viewport = UseViewportClass();
  const std::string toast = UseStatusText(status_toast);

  Lifecycle([toast_handle, toast, compact_toast = (viewport != ViewportClass::Expanded)] {
    if (compact_toast && !toast.empty()) {
      toast_handle.Show(toast, ToastOptions{.duration = 2.2});
    }
  }, toast, viewport != ViewportClass::Expanded);

  if (!recovery_checked) {
    recovery_checked = true;
    recovery_draft = FindExistingRecoveryDraft();
  }

  Lifecycle([open_queue, owner_win] {
    open_queue->window = owner_win;
    return [open_queue] { open_queue->window.reset(); };
  }, owner_win);

  Lifecycle([open_queue, tasks, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock] {
    if (open_queue->pending) {
      tasks.Launch(OpenPendingFiles(open_queue, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock));
    }
  }, open_queue->pending);

  const DocumentTabs& tabs_snap = doc_tabs;
  if (tabs_snap.empty()) {
    return Column {
      WindowTitleBar { Text(toast) },
    }.With(Grow(), Background(Color::White()));
  }
  const std::size_t safe_idx = std::min<std::size_t>(active_tab, tabs_snap.size() - 1);
  OfficeController current = tabs_snap[safe_idx].controller;
  const std::optional<File> current_source = tabs_snap[safe_idx].source;
  const DocumentFormat fmt = current.Format();
  const bool presenting = current.Presentation().IsPresenting();
  const OfficeThemeMode theme_mode = current.ThemeMode();
  const ShellPalette pal = ResolveShellPalette(theme_mode, fmt);

  // Debounce auto-recovery draft persistence per format off the UI thread so typing never stalls on disk/ZIP I/O.
  auto schedule_recovery_draft = [tasks, recovery_tasks, recovery_gens](OfficeController ctrl, DocumentFormat doc_fmt) {
    auto handle_arr = static_cast<std::shared_ptr<std::array<std::optional<TaskHandle>, 4>>>(recovery_tasks);
    auto gen_arr = static_cast<std::shared_ptr<std::array<std::uint64_t, 4>>>(recovery_gens);
    if (!handle_arr || !gen_arr) return;
    const std::size_t slot = static_cast<std::size_t>(doc_fmt) < 4 ? static_cast<std::size_t>(doc_fmt) : 0;
    if ((*handle_arr)[slot].has_value()) {
      (*handle_arr)[slot]->Cancel();
      (*handle_arr)[slot].reset();
    }
    const std::uint64_t token = ++((*gen_arr)[slot]);
    (*handle_arr)[slot] = tasks.Launch([ctrl, doc_fmt, gen_arr, slot, token]() -> Task<void> {
      co_await Delay(std::chrono::milliseconds(2000));
      if ((*gen_arr)[slot] != token) co_return;
      if (!ctrl.IsDirty() || ctrl.UndoCount() == 0) co_return;
      if (const OfficeDocument* doc = ctrl.Document()) {
        OfficeDocument snap = *doc;
        WriteOptions opts;
        if (const std::string pw = ctrl.DocumentPassword(); !pw.empty()) opts.password = pw;
        (void)co_await snap.SaveAsync(RecoveryDraftFileForFormat(doc_fmt), opts);
      }
    });
  };

  auto open_file_in_new_tab = [file_picker, tasks, resources, open_queue, status_toast] {
    if (!file_picker || !file_picker->CanOpenFiles()) {
      status_toast = StatusToast{app::strings::toast_picker_unavailable};
      return;
    }
    tasks.Launch([file_picker, resources, open_queue]() -> Task<void> {
      FilePickerFilter filter{
          .name = resources->GetString(app::strings::filter_office_documents),
          .extensions = kOfficeExtensions,
      };
      auto picked = co_await file_picker->OpenFileAsync(filter);
      if (picked) open_queue->Add(std::move(*picked));
    });
  };

  auto create_blank_tab = [session_anchor, resources, doc_tabs, active_tab, theme_mode](DocumentFormat target_fmt) {
    OfficeController next_ctrl = session_anchor.CreateSession();
    if (target_fmt == DocumentFormat::Xlsx) {
      next_ctrl.Load(OfficeDocument::CreateWorkbook(resources->GetString(app::strings::untitled_sheet_title)),
                     resources->GetString(app::strings::untitled_sheet_file));
    } else if (target_fmt == DocumentFormat::Pptx) {
      next_ctrl.Load(OfficeDocument::CreatePresentation(resources->GetString(app::strings::untitled_slide_title)),
                     resources->GetString(app::strings::untitled_slide_file));
    } else {
      next_ctrl.Load(OfficeDocument::CreateWord(resources->GetString(app::strings::untitled_word_title)),
                     resources->GetString(app::strings::untitled_word_file));
    }
    next_ctrl.SetThemeMode(theme_mode);
    doc_tabs.Update([&](DocumentTabs& list) { list.push_back({std::move(next_ctrl)}); });
    active_tab = doc_tabs->size() - 1;
  };

  auto save_as_current = [file_picker, tasks, resources, current, fmt, status_toast, doc_tabs] {
    if (file_picker && file_picker->CanSaveFiles()) {
      tasks.Launch([file_picker, resources, current, fmt, status_toast, doc_tabs]() -> Task<void> {
        const std::string fallback = resources->GetString(app::strings::untitled_word_file);
        const std::string name = current.DisplayName().empty() ? fallback : current.DisplayName();
        const std::string ext = (fmt == DocumentFormat::Xlsx)
                                    ? "xlsx"
                                    : (fmt == DocumentFormat::Pptx ? "pptx" : "docx");
        std::error_code ec;
        auto temp_path = std::filesystem::temp_directory_path(ec) / ("huxerui_office_" + name);
        File temp_file(temp_path.string());
        auto saved = co_await current.SaveAsync(temp_file);
        if (!saved.Succeeded()) {
          status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
          co_return;
        }
        SaveFileOptions opts{
            .suggested_name = name,
            .filter = FilePickerFilter{
                .name = resources->GetString(app::strings::filter_office_document),
                .extensions = {ext},
            },
        };
        const bool exported = co_await file_picker->SaveFileAsync(temp_file, opts);
        if (exported) {
          (void)OfficeController::ClearRecoveryDraft(RecoveryDraftFileForFormat(fmt));
          const DocumentTabs& list = doc_tabs;
          for (const auto& t : list) t.controller.RecordRecentDocument(name, name, fmt);
        }
        status_toast = exported
                           ? StatusToast{app::strings::toast_saved, name}
                           : StatusToast{app::strings::toast_save_cancelled};
      });
    } else {
      auto bytes = current.SaveToBytes();
      if (bytes.Succeeded()) {
        status_toast = StatusToast{app::strings::toast_exported, current.DisplayName(), std::to_string(bytes.Value().size())};
      } else {
        status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(bytes.Error().code)};
      }
    }
  };

  auto save_current = [tasks, current, current_source, fmt, status_toast, doc_tabs, save_as_current] {
    if (current_source.has_value()) {
      const File target = *current_source;
      tasks.Launch([current, target, fmt, status_toast, doc_tabs]() -> Task<void> {
        auto saved = co_await current.SaveAsync(target);
        if (!saved.Succeeded()) {
          status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
          co_return;
        }
        (void)OfficeController::ClearRecoveryDraft(RecoveryDraftFileForFormat(fmt));
        const std::string name = current.DisplayName().empty() ? target.Path() : current.DisplayName();
        const DocumentTabs& list = doc_tabs;
        for (const auto& t : list) t.controller.RecordRecentDocument(name, target.Path(), fmt);
        status_toast = StatusToast{app::strings::toast_saved, name};
      });
      return;
    }
    save_as_current();
  };

  auto close_tab_immediately = [doc_tabs, active_tab](std::size_t idx) {
    DocumentTabs list = doc_tabs;
    if (list.size() <= 1 || idx >= list.size()) return;
    list.erase(list.begin() + static_cast<std::ptrdiff_t>(idx));
    const std::size_t cur = active_tab;
    doc_tabs = std::move(list);
    if (cur >= idx && cur > 0) active_tab = cur - 1;
  };

  auto request_close_tab = [doc_tabs, pending_close_tab, close_tab_immediately](std::size_t idx) {
    const DocumentTabs& list = doc_tabs;
    if (list.size() <= 1 || idx >= list.size()) return;
    if (list[idx].controller.IsDirty()) {
      pending_close_tab = idx;
      return;
    }
    close_tab_immediately(idx);
  };

  auto print_current = [print_service, tasks, owner_win, current, status_toast] {
    if (!print_service) {
      status_toast = StatusToast{app::strings::toast_print_unavailable};
      return;
    }
    status_toast = StatusToast{app::strings::toast_printing};
    tasks.Launch([print_service, owner_win, current, status_toast]() -> Task<void> {
      try {
        auto result = co_await print_service->ShowDialogAsync(
            owner_win, current.BuildPrintableDocument(), current.DefaultPrintOptions());
        if (!result.Succeeded()) {
          status_toast = PrintFailure(result.Error().code);
        } else if (result.Value().outcome == print::SubmissionOutcome::Cancelled) {
          status_toast = StatusToast{app::strings::toast_print_cancelled};
        } else {
          status_toast = StatusToast{app::strings::toast_printed};
        }
      } catch (const std::exception&) {
        status_toast = PrintFailure(print::PrintErrorCode::PlatformFailure);
      }
    });
  };

  auto export_pdf_current = [file_picker, tasks, current, status_toast] {
    std::string base = current.DisplayName().empty() ? std::string("document") : current.DisplayName();
    if (const std::size_t dot = base.find_last_of('.'); dot != std::string::npos) base = base.substr(0, dot);
    const std::string pdf_name = base + ".pdf";
    if (file_picker && file_picker->CanSaveFiles()) {
      tasks.Launch([file_picker, current, status_toast, pdf_name]() -> Task<void> {
        std::error_code ec;
        const auto tmp_path = std::filesystem::temp_directory_path(ec) / ("huxerui_office_pdf_" + pdf_name);
        File tmp_file(tmp_path.string());
        auto res = current.ExportPdf(tmp_file);
        if (!res.Succeeded()) {
          status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(res.Error().code)};
          co_return;
        }
        SaveFileOptions opts{
            .suggested_name = pdf_name,
            .filter = FilePickerFilter{.name = "PDF Document", .extensions = {"pdf"}},
        };
        const bool ok = co_await file_picker->SaveFileAsync(tmp_file, opts);
        status_toast = ok ? StatusToast{app::strings::toast_saved, pdf_name}
                          : StatusToast{app::strings::toast_save_cancelled};
      });
    } else {
      auto bytes = current.ExportPdfToBytes();
      if (bytes.Succeeded()) {
        status_toast = StatusToast{app::strings::toast_exported, pdf_name, std::to_string(bytes.Value().size())};
      } else {
        status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(bytes.Error().code)};
      }
    }
  };

  auto tab_scroll = UseScrollController();
  // Keep manual scrolling independent of selection and layout changes.
  Lifecycle([tab_scroll, safe_idx] {
    const auto metrics = tab_scroll.Metrics();
    if (metrics.viewport_extent <= 0.0F) return;
    const float left = static_cast<float>(safe_idx) * (kDocumentTabWidth + kTitleTabGap);
    const float right = left + kDocumentTabWidth;
    if (left < metrics.offset || metrics.viewport_extent < kDocumentTabWidth) {
      tab_scroll.ScrollTo(left);
    } else if (right > metrics.offset + metrics.viewport_extent) {
      tab_scroll.ScrollTo(right - metrics.viewport_extent);
    }
  }, safe_idx, tab_scroll.ViewportExtent(), tab_scroll.ContentExtent());

  Views tab_strip_items;
  for (std::size_t i = 0; i < tabs_snap.size(); ++i) {
    const OfficeController& tab_ctrl = tabs_snap[i].controller;
    std::function<void()> close;
    if (tabs_snap.size() > 1) {
      close = [request_close_tab, i] { request_close_tab(i); };
    }
    tab_strip_items.Add(
        TitleTab(BadgeForFormat(tab_ctrl.Format()), tab_ctrl.DisplayName(), i == safe_idx, tab_ctrl.IsDirty(), pal,
                 [active_tab, i] { active_tab = i; }, std::move(close))
            .Key(i));
  }

  const std::string lbl_new_word = UseString(app::strings::menu_tab_new_word);
  const std::string lbl_new_sheet = UseString(app::strings::menu_tab_new_sheet);
  const std::string lbl_new_slide = UseString(app::strings::menu_tab_new_slide);
  const std::string lbl_open_file = UseString(app::strings::menu_tab_open_file);

  View open_button = Row {
    Image(app::images::add)
        .Fit(ImageFit::Contain)
        .Tint(pal.ink_secondary)
        .With(Frame{.width = 14.0F, .height = 14.0F}),
  }.With(
      Frame{.width = kOpenButtonWidth, .height = kTitleTabHeight},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      CornerRadius(6.0F),
      PointerCursor(PointerCursorKind::Hand),
      add_tab_anchor)
      .OnClick([tab_menu_popup, add_tab_anchor, pal, create_blank_tab, open_file_in_new_tab,
                lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file] {
        tab_menu_popup.Show(
            add_tab_anchor,
            [pal, create_blank_tab, open_file_in_new_tab,
             lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file](PopupContext ctx) -> View {
              auto menu_item = [&](ImageResource icon, std::string text, std::function<void()> action, bool tint_icon = false) {
                Image img = Image(std::move(icon)).Fit(ImageFit::Contain);
                if (tint_icon) {
                  img = std::move(img).Tint(pal.ink_secondary);
                }
                return Row {
                  std::move(img).With(Frame{.width = 15.0F, .height = 15.0F}),
                  Text(std::move(text)).Style(TextStyle{Font::System(12.0F), pal.ink}).With(Grow()),
                }.With(
                    Spacing(8.0F),
                    Padding(EdgeInsets::Symmetric(10.0F, 7.0F)),
                    CrossAlign(CrossAxisAlignment::Center),
                    CornerRadius(5.0F),
                    PointerCursor(PointerCursorKind::Hand))
                    .OnClick([ctx, act = std::move(action)] {
                      ctx.Dismiss();
                      act();
                    });
              };
              return Column {
                menu_item(app::images::doc_word, lbl_new_word, [create_blank_tab] { create_blank_tab(DocumentFormat::Docx); }, false),
                menu_item(app::images::doc_sheet, lbl_new_sheet, [create_blank_tab] { create_blank_tab(DocumentFormat::Xlsx); }, false),
                menu_item(app::images::doc_slide, lbl_new_slide, [create_blank_tab] { create_blank_tab(DocumentFormat::Pptx); }, false),
                Row {}.With(Frame{.height = 1.0F}, Background(pal.border)),
                menu_item(app::images::add, lbl_open_file, open_file_in_new_tab, true),
              }.With(
                  Frame{.width = 216.0F},
                  Spacing(2.0F),
                  Padding(6.0F),
                  Background(pal.surface),
                  Border(pal.border, 1.0F),
                  CornerRadius(8.0F),
                  Shadow{.color = Color::Rgb(15, 23, 42, 0.18F), .blur_radius = 16.0F},
                  CrossAlign(CrossAxisAlignment::Stretch));
            },
            PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
      });

  const float strip_width = static_cast<float>(tabs_snap.size()) * (kDocumentTabWidth + kTitleTabGap) + kOpenButtonWidth;
  Views title_items;
  if (viewport == ViewportClass::Compact) {
    const std::string cur_doc_name = current.DisplayName().empty()
                                         ? UseString(app::strings::app_name)
                                         : current.DisplayName();
    title_items.Add(
        CompactTopActionsBar(current, cur_doc_name, pal, tabs_snap, safe_idx, active_tab, show_search,
                             show_word_outline, show_inspector, request_close_tab, create_blank_tab,
                             open_file_in_new_tab, save_as_current, export_pdf_current, print_current,
                             lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file,
                             UseString(app::strings::action_save_as), UseString(app::strings::action_print),
                             UseString(app::strings::action_outline), UseString(app::strings::action_inspector)));
  } else {
    title_items.Add(TitleTab(app::images::office_brand, app::strings::app_name, false, false, pal));
    title_items.Add(
        Column {
          Row {
            ScrollView(Row { std::move(tab_strip_items) }.With(Spacing(kTitleTabGap)))
                .ScrollAxis(Axis::Horizontal)
                .Controller(tab_scroll)
                .With(Grow(), Frame{.height = kTitleTabHeight}),
            std::move(open_button),
          }.With(Frame{.max_width = strip_width}, Spacing(kTitleTabGap)),
        }.With(Grow(), CrossAlign(CrossAxisAlignment::Start)));

    if (!toast.empty() && viewport == ViewportClass::Expanded) {
      title_items.Add(
          Text(toast)
              .Style(TextStyle{Font::System(11.0F), pal.accent})
              .With(Padding(EdgeInsets::Symmetric(8.0F, 2.0F)),
                    Background(pal.surface),
                    Border(pal.border, 1.0F),
                    CornerRadius(4.0F)));
    }

    Views action_chips;
    if (viewport == ViewportClass::Expanded) {
      action_chips.Add(TitleActionChip(app::images::print, app::strings::action_print, false, pal, print_current));
      action_chips.Add(TitleActionChip(app::images::file_save, app::strings::action_save_as, false, pal, save_as_current));
    }
    action_chips.Add(TitleActionChip(app::images::search, app::strings::action_find_replace, show_search, pal,
                                     [show_search] { show_search = !show_search; }));
    if (fmt == DocumentFormat::Docx) {
      action_chips.Add(TitleActionChip(app::images::outline, app::strings::action_outline, show_word_outline, pal,
                                       [show_word_outline] { show_word_outline = !show_word_outline; }));
    }
    action_chips.Add(TitleActionChip(app::images::inspector, app::strings::action_inspector, show_inspector, pal,
                                     [show_inspector] { show_inspector = !show_inspector; }));
    title_items.Add(Row { std::move(action_chips) }.With(Spacing(3.0F), Padding(EdgeInsets{.right = 8.0F})));
  }

  View title_bar = (viewport == ViewportClass::Compact)
      ? View(Column {
          WindowTitleBar { std::move(title_items) }.With(
              Frame{.min_height = 49.0F},
              Padding(EdgeInsets{.right = 6.0F, .left = 8.0F}),
              Spacing(2.0F),
              Background(pal.surface)),
          Column {}.With(Frame{.height = 1.0F}, Background(pal.border)),
        }.With(CrossAlign(CrossAxisAlignment::Stretch)))
      : View(WindowTitleBar { std::move(title_items) }.With(
            Padding(EdgeInsets{.left = 12.0F}),
            Spacing(kTitleTabGap),
            Background(pal.chrome_bg)));

  if (presenting) {
    return Column {
      std::move(title_bar),
      OfficeView(current),
    }.With(
        Grow(),
        Background(Color::Rgb(16, 18, 22)),
        CrossAlign(CrossAxisAlignment::Stretch))
        .On<ViewEvents::BackRequested>([current] { current.Presentation().SetPresenting(false); });
  }

  OfficeRibbonCallbacks ribbon_cbs{
      .on_open = open_file_in_new_tab,
      .on_save_as = save_as_current,
      .on_new_document = create_blank_tab,
      .on_print = print_current,
      .on_export_pdf = export_pdf_current,
  };

  OfficeViewOptions view_opts;
  view_opts.presentation.show_thumbnails = true;
  auto build_doc_view = [&]() -> View {
    return OfficeView(current, view_opts)
        .On<OfficeEvents::DocumentChanged>([schedule_recovery_draft, current, fmt] {
          schedule_recovery_draft(current, fmt);
        });
  };
  View workspace_view = [&]() -> View {
    if (viewport == ViewportClass::Expanded) {
      Views workspace_cols;
      if (show_word_outline && fmt == DocumentFormat::Docx) {
        workspace_cols.Add(WordOutlineView(current));
      }
      workspace_cols.Add(build_doc_view());
      if (show_inspector) {
        workspace_cols.Add(OfficeInspectorView(current));
      }
      return Row { std::move(workspace_cols) }
          .Key("workspace")
          .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
    }
    const bool outline_open = static_cast<bool>(show_word_outline) && fmt == DocumentFormat::Docx;
    const bool inspector_open = show_inspector;
    View start_content = (fmt == DocumentFormat::Docx)
        ? (outline_open
               ? WordOutlineView(current)
               : View(Column {}.Key("drawer.start.idle").With(Frame{.width = 248.0F}, Background(pal.surface))))
        : View{};
    View end_content = inspector_open
        ? OfficeInspectorView(current)
        : View(Column {}.Key("drawer.end.idle").With(Frame{.width = 284.0F}, Background(pal.surface)));
    return Theme {
        MakeAppDrawerTheme(pal),
        DrawerLayout(
            build_doc_view(),
            StartDrawer(std::move(start_content))
                .Open(outline_open)
                .OnOpenChanged([show_word_outline](bool open) { show_word_outline = open; }),
            EndDrawer(std::move(end_content))
                .Open(inspector_open)
                .OnOpenChanged([show_inspector](bool open) { show_inspector = open; }))
            .Key("workspace.drawer")
            .With(Grow()),
    };
  }();

  Views app_rows;
  app_rows.Add(std::move(title_bar).Key("title"));
  if (viewport != ViewportClass::Compact) {
    app_rows.Add(OfficeRibbonView(current, std::move(ribbon_cbs)).Key("ribbon"));
  }

  const std::optional<std::pair<DocumentFormat, File>> rec_snap = recovery_draft;
  if (rec_snap.has_value()) {
    const auto [rec_fmt, rec_file] = *rec_snap;
    const std::string rec_prompt = UseString(app::strings::banner_recovery_prompt);
    const std::string rec_restore = UseString(app::strings::banner_recovery_restore);
    const std::string rec_dismiss = UseString(app::strings::banner_recovery_dismiss);
    app_rows.Add(
        Row {
          Text(rec_prompt).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Medium), pal.ink}).With(Grow()),
          Row {
            Text(rec_restore).Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
          }.With(Padding(EdgeInsets::Symmetric(10.0F, 4.0F)), Background(pal.accent), CornerRadius(4.0F),
                 PointerCursor(PointerCursorKind::Hand))
              .OnClick([session_anchor, doc_tabs, active_tab, recovery_draft, status_toast, theme_mode, rec_fmt, rec_file] {
                const std::string name = (rec_fmt == DocumentFormat::Xlsx)
                                             ? "Recovered.xlsx"
                                             : (rec_fmt == DocumentFormat::Pptx ? "Recovered.pptx" : "Recovered.docx");
                OfficeController next_ctrl = session_anchor.CreateSession();
                auto restored = next_ctrl.RestoreRecoveryDraft(rec_file, name);
                if (restored.Succeeded()) {
                  next_ctrl.SetThemeMode(theme_mode);
                  doc_tabs.Update([&](DocumentTabs& list) { list.push_back({std::move(next_ctrl)}); });
                  active_tab = doc_tabs->size() - 1;
                  status_toast = StatusToast{app::strings::toast_recovered, name};
                }
                (void)OfficeController::ClearRecoveryDraft(rec_file);
                recovery_draft = std::optional<std::pair<DocumentFormat, File>>{};
              }),
          Row {
            Text(rec_dismiss).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}),
          }.With(Padding(EdgeInsets::Symmetric(8.0F, 4.0F)), Background(pal.surface), Border(pal.border, 1.0F),
                 CornerRadius(4.0F), PointerCursor(PointerCursorKind::Hand))
              .OnClick([recovery_draft, rec_file] {
                (void)OfficeController::ClearRecoveryDraft(rec_file);
                recovery_draft = std::optional<std::pair<DocumentFormat, File>>{};
              }),
        }.Key("recovery")
            .With(Spacing(8.0F),
                  Padding(EdgeInsets::Symmetric(14.0F, 6.0F)),
                  CrossAlign(CrossAxisAlignment::Center),
                  Background(pal.chrome_bg),
                  Border(pal.border, 1.0F)));
  }

  if (show_search) {
    app_rows.Add(OfficeSearchBar(current, [show_search] { show_search = false; }).Key("search"));
  }
  app_rows.Add(std::move(workspace_view));
  app_rows.Add(OfficeStatusBar(current).Key("status"));

  const bool search_open_now = show_search;
  const bool outline_open_now = static_cast<bool>(show_word_outline) && fmt == DocumentFormat::Docx;
  const bool inspector_open_now = show_inspector;
  const bool any_back_state = search_open_now || outline_open_now || inspector_open_now ||
                              current.PrintPreviewOpen() || current.BackstageOpen() ||
                              (fmt == DocumentFormat::Xlsx && current.Spreadsheet().IsFormulaReferencePickActive());

  auto handle_shell_back = [current, fmt, owner_win, show_search, show_word_outline, show_inspector]() -> bool {
    if (current.PrintPreviewOpen()) {
      current.SetPrintPreviewOpen(false);
      return true;
    }
    if (current.BackstageOpen()) {
      current.SetBackstageOpen(false);
      return true;
    }
    if (show_search) {
      current.SetSearchQuery("", current.ActiveSearchOptions());
      owner_win.HideKeyboard();
      show_search = false;
      return true;
    }
    if (show_inspector) {
      show_inspector = false;
      return true;
    }
    if (show_word_outline && fmt == DocumentFormat::Docx) {
      show_word_outline = false;
      return true;
    }
    if (fmt == DocumentFormat::Xlsx && current.Spreadsheet().IsFormulaReferencePickActive()) {
      current.Spreadsheet().SetFormulaEditingDraft(false, {});
      owner_win.HideKeyboard();
      return true;
    }
    return false;
  };

  View shell = Column { std::move(app_rows) }.With(
      Grow(),
      Background(pal.shell_bg),
      CrossAlign(CrossAxisAlignment::Stretch),
      FileDropTarget::Accepts(FileDropOptions{.extensions = kOfficeExtensions, .allows_multiple = true}))
      .On<FileDropEvents::Dropped>([open_queue](const std::vector<FileReference>& files, const FileDropEvent&) {
        if (!open_queue || files.empty()) return;
        for (const auto& f : files) {
          if (IsOfficeFile(f)) open_queue->Add(f);
        }
      })
      .On<ViewEvents::KeyIntercept>([open_file_in_new_tab, save_current, save_as_current, print_current,
                                     create_blank_tab, request_close_tab, show_search, handle_shell_back,
                                     current, fmt, safe_idx](const KeyEvent& ev) {
        if (ev.type != KeyEventType::Down) return false;
        if (ev.key == Key::Escape &&
            !ev.modifiers.control && !ev.modifiers.meta && !ev.modifiers.alt) {
          if (handle_shell_back()) return true;
        }
        if (ev.key == Key::F5 && !ev.modifiers.control && !ev.modifiers.meta && !ev.modifiers.alt &&
            fmt == DocumentFormat::Pptx) {
          current.Presentation().SetPresenting(true);
          return true;
        }
        if (!(ev.modifiers.control || ev.modifiers.meta) || ev.modifiers.alt) return false;
        if (ev.key == Key::O) { open_file_in_new_tab(); return true; }
        if (ev.key == Key::S) {
          if (ev.modifiers.shift) save_as_current();
          else save_current();
          return true;
        }
        if (ev.key == Key::P) { print_current(); return true; }
        if (ev.key == Key::F || ev.key == Key::H) { show_search = !show_search; return true; }
        if (ev.key == Key::N) { create_blank_tab(fmt); return true; }
        if (ev.key == Key::W) { request_close_tab(safe_idx); return true; }
        return false;
      });
  if (any_back_state) {
    shell = std::move(shell).On<ViewEvents::BackRequested>([handle_shell_back] { (void)handle_shell_back(); });
  }

  // Unsaved-changes close confirmation dialog
  const std::optional<std::size_t> close_idx_snap = pending_close_tab;
  if (close_idx_snap.has_value() && *close_idx_snap < tabs_snap.size()) {
    const std::size_t target_i = *close_idx_snap;
    const std::string target_name = tabs_snap[target_i].controller.DisplayName();
    const std::string unsaved_title = UseString(app::strings::dlg_unsaved_title);
    const std::string unsaved_desc = UseString(app::strings::dlg_unsaved_desc, target_name);
    const std::string unsaved_save = UseString(app::strings::dlg_unsaved_save);
    const std::string unsaved_discard = UseString(app::strings::dlg_unsaved_discard);
    const std::string unsaved_cancel = UseString(app::strings::dlg_unlock_cancel);

    View confirm_card = Column {
      Text(unsaved_title).Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
      Text(unsaved_desc).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
      Row {
        Spacer(),
        Row {
          Text(unsaved_cancel).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.chrome_bg), Border(pal.border, 1.0F),
               CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_close_tab] { pending_close_tab = std::optional<std::size_t>{}; }),
        Row {
          Text(unsaved_discard).Style(TextStyle{Font::System(12.0F), Color::Rgb(196, 43, 28)}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.surface), Border(pal.border, 1.0F),
               CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_close_tab, close_tab_immediately, target_i] {
              pending_close_tab = std::optional<std::size_t>{};
              close_tab_immediately(target_i);
            }),
        Row {
          Text(unsaved_save).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(Padding(EdgeInsets::Symmetric(16.0F, 6.0F)), Background(pal.accent), CornerRadius(5.0F),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_close_tab, tasks, file_picker, resources, status_toast, close_tab_immediately, target_i,
                      target_ctrl = tabs_snap[target_i].controller, target_src = tabs_snap[target_i].source] {
              pending_close_tab = std::optional<std::size_t>{};
              const DocumentFormat tfmt = target_ctrl.Format();
              if (target_src.has_value()) {
                const File dst = *target_src;
                tasks.Launch([target_ctrl, dst, tfmt, status_toast, close_tab_immediately, target_i]() -> Task<void> {
                  auto res = co_await target_ctrl.SaveAsync(dst);
                  if (res.Succeeded()) {
                    (void)OfficeController::ClearRecoveryDraft(RecoveryDraftFileForFormat(tfmt));
                    status_toast = StatusToast{app::strings::toast_saved, target_ctrl.DisplayName()};
                    close_tab_immediately(target_i);
                  } else {
                    status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(res.Error().code)};
                  }
                });
              } else if (file_picker && file_picker->CanSaveFiles()) {
                tasks.Launch([file_picker, resources, target_ctrl, tfmt, status_toast, close_tab_immediately, target_i]() -> Task<void> {
                  const std::string name = target_ctrl.DisplayName().empty()
                                               ? resources->GetString(app::strings::untitled_word_file)
                                               : target_ctrl.DisplayName();
                  const std::string ext = (tfmt == DocumentFormat::Xlsx)
                                              ? "xlsx"
                                              : (tfmt == DocumentFormat::Pptx ? "pptx" : "docx");
                  std::error_code ec;
                  File temp_file((std::filesystem::temp_directory_path(ec) / ("huxerui_office_" + name)).string());
                  auto saved = co_await target_ctrl.SaveAsync(temp_file);
                  if (!saved.Succeeded()) {
                    status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
                    co_return;
                  }
                  SaveFileOptions opts{
                      .suggested_name = name,
                      .filter = FilePickerFilter{.name = resources->GetString(app::strings::filter_office_document), .extensions = {ext}},
                  };
                  if (co_await file_picker->SaveFileAsync(temp_file, opts)) {
                    (void)OfficeController::ClearRecoveryDraft(RecoveryDraftFileForFormat(tfmt));
                    status_toast = StatusToast{app::strings::toast_saved, name};
                    close_tab_immediately(target_i);
                  }
                });
              } else {
                close_tab_immediately(target_i);
              }
            }),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(
        Frame{.width = 410.0F},
        Spacing(12.0F),
        Padding(20.0F),
        Background(pal.surface),
        Border(pal.border, 1.0F),
        CornerRadius(10.0F),
        Shadow{.color = Color::Rgb(15, 23, 42, 0.28F), .blur_radius = 24.0F},
        CrossAlign(CrossAxisAlignment::Stretch),
        Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
            .Opacity(0.0F, 1.0F)
            .Scale(0.94F, 1.0F));

    return Stack {
      std::move(shell),
      Column { std::move(confirm_card) }.With(
          Grow(),
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(Color::Rgb(15, 23, 42, 0.45F))),
    }.With(Grow())
        .On<ViewEvents::BackRequested>([pending_close_tab] { pending_close_tab = std::optional<std::size_t>{}; });
  }

  const std::optional<PendingUnlock> unlock_snap = pending_unlock;
  if (!unlock_snap.has_value()) return shell;

  const std::string unlock_desc = UseString(app::strings::dlg_unlock_desc, unlock_snap->name);
  const std::string unlock_placeholder = UseString(app::strings::dlg_unlock_placeholder);
  const std::string unlock_title = UseString(app::strings::dlg_unlock_title);
  const std::string unlock_btn = UseString(app::strings::dlg_unlock_btn);
  const std::string unlock_cancel = UseString(app::strings::dlg_unlock_cancel);
  const std::string unlock_wrong = UseString(app::strings::dlg_unlock_wrong);

  auto resume_pending_queue = [tasks, open_queue, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock] {
    if (open_queue && !open_queue->files.empty()) {
      tasks.Launch(OpenPendingFiles(open_queue, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock));
    }
  };

  auto submit_unlock = [tasks, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock, unlock_pw, unlock_snap,
                        resume_pending_queue] {
    const std::string pw = unlock_pw->text;
    if (pw.empty() || !unlock_snap.has_value()) return;
    const PendingUnlock req = *unlock_snap;
    tasks.Launch([session_anchor, doc_tabs, active_tab, status_toast, pending_unlock, unlock_pw, req, pw,
                  resume_pending_queue]() -> Task<void> {
      status_toast = StatusToast{app::strings::toast_opening, req.name};
      ParseOptions opts;
      opts.open.password = pw;
      auto loaded = co_await OfficeDocument::OpenAsync(req.file, opts);
      if (!loaded.Succeeded()) {
        if (loaded.Error().code == OfficeErrorCode::EncryptedDocument) {
          PendingUnlock retry = req;
          retry.wrong_password = true;
          pending_unlock = std::move(retry);
          status_toast = std::optional<StatusToast>{};
        } else {
          pending_unlock = std::optional<PendingUnlock>{};
          unlock_pw = TextEditingValue::FromText("");
          status_toast = StatusToast{app::strings::toast_open_failed, req.name, OfficeErrorText(loaded.Error().code)};
          resume_pending_queue();
        }
        co_return;
      }
      OfficeController controller = session_anchor.CreateSession();
      controller.Load(std::move(loaded.Value()), req.name);
      controller.SetDocumentPassword(pw);
      const std::string rec_path = req.source ? req.source->Path() : req.name;
      controller.RecordRecentDocument(req.name, rec_path, controller.Format());
      doc_tabs.Update([&](DocumentTabs& list) {
        for (const auto& t : list) t.controller.RecordRecentDocument(req.name, rec_path, controller.Format());
        list.push_back({std::move(controller), req.source});
      });
      active_tab = doc_tabs->size() - 1;
      pending_unlock = std::optional<PendingUnlock>{};
      unlock_pw = TextEditingValue::FromText("");
      status_toast = StatusToast{app::strings::toast_opened, req.name};
      resume_pending_queue();
    });
  };

  Views modal_items;
  modal_items.Add(Text(unlock_title)
                      .Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink}));
  modal_items.Add(Text(unlock_desc).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}));
  modal_items.Add(TextField(unlock_pw)
                      .Secure(true)
                      .Placeholder(unlock_placeholder)
                      .OnChanged([unlock_pw](const TextEditingValue& v) { unlock_pw = v; })
                      .OnSubmitted(submit_unlock));
  if (unlock_snap->wrong_password) {
    modal_items.Add(Text(unlock_wrong).Style(TextStyle{Font::System(11.5F), Color::Rgb(196, 43, 28)}));
  }
  modal_items.Add(
      Row {
        Spacer(),
        Row {
          Text(unlock_cancel).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.chrome_bg),
               Border(pal.border, 1.0F), CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_unlock, unlock_pw, resume_pending_queue] {
              pending_unlock = std::optional<PendingUnlock>{};
              unlock_pw = TextEditingValue::FromText("");
              resume_pending_queue();
            }),
        Row {
          Text(unlock_btn).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(Padding(EdgeInsets::Symmetric(16.0F, 6.0F)), Background(pal.accent), CornerRadius(5.0F),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick(submit_unlock),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)));

  View modal_card = Column { std::move(modal_items) }.With(
      Frame{.width = 400.0F},
      Spacing(10.0F),
      Padding(20.0F),
      Background(pal.surface),
      Border(pal.border, 1.0F),
      CornerRadius(10.0F),
      Shadow{.color = Color::Rgb(15, 23, 42, 0.28F), .blur_radius = 24.0F},
      CrossAlign(CrossAxisAlignment::Stretch),
      Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
          .Opacity(0.0F, 1.0F)
          .Scale(0.94F, 1.0F));

  return Stack {
    std::move(shell),
    Column { std::move(modal_card) }.With(
        Grow(),
        MainAlign(MainAxisAlignment::Center),
        CrossAlign(CrossAxisAlignment::Center),
        Background(Color::Rgb(15, 23, 42, 0.45F))),
  }.With(Grow())
      .On<ViewEvents::BackRequested>([pending_unlock, unlock_pw, resume_pending_queue] {
        pending_unlock = std::optional<PendingUnlock>{};
        unlock_pw = TextEditingValue::FromText("");
        resume_pending_queue();
      });
}

} // namespace

View App() {
  return Theme {
      MakeAppPopupTheme(),
      ClearOfficeAppRoot(),
  };
}

const Application application{
    App,
    {
        .window = {
            .title = "ClearOffice",
            .initial_size = {1440.0F, 880.0F},
            .minimum_size = Size{360.0F, 520.0F},
            .chrome_mode = WindowChromeMode::Custom,
            .title_bar_height = 40.0F,
        },
        .show_debug_overlay = false,
        .single_instance = true,
        .application_hooks = {office::Install, InstallFileActivation},
    }
};
