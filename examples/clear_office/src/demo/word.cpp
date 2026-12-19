#include "documents.h"

#include <app_resources.h>

#include <algorithm>
#include <cmath>
#include <string>
#include <utility>

namespace clear_office {

using namespace huxerui;
using namespace huxerui::office;

namespace {

OfficeTableCell HeaderCell(std::string text) {
  return OfficeTableCell{
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(text), .bold = true, .color_rgb = "FFFFFF"}}}},
        .is_header = true,
        .background_rgb = "2F5496",
        .vertical_align = TableVerticalAlign::Center};
}

struct Anchors {
  std::size_t image = 0;
  std::size_t first_equation = 0;
  std::size_t last_equation = 0;
  std::size_t second_note = 0;
  std::size_t third_note = 0;
};

void AddIntroduction(WordDocument& w, const Resources& res) {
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
}

void AddArchitecture(WordDocument& w, const Resources& res, Anchors& anchors) {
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
  anchors.image = w.blocks.size() - 1;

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
}

void AddBenchmarks(WordDocument& w, const Resources& res, Anchors& anchors) {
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
  anchors.first_equation = w.blocks.size() - 1;

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_math_note)},
              OfficeRun{.text = "2", .superscript = true, .footnote_ref_id = "2"},
          },
          .space_after_pt = 6.0}});
  anchors.second_note = w.blocks.size() - 1;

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
  anchors.last_equation = w.blocks.size() - 1;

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
    const std::string brows[5][5] = {
        {res.GetString(app::strings::demo_word_bench_docx), "28 ms", "60 fps", "42 MB", "19 ms"},
        {res.GetString(app::strings::demo_word_bench_xlsx), "115 ms", "60 fps", "64 MB", "82 ms"},
        {res.GetString(app::strings::demo_word_bench_pptx), "41 ms", "60 fps", "55 MB", "34 ms"},
        {res.GetString(app::strings::demo_word_bench_pdf), "—", "—", "38 MB", "62 ms"},
        {res.GetString(app::strings::demo_word_bench_decrypt), "36 ms", "—", "29 MB", "39 ms"},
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
}

void AddCapabilities(WordDocument& w, const Resources& res) {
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
  hdr.cells.push_back(HeaderCell(res.GetString(app::strings::demo_word_col_category)));
  hdr.cells.push_back(HeaderCell(res.GetString(app::strings::demo_word_col_component)));
  hdr.cells.push_back(HeaderCell(res.GetString(app::strings::demo_word_col_module)));
  hdr.cells.push_back(HeaderCell(res.GetString(app::strings::demo_word_col_capabilities)));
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
}

void AddCharts(WordDocument& w, const Resources& res) {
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
  wch.series_name = res.GetString(app::strings::demo_throughput);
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
      .name = res.GetString(app::strings::demo_latency),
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
  mem_ch.categories = {res.GetString(app::strings::demo_rows_10k), res.GetString(app::strings::demo_rows_50k), res.GetString(app::strings::demo_rows_100k), res.GetString(app::strings::demo_rows_250k)};
  mem_ch.series_name = res.GetString(app::strings::demo_word_streaming);
  mem_ch.values = {18.0, 26.0, 34.0, 48.0};
  mem_ch.accent_rgb = "217346";
  mem_ch.show_data_labels = true;
  mem_ch.show_legend = true;
  mem_ch.width_pt = 420.0;
  mem_ch.height_pt = 195.0;
  mem_ch.extra_series.push_back(ChartSeries{
      .name = res.GetString(app::strings::demo_word_dom),
      .values = {92.0, 410.0, 860.0, 2150.0},
      .color_rgb = "B7472A"});
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Chart, .chart = std::move(mem_ch)});
}

void AddSecurity(WordDocument& w, const Resources& res, Anchors& anchors) {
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
  anchors.third_note = w.blocks.size() - 1;
  {
    OfficeTable sec_tbl;
    sec_tbl.border_color_rgb = "D0D7DE";
    sec_tbl.col_widths_pt = {130.0, 210.0, 86.0};
    sec_tbl.cell_margins = TableCellMargins{.left = 6.0, .right = 6.0, .top = 4.0, .bottom = 4.0};
    OfficeTableRow sh{.is_header_row = true};
    sh.cells = {HeaderCell(res.GetString(app::strings::demo_word_sec_col1)),
                HeaderCell(res.GetString(app::strings::demo_word_sec_col2)),
                HeaderCell(res.GetString(app::strings::demo_word_sec_col3))};
    sec_tbl.rows.push_back(std::move(sh));
    const std::string srows[4][3] = {
        {"ECMA-376 Agile Crypto", "AES-256-CBC + SHA-512 (100k iter) + HMAC-SHA512", res.GetString(app::strings::demo_verified)},
        {"ISO 32000-2 PDF Crypto", "PDF 1.7 V=5 R=6 AES-256 + mbedTLS CSPRNG", res.GetString(app::strings::demo_verified)},
        {"OpenType / CJK Shaping", res.GetString(app::strings::demo_word_shaping_detail), res.GetString(app::strings::demo_verified)},
        {res.GetString(app::strings::demo_word_license), res.GetString(app::strings::demo_word_license_types), res.GetString(app::strings::demo_passed)},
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
}

void AddReview(WordDocument& w, const Resources& res) {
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
          .value = res.GetString(app::strings::demo_enterprise),
          .options = {res.GetString(app::strings::demo_enterprise), res.GetString(app::strings::demo_professional), res.GetString(app::strings::demo_standard)}}});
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
}

void AddAppendix(WordDocument& w, const Resources& res, const Anchors& anchors) {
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
      .anchor_block = anchors.second_note});
  w.footnotes.push_back(Footnote{
      .id = "3",
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_fn_3)}}}},
      .anchor_block = anchors.third_note});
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
}

} // namespace

OfficeDocument BuildDemoWordDoc(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreateWord(res.GetString(app::strings::demo_word_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_word_creator);
  doc.Metadata().company = res.GetString(app::strings::demo_word_company);

  auto& w = *doc.AsWord();
  Anchors anchors;
  AddIntroduction(w, res);
  AddArchitecture(w, res, anchors);
  AddBenchmarks(w, res, anchors);
  AddCapabilities(w, res);
  AddCharts(w, res);
  AddSecurity(w, res, anchors);
  AddReview(w, res);
  AddAppendix(w, res, anchors);

  // Insert in reverse order to preserve the block anchors.
  OfficeController tmp;
  tmp.Load(std::move(doc));
  tmp.Word().SelectBlock(anchors.last_equation);
  tmp.Word().InsertEquation(
      R"(\mathcal{C}(\Delta G) = \mathcal{O}\!\left(|V_{\mathrm{dirty}}| + |E_{\mathrm{dirty}}|\log |V_{\mathrm{dirty}}|\right),\quad \int_{-\infty}^{\infty} e^{-x^2}\,dx = \sqrt{\pi})");
  tmp.Word().SelectBlock(anchors.first_equation);
  tmp.Word().InsertEquation(
      R"(R_{\mathrm{eff}} = \frac{1}{N}\sum_{i=1}^{N}\left(1 - \frac{t_i}{T_{\max}}\right)\sqrt{\frac{\mu_i^2 + \sigma_i^2}{2}})");
  tmp.Word().InsertEquation(
      R"(f(x) = \frac{1}{\sigma\sqrt{2\pi}}\,e^{-\frac{(x-\mu)^2}{2\sigma^2}})");
  tmp.Word().SelectBlock(anchors.image);
  tmp.Word().InsertImage(res.GetRawResource(app::raw::architecture_pipeline_png).ReadBytes(), "architecture_pipeline.png",
                         res.GetString(app::strings::demo_word_img_caption));
  tmp.Word().SelectBlock(0);
  tmp.Word().InsertTableOfContents(res.GetString(app::strings::demo_word_toc_title), 2, true);
  OfficeDocument out = *tmp.Document();
  // Re-sync footnote, comment & tracked-change block anchors to final post-TOC/post-insert block indices.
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

} // namespace clear_office
