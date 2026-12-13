#include <huxerui/office/export.h>

#include "internal/comments.h"

#include <nlohmann/json.hpp>

#include <algorithm>
#include <cmath>
#include <cstring>

namespace huxerui::office {

namespace {

using json = nlohmann::json;

std::string EscapeMdCell(std::string_view s) {
  std::string out;
  out.reserve(s.size() + 8);
  for (char c : s) {
    if (c == '|') out.append("\\|");
    else if (c == '\r') continue;
    else if (c == '\n') out.append("<br>");
    else out.push_back(c);
  }
  return out;
}

std::string Trim(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t' || s.front() == '\r' || s.front() == '\n'))
    s.remove_prefix(1);
  while (!s.empty() && (s.back() == ' ' || s.back() == '\t' || s.back() == '\r' || s.back() == '\n'))
    s.remove_suffix(1);
  return std::string(s);
}

std::string RenderRunMd(const OfficeRun& run, bool include_tracked) {
  if (run.is_deletion && !include_tracked) return {};
  std::string c = run.text;
  if (c.empty()) return {};
  if (run.is_deletion) {
    c = "~~" + c + "~~";
  } else {
    if (run.monospace) c = "`" + c + "`";
    else {
      if (run.bold && run.italic) c = "***" + c + "***";
      else if (run.bold) c = "**" + c + "**";
      else if (run.italic) c = "*" + c + "*";
      if (run.strikethrough) c = "~~" + c + "~~";
    }
    if (run.is_insertion && include_tracked) c = "<ins>" + c + "</ins>";
  }
  if (!run.hyperlink.empty()) c = "[" + c + "](" + run.hyperlink + ")";
  return c;
}

std::string RenderParagraphMd(const OfficeParagraph& p,
                              const OfficeDocument* doc,
                              const MarkdownOptions& opts) {
  std::string body;
  if (p.heading_level >= 1 && p.heading_level <= 6) {
    body = p.PlainText(opts.include_tracked_changes);
  } else {
    for (const auto& r : p.runs) body.append(RenderRunMd(r, opts.include_tracked_changes));
  }
  for (const auto& m : p.math_expressions) {
    if (!body.empty() && body.back() != ' ') body.push_back(' ');
    body.append("$").append(m).append("$");
  }
  if (opts.include_image_placeholders && doc) {
    for (const auto& id : p.image_ids) {
      const MediaAsset* asset = doc->FindMedia(id);
      const std::string alt = (asset && !asset->alt_text.empty()) ? asset->alt_text : id;
      const std::string path = asset ? asset->part_path : id;
      if (!body.empty() && body.back() != ' ') body.push_back(' ');
      body.append("![").append(alt).append("](").append(path).append(")");
    }
  }
  if (p.heading_level >= 1 && p.heading_level <= 6) {
    return std::string(p.heading_level, '#') + " " + Trim(body);
  }
  if (p.list.has_value()) {
    const std::string indent(static_cast<std::size_t>(p.list->level) * 2, ' ');
    return indent + (p.list->is_ordered ? "1. " : "- ") + Trim(body);
  }
  return body;
}

std::string RenderTableMd(const OfficeTable& table, bool include_tracked) {
  if (table.rows.empty()) return {};
  const std::size_t cols = table.ColCount();
  if (cols == 0) return {};

  std::vector<std::vector<std::string>> grid;
  for (const auto& row : table.rows) {
    std::vector<std::string> line;
    for (const auto& cell : row.cells) {
      line.push_back(cell.is_merged_continuation ? std::string{}
                                                 : EscapeMdCell(Trim(cell.PlainText(include_tracked))));
      for (std::uint32_t s = 1; s < cell.col_span; ++s) line.emplace_back();
    }
    while (line.size() < cols) line.emplace_back();
    grid.push_back(std::move(line));
  }

  std::string out;
  auto emit = [&](const std::vector<std::string>& r) {
    out.push_back('|');
    for (const auto& cell : r) {
      out.push_back(' ');
      out.append(cell);
      out.append(" |");
    }
    out.push_back('\n');
  };
  emit(grid[0]);
  out.push_back('|');
  for (std::size_t c = 0; c < cols; ++c) out.append(" --- |");
  out.push_back('\n');
  for (std::size_t r = 1; r < grid.size(); ++r) emit(grid[r]);
  return out;
}

std::string FormatCsvRow(const SheetRow& row, const CsvOptions& opts) {
  std::string out;
  std::uint32_t max_c = 0;
  for (const auto& c : row.cells) max_c = std::max(max_c, c.col);
  std::vector<std::string_view> dense(max_c);
  for (const auto& c : row.cells) {
    if (c.col >= 1 && c.col <= max_c) dense[c.col - 1] = c.DisplayText();
  }
  for (std::size_t i = 0; i < dense.size(); ++i) {
    if (i > 0) out.push_back(opts.delimiter);
    const std::string_view val = dense[i];
    bool quote = false;
    for (char ch : val) {
      if (ch == opts.delimiter || ch == '"' || ch == '\n' || ch == '\r') {
        quote = true;
        break;
      }
    }
    if (!quote) {
      out.append(val);
    } else {
      out.push_back('"');
      for (char ch : val) {
        if (ch == '"') out.append("\"\"");
        else out.push_back(ch);
      }
      out.push_back('"');
    }
  }
  out.append(opts.use_crlf ? "\r\n" : "\n");
  return out;
}

std::string_view CellTypeName(CellValueType t) noexcept {
  switch (t) {
    case CellValueType::Empty: return "empty";
    case CellValueType::String: return "string";
    case CellValueType::Number: return "number";
    case CellValueType::Boolean: return "boolean";
    case CellValueType::Date: return "date";
    case CellValueType::Formula: return "formula";
    case CellValueType::Error: return "error";
  }
  return "empty";
}

json ParagraphToJson(const OfficeParagraph& p, bool include_styles) {
  json j = {{"text", p.PlainText()}};
  if (p.heading_level > 0) j["heading_level"] = p.heading_level;
  if (!p.style_id.empty()) j["style"] = p.style_id;
  if (p.list) j["list"] = {{"ordered", p.list->is_ordered}, {"level", p.list->level}};
  if (!p.image_ids.empty()) j["images"] = p.image_ids;
  if (!p.math_expressions.empty()) j["math"] = p.math_expressions;
  if (include_styles && !p.runs.empty()) {
    json runs = json::array();
    for (const auto& r : p.runs) {
      json jr = {{"text", r.text}};
      if (r.bold) jr["bold"] = true;
      if (r.italic) jr["italic"] = true;
      if (!r.hyperlink.empty()) jr["hyperlink"] = r.hyperlink;
      runs.push_back(std::move(jr));
    }
    j["runs"] = std::move(runs);
  }
  return j;
}

json TableToJson(const OfficeTable& t) {
  json rows = json::array();
  for (const auto& r : t.rows) {
    json jr = json::array();
    for (const auto& c : r.cells) {
      json jc = {{"text", c.PlainText()}};
      if (c.row_span > 1) jc["row_span"] = c.row_span;
      if (c.col_span > 1) jc["col_span"] = c.col_span;
      if (c.is_header) jc["header"] = true;
      jr.push_back(std::move(jc));
    }
    rows.push_back(std::move(jr));
  }
  return {{"row_count", t.RowCount()}, {"col_count", t.ColCount()}, {"rows", std::move(rows)}};
}

std::string FormatBreadcrumb(const std::vector<std::string>& path) {
  std::string out;
  for (std::size_t i = 0; i < path.size(); ++i) {
    if (i > 0) out.append(" > ");
    out.append(path[i]);
  }
  return out;
}

std::size_t SafeUtf8SuffixStart(std::string_view text, std::size_t max_bytes) {
  if (text.size() <= max_bytes) return 0;
  std::size_t pos = text.size() - max_bytes;
  while (pos < text.size() && (static_cast<unsigned char>(text[pos]) & 0xC0U) == 0x80U) ++pos;
  return pos;
}

std::string RenderComment(const OfficeComment& comment, bool markdown) {
  std::string text = markdown ? "- **" : "";
  text += comment.author.empty() ? "Reviewer" : comment.author;
  if (markdown) text += "**";
  if (!comment.anchor.empty()) text += " (" + comment.anchor + ")";
  text += ": " + comment.text;
  for (const auto& reply : comment.replies) {
    text += markdown ? "\n  - " : "\n  ";
    text += reply;
  }
  return text;
}

void AppendComments(std::string& out, const std::vector<OfficeComment>& comments, bool markdown) {
  if (comments.empty()) return;
  if (markdown) out += "## Comments\n\n";
  for (const auto& comment : comments) out.append(RenderComment(comment, markdown)).push_back('\n');
  if (markdown) out.push_back('\n');
}

std::vector<OfficeComment> SheetComments(const Worksheet& sheet) {
  std::vector<OfficeComment> comments;
  internal::VisitSheetComments(sheet, [&](std::optional<std::size_t> index, CellPosition pos, const std::string& text) {
    if (index) comments.push_back(sheet.comments[*index]);
    else comments.push_back(OfficeComment{.text = text, .anchor = CellAddress::Format(pos.row, pos.col)});
    return true;
  });
  return comments;
}

std::string PlainTable(const OfficeTable& table, const PlainTextOptions& options) {
  std::string out;
  for (const auto& row : table.rows) {
    std::string line;
    for (std::size_t c = 0; c < row.cells.size(); ++c) {
      if (c > 0) line.append(options.table_cell_separator);
      line.append(row.cells[c].PlainText(options.include_deletions));
    }
    if (!line.empty()) out.append(line).push_back('\n');
  }
  return out;
}

template <class Paragraph, class Table>
void AppendRunningContent(std::string& out, const WordDocument& word, bool footer, bool markdown,
                          Paragraph paragraph, Table table) {
  auto variant = [&](HeaderFooterVariant kind, const std::string& edited) {
    std::string content;
    bool first = true;
    for (const auto& part : word.headers_footers) {
      if (part.is_footer != footer || part.kind != kind) continue;
      // The editable text mirrors the first part of each variant after import.
      if (first && !edited.empty() && edited != part.PlainText()) {
        content.append(edited).push_back('\n');
      } else {
        for (const auto& p : part.paragraphs) content.append(paragraph(p)).push_back('\n');
      }
      for (const auto& t : part.tables) content.append(table(t));
      first = false;
    }
    if (first) content = edited;
    content = Trim(content);
    if (content.empty()) return;
    if (markdown) out += "## ";
    if (kind == HeaderFooterVariant::First) out += "First Page ";
    if (kind == HeaderFooterVariant::Even) out += "Even Page ";
    out += footer ? "Footer" : "Header";
    out += markdown ? "\n\n" : ": ";
    out.append(content).append(markdown ? "\n\n" : "\n");
  };
  variant(HeaderFooterVariant::Default, footer ? word.footer_text : word.header_text);
  variant(HeaderFooterVariant::First, footer ? word.first_page_footer_text : word.first_page_header_text);
  variant(HeaderFooterVariant::Even, footer ? word.even_page_footer_text : word.even_page_header_text);
}

template <class Paragraph>
void AppendNotes(std::string& out, const WordDocument& word, bool markdown, Paragraph paragraph) {
  auto append = [&](const std::vector<Footnote>& notes, std::string_view title) {
    if (notes.empty()) return;
    if (markdown) out += "## ";
    out.append(title).append(markdown ? "\n\n" : "\n");
    for (std::size_t i = 0; i < notes.size(); ++i) {
      const auto& note = notes[i];
      out += markdown ? "- [" : "[";
      out += note.id.empty() ? std::to_string(i + 1) : note.id;
      out += "] ";
      for (std::size_t j = 0; j < note.paragraphs.size(); ++j) {
        if (j) out += "\n  ";
        out.append(paragraph(note.paragraphs[j]));
      }
      out.push_back('\n');
    }
    if (markdown) out.push_back('\n');
  };
  append(word.footnotes, "Footnotes");
  append(word.endnotes, "Endnotes");
}

template <class Emit>
bool EmitComments(const std::vector<OfficeComment>& comments, std::string_view source,
                  std::string_view context, const ChunkOptions& options, std::size_t index, Emit emit) {
  for (std::size_t i = 0; i < comments.size(); ++i) {
    DocumentChunk chunk;
    chunk.index = index++;
    chunk.chunk_id = std::string(source.substr(0, source.find(':'))) + "_chunk_" + std::to_string(chunk.index + 1);
    chunk.source_locator = std::string(source) + "comment=" + std::to_string(i + 1);
    if (!context.empty()) chunk.heading_path.emplace_back(context);
    chunk.heading_path.emplace_back("Comments");
    if (options.include_context_header) {
      const auto path = FormatBreadcrumb(chunk.heading_path);
      chunk.text = "[" + path + "]\n";
      chunk.markdown = "[Context: " + path + "]\n\n";
    }
    chunk.text += RenderComment(comments[i], false);
    chunk.markdown += RenderComment(comments[i], true);
    chunk.char_count = chunk.markdown.size();
    chunk.estimated_tokens = DocumentChunker::EstimateTokens(chunk.markdown);
    if (!emit(std::move(chunk))) return false;
  }
  return true;
}

} // namespace

std::string OfficeExporter::ToMarkdown(const OfficeDocument& doc, MarkdownOptions options) {
  std::string out;
  auto image = [&](const std::string& id, const std::string& caption) {
    if (!options.include_image_placeholders || id.empty()) return;
    const auto* asset = doc.FindMedia(id);
    const auto& alt = !caption.empty() ? caption : asset && !asset->alt_text.empty() ? asset->alt_text : id;
    const auto& path = asset && !asset->part_path.empty() ? asset->part_path : id;
    out.append("![").append(alt).append("](").append(path).append(")\n\n");
  };
  if (options.include_frontmatter) {
    out += "---\nformat: " + std::string(FormatName(doc.Format())) + "\n";
    if (!doc.Metadata().title.empty()) out += "title: \"" + doc.Metadata().title + "\"\n";
    if (!doc.Metadata().creator.empty()) out += "author: \"" + doc.Metadata().creator + "\"\n";
    out += "---\n\n";
  }

  if (const WordDocument* w = doc.AsWord()) {
    auto paragraph = [&](const OfficeParagraph& p) { return RenderParagraphMd(p, &doc, options); };
    auto table = [&](const OfficeTable& t) { return RenderTableMd(t, options.include_tracked_changes); };
    if (options.include_headers_footers) AppendRunningContent(out, *w, false, true, paragraph, table);
    bool prev_list = false;
    for (const auto& blk : w->blocks) {
      if (blk.kind == BlockKind::Paragraph) {
        const std::string line = RenderParagraphMd(blk.paragraph, &doc, options);
        if (!line.empty()) {
          if (prev_list && !blk.paragraph.list) out.push_back('\n');
          out.append(line);
          if (blk.paragraph.list) { out.push_back('\n'); prev_list = true; }
          else { out.append("\n\n"); prev_list = false; }
        }
      } else if (blk.kind == BlockKind::Table) {
        if (prev_list) { out.push_back('\n'); prev_list = false; }
        out.append(RenderTableMd(blk.table, options.include_tracked_changes)).push_back('\n');
      } else if (blk.kind == BlockKind::TextBox) {
        if (prev_list) { out.push_back('\n'); prev_list = false; }
        for (const auto& p : blk.textbox_paragraphs) {
          out.append("> ").append(RenderParagraphMd(p, &doc, options)).push_back('\n');
        }
        out.push_back('\n');
      } else if (blk.kind == BlockKind::PageBreak || blk.kind == BlockKind::HorizontalRule) {
        out.append("---\n\n");
      } else if (blk.kind == BlockKind::Image) {
        image(blk.image_id, blk.image_caption);
      } else if (blk.kind == BlockKind::Video) {
        out.append("[Video: ").append(blk.video.title).append("](").append(blk.video.source_path).append(")\n\n");
      } else if (blk.kind == BlockKind::Chart) {
        out.append("**Chart: ").append(blk.chart.title).append("**\n\n");
      } else if (blk.kind == BlockKind::Toc) {
        out.append("## ").append(blk.toc.title.empty() ? "Table of Contents" : blk.toc.title).append("\n\n");
        for (const auto& e : blk.toc.entries) {
          for (std::uint32_t k = 1; k < e.level; ++k) out.append("  ");
          out.append("- ").append(e.title);
          if (blk.toc.show_page_numbers) out.append(" (p.").append(std::to_string(e.page_number)).push_back(')');
          out.push_back('\n');
        }
        out.push_back('\n');
      }
    }
    if (options.include_footnotes) AppendNotes(out, *w, true, paragraph);
    if (options.include_comments) AppendComments(out, w->comments, true);
    if (options.include_headers_footers) AppendRunningContent(out, *w, true, true, paragraph, table);
  } else if (const Workbook* wb = doc.AsWorkbook()) {
    for (const auto& sheet : wb->sheets) {
      if (sheet.visibility != SheetVisibility::Visible && !options.include_hidden_sheets) continue;
      out.append("## Sheet: ").append(sheet.name).append("\n\n");
      if (options.include_comments) AppendComments(out, SheetComments(sheet), true);
      if (sheet.rows.empty() || !options.max_rows_per_sheet || !options.max_cols_per_sheet) continue;
      const std::size_t cols = std::min<std::size_t>(std::max<std::uint32_t>(1, sheet.max_col), options.max_cols_per_sheet);
      const std::size_t rows = std::min(sheet.rows.size(), options.max_rows_per_sheet);
      auto emit_row = [&](const SheetRow& row) {
        std::vector<std::string> cells(cols);
        for (const auto& c : row.cells) {
          if (c.col >= 1 && c.col <= cols) cells[c.col - 1] = EscapeMdCell(c.DisplayText());
        }
        out.push_back('|');
        for (const auto& v : cells) out.append(" ").append(v).append(" |");
        out.push_back('\n');
      };
      emit_row(sheet.rows[0]);
      out.push_back('|');
      for (std::size_t c = 0; c < cols; ++c) out.append(" --- |");
      out.push_back('\n');
      for (std::size_t r = 1; r < rows; ++r) emit_row(sheet.rows[r]);
      out.push_back('\n');
    }
  } else if (const Presentation* pres = doc.AsPresentation()) {
    for (const auto& slide : pres->slides) {
      if (slide.hidden && !options.include_hidden_slides) continue;
      out.append("## Slide ").append(std::to_string(slide.index));
      if (!slide.title.empty()) out.append(": ").append(Trim(slide.title));
      out.append("\n\n");
      for (const auto& el : slide.elements) {
        if (el.kind == SlideElementKind::Title) continue;
        if (el.kind == SlideElementKind::Picture) image(el.image_id, el.alt_text);
        if (el.kind == SlideElementKind::Table && el.table) {
          out.append(RenderTableMd(*el.table, false)).push_back('\n');
        } else {
          for (const auto& p : el.paragraphs) {
            const std::string line = RenderParagraphMd(p, &doc, options);
            if (!line.empty()) out.append(line).push_back('\n');
          }
          if (!el.paragraphs.empty()) out.push_back('\n');
        }
      }
      if (options.include_comments) AppendComments(out, slide.comments, true);
      if (options.include_speaker_notes && !slide.notes.empty()) {
        out.append("> **Speaker Notes:** ").append(slide.NotesText()).append("\n\n");
      }
    }
  }
  return out;
}

std::string OfficeExporter::ToPlainText(const OfficeDocument& doc, PlainTextOptions options) {
  std::string out;
  auto append_line = [&](std::string_view line) {
    if (line.empty()) return;
    out.append(line).push_back('\n');
  };
  if (const WordDocument* w = doc.AsWord()) {
    auto paragraph = [&](const OfficeParagraph& p) { return p.PlainText(options.include_deletions); };
    auto table = [&](const OfficeTable& t) { return PlainTable(t, options); };
    if (options.include_headers_footers) AppendRunningContent(out, *w, false, false, paragraph, table);
    for (const auto& blk : w->blocks) {
      if (blk.kind == BlockKind::Paragraph) append_line(blk.paragraph.PlainText(options.include_deletions));
      else if (blk.kind == BlockKind::Table) {
        out.append(table(blk.table));
      } else if (blk.kind == BlockKind::TextBox) {
        for (const auto& p : blk.textbox_paragraphs) append_line(p.PlainText(options.include_deletions));
      }
    }
    if (options.include_footnotes) AppendNotes(out, *w, false, paragraph);
    if (options.include_comments) AppendComments(out, w->comments, false);
    if (options.include_headers_footers) AppendRunningContent(out, *w, true, false, paragraph, table);
  } else if (const Workbook* wb = doc.AsWorkbook()) {
    for (const auto& sheet : wb->sheets) {
      if (sheet.visibility != SheetVisibility::Visible && !options.include_hidden_sheets) continue;
      append_line("[" + sheet.name + "]");
      for (const auto& row : sheet.rows) {
        std::string line;
        for (std::size_t i = 0; i < row.cells.size(); ++i) {
          if (i > 0) line.append(options.table_cell_separator);
          line.append(row.cells[i].DisplayText());
        }
        append_line(line);
      }
      if (options.include_comments) AppendComments(out, SheetComments(sheet), false);
    }
  } else if (const Presentation* pres = doc.AsPresentation()) {
    for (const auto& sl : pres->slides) {
      if (sl.hidden && !options.include_hidden_slides) continue;
      append_line("Slide " + std::to_string(sl.index) + (sl.title.empty() ? "" : (": " + sl.title)));
      for (const auto& el : sl.elements) {
        if (el.kind != SlideElementKind::Title) append_line(el.PlainText());
      }
      if (options.include_comments) AppendComments(out, sl.comments, false);
      if (options.include_speaker_notes && !sl.notes.empty()) append_line("Notes: " + sl.NotesText());
    }
  }
  return out;
}

std::string OfficeExporter::ToJson(const OfficeDocument& doc, JsonOptions options) {
  json root = {
      {"schema_version", 2},
      {"format", FormatName(doc.Format())},
      {"producer", {
          {"suite", ProducerName(doc.Producer().producer)},
          {"application", doc.Producer().application},
          {"app_version", doc.Producer().app_version},
      }},
  };

  if (options.include_metadata) {
    root["metadata"] = {
        {"title", doc.Metadata().title},
        {"subject", doc.Metadata().subject},
        {"creator", doc.Metadata().creator},
        {"company", doc.Metadata().company},
        {"created", doc.Metadata().created},
        {"modified", doc.Metadata().modified},
    };
  }

  if (options.include_media_manifest) {
    json manifest = json::array();
    for (const auto& asset : doc.Media()) {
      json entry = {
          {"id", asset.id}, {"part_path", asset.part_path}, {"filename", asset.filename},
          {"content_type", asset.content_type}, {"alt_text", asset.alt_text},
          {"byte_size", asset.byte_size ? asset.byte_size : asset.bytes.size()},
      };
      if (asset.width_pt) entry["width_pt"] = *asset.width_pt;
      if (asset.height_pt) entry["height_pt"] = *asset.height_pt;
      manifest.push_back(std::move(entry));
    }
    root["media_manifest"] = std::move(manifest);
  }

  if (const WordDocument* w = doc.AsWord()) {
    json blocks = json::array();
    for (const auto& blk : w->blocks) {
      if (blk.kind == BlockKind::Paragraph) {
        blocks.push_back({{"type", "paragraph"}, {"paragraph", ParagraphToJson(blk.paragraph, options.include_styles)}});
      } else if (blk.kind == BlockKind::Table) {
        blocks.push_back({{"type", "table"}, {"table", TableToJson(blk.table)}});
      } else if (blk.kind == BlockKind::PageBreak) {
        blocks.push_back({{"type", "page_break"}});
      } else if (blk.kind == BlockKind::HorizontalRule) {
        blocks.push_back({{"type", "horizontal_rule"}});
      } else if (blk.kind == BlockKind::Image) {
        blocks.push_back({{"type", "image"}, {"image_id", blk.image_id}, {"caption", blk.image_caption}});
      } else if (blk.kind == BlockKind::Video) {
        blocks.push_back({{"type", "video"}, {"title", blk.video.title}, {"source", blk.video.source_path}});
      } else if (blk.kind == BlockKind::Chart) {
        blocks.push_back({{"type", "chart"}, {"title", blk.chart.title}});
      } else if (blk.kind == BlockKind::Toc) {
        json entries = json::array();
        for (const auto& e : blk.toc.entries) {
          entries.push_back({{"level", e.level}, {"title", e.title}, {"page", e.page_number}});
        }
        blocks.push_back({{"type", "toc"}, {"title", blk.toc.title}, {"max_level", blk.toc.max_level},
                          {"show_page_numbers", blk.toc.show_page_numbers}, {"entries", std::move(entries)}});
      }
    }
    root["word"] = {{"blocks", std::move(blocks)}};
  } else if (const Workbook* wb = doc.AsWorkbook()) {
    json sheets = json::array();
    for (const auto& s : wb->sheets) {
      json rows = json::array();
      const std::size_t limit = std::min(s.rows.size(), options.max_rows_per_sheet);
      for (std::size_t r = 0; r < limit; ++r) {
        json cells = json::array();
        for (const auto& c : s.rows[r].cells) {
          json jc = {
              {"ref", c.ref},
              {"col", c.col},
              {"type", CellTypeName(c.type)},
              {"value", c.DisplayText()},
          };
          if (c.numeric_value) jc["numeric"] = *c.numeric_value;
          if (!c.formula.empty()) jc["formula"] = c.formula;
          cells.push_back(std::move(jc));
        }
        rows.push_back({{"row", s.rows[r].row_index}, {"cells", std::move(cells)}});
      }
      sheets.push_back({{"name", s.name}, {"rows", std::move(rows)}});
    }
    root["workbook"] = {{"sheets", std::move(sheets)}};
  } else if (const Presentation* pres = doc.AsPresentation()) {
    json slides = json::array();
    for (const auto& sl : pres->slides) {
      json elems = json::array();
      for (const auto& el : sl.elements) {
        json je = {{"name", el.name}, {"text", el.PlainText()}};
        if (el.table) je["table"] = TableToJson(*el.table);
        elems.push_back(std::move(je));
      }
      slides.push_back({
          {"index", sl.index},
          {"title", sl.title},
          {"hidden", sl.hidden},
          {"notes", sl.NotesText()},
          {"elements", std::move(elems)},
      });
    }
    root["presentation"] = {{"slides", std::move(slides)}};
  }

  return options.pretty ? root.dump(static_cast<int>(options.indent_spaces)) : root.dump();
}

std::string OfficeExporter::SheetToCsv(const Worksheet& sheet, CsvOptions options) {
  std::string out;
  for (const auto& row : sheet.rows) {
    if (row.cells.empty() && !options.include_empty_trailing_rows) continue;
    out.append(FormatCsvRow(row, options));
  }
  return out;
}

OfficeResult<void> OfficeExporter::StreamCsv(const WorkbookReader& reader,
                                             std::size_t sheet_index,
                                             OutputStream& out,
                                             CsvOptions options) {
  OfficeError io_failure;
  bool failed = false;
  auto res = reader.StreamRows(sheet_index, [&](const SheetRow& row) -> bool {
    if (row.cells.empty() && !options.include_empty_trailing_rows) return true;
    const std::string line = FormatCsvRow(row, options);
    const std::span<const std::byte> bytes(reinterpret_cast<const std::byte*>(line.data()), line.size());
    auto wres = out.Write(bytes);
    if (!wres.Succeeded()) {
      io_failure = OfficeError{OfficeErrorCode::IoError, wres.Error().message, {}, wres.Error()};
      failed = true;
      return false;
    }
    return true;
  });
  if (failed) return OfficeResult<void>::Failure(std::move(io_failure));
  return res;
}

DocumentChunker::DocumentChunker(ChunkOptions options) : options_(std::move(options)) {}

std::size_t DocumentChunker::EstimateTokens(std::string_view utf8_text) noexcept {
  std::size_t ascii = 0, non_ascii = 0;
  for (std::size_t i = 0; i < utf8_text.size();) {
    const auto b = static_cast<unsigned char>(utf8_text[i]);
    if (b < 0x80U) { ++ascii; ++i; }
    else {
      ++non_ascii;
      if ((b & 0xE0U) == 0xC0U) i += 2;
      else if ((b & 0xF0U) == 0xE0U) i += 3;
      else if ((b & 0xF8U) == 0xF0U) i += 4;
      else ++i;
    }
  }
  return (ascii + 3) / 4 + static_cast<std::size_t>(std::ceil(static_cast<double>(non_ascii) * 1.4));
}

std::vector<DocumentChunk> DocumentChunker::Chunk(const OfficeDocument& doc) const {
  std::vector<DocumentChunk> chunks;
  const std::size_t max_chars = std::max<std::size_t>(128, options_.max_chars);
  MarkdownOptions md_opts;
  md_opts.include_speaker_notes = options_.include_speaker_notes;

  auto push = [&](std::string loc, std::vector<std::string> hp, std::string txt, std::string md,
                  bool tbl, bool img, bool frm) {
    txt = Trim(txt);
    md = Trim(md);
    if (txt.empty() && md.empty()) return;
    if (options_.include_context_header && !hp.empty()) {
      const std::string bc = FormatBreadcrumb(hp);
      md = "[Context: " + bc + "]\n\n" + md;
      txt = "[" + bc + "]\n" + txt;
    }
    DocumentChunk ch;
    ch.index = chunks.size();
    ch.chunk_id = std::string(FormatName(doc.Format())) + "_chunk_" + std::to_string(ch.index + 1);
    ch.source_locator = std::move(loc);
    ch.heading_path = std::move(hp);
    ch.char_count = md.size();
    ch.estimated_tokens = EstimateTokens(md);
    ch.text = std::move(txt);
    ch.markdown = std::move(md);
    ch.has_table = tbl;
    ch.has_image = img;
    ch.has_formula = frm;
    chunks.push_back(std::move(ch));
  };

  auto add_comments = [&](const auto& comments, std::string_view source, std::string_view context) {
    EmitComments(comments, source, context, options_, chunks.size(), [&](DocumentChunk chunk) {
      chunks.push_back(std::move(chunk));
      return true;
    });
  };

  if (const WordDocument* w = doc.AsWord()) {
    std::vector<std::pair<std::uint32_t, std::string>> hstack;
    auto path = [&]() {
      std::vector<std::string> p;
      for (const auto& [l, t] : hstack) p.push_back(t);
      return p;
    };
    std::string buf_txt, buf_md;
    std::size_t s_blk = 0, e_blk = 0;
    bool has_tbl = false, has_img = false;

    auto flush = [&](bool carry) {
      if (buf_md.empty()) return;
      std::string ov_t, ov_m;
      if (carry && options_.overlap_chars > 0 && buf_md.size() > options_.overlap_chars) {
        ov_m = buf_md.substr(SafeUtf8SuffixStart(buf_md, options_.overlap_chars));
        ov_t = buf_txt.substr(SafeUtf8SuffixStart(buf_txt, options_.overlap_chars));
      }
      push("docx:blocks=" + std::to_string(s_blk + 1) + ".." + std::to_string(e_blk + 1),
           path(), buf_txt, buf_md, has_tbl, has_img, false);
      buf_txt = std::move(ov_t);
      buf_md = std::move(ov_m);
      has_tbl = false;
      has_img = false;
    };

    for (std::size_t i = 0; i < w->blocks.size(); ++i) {
      const auto& blk = w->blocks[i];
      if (blk.kind == BlockKind::Paragraph && blk.paragraph.heading_level > 0) {
        flush(false);
        while (!hstack.empty() && hstack.back().first >= blk.paragraph.heading_level) hstack.pop_back();
        hstack.emplace_back(blk.paragraph.heading_level, Trim(blk.paragraph.PlainText()));
        s_blk = e_blk = i;
        buf_txt = blk.paragraph.PlainText();
        buf_md = RenderParagraphMd(blk.paragraph, &doc, md_opts);
      } else if (blk.kind == BlockKind::Table) {
        const std::string tm = RenderTableMd(blk.table, true);
        if (!buf_md.empty() && buf_md.size() + tm.size() > max_chars) { flush(false); s_blk = i; }
        if (buf_md.empty()) s_blk = i;
        e_blk = i;
        if (!buf_md.empty()) { buf_md.append("\n\n"); buf_txt.push_back('\n'); }
        buf_md.append(tm);
        buf_txt.append(tm);
        has_tbl = true;
      } else if (blk.kind == BlockKind::Paragraph) {
        const std::string pm = RenderParagraphMd(blk.paragraph, &doc, md_opts);
        const std::string pt = blk.paragraph.PlainText();
        if (pm.empty()) continue;
        if (!buf_md.empty() && buf_md.size() + pm.size() + 2 > max_chars) { flush(true); s_blk = i; }
        if (buf_md.empty()) s_blk = i;
        e_blk = i;
        if (!buf_md.empty()) { buf_md.append("\n\n"); buf_txt.push_back('\n'); }
        buf_md.append(pm);
        buf_txt.append(pt);
        has_img = has_img || !blk.paragraph.image_ids.empty();
      }
    }
    flush(false);
    if (options_.include_comments) add_comments(w->comments, "docx:", {});
  } else if (const Workbook* wb = doc.AsWorkbook()) {
    for (const auto& sheet : wb->sheets) {
      if (sheet.visibility != SheetVisibility::Visible && !options_.include_hidden_content) continue;
      if (options_.include_comments) {
        add_comments(SheetComments(sheet), "xlsx:sheet=" + sheet.name + ",", "Sheet: " + sheet.name);
      }
      if (sheet.rows.empty()) continue;
      const std::size_t cols = std::min<std::size_t>(std::max<std::uint32_t>(1, sheet.max_col), 64);
      auto fmt_row = [&](const SheetRow& row, bool& rf) {
        std::vector<std::string> cells(cols);
        for (const auto& c : row.cells) {
          if (!c.formula.empty()) rf = true;
          if (c.col >= 1 && c.col <= cols) cells[c.col - 1] = EscapeMdCell(c.DisplayText());
        }
        std::string line = "|";
        for (const auto& v : cells) line.append(" ").append(v).append(" |");
        line.push_back('\n');
        return line;
      };
      bool hf = false;
      const std::string header = fmt_row(sheet.rows[0], hf);
      std::string sep = "|";
      for (std::size_t c = 0; c < cols; ++c) sep.append(" --- |");
      sep.push_back('\n');

      std::size_t r = 1;
      if (sheet.rows.size() == 1) {
        push("xlsx:sheet=" + sheet.name + ",rows=1..1", {"Sheet: " + sheet.name},
             header + sep, header + sep, true, false, hf);
        continue;
      }
      while (r < sheet.rows.size()) {
        std::string batch = (r == 1 || options_.repeat_table_headers) ? (header + sep) : std::string{};
        const std::uint32_t r0 = sheet.rows[r].row_index;
        std::uint32_t r1 = r0;
        bool bf = !batch.empty() && hf;
        while (r < sheet.rows.size()) {
          bool rf = false;
          const std::string line = fmt_row(sheet.rows[r], rf);
          if (batch.size() + line.size() > max_chars && r1 != r0) break;
          batch.append(line);
          bf = bf || rf;
          r1 = sheet.rows[r].row_index;
          ++r;
        }
        push("xlsx:sheet=" + sheet.name + ",rows=" + std::to_string(r0) + ".." + std::to_string(r1),
             {"Sheet: " + sheet.name}, batch, batch, true, false, bf);
      }
    }
  } else if (const Presentation* pres = doc.AsPresentation()) {
    for (const auto& sl : pres->slides) {
      if (sl.hidden && !options_.include_hidden_content) continue;
      std::string md, txt;
      bool has_tbl = false, has_img = false;
      for (const auto& el : sl.elements) {
        if (el.kind == SlideElementKind::Table && el.table) {
          has_tbl = true;
          md.append(RenderTableMd(*el.table, false)).push_back('\n');
        } else if (el.kind == SlideElementKind::Picture) {
          has_img = true;
        } else {
          for (const auto& p : el.paragraphs) {
            md.append(RenderParagraphMd(p, &doc, md_opts)).push_back('\n');
            txt.append(p.PlainText()).push_back('\n');
          }
        }
      }
      if (options_.include_speaker_notes && !sl.notes.empty()) {
        md.append("\n> Speaker Notes: ").append(sl.NotesText()).push_back('\n');
        txt.append("\nNotes: ").append(sl.NotesText()).push_back('\n');
      }
      push("pptx:slide=" + std::to_string(sl.index),
           {"Slide " + std::to_string(sl.index) + (sl.title.empty() ? "" : (": " + sl.title))},
           txt, md, has_tbl, has_img, false);
      if (options_.include_comments) {
        add_comments(sl.comments, "pptx:slide=" + std::to_string(sl.index) + ",", "Slide " + std::to_string(sl.index));
      }
    }
  }

  for (auto& ch : chunks) ch.total_chunks = chunks.size();
  return chunks;
}

OfficeResult<void> DocumentChunker::StreamChunks(const OfficePackage& package,
                                                 std::function<bool(DocumentChunk)> on_chunk) const {
  const std::size_t max_chars = std::max<std::size_t>(128, options_.max_chars);
  std::size_t chunk_index = 0;
  auto stream_comments = [&](const auto& comments, std::string_view source, std::string_view context) {
    return EmitComments(comments, source, context, options_, chunk_index, [&](DocumentChunk chunk) {
      ++chunk_index;
      return on_chunk(std::move(chunk));
    });
  };

  if (package.Format() == DocumentFormat::Xlsx) {
    auto wb_res = package.OpenWorkbookReader();
    if (!wb_res.Succeeded()) return OfficeResult<void>::Failure(std::move(wb_res.Error()));
    const auto& reader = wb_res.Value();
    const auto sheets = reader.Sheets();

    for (const auto& sum : sheets) {
      if (sum.visibility != SheetVisibility::Visible && !options_.include_hidden_content) continue;
      if (options_.include_comments &&
          !stream_comments(reader.ReadComments(sum), "xlsx:sheet=" + sum.name + ",", "Sheet: " + sum.name)) {
        break;
      }
      std::string header_line;
      std::string sep_line;
      std::string batch;
      std::uint32_t first_row = 0;
      std::uint32_t last_row = 0;
      std::size_t header_cols = 0;
      std::uint32_t header_row = 0;
      bool header_formula = false;
      bool batch_formula = false;
      bool stop = false;

      auto emit_batch = [&]() {
        if (batch.empty() || first_row == 0) return;
        DocumentChunk ch;
        ch.index = chunk_index++;
        ch.chunk_id = "xlsx_chunk_" + std::to_string(ch.index + 1);
        ch.source_locator = "xlsx:sheet=" + sum.name + ",rows=" + std::to_string(first_row) +
                            ".." + std::to_string(last_row);
        ch.heading_path = {"Sheet: " + sum.name};
        ch.markdown = options_.include_context_header
                          ? ("[Context: Sheet: " + sum.name + "]\n\n" + batch)
                          : batch;
        ch.text = ch.markdown;
        ch.char_count = ch.markdown.size();
        ch.estimated_tokens = EstimateTokens(ch.markdown);
        ch.has_table = true;
        ch.has_formula = batch_formula;
        if (!on_chunk(std::move(ch))) stop = true;
        batch = options_.repeat_table_headers ? (header_line + sep_line) : std::string{};
        first_row = 0;
        last_row = 0;
        batch_formula = options_.repeat_table_headers && header_formula;
      };

      auto sres = reader.StreamRows(sum.index, [&](const SheetRow& row) -> bool {
        if (stop) return false;
        std::size_t cols = header_cols;
        for (const auto& c : row.cells) cols = std::max<std::size_t>(cols, c.col);
        cols = std::min<std::size_t>(std::max<std::size_t>(1, cols), 64);

        std::vector<std::string> dense(cols);
        bool row_f = false;
        for (const auto& c : row.cells) {
          if (!c.formula.empty()) row_f = true;
          if (c.col >= 1 && c.col <= cols) dense[c.col - 1] = EscapeMdCell(c.DisplayText());
        }
        std::string line = "|";
        for (const auto& v : dense) line.append(" ").append(v).append(" |");
        line.push_back('\n');

        if (header_line.empty()) {
          header_cols = cols;
          header_row = row.row_index;
          batch_formula = header_formula = row_f;
          header_line = line;
          sep_line = "|";
          for (std::size_t c = 0; c < cols; ++c) sep_line.append(" --- |");
          sep_line.push_back('\n');
          batch = header_line + sep_line;
          return true;
        }
        if (first_row != 0 && batch.size() + line.size() > max_chars) {
          emit_batch();
          if (stop) return false;
        }
        if (first_row == 0) first_row = row.row_index;
        last_row = row.row_index;
        batch.append(line);
        batch_formula = batch_formula || row_f;
        return true;
      });
      if (!sres.Succeeded()) return sres;
      if (header_row && first_row == 0 && last_row == 0) first_row = last_row = header_row;
      if (!stop) emit_batch();
      if (stop) break;
    }
    return OfficeResult<void>::Success();
  }

  if (package.Format() == DocumentFormat::Pptx) {
    auto pr_res = package.OpenPresentationReader();
    if (!pr_res.Succeeded()) return OfficeResult<void>::Failure(std::move(pr_res.Error()));
    const auto& reader = pr_res.Value();
    for (std::size_t i = 0; i < reader.SlideCount(); ++i) {
      auto sres = reader.ReadSlide(i);
      if (!sres.Succeeded()) continue;
      const auto& sl = sres.Value();
      if (sl.hidden && !options_.include_hidden_content) continue;
      std::string text = sl.title;
      for (const auto& el : sl.elements) {
        if (el.kind != SlideElementKind::Title) text.append("\n").append(el.PlainText());
      }
      if (options_.include_speaker_notes && !sl.notes.empty()) {
        text.append("\nNotes: ").append(sl.NotesText());
      }
      DocumentChunk ch;
      ch.index = chunk_index++;
      ch.chunk_id = "pptx_chunk_" + std::to_string(ch.index + 1);
      ch.source_locator = "pptx:slide=" + std::to_string(sl.index);
      ch.heading_path = {"Slide " + std::to_string(sl.index) + (sl.title.empty() ? "" : (": " + sl.title))};
      ch.text = Trim(text);
      ch.markdown = ch.text;
      ch.char_count = ch.markdown.size();
      ch.estimated_tokens = EstimateTokens(ch.markdown);
      if (!on_chunk(std::move(ch))) break;
      if (options_.include_comments &&
          !stream_comments(sl.comments, "pptx:slide=" + std::to_string(sl.index) + ",", "Slide " + std::to_string(sl.index))) {
        break;
      }
    }
    return OfficeResult<void>::Success();
  }

  // DOCX streaming path via WordReader
  auto wr_res = package.OpenWordReader();
  if (!wr_res.Succeeded()) return OfficeResult<void>::Failure(std::move(wr_res.Error()));
  std::string buf;
  std::size_t blk_idx = 0;
  std::size_t start_blk = 1;
  bool stop = false;
  auto flush = [&]() {
    if (buf.empty()) return;
    DocumentChunk ch;
    ch.index = chunk_index++;
    ch.chunk_id = "docx_chunk_" + std::to_string(ch.index + 1);
    ch.source_locator = "docx:blocks=" + std::to_string(start_blk) + ".." + std::to_string(blk_idx);
    ch.text = Trim(buf);
    ch.markdown = ch.text;
    ch.char_count = ch.markdown.size();
    ch.estimated_tokens = EstimateTokens(ch.markdown);
    if (!on_chunk(std::move(ch))) stop = true;
    buf.clear();
    start_blk = blk_idx + 1;
  };

  auto res = wr_res.Value().StreamBlocks([&](const DocumentBlock& blk) -> bool {
    if (stop) return false;
    ++blk_idx;
    std::string piece;
    if (blk.kind == BlockKind::Paragraph) piece = blk.paragraph.PlainText();
    else if (blk.kind == BlockKind::Table) piece = RenderTableMd(blk.table, true);
    if (piece.empty()) return true;
    if (!buf.empty() && buf.size() + piece.size() > max_chars) flush();
    if (stop) return false;
    if (!buf.empty()) buf.append("\n\n");
    buf.append(piece);
    return true;
  });
  if (!res.Succeeded()) return res;
  if (!stop) flush();
  if (!stop && options_.include_comments) stream_comments(wr_res.Value().ReadComments(), "docx:", {});
  return OfficeResult<void>::Success();
}

std::string DocumentChunker::ToJson(std::span<const DocumentChunk> chunks, bool pretty) {
  json arr = json::array();
  for (const auto& ch : chunks) {
    arr.push_back({
        {"chunk_id", ch.chunk_id},
        {"index", ch.index},
        {"source_locator", ch.source_locator},
        {"heading_path", ch.heading_path},
        {"text", ch.text},
        {"markdown", ch.markdown},
        {"char_count", ch.char_count},
        {"estimated_tokens", ch.estimated_tokens},
        {"has_table", ch.has_table},
        {"has_image", ch.has_image},
        {"has_formula", ch.has_formula},
    });
  }
  json root = {{"total_chunks", chunks.size()}, {"chunks", std::move(arr)}};
  return pretty ? root.dump(2) : root.dump();
}

} // namespace huxerui::office
