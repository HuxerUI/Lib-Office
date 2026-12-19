#include <huxerui/office/export.h>

#include "core/comments.h"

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
    if (c == '\\') out.append("\\\\");
    else if (c == '|') out.append("\\|");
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
    const std::string indent(static_cast<std::size_t>(std::min<std::uint32_t>(p.list->level, 32U)) * 2, ' ');
    return indent + (p.list->is_ordered ? "1. " : "- ") + Trim(body);
  }
  return body;
}

std::string TableRowMd(const OfficeTableRow& row, std::size_t cols, bool include_tracked) {
  std::string out = "|";
  std::size_t written = 0;
  for (std::size_t idx = 0; idx < row.cells.size(); ++idx) {
    const auto& cell = row.cells[idx];
    out.push_back(' ');
    if (!cell.is_merged_continuation) out += EscapeMdCell(Trim(cell.PlainText(include_tracked)));
    out += " |";
    ++written;
    if (!cell.is_merged_continuation && cell.col_span > 1) {
      std::size_t cont = 0;
      while (idx + 1 + cont < row.cells.size() && cont + 1 < cell.col_span &&
             row.cells[idx + 1 + cont].is_merged_continuation) {
        ++cont;
      }
      for (std::uint32_t i = static_cast<std::uint32_t>(1 + cont); i < cell.col_span; ++i) {
        out += "  |";
        ++written;
      }
    }
  }
  for (; written < cols; ++written) out += "  |";
  out.push_back('\n');
  return out;
}

std::string TableHeaderMd(const OfficeTable& table, std::size_t cols, bool include_tracked) {
  auto header = TableRowMd(table.rows.front(), cols, include_tracked);
  header.push_back('|');
  for (std::size_t c = 0; c < cols; ++c) header += " --- |";
  header.push_back('\n');
  return header;
}

std::string RenderTableMd(const OfficeTable& table, bool include_tracked) {
  const auto cols = table.ColCount();
  if (table.rows.empty() || !cols) return {};
  auto out = TableHeaderMd(table, cols, include_tracked);
  for (std::size_t i = 1; i < table.rows.size(); ++i) out += TableRowMd(table.rows[i], cols, include_tracked);
  return out;
}

std::string FormatCsvRow(const SheetRow& row, const CsvOptions& opts) {
  std::string out;
  std::uint32_t max_c = 0;
  for (const auto& c : row.cells) max_c = std::max(max_c, c.col);
  max_c = std::min<std::uint32_t>(max_c, 16384U);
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

json StyledParagraphs(const std::vector<OfficeParagraph>& paragraphs) {
  json result = json::array();
  for (const auto& p : paragraphs) result.push_back(ParagraphToJson(p, true));
  return result;
}

json TableToJson(const OfficeTable& t, bool include_styles) {
  json rows = json::array();
  for (const auto& r : t.rows) {
    json jr = json::array();
    for (const auto& c : r.cells) {
      json jc = {{"text", c.PlainText()}};
      if (c.row_span > 1) jc["row_span"] = c.row_span;
      if (c.col_span > 1) jc["col_span"] = c.col_span;
      if (c.is_header) jc["header"] = true;
      if (include_styles) jc["paragraphs"] = StyledParagraphs(c.paragraphs);
      jr.push_back(std::move(jc));
    }
    rows.push_back(std::move(jr));
  }
  return {{"row_count", t.RowCount()}, {"col_count", t.ColCount()}, {"rows", std::move(rows)}};
}

json ElementToJson(const SlideElement& element, bool include_styles) {
  json result = {{"name", element.name}, {"text", element.PlainText()}};
  if (element.table) result["table"] = TableToJson(*element.table, include_styles);
  if (include_styles) {
    if (!element.paragraphs.empty()) result["paragraphs"] = StyledParagraphs(element.paragraphs);
    for (const auto& child : element.children) result["children"].push_back(ElementToJson(child, true));
  }
  return result;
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

void FinalizeChunk(DocumentChunk& chunk, const ChunkOptions& options, std::size_t index) {
  chunk.index = index;
  chunk.chunk_id = chunk.source_locator.substr(0, chunk.source_locator.find(':')) +
                   "_chunk_" + std::to_string(index + 1);
  if (options.include_context_header && !chunk.heading_path.empty()) {
    const auto path = FormatBreadcrumb(chunk.heading_path);
    chunk.text = "[" + path + "]\n" + chunk.text;
    chunk.markdown = "[Context: " + path + "]\n\n" + chunk.markdown;
  }
  chunk.char_count = chunk.markdown.size();
  chunk.estimated_tokens = DocumentChunker::EstimateTokens(chunk.markdown);
}

class WordChunkBuilder {
public:
  WordChunkBuilder(const ChunkOptions& options, const OfficeDocument* doc,
                   std::function<bool(DocumentChunk)> emit)
      : options_(options), doc_(doc), emit_(std::move(emit)), limit_(std::max<std::size_t>(128, options.max_chars)) {}

  bool Append(const DocumentBlock& block) {
    ++index_;
    if (block.kind == BlockKind::Table) return AppendTable(block.table);
    if (block.kind != BlockKind::Paragraph) return true;
    const auto& p = block.paragraph;
    const auto md = RenderParagraphMd(p, doc_, {});
    if (md.empty()) return true;
    if (p.heading_level) {
      if (!Flush()) return false;
      while (!headings_.empty() && headings_.back().first >= p.heading_level) headings_.pop_back();
      headings_.emplace_back(p.heading_level, Trim(p.PlainText()));
    } else if (!chunk_.markdown.empty() && chunk_.markdown.size() + md.size() + 2 > limit_) {
      if (!Flush(true)) return false;
    }
    AppendText(p.PlainText(), md);
    chunk_.has_image |= !p.image_ids.empty();
    chunk_.has_formula |= !p.math_expressions.empty();
    return true;
  }

  bool Flush(bool overlap = false) {
    if (chunk_.markdown.empty()) return true;
    DocumentChunk carry;
    if (overlap && !chunk_.has_table && options_.overlap_chars && chunk_.markdown.size() > options_.overlap_chars) {
      carry.text = chunk_.text.substr(SafeUtf8SuffixStart(chunk_.text, options_.overlap_chars));
      carry.markdown = chunk_.markdown.substr(SafeUtf8SuffixStart(chunk_.markdown, options_.overlap_chars));
    }
    chunk_.source_locator = "docx:blocks=" + std::to_string(first_) + ".." + std::to_string(last_);
    for (const auto& item : headings_) chunk_.heading_path.push_back(item.second);
    chunk_.text = Trim(chunk_.text);
    chunk_.markdown = Trim(chunk_.markdown);
    if (!emit_(std::move(chunk_))) return false;
    chunk_ = std::move(carry);
    first_ = index_;
    return true;
  }

private:
  void AppendText(std::string_view text, std::string_view markdown) {
    if (chunk_.markdown.empty()) {
      first_ = index_;
    } else {
      chunk_.markdown += "\n\n";
      chunk_.text.push_back('\n');
    }
    last_ = index_;
    chunk_.text.append(text);
    chunk_.markdown.append(markdown);
  }

  bool AppendTable(const OfficeTable& table) {
    const auto cols = table.ColCount();
    if (table.rows.empty() || !cols) return true;
    const auto header = TableHeaderMd(table, cols, true);
    std::string batch = header;
    bool has_data = false;
    for (std::size_t i = 1; i < table.rows.size(); ++i) {
      auto line = TableRowMd(table.rows[i], cols, true);
      if (has_data && batch.size() + line.size() > limit_) {
        if (!AppendBatch(batch) || !Flush()) return false;
        batch = options_.repeat_table_headers ? header : std::string{};
      }
      batch += line;
      has_data = true;
    }
    return AppendBatch(batch);
  }

  bool AppendBatch(const std::string& batch) {
    if (!chunk_.markdown.empty() && chunk_.markdown.size() + batch.size() + 2 > limit_ && !Flush()) return false;
    AppendText(batch, batch);
    chunk_.has_table = true;
    return true;
  }

  const ChunkOptions& options_;
  const OfficeDocument* doc_;
  std::function<bool(DocumentChunk)> emit_;
  std::size_t limit_;
  std::size_t index_ = 0;
  std::size_t first_ = 0;
  std::size_t last_ = 0;
  std::vector<std::pair<std::uint32_t, std::string>> headings_;
  DocumentChunk chunk_;
};

class SheetChunkBuilder {
public:
  SheetChunkBuilder(const ChunkOptions& options, std::string_view name, std::size_t cols,
                    std::function<bool(DocumentChunk)> emit)
      : options_(options), name_(name), cols_(cols), emit_(std::move(emit)) {}

  bool Append(const SheetRow& row) {
    std::size_t cols = cols_;
    for (const auto& c : row.cells) cols = std::max<std::size_t>(cols, c.col);
    cols = std::clamp<std::size_t>(cols, 1, 64);
    std::vector<std::string> cells(cols);
    bool formula = false;
    for (const auto& c : row.cells) {
      if (c.col == 0 || c.col > cols) continue;
      formula |= !c.formula.empty();
      cells[c.col - 1] = EscapeMdCell(c.DisplayText());
    }
    std::string line = "|";
    for (const auto& value : cells) line.append(" ").append(value).append(" |");
    line.push_back('\n');
    if (header_.empty()) {
      cols_ = cols;
      header_ = std::move(line);
      header_.push_back('|');
      for (std::size_t c = 0; c < cols; ++c) header_ += " --- |";
      header_.push_back('\n');
      header_row_ = row.row_index;
      header_formula_ = formula;
      batch_ = header_;
      formula_ = formula;
      return true;
    }
    if (first_ && batch_.size() + line.size() > std::max<std::size_t>(128, options_.max_chars)) {
      if (!Flush()) return false;
      batch_ = options_.repeat_table_headers ? header_ : std::string{};
      formula_ = options_.repeat_table_headers && header_formula_;
      first_ = 0;
    }
    if (!first_) first_ = row.row_index;
    last_ = row.row_index;
    batch_ += line;
    formula_ |= formula;
    return true;
  }

  bool Flush() {
    if (batch_.empty()) return true;
    DocumentChunk chunk;
    chunk.source_locator = "xlsx:sheet=" + name_ + ",rows=" + std::to_string(first_ ? first_ : header_row_) +
                           ".." + std::to_string(last_ ? last_ : header_row_);
    chunk.heading_path = {"Sheet: " + name_};
    chunk.markdown = chunk.text = Trim(batch_);
    chunk.has_table = true;
    chunk.has_formula = formula_;
    return emit_(std::move(chunk));
  }

private:
  const ChunkOptions& options_;
  std::string name_;
  std::size_t cols_;
  std::function<bool(DocumentChunk)> emit_;
  std::string header_;
  std::string batch_;
  std::uint32_t header_row_ = 0;
  std::uint32_t first_ = 0;
  std::uint32_t last_ = 0;
  bool header_formula_ = false;
  bool formula_ = false;
};

DocumentChunk SlideChunk(const Slide& slide, const OfficeDocument* doc, const ChunkOptions& options) {
  DocumentChunk chunk;
  chunk.source_locator = "pptx:slide=" + std::to_string(slide.index);
  chunk.heading_path = {"Slide " + std::to_string(slide.index) + (slide.title.empty() ? "" : ": " + slide.title)};
  const bool has_title = std::any_of(slide.elements.begin(), slide.elements.end(), [](const SlideElement& el) {
    return el.kind == SlideElementKind::Title && !el.paragraphs.empty();
  });
  if (!has_title && !slide.title.empty()) chunk.markdown = chunk.text = slide.title + "\n";
  auto emit_chunk_el = [&](auto&& self, const SlideElement& el) -> void {
    chunk.has_image |= el.kind == SlideElementKind::Picture;
    if (el.table) {
      chunk.has_table = true;
      chunk.markdown += RenderTableMd(*el.table, false);
    } else {
      for (const auto& p : el.paragraphs) {
        chunk.has_formula |= !p.math_expressions.empty();
        chunk.has_image |= !p.image_ids.empty();
        chunk.markdown.append(RenderParagraphMd(p, doc, {})).push_back('\n');
      }
    }
    for (const auto& child : el.children) self(self, child);
  };
  for (const auto& el : slide.elements) {
    emit_chunk_el(emit_chunk_el, el);
    chunk.text.append(el.PlainText()).push_back('\n');
  }
  if (options.include_speaker_notes && !slide.notes.empty()) {
    chunk.markdown.append("\n> Speaker Notes: ").append(slide.NotesText());
    chunk.text.append("\nNotes: ").append(slide.NotesText());
  }
  chunk.markdown = Trim(chunk.markdown);
  chunk.text = Trim(chunk.text);
  return chunk;
}

template <class Emit>
bool EmitComments(const std::vector<OfficeComment>& comments, std::string_view source,
                  std::string_view context, Emit emit) {
  for (std::size_t i = 0; i < comments.size(); ++i) {
    DocumentChunk chunk;
    chunk.source_locator = std::string(source) + "comment=" + std::to_string(i + 1);
    if (!context.empty()) chunk.heading_path.emplace_back(context);
    chunk.heading_path.emplace_back("Comments");
    chunk.text = RenderComment(comments[i], false);
    chunk.markdown = RenderComment(comments[i], true);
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
    auto yaml_escape = [](std::string_view s) {
      std::string out;
      out.reserve(s.size());
      for (char ch : s) {
        if (ch == '\\') out += "\\\\";
        else if (ch == '"') out += "\\\"";
        else if (ch == '\n') out += "\\n";
        else if (ch == '\r') continue;
        else out.push_back(ch);
      }
      return out;
    };
    out += "---\nformat: " + std::string(FormatName(doc.Format())) + "\n";
    if (!doc.Metadata().title.empty()) out += "title: \"" + yaml_escape(doc.Metadata().title) + "\"\n";
    if (!doc.Metadata().creator.empty()) out += "author: \"" + yaml_escape(doc.Metadata().creator) + "\"\n";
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
      } else if (blk.kind == BlockKind::ContentControl) {
        const auto& cc = blk.content_control;
        if (!cc.alias.empty()) out.append("**").append(cc.alias).append("**: ");
        if (cc.kind == ContentControlKind::CheckBox) {
          out.append(cc.checked ? "[x] " : "[ ] ").append(cc.value);
        } else {
          out.append(cc.value);
        }
        out.append("\n\n");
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
      auto emit_slide_el = [&](auto&& self, const SlideElement& el) -> void {
        if (el.kind == SlideElementKind::Title) return;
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
        for (const auto& child : el.children) self(self, child);
      };
      for (const auto& el : slide.elements) emit_slide_el(emit_slide_el, el);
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
        blocks.push_back({{"type", "table"}, {"table", TableToJson(blk.table, options.include_styles)}});
      } else if (blk.kind == BlockKind::TextBox) {
        json paragraphs = json::array();
        for (const auto& p : blk.textbox_paragraphs) paragraphs.push_back(ParagraphToJson(p, options.include_styles));
        blocks.push_back({{"type", "text_box"}, {"paragraphs", std::move(paragraphs)}});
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
      } else if (blk.kind == BlockKind::ContentControl) {
        const auto& cc = blk.content_control;
        blocks.push_back({{"type", "content_control"}, {"tag", cc.tag}, {"alias", cc.alias},
                          {"value", cc.value}, {"checked", cc.checked}, {"options", cc.options}});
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
        elems.push_back(ElementToJson(el, options.include_styles));
      }
      json slide = {{"index", sl.index}, {"title", sl.title}, {"hidden", sl.hidden},
                    {"notes", sl.NotesText()}, {"elements", std::move(elems)}};
      if (options.include_styles && !sl.notes.empty()) slide["note_paragraphs"] = StyledParagraphs(sl.notes);
      slides.push_back(std::move(slide));
    }
    root["presentation"] = {{"slides", std::move(slides)}};
  }

  return options.pretty
             ? root.dump(static_cast<int>(options.indent_spaces), ' ', false, nlohmann::json::error_handler_t::replace)
             : root.dump(-1, ' ', false, nlohmann::json::error_handler_t::replace);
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
  auto emit = [&](DocumentChunk chunk) {
    FinalizeChunk(chunk, options_, chunks.size());
    chunks.push_back(std::move(chunk));
    return true;
  };

  if (const WordDocument* w = doc.AsWord()) {
    WordChunkBuilder builder(options_, &doc, emit);
    for (const auto& block : w->blocks) builder.Append(block);
    builder.Flush();
    if (options_.include_comments) EmitComments(w->comments, "docx:", {}, emit);
  } else if (const Workbook* wb = doc.AsWorkbook()) {
    for (const auto& sheet : wb->sheets) {
      if (sheet.visibility != SheetVisibility::Visible && !options_.include_hidden_content) continue;
      if (options_.include_comments) {
        EmitComments(SheetComments(sheet), "xlsx:sheet=" + sheet.name + ",", "Sheet: " + sheet.name, emit);
      }
      SheetChunkBuilder builder(options_, sheet.name, sheet.max_col, emit);
      for (const auto& row : sheet.rows) builder.Append(row);
      builder.Flush();
    }
  } else if (const Presentation* pres = doc.AsPresentation()) {
    for (const auto& sl : pres->slides) {
      if (sl.hidden && !options_.include_hidden_content) continue;
      auto chunk = SlideChunk(sl, &doc, options_);
      if (!chunk.markdown.empty() || !chunk.text.empty()) emit(std::move(chunk));
      if (options_.include_comments) {
        EmitComments(sl.comments, "pptx:slide=" + std::to_string(sl.index) + ",", "Slide " + std::to_string(sl.index), emit);
      }
    }
  }

  for (auto& ch : chunks) ch.total_chunks = chunks.size();
  return chunks;
}

OfficeResult<void> DocumentChunker::StreamChunks(const OfficePackage& package,
                                                 std::function<bool(DocumentChunk)> on_chunk) const {
  std::size_t chunk_index = 0;
  auto emit = [&](DocumentChunk chunk) {
    FinalizeChunk(chunk, options_, chunk_index++);
    return on_chunk(std::move(chunk));
  };

  if (package.Format() == DocumentFormat::Xlsx) {
    auto reader = package.OpenWorkbookReader();
    if (!reader.Succeeded()) return OfficeResult<void>::Failure(std::move(reader.Error()));
    const auto sheets = reader->Sheets();

    for (const auto& sum : sheets) {
      if (sum.visibility != SheetVisibility::Visible && !options_.include_hidden_content) continue;
      if (options_.include_comments &&
          !EmitComments(reader->ReadComments(sum), "xlsx:sheet=" + sum.name + ",", "Sheet: " + sum.name, emit)) {
        break;
      }
      SheetChunkBuilder builder(options_, sum.name, 0, emit);
      bool stopped = false;
      auto result = reader->StreamRows(sum.index, [&](const SheetRow& row) {
        stopped = !builder.Append(row);
        return !stopped;
      });
      if (!result.Succeeded()) return result;
      if (stopped || !builder.Flush()) break;
    }
    return OfficeResult<void>::Success();
  }

  if (package.Format() == DocumentFormat::Pptx) {
    auto reader = package.OpenPresentationReader();
    if (!reader.Succeeded()) return OfficeResult<void>::Failure(std::move(reader.Error()));
    for (std::size_t i = 0; i < reader->SlideCount(); ++i) {
      auto slide = reader->ReadSlide(i);
      if (!slide.Succeeded()) continue;
      if (slide->hidden && !options_.include_hidden_content) continue;
      auto chunk = SlideChunk(slide.Value(), nullptr, options_);
      if ((!chunk.markdown.empty() || !chunk.text.empty()) && !emit(std::move(chunk))) break;
      if (options_.include_comments &&
          !EmitComments(slide->comments, "pptx:slide=" + std::to_string(slide->index) + ",",
                        "Slide " + std::to_string(slide->index), emit)) {
        break;
      }
    }
    return OfficeResult<void>::Success();
  }

  // DOCX streaming path via WordReader
  auto reader = package.OpenWordReader();
  if (!reader.Succeeded()) return OfficeResult<void>::Failure(std::move(reader.Error()));
  WordChunkBuilder builder(options_, nullptr, emit);
  bool stopped = false;
  auto result = reader->StreamBlocks([&](const DocumentBlock& block) {
    stopped = !builder.Append(block);
    return !stopped;
  });
  if (!result.Succeeded()) return result;
  if (!stopped && builder.Flush() && options_.include_comments) {
    EmitComments(reader->ReadComments(), "docx:", {}, emit);
  }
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
  return pretty
             ? root.dump(2, ' ', false, nlohmann::json::error_handler_t::replace)
             : root.dump(-1, ' ', false, nlohmann::json::error_handler_t::replace);
}

} // namespace huxerui::office
