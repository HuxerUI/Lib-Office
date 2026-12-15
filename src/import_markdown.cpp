#include <huxerui/office/document.h>

#include <huxerui/markdown/document.h>

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <exception>
#include <filesystem>
#include <stdexcept>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

namespace huxerui::office {
namespace {

using md_doc_t = markdown::MarkdownDocument;
using md_node_t = markdown::MarkdownNode;
using md_kind_t = markdown::NodeKind;
using md_align_t = markdown::CellAlignment;
using md_admon_t = markdown::AdmonitionKind;

std::filesystem::path Utf8ToFsPath(std::string_view utf8) {
  std::u8string u8(reinterpret_cast<const char8_t*>(utf8.data()), utf8.size());
  return std::filesystem::path(std::move(u8));
}

struct InlineStyle {
  bool bold = false;
  bool italic = false;
  bool underline = false;
  bool strikethrough = false;
  bool monospace = false;
  bool is_insertion = false;
  std::string font_family;
  std::string color_rgb;
  std::string highlight;
  std::string hyperlink;
};

struct BlockContext {
  std::uint32_t quote_depth = 0;
  std::string shading_rgb;
  std::optional<ListInfo> list;
};

struct MarkdownBuildState {
  const MarkdownImportOptions& options;
  WordDocument& word;
  std::string inferred_title;
  std::uint32_t next_num_id = 0;
  std::uint32_t next_task_id = 0;
  std::unordered_map<unsigned, std::size_t> footnote_anchor_blocks;
};

bool SameRunStyle(const OfficeRun& a, const OfficeRun& b) {
  return a.bold == b.bold && a.italic == b.italic && a.underline == b.underline &&
         a.strikethrough == b.strikethrough && a.superscript == b.superscript && a.subscript == b.subscript &&
         a.monospace == b.monospace && a.hidden == b.hidden && a.font_family == b.font_family &&
         a.color_rgb == b.color_rgb && a.highlight == b.highlight && a.hyperlink == b.hyperlink &&
         a.is_insertion == b.is_insertion && a.is_deletion == b.is_deletion &&
         a.footnote_ref_id == b.footnote_ref_id && a.endnote_ref_id == b.endnote_ref_id &&
         a.merge_field == b.merge_field && a.dynamic_field == b.dynamic_field;
}

void PushRun(OfficeParagraph& para, OfficeRun run) {
  if (run.text.empty() && run.footnote_ref_id.empty()) return;
  if (!para.runs.empty() && run.footnote_ref_id.empty() && SameRunStyle(para.runs.back(), run)) {
    para.runs.back().text.append(run.text);
    return;
  }
  para.runs.push_back(std::move(run));
}

OfficeRun MakeStyledRun(std::string text, const InlineStyle& st) {
  OfficeRun r;
  r.text = std::move(text);
  r.bold = st.bold;
  r.italic = st.italic;
  r.underline = st.underline;
  r.strikethrough = st.strikethrough;
  r.monospace = st.monospace;
  r.is_insertion = st.is_insertion;
  r.font_family = st.font_family;
  r.color_rgb = st.color_rgb;
  r.highlight = st.highlight;
  r.hyperlink = st.hyperlink;
  return r;
}

void AppendInlineNode(const md_node_t& node, OfficeParagraph& para, const InlineStyle& style,
                      MarkdownBuildState& state, std::size_t current_block_index) {
  switch (node.kind) {
    case md_kind_t::Text:
      PushRun(para, MakeStyledRun(node.text, style));
      break;
    case md_kind_t::Strong: {
      InlineStyle next = style;
      next.bold = true;
      for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      break;
    }
    case md_kind_t::Emphasis: {
      InlineStyle next = style;
      next.italic = true;
      for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      break;
    }
    case md_kind_t::Strikethrough: {
      InlineStyle next = style;
      next.strikethrough = true;
      for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      break;
    }
    case md_kind_t::Underline: {
      InlineStyle next = style;
      next.underline = true;
      for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      break;
    }
    case md_kind_t::Highlight: {
      InlineStyle next = style;
      next.highlight = "yellow";
      for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      break;
    }
    case md_kind_t::Insertion: {
      InlineStyle next = style;
      next.underline = true;
      next.is_insertion = true;
      for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      break;
    }
    case md_kind_t::Code: {
      InlineStyle next = style;
      next.monospace = true;
      next.font_family = "Consolas";
      if (next.color_rgb.empty()) next.color_rgb = "B42318";
      PushRun(para, MakeStyledRun(node.text, next));
      break;
    }
    case md_kind_t::Link: {
      InlineStyle next = style;
      next.hyperlink = node.destination;
      next.underline = true;
      next.color_rgb = "2563EB";
      if (node.children.empty()) {
        PushRun(para, MakeStyledRun(node.destination, next));
      } else {
        for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      }
      break;
    }
    case md_kind_t::WikiLink: {
      InlineStyle next = style;
      next.hyperlink = node.destination;
      next.underline = true;
      next.color_rgb = "2563EB";
      if (node.children.empty()) {
        PushRun(para, MakeStyledRun(node.text.empty() ? node.destination : node.text, next));
      } else {
        for (const auto& ch : node.children) AppendInlineNode(ch, para, next, state, current_block_index);
      }
      break;
    }
    case md_kind_t::Image: {
      std::string alt;
      for (const auto& ch : node.children) {
        if (!ch.text.empty()) alt.append(ch.text);
      }
      if (alt.empty()) alt = !node.title.empty() ? node.title : node.destination;
      if (!alt.empty()) {
        InlineStyle next = style;
        next.italic = true;
        if (next.color_rgb.empty()) next.color_rgb = "475569";
        PushRun(para, MakeStyledRun("[" + alt + "]", next));
      }
      break;
    }
    case md_kind_t::InlineMath:
    case md_kind_t::DisplayMath:
      if (!node.text.empty()) {
        para.math_expressions.push_back(node.text);
      }
      break;
    case md_kind_t::FootnoteReference: {
      const unsigned num = node.footnote_number > 0 ? node.footnote_number : 1u;
      if (!state.footnote_anchor_blocks.contains(num)) {
        state.footnote_anchor_blocks[num] = current_block_index;
      }
      OfficeRun ref_run;
      ref_run.text = std::to_string(num);
      ref_run.superscript = true;
      ref_run.color_rgb = "2563EB";
      ref_run.footnote_ref_id = std::to_string(num);
      PushRun(para, std::move(ref_run));
      break;
    }
    default:
      if (!node.text.empty()) {
        PushRun(para, MakeStyledRun(node.text, style));
      }
      for (const auto& ch : node.children) AppendInlineNode(ch, para, style, state, current_block_index);
      break;
  }
}

std::string CollectNodePlainText(const md_node_t& node) {
  std::string out;
  if (!node.text.empty()) out.append(node.text);
  for (const auto& ch : node.children) {
    if (ch.kind == md_kind_t::UnorderedList || ch.kind == md_kind_t::OrderedList) continue;
    const std::string sub = CollectNodePlainText(ch);
    if (!sub.empty()) {
      if (!out.empty() && ch.kind == md_kind_t::Paragraph) out.push_back(' ');
      out.append(sub);
    }
  }
  return out;
}

ParagraphAlign MapCellAlign(md_align_t align) {
  switch (align) {
    case md_align_t::Left: return ParagraphAlign::Left;
    case md_align_t::Center: return ParagraphAlign::Center;
    case md_align_t::Right: return ParagraphAlign::Right;
    case md_align_t::Default: return ParagraphAlign::Default;
  }
  return ParagraphAlign::Default;
}

std::pair<std::string, std::string> AdmonitionPresentation(md_admon_t kind) {
  switch (kind) {
    case md_admon_t::Tip: return {"Tip", "ECFDF5"};
    case md_admon_t::Important: return {"Important", "F5F3FF"};
    case md_admon_t::Warning: return {"Warning", "FFFBEB"};
    case md_admon_t::Caution: return {"Caution", "FEF2F2"};
    case md_admon_t::Note: return {"Note", "EFF6FF"};
  }
  return {"Note", "EFF6FF"};
}

void ApplyBlockContext(OfficeParagraph& p, const BlockContext& ctx) {
  if (ctx.quote_depth > 0) {
    p.indent_left_pt += static_cast<double>(ctx.quote_depth) * 24.0;
  }
  if (!ctx.shading_rgb.empty() && p.shading_rgb.empty()) {
    p.shading_rgb = ctx.shading_rgb;
  }
  if (ctx.list.has_value()) {
    p.list = ctx.list;
  }
}

void EmitBlocks(const md_node_t& node, const BlockContext& ctx, std::uint32_t list_depth,
                MarkdownBuildState& state);

void EmitList(const md_node_t& list_node, bool ordered, const BlockContext& ctx, std::uint32_t list_depth,
              MarkdownBuildState& state) {
  const std::string num_id = std::to_string(++state.next_num_id);
  const std::uint32_t start = list_node.list_start > 0 ? list_node.list_start : 1u;
  for (const auto& item : list_node.children) {
    if (item.kind != md_kind_t::ListItem) continue;
    if (item.task_checked.has_value() && state.options.parse_task_lists) {
      std::string label = CollectNodePlainText(item);
      WordContentControl cc;
      cc.kind = ContentControlKind::CheckBox;
      cc.tag = "md_task_" + std::to_string(++state.next_task_id);
      cc.alias = label;
      cc.value = std::move(label);
      cc.checked = *item.task_checked;
      state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::ContentControl, .content_control = std::move(cc)});
      for (const auto& ch : item.children) {
        if (ch.kind == md_kind_t::UnorderedList || ch.kind == md_kind_t::OrderedList) {
          EmitList(ch, ch.kind == md_kind_t::OrderedList, ctx, list_depth + 1, state);
        }
      }
      continue;
    }

    ListInfo li;
    li.is_ordered = ordered;
    li.level = list_depth;
    li.num_id = num_id;
    li.format = ordered ? "decimal" : "bullet";
    li.start = start;

    bool attached_marker = false;
    for (const auto& ch : item.children) {
      if (ch.kind == md_kind_t::UnorderedList || ch.kind == md_kind_t::OrderedList) {
        EmitList(ch, ch.kind == md_kind_t::OrderedList, ctx, list_depth + 1, state);
      } else {
        BlockContext item_ctx = ctx;
        if (!attached_marker) {
          item_ctx.list = li;
          attached_marker = true;
        }
        EmitBlocks(ch, item_ctx, list_depth, state);
      }
    }
  }
}

void EmitTable(const md_node_t& table_node, MarkdownBuildState& state) {
  OfficeTable tbl;
  const std::size_t blk_idx = state.word.blocks.size();
  auto append_section = [&](const md_node_t& sec, bool is_head) {
    for (const auto& row_node : sec.children) {
      if (row_node.kind != md_kind_t::TableRow) continue;
      OfficeTableRow row;
      row.is_header_row = is_head;
      for (const auto& cell_node : row_node.children) {
        if (cell_node.kind != md_kind_t::TableHeaderCell && cell_node.kind != md_kind_t::TableCell) continue;
        OfficeTableCell cell;
        const bool hdr = is_head || (cell_node.kind == md_kind_t::TableHeaderCell);
        cell.is_header = hdr;
        cell.align = MapCellAlign(cell_node.alignment);
        if (hdr) cell.background_rgb = "F1F5F9";
        OfficeParagraph cp;
        cp.align = cell.align;
        InlineStyle st;
        st.bold = hdr;
        for (const auto& ch : cell_node.children) {
          AppendInlineNode(ch, cp, st, state, blk_idx);
        }
        cell.paragraphs.push_back(std::move(cp));
        row.cells.push_back(std::move(cell));
      }
      if (!row.cells.empty()) tbl.rows.push_back(std::move(row));
    }
  };
  for (const auto& ch : table_node.children) {
    if (ch.kind == md_kind_t::TableHead) append_section(ch, true);
    else if (ch.kind == md_kind_t::TableBody) append_section(ch, false);
  }
  if (!tbl.rows.empty()) {
    state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});
  }
}

void EmitFootnotes(const md_node_t& fn_section, MarkdownBuildState& state) {
  for (const auto& def : fn_section.children) {
    if (def.kind != md_kind_t::FootnoteDefinition) continue;
    const unsigned num = def.footnote_number > 0 ? def.footnote_number : 1u;
    Footnote fn;
    fn.id = std::to_string(num);
    fn.is_endnote = false;
    if (const auto it = state.footnote_anchor_blocks.find(num); it != state.footnote_anchor_blocks.end()) {
      fn.anchor_block = it->second;
    }
    for (const auto& ch : def.children) {
      OfficeParagraph p;
      InlineStyle st;
      if (ch.kind == md_kind_t::Paragraph) {
        for (const auto& in : ch.children) AppendInlineNode(in, p, st, state, fn.anchor_block);
      } else {
        AppendInlineNode(ch, p, st, state, fn.anchor_block);
      }
      if (!p.IsEmpty()) fn.paragraphs.push_back(std::move(p));
    }
    if (fn.paragraphs.empty()) {
      fn.paragraphs.push_back(OfficeParagraph{});
    }
    state.word.footnotes.push_back(std::move(fn));
  }
}

void EmitBlocks(const md_node_t& node, const BlockContext& ctx, std::uint32_t list_depth,
                MarkdownBuildState& state) {
  switch (node.kind) {
    case md_kind_t::Document:
      for (const auto& ch : node.children) EmitBlocks(ch, ctx, list_depth, state);
      break;
    case md_kind_t::Heading: {
      const std::size_t blk_idx = state.word.blocks.size();
      OfficeParagraph p;
      p.heading_level = std::clamp<std::uint32_t>(node.heading_level, 1u, 6u);
      p.style_id = "Heading" + std::to_string(p.heading_level);
      p.space_before_pt = (p.heading_level == 1) ? 12.0 : 8.0;
      p.space_after_pt = 4.0;
      ApplyBlockContext(p, ctx);
      InlineStyle st;
      st.bold = true;
      for (const auto& ch : node.children) AppendInlineNode(ch, p, st, state, blk_idx);
      if (p.heading_level == 1 && state.inferred_title.empty()) {
        state.inferred_title = p.PlainText();
      }
      state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
      break;
    }
    case md_kind_t::Paragraph: {
      const std::size_t blk_idx = state.word.blocks.size();
      OfficeParagraph p;
      p.space_after_pt = 6.0;
      ApplyBlockContext(p, ctx);
      InlineStyle st;
      const bool only_display_math =
          (node.children.size() == 1 && node.children.front().kind == md_kind_t::DisplayMath);
      if (only_display_math) p.align = ParagraphAlign::Center;
      for (const auto& ch : node.children) AppendInlineNode(ch, p, st, state, blk_idx);
      if (!p.IsEmpty()) {
        state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
      }
      break;
    }
    case md_kind_t::DisplayMath: {
      if (!node.text.empty()) {
        OfficeParagraph p;
        p.align = ParagraphAlign::Center;
        p.space_before_pt = 6.0;
        p.space_after_pt = 6.0;
        ApplyBlockContext(p, ctx);
        p.math_expressions.push_back(node.text);
        state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
      }
      break;
    }
    case md_kind_t::ThematicBreak:
      state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::HorizontalRule});
      break;
    case md_kind_t::CodeBlock: {
      std::string code = node.text;
      while (!code.empty() && (code.back() == '\n' || code.back() == '\r')) code.pop_back();
      OfficeParagraph p;
      p.shading_rgb = "F1F5F9";
      p.indent_left_pt = 12.0 + static_cast<double>(ctx.quote_depth) * 24.0;
      p.space_before_pt = 4.0;
      p.space_after_pt = 6.0;
      if (ctx.list.has_value()) p.list = ctx.list;
      OfficeRun r;
      r.text = std::move(code);
      r.monospace = true;
      r.font_family = "Consolas";
      r.color_rgb = "1E293B";
      p.runs.push_back(std::move(r));
      state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
      break;
    }
    case md_kind_t::BlockQuote: {
      BlockContext next = ctx;
      next.quote_depth += 1;
      if (next.shading_rgb.empty()) next.shading_rgb = "F8FAFC";
      for (const auto& ch : node.children) EmitBlocks(ch, next, list_depth, state);
      break;
    }
    case md_kind_t::Admonition: {
      const auto [label, bg_rgb] = AdmonitionPresentation(node.admonition_kind);
      OfficeParagraph hdr;
      hdr.shading_rgb = bg_rgb;
      hdr.indent_left_pt = 18.0 + static_cast<double>(ctx.quote_depth) * 24.0;
      hdr.space_before_pt = 4.0;
      hdr.space_after_pt = 2.0;
      hdr.runs.push_back(OfficeRun{.text = label, .bold = true, .color_rgb = "1E3A8A"});
      state.word.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(hdr)});

      BlockContext next = ctx;
      next.quote_depth += 1;
      next.shading_rgb = bg_rgb;
      for (const auto& ch : node.children) EmitBlocks(ch, next, list_depth, state);
      break;
    }
    case md_kind_t::UnorderedList:
      EmitList(node, false, ctx, list_depth, state);
      break;
    case md_kind_t::OrderedList:
      EmitList(node, true, ctx, list_depth, state);
      break;
    case md_kind_t::Table:
      EmitTable(node, state);
      break;
    case md_kind_t::FootnoteSection:
      EmitFootnotes(node, state);
      break;
    case md_kind_t::BlankLines:
      break;
    default:
      for (const auto& ch : node.children) EmitBlocks(ch, ctx, list_depth, state);
      break;
  }
}

} // namespace

OfficeResult<OfficeDocument> OfficeDocument::CreateWordFromMarkdown(std::string_view markdown,
                                                                    MarkdownImportOptions options) {
  if (markdown.size() >= 3 && static_cast<unsigned char>(markdown[0]) == 0xEF &&
      static_cast<unsigned char>(markdown[1]) == 0xBB && static_cast<unsigned char>(markdown[2]) == 0xBF) {
    markdown.remove_prefix(3);
  }

  markdown::ParseOptions md_opts;
  md_opts.tables = true;
  md_opts.strikethrough = true;
  md_opts.task_lists = options.parse_task_lists;
  md_opts.highlight = true;
  md_opts.insertions = true;
  md_opts.admonitions = options.parse_admonitions;
  md_opts.footnotes = options.parse_footnotes;
  md_opts.math = options.parse_math;

  md_doc_t parsed;
  try {
    parsed = markdown::ParseMarkdown(markdown, md_opts);
  } catch (const std::length_error& ex) {
    return OfficeResult<OfficeDocument>::Failure(
        {OfficeErrorCode::LimitExceeded, std::string("Markdown exceeds parser limits: ") + ex.what(), {}, std::nullopt});
  } catch (const std::exception& ex) {
    return OfficeResult<OfficeDocument>::Failure(
        {OfficeErrorCode::InvalidArgument, std::string("Failed to parse Markdown: ") + ex.what(), {}, std::nullopt});
  }

  OfficeDocument doc = OfficeDocument::CreateWord(options.title.empty() ? "Untitled Document" : options.title);
  WordDocument* word = doc.AsWord();
  word->blocks.clear();

  MarkdownBuildState state{options, *word, {}, 0, 0, {}};
  EmitBlocks(parsed.Root(), BlockContext{}, 0, state);

  if (options.title.empty() && !state.inferred_title.empty()) {
    doc.Metadata().title = state.inferred_title;
  }
  if (word->blocks.empty()) {
    word->blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = OfficeParagraph{}});
  }
  return OfficeResult<OfficeDocument>::Success(std::move(doc));
}

OfficeResult<OfficeDocument> OfficeDocument::CreateWordFromMarkdown(const File& file,
                                                                    MarkdownImportOptions options) {
  auto raw = file.ReadBytes();
  if (!raw.Succeeded()) {
    OfficeErrorCode code = OfficeErrorCode::IoError;
    if (raw.Error().code == IoErrorCode::NotFound) code = OfficeErrorCode::FileNotFound;
    else if (raw.Error().code == IoErrorCode::TooLarge) code = OfficeErrorCode::LimitExceeded;
    return OfficeResult<OfficeDocument>::Failure({code, raw.Error().message, {}, raw.Error()});
  }
  const std::string_view sv(reinterpret_cast<const char*>(raw.Value().data()), raw.Value().size());
  if (options.title.empty()) {
    const std::filesystem::path p = Utf8ToFsPath(file.Path());
    const auto stem = p.stem().u8string();
    if (!stem.empty()) options.title.assign(reinterpret_cast<const char*>(stem.data()), stem.size());
  }
  return CreateWordFromMarkdown(sv, std::move(options));
}

} // namespace huxerui::office
