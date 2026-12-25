#include "ooxml/format_writers.h"
#include "core/comments.h"
#include "render/math_layout.h"
#include "ooxml/opc.h"
#include "core/word_fields.h"

#define STBI_NO_STDIO
#define STBI_NO_HDR
#define STBI_NO_PIC
#define STBI_NO_PNM
#include <stb_image.h>

#include <algorithm>
#include <atomic>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <functional>
#include <optional>
#include <unordered_map>
#include <unordered_set>
#include <utility>

namespace huxerui::office::internal {

namespace {

struct CustomNumRegistry {
  struct LevelSpec {
    std::string fmt;
    std::string lvl_text;
    std::uint32_t start = 1;
    bool is_ordered = true;
  };
  struct SeriesSpec {
    std::string emitted_id;
    std::unordered_map<std::uint32_t, LevelSpec> levels;
  };
  std::unordered_map<std::string, std::size_t> key_to_idx;
  std::vector<SeriesSpec> series;
  std::uint32_t next_id = 3;

  std::string ResolveNumId(const ListInfo& info) {
    const bool is_checklist = !info.is_ordered &&
                              (info.marker == "[ ]" || info.marker == "[x]" ||
                               info.marker == "\xE2\x98\x90" || info.marker == "\xE2\x98\x91" ||
                               info.level_text == "[ ]" || info.level_text == "[x]" ||
                               info.level_text == "\xE2\x98\x90" || info.level_text == "\xE2\x98\x91");
    if (is_checklist) {
      const bool checked = (info.marker == "[x]" || info.marker == "\xE2\x98\x91" ||
                            info.level_text == "[x]" || info.level_text == "\xE2\x98\x91");
      const std::string glyph = checked ? "\xE2\x98\x91" : "\xE2\x98\x90";
      const std::string key = checked ? "chk:1" : "chk:0";
      std::size_t idx = 0;
      if (auto it = key_to_idx.find(key); it != key_to_idx.end()) {
        idx = it->second;
      } else {
        idx = series.size();
        key_to_idx.emplace(key, idx);
        SeriesSpec s;
        s.emitted_id = std::to_string(next_id++);
        series.push_back(std::move(s));
      }
      const std::uint32_t lv = std::min<std::uint32_t>(info.level, 8);
      series[idx].levels.try_emplace(lv, LevelSpec{
          .fmt = "bullet",
          .lvl_text = glyph,
          .start = 1,
          .is_ordered = false,
      });
      return series[idx].emitted_id;
    }
    auto is_default_bullet_text = [](std::string_view lt) {
      return lt.empty() || lt == "\xE2\x80\xA2" || lt == "\xE2\x97\xA6" || lt == "\xE2\x96\xAA";
    };
    auto is_default_ordered_text = [](std::string_view lt, std::uint32_t lvl) {
      if (lt.empty()) return true;
      if (lvl == 0) return lt == "%1.";
      if (lvl == 1) return lt == "%1.%2.";
      if (lvl == 2) return lt == "%1.%2.%3.";
      if (lvl == 3) return lt == "%1.%2.%3.%4.";
      return false;
    };
    auto is_default_ordered_fmt = [](std::string_view fmt, std::uint32_t lvl) {
      if (fmt.empty()) return true;
      if (lvl == 0 || lvl == 3) return fmt == "decimal";
      if (lvl == 1) return fmt == "lowerLetter";
      if (lvl == 2) return fmt == "lowerRoman";
      return false;
    };
    const bool is_default =
        info.start <= 1 &&
        (info.num_id.empty() || info.num_id == "1" || info.num_id == "2") &&
        (info.is_ordered
             ? (is_default_ordered_fmt(info.format, info.level) && is_default_ordered_text(info.level_text, info.level))
             : ((info.format.empty() || info.format == "bullet") && is_default_bullet_text(info.level_text)));
    if (is_default) return info.is_ordered ? "2" : "1";
    const std::string key = !info.num_id.empty()
                                ? ("id:" + info.num_id)
                                : ("spec:" + std::string(info.is_ordered ? "O|" : "B|") + info.format + "|" +
                                   info.level_text + "|" + std::to_string(info.start));
    std::size_t idx = 0;
    if (auto it = key_to_idx.find(key); it != key_to_idx.end()) {
      idx = it->second;
    } else {
      idx = series.size();
      key_to_idx.emplace(key, idx);
      SeriesSpec s;
      s.emitted_id = std::to_string(next_id++);
      series.push_back(std::move(s));
    }
    const std::uint32_t lv = std::min<std::uint32_t>(info.level, 8);
    series[idx].levels.try_emplace(lv, LevelSpec{
        .fmt = info.format.empty() ? (info.is_ordered ? std::string("decimal") : std::string("bullet")) : info.format,
        .lvl_text = info.level_text,
        .start = std::max<std::uint32_t>(1, info.start),
        .is_ordered = info.is_ordered,
    });
    return series[idx].emitted_id;
  }
};

pugi::xml_node AppendDocxParagraph(pugi::xml_node parent,
                         const OfficeParagraph& p,
                         std::vector<std::pair<std::string, std::string>>& ext_links,
                         PageNumberFormat format = PageNumberFormat::SimpleNumber,
                         CustomNumRegistry* num_reg = nullptr,
                         std::uint32_t* next_rev_id = nullptr,
                         const std::function<void(pugi::xml_node, const std::string&)>& emit_inline_image = {}) {
  const auto height = p.line_height;
  auto pnode = parent.append_child("w:p");
  const bool has_spacing = (p.space_before_pt > 0.01 || p.space_after_pt > 0.01 ||
                            std::fabs(p.line_spacing - 1.15) > 0.001 || height.rule != LineHeightRule::Multiple);
  const bool has_ind = (p.indent_left_pt > 0.01 || p.indent_right_pt > 0.01 || std::fabs(p.first_line_indent_pt) > 0.01);
  const std::string shd_rgb = NormalizeRgb6(p.shading_rgb);
  if (p.heading_level > 0 || !p.style_id.empty() || p.align != ParagraphAlign::Default ||
      p.list.has_value() || has_spacing || has_ind || !shd_rgb.empty() ||
      p.page_break_before || p.keep_with_next || p.keep_lines_together || !p.widow_control ||
      !p.tab_stops.empty()) {
    auto ppr = pnode.append_child("w:pPr");
    if (p.heading_level >= 1 && p.heading_level <= 6) {
      const std::string sid = !p.style_id.empty() ? p.style_id : ("Heading" + std::to_string(p.heading_level));
      ppr.append_child("w:pStyle").append_attribute("w:val") = sid.c_str();
      ppr.append_child("w:outlineLvl").append_attribute("w:val") =
          static_cast<unsigned>(p.heading_level - 1);
    } else if (!p.style_id.empty()) {
      ppr.append_child("w:pStyle").append_attribute("w:val") = p.style_id.c_str();
    }
    if (p.keep_with_next) ppr.append_child("w:keepNext");
    if (p.keep_lines_together) ppr.append_child("w:keepLines");
    if (p.page_break_before) ppr.append_child("w:pageBreakBefore");
    if (!p.widow_control) ppr.append_child("w:widowControl").append_attribute("w:val") = "0";
    if (p.list.has_value()) {
      auto np = ppr.append_child("w:numPr");
      np.append_child("w:ilvl").append_attribute("w:val") = p.list->level;
      const std::string nid = num_reg ? num_reg->ResolveNumId(*p.list) : (p.list->is_ordered ? "2" : "1");
      np.append_child("w:numId").append_attribute("w:val") = nid.c_str();
    }
    if (!shd_rgb.empty()) {
      auto shd = ppr.append_child("w:shd");
      shd.append_attribute("w:val") = "clear";
      shd.append_attribute("w:color") = "auto";
      shd.append_attribute("w:fill") = shd_rgb.c_str();
    }
    if (!p.tab_stops.empty()) {
      auto tabs = ppr.append_child("w:tabs");
      for (const auto& ts : p.tab_stops) {
        auto t = tabs.append_child("w:tab");
        const char* v = "left";
        if (ts.align == TabAlign::Center) v = "center";
        else if (ts.align == TabAlign::Right) v = "right";
        else if (ts.align == TabAlign::Decimal) v = "decimal";
        t.append_attribute("w:val") = v;
        t.append_attribute("w:pos") = static_cast<int>(std::llround(ts.position_pt * 20.0));
      }
    }
    if (has_spacing) {
      auto sp = ppr.append_child("w:spacing");
      if (p.space_before_pt > 0.01) sp.append_attribute("w:before") = static_cast<int>(std::llround(p.space_before_pt * 20.0));
      if (p.space_after_pt > 0.01) sp.append_attribute("w:after") = static_cast<int>(std::llround(p.space_after_pt * 20.0));
      if (height.rule != LineHeightRule::Multiple) {
        sp.append_attribute("w:line") = static_cast<int>(std::llround(height.points * 20));
        sp.append_attribute("w:lineRule") = height.rule == LineHeightRule::Exact ? "exact" : "atLeast";
      } else if (p.line_spacing > 0.1) {
        sp.append_attribute("w:line") = static_cast<int>(std::llround(p.line_spacing * 240.0));
        sp.append_attribute("w:lineRule") = "auto";
      }
    }
    if (has_ind) {
      auto ind = ppr.append_child("w:ind");
      if (p.indent_left_pt > 0.01) ind.append_attribute("w:left") = static_cast<int>(std::llround(p.indent_left_pt * 20.0));
      if (p.indent_right_pt > 0.01) ind.append_attribute("w:right") = static_cast<int>(std::llround(p.indent_right_pt * 20.0));
      if (p.first_line_indent_pt > 0.01) {
        ind.append_attribute("w:firstLine") = static_cast<int>(std::llround(p.first_line_indent_pt * 20.0));
      } else if (p.first_line_indent_pt < -0.01) {
        ind.append_attribute("w:hanging") = static_cast<int>(std::llround(-p.first_line_indent_pt * 20.0));
      }
    }
    if (p.align != ParagraphAlign::Default) {
      const char* jc = "left";
      if (p.align == ParagraphAlign::Center) jc = "center";
      else if (p.align == ParagraphAlign::Right) jc = "right";
      else if (p.align == ParagraphAlign::Justify) jc = "both";
      ppr.append_child("w:jc").append_attribute("w:val") = jc;
    }
  }

  std::uint32_t fallback_rev_id = 1;
  auto alloc_rev_id = [&]() -> std::uint32_t {
    return next_rev_id ? (*next_rev_id)++ : fallback_rev_id++;
  };
  for (const auto& run : p.runs) {
    pugi::xml_node container = pnode;
    if (!run.hyperlink.empty()) {
      container = pnode.append_child("w:hyperlink");
      if (run.hyperlink.front() == '#' && run.hyperlink.size() > 1) {
        container.append_attribute("w:anchor") = run.hyperlink.substr(1).c_str();
      } else {
        const std::string rid = "rLink" + std::to_string(ext_links.size() + 1);
        ext_links.emplace_back(rid, run.hyperlink);
        container.append_attribute("r:id") = rid.c_str();
      }
    }
    if (run.is_insertion) {
      auto ins = container.append_child("w:ins");
      ins.append_attribute("w:id") = alloc_rev_id();
      ins.append_attribute("w:author") = run.revision_author.c_str();
      ins.append_attribute("w:date") = run.revision_date.c_str();
      container = ins;
    } else if (run.is_deletion) {
      auto del = container.append_child("w:del");
      del.append_attribute("w:id") = alloc_rev_id();
      del.append_attribute("w:author") = run.revision_author.c_str();
      del.append_attribute("w:date") = run.revision_date.c_str();
      container = del;
    }

    if (run.page_field) {
      container = container.append_child("w:fldSimple");
      container.append_attribute("w:instr") = *run.page_field == PageField::Total ? "NUMPAGES" :
          format == PageNumberFormat::RomanLower ? "PAGE \\* roman" : "PAGE";
      container.append_attribute("w:dirty") = "true";
    } else if (!run.merge_field.empty()) {
      container = container.append_child("w:fldSimple");
      const std::string instr = " MERGEFIELD " + run.merge_field + " ";
      container.append_attribute("w:instr") = instr.c_str();
    } else if (!run.dynamic_field.empty()) {
      container = container.append_child("w:fldSimple");
      const std::string instr = " " + run.dynamic_field + " ";
      container.append_attribute("w:instr") = instr.c_str();
      container.append_attribute("w:dirty") = "true";
    }
    auto rnode = container.append_child("w:r");
    if (!run.footnote_ref_id.empty() || !run.endnote_ref_id.empty()) {
      auto rpr = rnode.append_child("w:rPr");
      rpr.append_child("w:rStyle").append_attribute("w:val") =
          run.endnote_ref_id.empty() ? "FootnoteReference" : "EndnoteReference";
      rpr.append_child("w:vertAlign").append_attribute("w:val") = "superscript";
      if (!run.color_rgb.empty()) {
        const std::string cnorm = NormalizeRgb6(run.color_rgb);
        if (!cnorm.empty()) rpr.append_child("w:color").append_attribute("w:val") = cnorm.c_str();
      }
      if (!run.footnote_ref_id.empty()) {
        rnode.append_child("w:footnoteReference").append_attribute("w:id") = run.footnote_ref_id.c_str();
      } else {
        rnode.append_child("w:endnoteReference").append_attribute("w:id") = run.endnote_ref_id.c_str();
      }
      continue;
    }
    if (run.bold || run.italic || run.underline || run.strikethrough || run.hidden ||
        run.superscript || run.subscript || !run.highlight.empty() ||
        run.font_size_pt.has_value() || !run.color_rgb.empty() || !run.font_family.empty() ||
        !run.east_asia_font.empty() || std::fabs(run.char_spacing_pt) > 0.01 || run.char_scale_percent != 100) {
      auto rpr = rnode.append_child("w:rPr");
      if (!run.font_family.empty() || !run.east_asia_font.empty()) {
        auto rf = rpr.append_child("w:rFonts");
        if (!run.font_family.empty()) {
          rf.append_attribute("w:ascii") = run.font_family.c_str();
          rf.append_attribute("w:hAnsi") = run.font_family.c_str();
        }
        if (!run.east_asia_font.empty()) {
          rf.append_attribute("w:eastAsia") = run.east_asia_font.c_str();
        }
      }
      if (run.bold) rpr.append_child("w:b");
      if (run.italic) rpr.append_child("w:i");
      if (run.strikethrough) rpr.append_child("w:strike");
      if (run.hidden) rpr.append_child("w:vanish");
      if (!run.color_rgb.empty()) {
        const std::string cnorm = NormalizeRgb6(run.color_rgb);
        if (!cnorm.empty()) rpr.append_child("w:color").append_attribute("w:val") = cnorm.c_str();
      }
      if (run.font_size_pt) {
        rpr.append_child("w:sz").append_attribute("w:val") =
            static_cast<int>(std::llround(*run.font_size_pt * 2.0));
      }
      if (std::fabs(run.char_spacing_pt) > 0.01) {
        rpr.append_child("w:spacing").append_attribute("w:val") =
            static_cast<int>(std::llround(run.char_spacing_pt * 20.0));
      }
      if (run.char_scale_percent != 100) {
        rpr.append_child("w:w").append_attribute("w:val") = std::clamp(run.char_scale_percent, 50, 200);
      }
      if (!run.highlight.empty()) {
        const std::string hnorm = NormalizeRgb6(run.highlight);
        if (!hnorm.empty()) {
          auto shd = rpr.append_child("w:shd");
          shd.append_attribute("w:val") = "clear";
          shd.append_attribute("w:color") = "auto";
          shd.append_attribute("w:fill") = hnorm.c_str();
        } else {
          rpr.append_child("w:highlight").append_attribute("w:val") = run.highlight.c_str();
        }
      }
      if (run.underline) rpr.append_child("w:u").append_attribute("w:val") = "single";
      if (run.superscript) rpr.append_child("w:vertAlign").append_attribute("w:val") = "superscript";
      else if (run.subscript) rpr.append_child("w:vertAlign").append_attribute("w:val") = "subscript";
    }
    std::size_t start = 0;
    while (start < run.text.size()) {
      const auto end = run.text.find_first_of("\t\n", start);
      if (end != start) {
        auto tnode = rnode.append_child(run.is_deletion ? "w:delText" : "w:t");
        tnode.append_attribute("xml:space") = "preserve";
        tnode.text().set(run.text.substr(start, end - start).c_str());
      }
      if (end == std::string::npos) break;
      rnode.append_child(run.text[end] == '\t' ? "w:tab" : "w:br");
      start = end + 1;
    }
  }
  if (!p.math_expressions.empty()) {
    for (const auto& expr : p.math_expressions) {
      if (expr.empty()) continue;
      auto om = pnode.append_child("m:oMath");
      // Native OOXML matrix serialization for LaTeX \begin{pmatrix|bmatrix|matrix} ... \end{...}
      const std::size_t mat_beg = expr.find("\\begin{");
      const std::size_t mat_end = (mat_beg != std::string::npos) ? expr.find("\\end{", mat_beg) : std::string::npos;
      if (mat_beg != std::string::npos && mat_end != std::string::npos) {
        const std::size_t env_end = expr.find('}', mat_beg + 7);
        const std::string env = (env_end != std::string::npos) ? expr.substr(mat_beg + 7, env_end - (mat_beg + 7)) : "";
        if ((env == "pmatrix" || env == "bmatrix" || env == "matrix") && env_end != std::string::npos && env_end < mat_end) {
          if (mat_beg > 0) EmitOmmlNode(om, ParseMathExpression(expr.substr(0, mat_beg)));
          pugi::xml_node mat_parent = om;
          if (env == "pmatrix" || env == "bmatrix") {
            auto d = om.append_child("m:d");
            auto dpr = d.append_child("m:dPr");
            dpr.append_child("m:begChr").append_attribute("m:val") = (env == "bmatrix") ? "[" : "(";
            dpr.append_child("m:endChr").append_attribute("m:val") = (env == "bmatrix") ? "]" : ")";
            mat_parent = d.append_child("m:e");
          }
          auto mnode = mat_parent.append_child("m:m");
          const std::string body = expr.substr(env_end + 1, mat_end - (env_end + 1));
          std::size_t rpos = 0;
          while (rpos <= body.size()) {
            const std::size_t rsep = body.find("\\\\", rpos);
            const std::string row_s = (rsep == std::string::npos) ? body.substr(rpos) : body.substr(rpos, rsep - rpos);
            auto mr = mnode.append_child("m:mr");
            std::size_t cpos = 0;
            while (cpos <= row_s.size()) {
              const std::size_t csep = row_s.find('&', cpos);
              const std::string cell_s = (csep == std::string::npos) ? row_s.substr(cpos) : row_s.substr(cpos, csep - cpos);
              auto ce = mr.append_child("m:e");
              EmitOmmlNode(ce, ParseMathExpression(cell_s));
              if (csep == std::string::npos) break;
              cpos = csep + 1;
            }
            if (rsep == std::string::npos) break;
            rpos = rsep + 2;
          }
          const std::size_t tail_start = expr.find('}', mat_end);
          if (tail_start != std::string::npos && tail_start + 1 < expr.size()) {
            EmitOmmlNode(om, ParseMathExpression(expr.substr(tail_start + 1)));
          }
          continue;
        }
      }
      EmitOmmlNode(om, ParseMathExpression(expr));
    }
  }
  if (emit_inline_image && !p.image_ids.empty()) {
    for (const auto& img_id : p.image_ids) {
      if (!img_id.empty()) emit_inline_image(pnode, img_id);
    }
  }
  if (!p.bookmarks.empty()) {
    static std::atomic<std::uint32_t> bm_seq{1000};
    for (const auto& bm : p.bookmarks) {
      if (bm.empty()) continue;
      auto bs = pnode.append_child("w:bookmarkStart");
      const std::uint32_t bid = bm_seq.fetch_add(1, std::memory_order_relaxed);
      bs.append_attribute("w:id") = bid;
      bs.append_attribute("w:name") = bm.c_str();
      auto be = pnode.append_child("w:bookmarkEnd");
      be.append_attribute("w:id") = bid;
    }
  }
  return pnode;
}

} // namespace

OfficeResult<Bytes> SerializeDocx(const OfficeDocument& doc, const WriteOptions& opts) {
  const WordDocument* w = doc.AsWord();
  if (!w) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document does not contain Word content", {}, std::nullopt});
  }

  std::vector<ZipWriteEntry> entries;
  pugi::xml_document ct;
  AddXmlDecl(ct);
  auto troot = ct.append_child("Types");
  troot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/content-types";
  std::unordered_map<std::string, bool> registered_exts;
  auto add_def = [&](const std::string& ext, const char* mime) {
    if (registered_exts.count(ext)) return;
    registered_exts[ext] = true;
    auto d = troot.append_child("Default");
    d.append_attribute("Extension") = ext.c_str();
    d.append_attribute("ContentType") = mime;
  };
  auto add_ovr = [&](const std::string& part, const char* mime) {
    auto o = troot.append_child("Override");
    o.append_attribute("PartName") = part.c_str();
    o.append_attribute("ContentType") = mime;
  };
  const PackageImpl* source_pkg = PackageImpl::Source(doc);
  const bool has_vba = source_pkg && source_pkg->Store().FindEntry("word/vbaProject.bin", true) != nullptr;
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/word/document.xml",
          has_vba ? "application/vnd.ms-word.document.macroEnabled.main+xml"
                  : "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
  add_ovr("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
  add_ovr("/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");

  pugi::xml_document drels;
  AddXmlDecl(drels);
  auto dr = drels.append_child("Relationships");
  dr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  auto add_drel = [&](const std::string& id, const char* type, const std::string& target, bool ext = false) {
    auto r = dr.append_child("Relationship");
    r.append_attribute("Id") = id.c_str();
    r.append_attribute("Type") = type;
    r.append_attribute("Target") = target.c_str();
    if (ext) r.append_attribute("TargetMode") = "External";
  };
  add_drel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
  add_drel("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", "numbering.xml");
  if (has_vba) {
    add_def("bin", "application/vnd.ms-office.vbaProject");
    add_drel("rVbaProject", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin");
    auto copy_vba_part = [&](const char* part_path, const char* ovr_mime) {
      if (const ZipEntryMeta* ent = source_pkg->Store().FindEntry(part_path, true)) {
        if (auto raw = source_pkg->Store().ReadEntry(*ent, source_pkg->Options().max_part_bytes); raw.Succeeded()) {
          entries.push_back(ZipWriteEntry{.path = part_path, .data = std::move(raw.Value()), .compress = opts.compress});
          if (ovr_mime) add_ovr(std::string("/") + part_path, ovr_mime);
        }
      }
    };
    copy_vba_part("word/vbaProject.bin", nullptr);
    copy_vba_part("word/vbaData.xml", "application/vnd.ms-word.vbaData+xml");
    copy_vba_part("word/_rels/vbaProject.bin.rels", nullptr);
  }

  std::unordered_map<std::string, std::string> img_rid_map;
  std::size_t next_img_idx = 1;
  auto ensure_word_image = [&](const std::string& media_id) -> OfficeResult<std::string> {
    if (auto it = img_rid_map.find(media_id); it != img_rid_map.end()) return OfficeResult<std::string>::Success(it->second);
    const MediaAsset* asset = doc.FindMedia(media_id);
    auto data = PackageImpl::ReadMedia(doc, media_id);
    if (!data.Succeeded()) return OfficeResult<std::string>::Failure(std::move(data.Error()));
    const std::string ext = MediaExtFromMimeOrPath(*asset);
    add_def(ext, MimeForImageExt(ext));
    const std::string idx_s = std::to_string(next_img_idx++);
    const std::string fname = "image" + idx_s + "." + ext;
    const std::string rid = "rImg" + idx_s;
    entries.push_back(ZipWriteEntry{
        .path = "word/media/" + fname,
        .data = std::move(data.Value()),
        .compress = false,
    });
    add_drel(rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "media/" + fname);
    img_rid_map.emplace(media_id, rid);
    return OfficeResult<std::string>::Success(rid);
  };

  std::vector<std::pair<std::string, std::string>> ext_links;
  pugi::xml_document body_doc;
  AddXmlDecl(body_doc);
  auto root = body_doc.append_child("w:document");
  root.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  root.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  root.append_attribute("xmlns:wp") = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  root.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
  root.append_attribute("xmlns:pic") = "http://schemas.openxmlformats.org/drawingml/2006/picture";
  root.append_attribute("xmlns:c") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  root.append_attribute("xmlns:wps") = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
  root.append_attribute("xmlns:m") = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  std::size_t next_word_chart_idx = 1;

  if (const std::string bg_rgb = NormalizeRgb6(w->page_color_rgb); !bg_rgb.empty()) {
    root.append_child("w:background").append_attribute("w:color") = bg_rgb.c_str();
  }
  if (!w->watermark_text.empty()) {
    root.append_attribute("xmlns:mc") = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    root.append_attribute("xmlns:hvo") = kVideoMetadata;
    root.append_attribute("mc:Ignorable") = "hvo";
    root.append_attribute("hvo:watermark") = w->watermark_text.c_str();
  }

  VideoParts videos{doc, entries, troot};
  auto body = root.append_child("w:body");
  std::uint32_t doc_pr_id = 1;

  auto resolve_image_aspect = [&](const MediaAsset* asset) -> double {
    if (asset && asset->height_pt.value_or(0) > 0 && asset->width_pt.value_or(0) > 0) {
      return *asset->height_pt / *asset->width_pt;
    }
    if (asset) {
      auto raw = PackageImpl::ReadMedia(doc, asset->id);
      if (raw.Succeeded() && !raw->empty()) {
        int iw = 0, ih = 0, ich = 0;
        if (stbi_info_from_memory(reinterpret_cast<const stbi_uc*>(raw->data()),
                                  static_cast<int>(raw->size()), &iw, &ih, &ich) &&
            iw > 0 && ih > 0) {
          return static_cast<double>(ih) / static_cast<double>(iw);
        }
      }
    }
    return 0.5625;
  };
  auto emit_inline_image_run = [&](pugi::xml_node pnode, const std::string& img_id) {
    auto rel = ensure_word_image(img_id);
    if (!rel.Succeeded()) return;
    const MediaAsset* asset = doc.FindMedia(img_id);
    const double w_pt = (asset && asset->width_pt.value_or(0) > 0) ? *asset->width_pt : 180.0;
    const double h_pt = (asset && asset->height_pt.value_or(0) > 0) ? *asset->height_pt
                                                                    : (w_pt * resolve_image_aspect(asset));
    const long long cx = static_cast<long long>(std::llround(w_pt * 12700.0));
    const long long cy = static_cast<long long>(std::llround(h_pt * 12700.0));
    auto inl = pnode.append_child("w:r").append_child("w:drawing").append_child("wp:inline");
    auto ext = inl.append_child("wp:extent");
    ext.append_attribute("cx") = cx;
    ext.append_attribute("cy") = cy;
    auto dpr = inl.append_child("wp:docPr");
    dpr.append_attribute("id") = doc_pr_id++;
    dpr.append_attribute("name") = "Picture";
    if (asset && !asset->alt_text.empty()) dpr.append_attribute("descr") = asset->alt_text.c_str();
    auto gd = inl.append_child("a:graphic").append_child("a:graphicData");
    gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    auto pic = gd.append_child("pic:pic");
    auto nv = pic.append_child("pic:nvPicPr");
    auto cnv = nv.append_child("pic:cNvPr");
    cnv.append_attribute("id") = doc_pr_id++;
    cnv.append_attribute("name") = "Picture";
    nv.append_child("pic:cNvPicPr");
    auto bf = pic.append_child("pic:blipFill");
    bf.append_child("a:blip").append_attribute("r:embed") = rel->c_str();
    bf.append_child("a:stretch").append_child("a:fillRect");
    auto sppr = pic.append_child("pic:spPr");
    auto xfrm = sppr.append_child("a:xfrm");
    auto off = xfrm.append_child("a:off");
    off.append_attribute("x") = "0";
    off.append_attribute("y") = "0";
    auto xext = xfrm.append_child("a:ext");
    xext.append_attribute("cx") = cx;
    xext.append_attribute("cy") = cy;
    sppr.append_child("a:prstGeom").append_attribute("prst") = "rect";
  };

  std::vector<std::string> comment_ids;
  std::unordered_set<std::string> used_ids;
  std::unordered_map<std::size_t, std::vector<std::size_t>> block_comments;
  std::size_t next_id = 1;
  for (const auto& comment : w->comments) {
    auto id = comment.id;
    while (id.empty() || !used_ids.insert(id).second) id = std::to_string(next_id++);
    if (auto block = WordCommentBlock(comment.anchor)) {
      block_comments[*block].push_back(comment_ids.size());
    }
    comment_ids.push_back(std::move(id));
  }

  CustomNumRegistry custom_nums;
  std::uint32_t next_rev_id = 1;

  auto write_docx_table = [&](auto&& self, pugi::xml_node parent_node, const OfficeTable& table_data,
                              std::vector<std::pair<std::string, std::string>>& target_links,
                              CustomNumRegistry* target_nums,
                              const std::function<void(pugi::xml_node, const std::string&)>& img_emitter) -> void {
    auto tbl = parent_node.append_child("w:tbl");
    auto tblpr = tbl.append_child("w:tblPr");
    if (!table_data.style_id.empty()) {
      tblpr.append_child("w:tblStyle").append_attribute("w:val") = table_data.style_id.c_str();
    }
    if (table_data.width_pt) {
      auto tw = tblpr.append_child("w:tblW");
      tw.append_attribute("w:w") = static_cast<int>(std::llround(*table_data.width_pt * 20.0));
      tw.append_attribute("w:type") = "dxa";
    } else if (table_data.width_percent < 99.5) {
      auto tw = tblpr.append_child("w:tblW");
      tw.append_attribute("w:w") = static_cast<int>(std::llround(std::clamp(table_data.width_percent, 10.0, 100.0) * 50.0));
      tw.append_attribute("w:type") = "pct";
    }
    if (table_data.table_align == ParagraphAlign::Center || table_data.table_align == ParagraphAlign::Right) {
      tblpr.append_child("w:jc").append_attribute("w:val") =
          (table_data.table_align == ParagraphAlign::Center) ? "center" : "right";
    }
    if (!table_data.caption.empty()) {
      tblpr.append_child("w:tblCaption").append_attribute("w:val") = table_data.caption.c_str();
    }
    auto tborders = tblpr.append_child("w:tblBorders");
    const std::string bcol = NormalizeRgb6(table_data.border_color_rgb).empty()
                                 ? std::string("CBD5E1")
                                 : NormalizeRgb6(table_data.border_color_rgb);
    const TableBorderSides sides = table_data.EffectiveBorders();
    const int bsz = std::clamp(static_cast<int>(std::llround(table_data.border_width_pt * 8.0)), 2, 96);
    auto emit_tb = [&](const char* side, bool on) {
      auto n = tborders.append_child(side);
      n.append_attribute("w:val") = on ? "single" : "none";
      if (on) {
        n.append_attribute("w:sz") = bsz;
        n.append_attribute("w:space") = "0";
        n.append_attribute("w:color") = bcol.c_str();
      }
    };
    emit_tb("w:top", sides.top);
    emit_tb("w:left", sides.left);
    emit_tb("w:bottom", sides.bottom);
    emit_tb("w:right", sides.right);
    emit_tb("w:insideH", sides.inside_h);
    emit_tb("w:insideV", sides.inside_v);
    auto write_margins = [](pugi::xml_node mar, const TableCellMargins& margins) {
      auto emit = [&](const char* side, double points) {
        auto m = mar.append_child(side);
        m.append_attribute("w:w") = static_cast<int>(std::llround(std::max(0.0, points) * 20.0));
        m.append_attribute("w:type") = "dxa";
      };
      emit("w:top", margins.top);
      emit("w:left", margins.left);
      emit("w:bottom", margins.bottom);
      emit("w:right", margins.right);
    };
    if (table_data.cell_margins || std::fabs(table_data.cell_padding_pt - 5.4) > 0.05) {
      const double pad = table_data.cell_padding_pt;
      write_margins(tblpr.append_child("w:tblCellMar"), table_data.cell_margins.value_or(TableCellMargins{pad, pad}));
    }
    auto tlook = tblpr.append_child("w:tblLook");
    tlook.append_attribute("w:firstRow") = "1";
    tlook.append_attribute("w:noHBand") = table_data.banded_rows ? "0" : "1";

    if (!table_data.col_widths_pt.empty()) {
      auto grid = tbl.append_child("w:tblGrid");
      for (double w_pt : table_data.col_widths_pt) {
        grid.append_child("w:gridCol").append_attribute("w:w") = static_cast<int>(std::round(w_pt * 20.0));
      }
    }
    for (const auto& row : table_data.rows) {
      auto tr = tbl.append_child("w:tr");
      if (row.is_header_row || row.min_height_pt > 0.0 || row.cant_split) {
        auto trpr = tr.append_child("w:trPr");
        if (row.cant_split) trpr.append_child("w:cantSplit");
        if (row.is_header_row) trpr.append_child("w:tblHeader");
        if (row.min_height_pt > 0.0) {
          auto height = trpr.append_child("w:trHeight");
          height.append_attribute("w:val") = static_cast<int>(std::round(row.min_height_pt * 20.0));
          if (row.exact_height) height.append_attribute("w:hRule") = "exact";
        }
      }
      std::uint32_t skip_horiz = 0;
      for (const auto& cell : row.cells) {
        if (skip_horiz > 0) {
          --skip_horiz;
          continue;
        }
        if (cell.col_span > 1) skip_horiz = cell.col_span - 1;
        auto tc = tr.append_child("w:tc");
        auto tcpr = tc.append_child("w:tcPr");
        if (cell.col_span > 1) tcpr.append_child("w:gridSpan").append_attribute("w:val") = cell.col_span;
        if (cell.row_span > 1) tcpr.append_child("w:vMerge").append_attribute("w:val") = "restart";
        else if (cell.is_merged_continuation) tcpr.append_child("w:vMerge");
        if (const std::string cshd = NormalizeRgb6(cell.background_rgb); !cshd.empty()) {
          auto shd = tcpr.append_child("w:shd");
          shd.append_attribute("w:val") = "clear";
          shd.append_attribute("w:color") = "auto";
          shd.append_attribute("w:fill") = cshd.c_str();
        }
        const bool has_cell_borders =
            cell.border_top_style != CellBorderStyle::None ||
            cell.border_bottom_style != CellBorderStyle::None ||
            cell.border_left_style != CellBorderStyle::None ||
            cell.border_right_style != CellBorderStyle::None ||
            cell.border_diag_down_style != CellBorderStyle::None ||
            cell.border_diag_up_style != CellBorderStyle::None;
        if (has_cell_borders) {
          auto tcb = tcpr.append_child("w:tcBorders");
          const std::string cbcol = NormalizeRgb6(cell.border_rgb).empty() ? bcol : NormalizeRgb6(cell.border_rgb);
          auto emit_cb = [&](const char* side, CellBorderStyle st) {
            if (st == CellBorderStyle::None) return;
            auto bn = tcb.append_child(side);
            const char* val = "single";
            int sz = 4;
            if (st == CellBorderStyle::Medium) { val = "single"; sz = 12; }
            else if (st == CellBorderStyle::Thick) { val = "thick"; sz = 18; }
            else if (st == CellBorderStyle::Dashed) { val = "dashed"; sz = 6; }
            else if (st == CellBorderStyle::Double) { val = "double"; sz = 6; }
            bn.append_attribute("w:val") = val;
            bn.append_attribute("w:sz") = sz;
            bn.append_attribute("w:space") = "0";
            bn.append_attribute("w:color") = cbcol.c_str();
          };
          emit_cb("w:top", cell.border_top_style);
          emit_cb("w:left", cell.border_left_style);
          emit_cb("w:bottom", cell.border_bottom_style);
          emit_cb("w:right", cell.border_right_style);
          emit_cb("w:tl2br", cell.border_diag_down_style);
          emit_cb("w:tr2bl", cell.border_diag_up_style);
        }
        if (cell.margins) write_margins(tcpr.append_child("w:tcMar"), *cell.margins);
        if (cell.vertical_align == TableVerticalAlign::Center) {
          tcpr.append_child("w:vAlign").append_attribute("w:val") = "center";
        } else if (cell.vertical_align == TableVerticalAlign::Bottom) {
          tcpr.append_child("w:vAlign").append_attribute("w:val") = "bottom";
        }
        for (const auto& p : cell.paragraphs) {
          AppendDocxParagraph(tc, p, target_links, PageNumberFormat::SimpleNumber, target_nums, &next_rev_id, img_emitter);
        }
        for (const auto& nt : cell.nested_tables) self(self, tc, nt, target_links, target_nums, img_emitter);
        // OOXML requires at least one <w:p> as the final child of <w:tc> (even after nested <w:tbl>).
        if (cell.paragraphs.empty() || !cell.nested_tables.empty()) {
          tc.append_child("w:p");
        }
      }
    }
  };

  auto emit_part_link_rels = [&](const std::string& part_filename,
                                 const std::vector<std::pair<std::string, std::string>>& links) {
    if (links.empty()) return;
    pugi::xml_document prels;
    AddXmlDecl(prels);
    auto rroot = prels.append_child("Relationships");
    rroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
    for (const auto& [rid, url] : links) {
      auto r = rroot.append_child("Relationship");
      r.append_attribute("Id") = rid.c_str();
      r.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
      r.append_attribute("Target") = url.c_str();
      r.append_attribute("TargetMode") = "External";
    }
    entries.push_back(MakeXmlEntry("word/_rels/" + part_filename + ".rels", prels, opts.compress));
  };

  struct EmittedHfRef {
    bool is_footer = false;
    const char* type = "default";
    std::string rid;
  };
  std::vector<EmittedHfRef> emitted_hf_refs;
  for (bool footer : {false, true}) {
    for (auto kind : {HeaderFooterVariant::Default, HeaderFooterVariant::First, HeaderFooterVariant::Even}) {
      if (kind == HeaderFooterVariant::First && !w->different_first_page) continue;
      if (kind == HeaderFooterVariant::Even && !w->different_odd_even) continue;
      const auto paragraphs = RunningParagraphs(*w, footer, kind);
      std::vector<OfficeTable> hf_tables;
      for (const auto& part : w->headers_footers) {
        if (part.is_footer == footer && part.kind == kind && !part.tables.empty()) {
          hf_tables = part.tables;
          break;
        }
      }
      const bool emit_vml_watermark = (!footer && kind == HeaderFooterVariant::Default && !w->watermark_text.empty());
      if (paragraphs.empty() && hf_tables.empty() && !emit_vml_watermark) continue;
      const std::string name = footer ? "footer" : "header";
      const std::string suffix = std::to_string(static_cast<unsigned>(kind) + 1);
      const std::string file = name + suffix + ".xml";
      const std::string rid = (footer ? "rFtr" : "rHdr") + suffix;
      add_ovr("/word/" + file, ("application/vnd.openxmlformats-officedocument.wordprocessingml." + name + "+xml").c_str());
      add_drel(rid, ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + name).c_str(), file);
      pugi::xml_document part;
      AddXmlDecl(part);
      auto part_root = part.append_child(footer ? "w:ftr" : "w:hdr");
      part_root.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
      part_root.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
      if (emit_vml_watermark) {
        part_root.append_attribute("xmlns:v") = "urn:schemas-microsoft-com:vml";
        auto wp = part_root.append_child("w:p");
        auto pict = wp.append_child("w:r").append_child("w:pict");
        auto vshape = pict.append_child("v:shape");
        vshape.append_attribute("id") = "PowerPlusWaterMarkObject1";
        vshape.append_attribute("style") = "position:absolute;width:468pt;height:117pt;rotation:315;z-index:-251658240";
        vshape.append_attribute("fillcolor") = "silver";
        vshape.append_attribute("stroked") = "f";
        auto vtp = vshape.append_child("v:textpath");
        vtp.append_attribute("style") = "font-family:\"Calibri\";font-size:1pt";
        vtp.append_attribute("string") = w->watermark_text.c_str();
      }
      std::vector<std::pair<std::string, std::string>> part_links;
      for (const auto& p : paragraphs) AppendDocxParagraph(part_root, p, part_links, w->page_number_format);
      for (const auto& t : hf_tables) write_docx_table(write_docx_table, part_root, t, part_links, nullptr, {});
      emit_part_link_rels(file, part_links);
      entries.push_back(MakeXmlEntry("word/" + file, part, opts.compress));
      const char* kind_attr = kind == HeaderFooterVariant::First ? "first"
                            : kind == HeaderFooterVariant::Even ? "even" : "default";
      emitted_hf_refs.push_back(EmittedHfRef{.is_footer = footer, .type = kind_attr, .rid = rid});
    }
  }
  auto attach_hf_refs = [&](pugi::xml_node sect_node, bool include_first_page) {
    for (const auto& href : emitted_hf_refs) {
      if (!include_first_page && std::string_view(href.type) == "first") continue;
      auto ref = sect_node.append_child(href.is_footer ? "w:footerReference" : "w:headerReference");
      ref.append_attribute("w:type") = href.type;
      ref.append_attribute("r:id") = href.rid.c_str();
    }
    if (include_first_page && w->different_first_page) sect_node.append_child("w:titlePg");
  };

  std::size_t section_index = 0;
  bool emitted_first_sect_hf = false;
  for (std::size_t i = 0; i < w->blocks.size(); ++i) {
    const auto& blk = w->blocks[i];
    const auto previous = body.last_child();
    if (blk.kind == BlockKind::Paragraph) {
      AppendDocxParagraph(body, blk.paragraph, ext_links, PageNumberFormat::SimpleNumber, &custom_nums, &next_rev_id);
    } else if (blk.kind == BlockKind::Table) {
      write_docx_table(write_docx_table, body, blk.table, ext_links, &custom_nums, emit_inline_image_run);
    } else if (blk.kind == BlockKind::Shape) {
      const auto& sh = blk.shape;
      auto p = body.append_child("w:p");
      p.append_attribute("xmlns:mc") = "http://schemas.openxmlformats.org/markup-compatibility/2006";
      p.append_attribute("xmlns:hvo") = kVideoMetadata;
      p.append_attribute("mc:Ignorable") = "hvo";
      p.append_attribute("hvo:shapePreset") = sh.preset.c_str();
      p.append_attribute("hvo:width") = sh.width_pt;
      p.append_attribute("hvo:height") = sh.height_pt;
      if (!sh.fill_rgb.empty()) p.append_attribute("hvo:fill") = sh.fill_rgb.c_str();
      if (!sh.stroke_rgb.empty()) p.append_attribute("hvo:stroke") = sh.stroke_rgb.c_str();
      if (!sh.text_rgb.empty()) p.append_attribute("hvo:textColor") = sh.text_rgb.c_str();
      if (std::fabs(sh.rotation_deg) > 0.01) p.append_attribute("hvo:rotation") = sh.rotation_deg;
      if (std::fabs(sh.offset_x_pt) > 0.01) p.append_attribute("hvo:offsetX") = sh.offset_x_pt;
      if (std::fabs(sh.offset_y_pt) > 0.01) p.append_attribute("hvo:offsetY") = sh.offset_y_pt;
      if (sh.wrap != ImageWrapMode::Inline) {
        const char* wname = "inline";
        switch (sh.wrap) {
          case ImageWrapMode::SquareLeft: wname = "squareLeft"; break;
          case ImageWrapMode::SquareRight: wname = "squareRight"; break;
          case ImageWrapMode::BehindText: wname = "behindText"; break;
          case ImageWrapMode::InFrontOfText: wname = "inFrontOfText"; break;
          case ImageWrapMode::Tight: wname = "tight"; break;
          case ImageWrapMode::TopAndBottom: wname = "topAndBottom"; break;
          default: break;
        }
        p.append_attribute("hvo:wrap") = wname;
      }
      if (!sh.text.empty()) {
        p.append_child("w:r").append_child("w:t").text().set(sh.text.c_str());
      }
    } else if (blk.kind == BlockKind::ContentControl) {
      const auto& cc = blk.content_control;
      auto sdt = body.append_child("w:sdt");
      auto spr = sdt.append_child("w:sdtPr");
      if (!cc.alias.empty()) spr.append_child("w:alias").append_attribute("w:val") = cc.alias.c_str();
      if (!cc.tag.empty()) spr.append_child("w:tag").append_attribute("w:val") = cc.tag.c_str();
      if (cc.kind == ContentControlKind::CheckBox) {
        auto cb = spr.append_child("w14:checkbox");
        cb.append_attribute("xmlns:w14") = "http://schemas.microsoft.com/office/word/2010/wordml";
        cb.append_child("w14:checked").append_attribute("w14:val") = cc.checked ? "1" : "0";
      } else if (cc.kind == ContentControlKind::DropDownList) {
        auto dd = spr.append_child("w:dropDownList");
        for (const auto& opt_s : cc.options) {
          auto li = dd.append_child("w:listItem");
          li.append_attribute("w:displayText") = opt_s.c_str();
          li.append_attribute("w:value") = opt_s.c_str();
        }
      } else if (cc.kind == ContentControlKind::DatePicker) {
        auto dt = spr.append_child("w:date");
        const bool is_iso_date = cc.value.size() == 10 && cc.value[4] == '-' && cc.value[7] == '-' &&
                                 std::all_of(cc.value.begin(), cc.value.end(), [](char ch) {
                                   return ch == '-' || (ch >= '0' && ch <= '9');
                                 });
        if (is_iso_date) dt.append_attribute("w:fullDate") = (cc.value + "T00:00:00Z").c_str();
        dt.append_child("w:dateFormat").append_attribute("w:val") =
            cc.date_format.empty() ? "yyyy-MM-dd" : cc.date_format.c_str();
      } else {
        spr.append_child("w:text");
      }
      auto sc = sdt.append_child("w:sdtContent");
      auto cp = sc.append_child("w:p");
      std::string disp = cc.value;
      if (cc.kind == ContentControlKind::CheckBox) {
        disp = cc.checked ? "\xE2\x98\x91" : "\xE2\x98\x90";
        if (!cc.value.empty()) disp += " " + cc.value;
      }
      cp.append_child("w:r").append_child("w:t").text().set(disp.c_str());
    } else if (blk.kind == BlockKind::Video) {
      const auto& video = blk.video;
      // Word readers without the Lib-Office extension still display the title as ordinary text.
      auto p = body.append_child("w:p");
      p.append_attribute("xmlns:mc") = "http://schemas.openxmlformats.org/markup-compatibility/2006";
      p.append_attribute("xmlns:hvo") = kVideoMetadata;
      p.append_attribute("mc:Ignorable") = "hvo";
      p.append_attribute("hvo:videoTitle") = video.title.c_str();
      p.append_attribute("hvo:duration") = video.duration_text.c_str();
      p.append_attribute("hvo:width") = video.width_pt;
      p.append_attribute("hvo:height") = video.height_pt;
      p.append_attribute("hvo:mime") = video.mime_type.c_str();
      p.append_child("w:r").append_child("w:t").text().set(video.title.empty() ? "Video" : video.title.c_str());
      if (!video.media_id.empty() || !video.source_path.empty()) {
        auto target = video.source_path;
        if (!video.media_id.empty()) {
          auto part = videos.Add(video, "word");
          if (!part.Succeeded()) return OfficeResult<Bytes>::Failure(std::move(part.Error()));
          target = std::move(part.Value());
        }
        const auto rid = "rVideo" + std::to_string(i + 1);
        add_drel(rid, kVideoRelationship, target, video.media_id.empty());
        p.append_attribute("hvo:videoRel") = rid.c_str();
      }
    } else if (blk.kind == BlockKind::Image && !blk.image_id.empty()) {
      const auto relation = ensure_word_image(blk.image_id);
      if (!relation.Succeeded()) return OfficeResult<Bytes>::Failure(relation.Error());
      const auto& img_rid = relation.Value();
      const auto* asset = doc.FindMedia(blk.image_id);
      const PageSetup setup = section_index < w->sections.size() ? w->sections[section_index] : PageSetup{};
      const double printable = std::max(1.0, setup.width_pt - setup.margin_left_pt - setup.margin_right_pt);
      const double w_pt = printable * std::clamp(blk.image_width_percent, 0.01, 100.0) / 100.0;
      const double h_pt = w_pt * resolve_image_aspect(asset);
      const long long cx = static_cast<long long>(std::llround(w_pt * 12700.0));
      const long long cy = static_cast<long long>(std::llround(h_pt * 12700.0));

      auto p = AppendDocxParagraph(body, blk.paragraph, ext_links, PageNumberFormat::SimpleNumber, nullptr, &next_rev_id);
      auto drw = p.append_child("w:r").append_child("w:drawing");
      const bool floating = blk.image_wrap != ImageWrapMode::Inline;
      auto inl = drw.append_child(floating ? "wp:anchor" : "wp:inline");
      if (floating) {
        inl.append_attribute("simplePos") = "0";
        inl.append_attribute("relativeHeight") = doc_pr_id;
        inl.append_attribute("behindDoc") = blk.image_wrap == ImageWrapMode::BehindText ? "1" : "0";
        inl.append_attribute("locked") = "0";
        inl.append_attribute("layoutInCell") = "1";
        inl.append_attribute("allowOverlap") = "1";
        auto pos = inl.append_child("wp:simplePos");
        pos.append_attribute("x") = "0";
        pos.append_attribute("y") = "0";
        auto ph = inl.append_child("wp:positionH");
        ph.append_attribute("relativeFrom") = "column";
        ph.append_child("wp:align").text().set(blk.image_wrap == ImageWrapMode::SquareLeft ? "left" :
                                                blk.image_wrap == ImageWrapMode::SquareRight ? "right" : "center");
        auto pv = inl.append_child("wp:positionV");
        pv.append_attribute("relativeFrom") = "paragraph";
        pv.append_child("wp:posOffset").text().set("0");
      }
      auto ext = inl.append_child("wp:extent");
      ext.append_attribute("cx") = cx;
      ext.append_attribute("cy") = cy;
      if (floating) {
        if (blk.image_wrap == ImageWrapMode::SquareLeft || blk.image_wrap == ImageWrapMode::SquareRight) {
          inl.append_child("wp:wrapSquare").append_attribute("wrapText") = "bothSides";
        } else if (blk.image_wrap == ImageWrapMode::Tight) {
          auto wt = inl.append_child("wp:wrapTight");
          wt.append_attribute("wrapText") = "bothSides";
          auto poly = wt.append_child("wp:wrapPolygon");
          poly.append_attribute("edited") = "0";
          auto add_pt = [&](const char* tag, int x, int y) {
            auto n = poly.append_child(tag);
            n.append_attribute("x") = x;
            n.append_attribute("y") = y;
          };
          add_pt("wp:start", 0, 0);
          add_pt("wp:lineTo", 0, 21600);
          add_pt("wp:lineTo", 21600, 21600);
          add_pt("wp:lineTo", 21600, 0);
          add_pt("wp:lineTo", 0, 0);
        } else if (blk.image_wrap == ImageWrapMode::TopAndBottom) {
          inl.append_child("wp:wrapTopAndBottom");
        } else {
          inl.append_child("wp:wrapNone");
        }
      }
      auto dpr = inl.append_child("wp:docPr");
      dpr.append_attribute("id") = doc_pr_id++;
      dpr.append_attribute("name") = "Picture";
      if (!blk.image_caption.empty()) dpr.append_attribute("descr") = blk.image_caption.c_str();
      auto gd = inl.append_child("a:graphic").append_child("a:graphicData");
      gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/picture";
      auto pic = gd.append_child("pic:pic");
      auto nv = pic.append_child("pic:nvPicPr");
      auto cnv = nv.append_child("pic:cNvPr");
      cnv.append_attribute("id") = doc_pr_id++;
      cnv.append_attribute("name") = "Picture";
      if (!blk.image_caption.empty()) cnv.append_attribute("descr") = blk.image_caption.c_str();
      nv.append_child("pic:cNvPicPr");
      auto bf = pic.append_child("pic:blipFill");
      bf.append_child("a:blip").append_attribute("r:embed") = img_rid.c_str();
      bf.append_child("a:stretch").append_child("a:fillRect");
      auto sppr = pic.append_child("pic:spPr");
      auto xfrm = sppr.append_child("a:xfrm");
      auto off = xfrm.append_child("a:off");
      off.append_attribute("x") = "0";
      off.append_attribute("y") = "0";
      auto xext = xfrm.append_child("a:ext");
      xext.append_attribute("cx") = cx;
      xext.append_attribute("cy") = cy;
      sppr.append_child("a:prstGeom").append_attribute("prst") = "rect";
    } else if (blk.kind == BlockKind::PageBreak) {
      body.append_child("w:p").append_child("w:r").append_child("w:br").append_attribute("w:type") = "page";
    } else if (blk.kind == BlockKind::ColumnBreak) {
      body.append_child("w:p").append_child("w:r").append_child("w:br").append_attribute("w:type") = "column";
    } else if (blk.kind == BlockKind::SectionBreak) {
      const std::size_t prev_sec = section_index;
      section_index = (blk.section_index > section_index) ? blk.section_index : (section_index + 1);
      const PageSetup sps = (prev_sec < w->sections.size())
                                ? w->sections[prev_sec]
                                : (!w->sections.empty() ? w->sections.front() : PageSetup{});
      auto sp_p = body.append_child("w:p");
      auto sp_sect = sp_p.append_child("w:pPr").append_child("w:sectPr");
      if (!emitted_first_sect_hf) {
        attach_hf_refs(sp_sect, true);
        emitted_first_sect_hf = true;
      }
      sp_sect.append_child("w:type").append_attribute("w:val") = blk.section_continuous ? "continuous" : "nextPage";
      auto pgsz = sp_sect.append_child("w:pgSz");
      pgsz.append_attribute("w:w") = static_cast<int>(std::llround(sps.width_pt * 20.0));
      pgsz.append_attribute("w:h") = static_cast<int>(std::llround(sps.height_pt * 20.0));
      if (sps.landscape) pgsz.append_attribute("w:orient") = "landscape";
      auto pgmar = sp_sect.append_child("w:pgMar");
      pgmar.append_attribute("w:header") = static_cast<int>(std::llround(sps.header_distance_pt * 20.0));
      pgmar.append_attribute("w:footer") = static_cast<int>(std::llround(sps.footer_distance_pt * 20.0));
      pgmar.append_attribute("w:top") = static_cast<int>(std::llround(sps.margin_top_pt * 20.0));
      pgmar.append_attribute("w:right") = static_cast<int>(std::llround(sps.margin_right_pt * 20.0));
      pgmar.append_attribute("w:bottom") = static_cast<int>(std::llround(sps.margin_bottom_pt * 20.0));
      pgmar.append_attribute("w:left") = static_cast<int>(std::llround(sps.margin_left_pt * 20.0));
      const std::uint32_t sp_cols = std::clamp<std::uint32_t>(sps.columns, 1, 4);
      if (sp_cols > 1 || sps.column_separator || !sps.column_widths_pt.empty()) {
        auto cols_n = sp_sect.append_child("w:cols");
        cols_n.append_attribute("w:num") = sp_cols;
        const int sp_twips = static_cast<int>(std::llround(std::clamp(sps.column_spacing_pt, 0.0, 144.0) * 20.0));
        cols_n.append_attribute("w:space") = sp_twips;
        if (sps.column_separator) cols_n.append_attribute("w:sep") = "1";
        if (sps.column_widths_pt.size() == sp_cols && sp_cols > 1) {
          cols_n.append_attribute("w:equalWidth") = "0";
          for (std::size_t ci = 0; ci < sp_cols; ++ci) {
            auto cn = cols_n.append_child("w:col");
            cn.append_attribute("w:w") = static_cast<int>(std::llround(std::max(36.0, sps.column_widths_pt[ci]) * 20.0));
            if (ci + 1 < sp_cols) cn.append_attribute("w:space") = sp_twips;
          }
        }
      }
    } else if (blk.kind == BlockKind::HorizontalRule) {
      auto ppr = body.append_child("w:p").append_child("w:pPr");
      auto btm = ppr.append_child("w:pBdr").append_child("w:bottom");
      btm.append_attribute("w:val") = "single";
      btm.append_attribute("w:sz") = "6";
      btm.append_attribute("w:color") = "CBD5E1";
    } else if (blk.kind == BlockKind::TextBox) {
      auto p = body.append_child("w:p");
      auto inl = p.append_child("w:r").append_child("w:drawing").append_child("wp:inline");
      auto ext = inl.append_child("wp:extent");
      ext.append_attribute("cx") = "5486400";
      ext.append_attribute("cy") = "1371600";
      auto dpr = inl.append_child("wp:docPr");
      dpr.append_attribute("id") = doc_pr_id++;
      dpr.append_attribute("name") = "TextBox";
      auto gd = inl.append_child("a:graphic").append_child("a:graphicData");
      gd.append_attribute("uri") = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
      auto wsp = gd.append_child("wps:wsp");
      wsp.append_child("wps:cNvSpPr").append_attribute("txBox") = "1";
      auto sppr = wsp.append_child("wps:spPr");
      sppr.append_child("a:prstGeom").append_attribute("prst") = "rect";
      auto txbx = wsp.append_child("wps:txbx").append_child("w:txbxContent");
      if (blk.textbox_paragraphs.empty()) {
        txbx.append_child("w:p");
      } else {
        for (const auto& tp : blk.textbox_paragraphs) {
          AppendDocxParagraph(txbx, tp, ext_links, PageNumberFormat::SimpleNumber, &custom_nums, &next_rev_id,
                              emit_inline_image_run);
        }
      }
      wsp.append_child("wps:bodyPr");
    } else if (blk.kind == BlockKind::Chart) {
      const std::string cidx = std::to_string(next_word_chart_idx++);
      const std::string cpath = "word/charts/chart" + cidx + ".xml";
      const std::string crid = "rChart" + cidx;
      add_ovr("/" + cpath, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
      add_drel(crid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart", "charts/chart" + cidx + ".xml");
      entries.push_back(MakeXmlEntry(cpath, BuildChartSpaceXml(blk.chart), opts.compress));

      const PageSetup setup = section_index < w->sections.size() ? w->sections[section_index] : PageSetup{};
      const double w_pt = (blk.chart.width_pt > 20.0)
                              ? blk.chart.width_pt
                              : std::max(180.0, setup.width_pt - setup.margin_left_pt - setup.margin_right_pt);
      const double h_pt = std::clamp(blk.chart.height_pt, 80.0, 600.0);
      auto p = body.append_child("w:p");
      auto inl = p.append_child("w:r").append_child("w:drawing").append_child("wp:inline");
      auto ext = inl.append_child("wp:extent");
      ext.append_attribute("cx") = static_cast<long long>(std::llround(w_pt * 12700.0));
      ext.append_attribute("cy") = static_cast<long long>(std::llround(h_pt * 12700.0));
      auto dpr = inl.append_child("wp:docPr");
      dpr.append_attribute("id") = doc_pr_id++;
      dpr.append_attribute("name") = blk.chart.title.empty() ? "Chart" : blk.chart.title.c_str();
      auto gd = inl.append_child("a:graphic").append_child("a:graphicData");
      gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
      auto cref = gd.append_child("c:chart");
      cref.append_attribute("r:id") = crid.c_str();
    } else if (blk.kind == BlockKind::Toc) {
      auto sdt = body.append_child("w:sdt");
      auto spr = sdt.append_child("w:sdtPr");
      auto dpo = spr.append_child("w:docPartObj");
      dpo.append_child("w:docPartGallery").append_attribute("w:val") = "Table of Contents";
      dpo.append_child("w:docPartUnique");
      auto sc = sdt.append_child("w:sdtContent");
      {
        auto hp = sc.append_child("w:p");
        hp.append_child("w:pPr").append_child("w:pStyle").append_attribute("w:val") = "TOCHeading";
        auto hr = hp.append_child("w:r");
        hr.append_child("w:rPr").append_child("w:b");
        hr.append_child("w:t").text().set(blk.toc.title.empty() ? "Table of Contents" : blk.toc.title.c_str());
      }
      {
        auto fp = sc.append_child("w:p");
        const std::string instr = "TOC \\o \"1-" + std::to_string(std::clamp<std::uint32_t>(blk.toc.max_level, 1, 6)) +
                                  "\" \\h \\z \\u" + (blk.toc.show_page_numbers ? "" : " \\n");
        fp.append_child("w:fldSimple").append_attribute("w:instr") = instr.c_str();
      }
      for (const auto& entry : blk.toc.entries) {
        auto ep = sc.append_child("w:p");
        ep.append_child("w:pPr").append_child("w:pStyle").append_attribute("w:val") =
            ("TOC" + std::to_string(std::clamp<std::uint32_t>(entry.level, 1, 6))).c_str();
        ep.append_child("w:r").append_child("w:t").text().set(entry.title.c_str());
        if (blk.toc.show_page_numbers) {
          ep.append_child("w:r").append_child("w:tab");
          ep.append_child("w:r").append_child("w:t").text().set(std::to_string(entry.page_number).c_str());
        }
      }
    }
    if (auto it = block_comments.find(i); it != block_comments.end()) {
      auto p = previous ? previous.next_sibling() : body.first_child();
      if (p && std::string_view(p.name()) != "w:p") {
        p = p.find_node([](pugi::xml_node node) { return std::string_view(node.name()) == "w:p"; });
      }
      if (p) {
        for (auto index : it->second) {
          pugi::xml_node first_run = p.first_child();
          if (first_run && std::string_view(first_run.name()) == "w:pPr") first_run = first_run.next_sibling();
          auto rs = first_run ? p.insert_child_before("w:commentRangeStart", first_run)
                              : p.append_child("w:commentRangeStart");
          rs.append_attribute("w:id") = comment_ids[index].c_str();
          auto re = p.append_child("w:commentRangeEnd");
          re.append_attribute("w:id") = comment_ids[index].c_str();
          auto ref = p.append_child("w:r").append_child("w:commentReference");
          ref.append_attribute("w:id") = comment_ids[index].c_str();
        }
      }
    }
  }

  const PageSetup ps = !w->sections.empty() ? w->sections.back() : PageSetup{};
  auto sect = body.append_child("w:sectPr");
  if (!emitted_first_sect_hf) {
    attach_hf_refs(sect, true);
    emitted_first_sect_hf = true;
  }
  if (w->different_odd_even) {
    add_ovr("/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml");
    add_drel("rSettings", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings", "settings.xml");
    pugi::xml_document settings;
    AddXmlDecl(settings);
    auto part_root = settings.append_child("w:settings");
    part_root.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    part_root.append_child("w:evenAndOddHeaders");
    entries.push_back(MakeXmlEntry("word/settings.xml", settings, opts.compress));
  }
  auto pgsz = sect.append_child("w:pgSz");
  pgsz.append_attribute("w:w") = static_cast<int>(std::llround(ps.width_pt * 20.0));
  pgsz.append_attribute("w:h") = static_cast<int>(std::llround(ps.height_pt * 20.0));
  if (ps.landscape) pgsz.append_attribute("w:orient") = "landscape";
  auto pgmar = sect.append_child("w:pgMar");
  pgmar.append_attribute("w:header") = static_cast<int>(std::llround(ps.header_distance_pt * 20.0));
  pgmar.append_attribute("w:footer") = static_cast<int>(std::llround(ps.footer_distance_pt * 20.0));
  pgmar.append_attribute("w:top") = static_cast<int>(std::llround(ps.margin_top_pt * 20.0));
  pgmar.append_attribute("w:right") = static_cast<int>(std::llround(ps.margin_right_pt * 20.0));
  pgmar.append_attribute("w:bottom") = static_cast<int>(std::llround(ps.margin_bottom_pt * 20.0));
  pgmar.append_attribute("w:left") = static_cast<int>(std::llround(ps.margin_left_pt * 20.0));
  const std::uint32_t final_cols = std::clamp<std::uint32_t>(
      (ps.columns > 1 || w->sections.size() > 1) ? ps.columns : w->columns, 1, 4);
  if (final_cols > 1 || ps.column_separator || !ps.column_widths_pt.empty()) {
    auto cols_n = sect.append_child("w:cols");
    cols_n.append_attribute("w:num") = final_cols;
    const int sp_twips = static_cast<int>(std::llround(std::clamp(ps.column_spacing_pt, 0.0, 144.0) * 20.0));
    cols_n.append_attribute("w:space") = sp_twips;
    if (ps.column_separator) cols_n.append_attribute("w:sep") = "1";
    if (ps.column_widths_pt.size() == final_cols && final_cols > 1) {
      cols_n.append_attribute("w:equalWidth") = "0";
      for (std::size_t ci = 0; ci < final_cols; ++ci) {
        auto cn = cols_n.append_child("w:col");
        cn.append_attribute("w:w") = static_cast<int>(std::llround(std::max(36.0, ps.column_widths_pt[ci]) * 20.0));
        if (ci + 1 < final_cols) cn.append_attribute("w:space") = sp_twips;
      }
    }
  }

  pugi::xml_document styles_doc;
  AddXmlDecl(styles_doc);
  auto sroot = styles_doc.append_child("w:styles");
  sroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  std::unordered_set<std::string> written_styles;
  for (const auto& sd : w->styles) {
    if (sd.style_id.empty() || !written_styles.insert(sd.style_id).second) continue;
    auto st = sroot.append_child("w:style");
    st.append_attribute("w:type") = "paragraph";
    st.append_attribute("w:styleId") = sd.style_id.c_str();
    st.append_child("w:name").append_attribute("w:val") = (sd.name.empty() ? sd.style_id : sd.name).c_str();
    auto ppr = st.append_child("w:pPr");
    if (sd.style_id.size() == 8 && sd.style_id.rfind("Heading", 0) == 0 && sd.style_id[7] >= '1' && sd.style_id[7] <= '6') {
      ppr.append_child("w:outlineLvl").append_attribute("w:val") = static_cast<int>(sd.style_id[7] - '1');
    }
    if (sd.align != ParagraphAlign::Default) {
      const char* jv = "left";
      if (sd.align == ParagraphAlign::Center) jv = "center";
      else if (sd.align == ParagraphAlign::Right) jv = "right";
      else if (sd.align == ParagraphAlign::Justify) jv = "both";
      ppr.append_child("w:jc").append_attribute("w:val") = jv;
    }
    if (sd.space_before_pt > 0.01 || sd.space_after_pt > 0.01 || std::fabs(sd.line_spacing - 1.0) > 0.001) {
      auto sp = ppr.append_child("w:spacing");
      if (sd.space_before_pt > 0.01) sp.append_attribute("w:before") = static_cast<int>(std::llround(sd.space_before_pt * 20.0));
      if (sd.space_after_pt > 0.01) sp.append_attribute("w:after") = static_cast<int>(std::llround(sd.space_after_pt * 20.0));
      if (std::fabs(sd.line_spacing - 1.0) > 0.001) sp.append_attribute("w:line") = static_cast<int>(std::llround(sd.line_spacing * 240.0));
    }
    auto rpr = st.append_child("w:rPr");
    if (!sd.font_family.empty()) {
      auto rf = rpr.append_child("w:rFonts");
      rf.append_attribute("w:ascii") = sd.font_family.c_str();
      rf.append_attribute("w:hAnsi") = sd.font_family.c_str();
      rf.append_attribute("w:eastAsia") = sd.font_family.c_str();
    }
    if (sd.font_size_pt.has_value() && *sd.font_size_pt > 0.0) {
      const int hpt = static_cast<int>(std::llround(*sd.font_size_pt * 2.0));
      rpr.append_child("w:sz").append_attribute("w:val") = hpt;
      rpr.append_child("w:szCs").append_attribute("w:val") = hpt;
    }
    if (sd.bold) rpr.append_child("w:b");
    if (sd.italic) rpr.append_child("w:i");
    if (const std::string c = NormalizeRgb6(sd.color_rgb); !c.empty()) {
      rpr.append_child("w:color").append_attribute("w:val") = c.c_str();
    }
  }
  for (int h = 1; h <= 6; ++h) {
    const std::string hid = "Heading" + std::to_string(h);
    if (written_styles.contains(hid)) continue;
    auto st = sroot.append_child("w:style");
    st.append_attribute("w:type") = "paragraph";
    st.append_attribute("w:styleId") = hid.c_str();
    st.append_child("w:name").append_attribute("w:val") = ("heading " + std::to_string(h)).c_str();
    st.append_child("w:pPr").append_child("w:outlineLvl").append_attribute("w:val") = h - 1;
  }

  pugi::xml_document num_doc;
  AddXmlDecl(num_doc);
  auto nroot = num_doc.append_child("w:numbering");
  nroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  auto add_abs = [&](const char* id, bool ordered) {
    auto a = nroot.append_child("w:abstractNum");
    a.append_attribute("w:abstractNumId") = id;
    static constexpr const char* kBulletGlyphs[4] = {"\xE2\x80\xA2", "\xE2\x97\xA6", "\xE2\x96\xAA", "\xE2\x80\xA2"};
    static constexpr const char* kOrdFmts[4] = {"decimal", "lowerLetter", "lowerRoman", "decimal"};
    static constexpr const char* kOrdTexts[4] = {"%1.", "%1.%2.", "%1.%2.%3.", "%1.%2.%3.%4."};
    for (int ilvl = 0; ilvl < 4; ++ilvl) {
      auto lv = a.append_child("w:lvl");
      lv.append_attribute("w:ilvl") = ilvl;
      lv.append_child("w:start").append_attribute("w:val") = "1";
      lv.append_child("w:numFmt").append_attribute("w:val") = ordered ? kOrdFmts[ilvl] : "bullet";
      lv.append_child("w:lvlText").append_attribute("w:val") = ordered ? kOrdTexts[ilvl] : kBulletGlyphs[ilvl];
      auto ppr = lv.append_child("w:pPr");
      auto ind = ppr.append_child("w:ind");
      ind.append_attribute("w:left") = (ilvl + 1) * 720;
      ind.append_attribute("w:hanging") = 360;
    }
  };
  add_abs("1", false);
  add_abs("2", true);
  auto n1 = nroot.append_child("w:num");
  n1.append_attribute("w:numId") = "1";
  n1.append_child("w:abstractNumId").append_attribute("w:val") = "1";
  auto n2 = nroot.append_child("w:num");
  n2.append_attribute("w:numId") = "2";
  n2.append_child("w:abstractNumId").append_attribute("w:val") = "2";

  for (const auto& cs : custom_nums.series) {
    auto a = nroot.append_child("w:abstractNum");
    a.append_attribute("w:abstractNumId") = cs.emitted_id.c_str();
    for (std::uint32_t ilvl = 0; ilvl < 9; ++ilvl) {
      auto it = cs.levels.find(ilvl);
      if (it == cs.levels.end() && ilvl >= 4) continue;
      auto lv = a.append_child("w:lvl");
      lv.append_attribute("w:ilvl") = ilvl;
      const std::uint32_t st = (it != cs.levels.end()) ? it->second.start : 1U;
      const std::string fmt = (it != cs.levels.end() && !it->second.fmt.empty())
                                  ? it->second.fmt
                                  : std::string("decimal");
      std::string lt = (it != cs.levels.end()) ? it->second.lvl_text : std::string{};
      if (lt.empty()) {
        if (fmt == "bullet") lt = "\xE2\x80\xA2";
        else lt = "%" + std::to_string(ilvl + 1) + ".";
      }
      lv.append_child("w:start").append_attribute("w:val") = st;
      lv.append_child("w:numFmt").append_attribute("w:val") = fmt.c_str();
      lv.append_child("w:lvlText").append_attribute("w:val") = lt.c_str();
      auto ppr = lv.append_child("w:pPr");
      auto ind = ppr.append_child("w:ind");
      ind.append_attribute("w:left") = (ilvl + 1) * 720;
      ind.append_attribute("w:hanging") = 360;
    }
    auto nm = nroot.append_child("w:num");
    nm.append_attribute("w:numId") = cs.emitted_id.c_str();
    nm.append_child("w:abstractNumId").append_attribute("w:val") = cs.emitted_id.c_str();
  }

  if (const auto* source = PackageImpl::Source(doc)) {
    auto copy_if_present = [&](const std::string& path, const char* rid, const char* rel_type, const char* mime) {
      if (const auto* e = source->Store().FindEntry(path)) {
        if (auto raw = source->Store().ReadEntry(*e, source->Options().max_part_bytes); raw.Succeeded()) {
          add_ovr("/" + path, mime);
          if (rid && rel_type) add_drel(rid, rel_type, path.substr(5));
          entries.push_back(ZipWriteEntry{path, std::move(raw.Value()), opts.compress});
        }
      }
    };
    copy_if_present("word/theme/theme1.xml", "rTheme1",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
                    "application/vnd.openxmlformats-officedocument.theme+xml");
    copy_if_present("word/fontTable.xml", "rFontTable",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml");
  }

  if (!w->comments.empty()) {
    add_drel("rId3", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments", "comments.xml");
    add_ovr("/word/comments.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml");
    pugi::xml_document cdoc;
    AddXmlDecl(cdoc);
    auto croot = cdoc.append_child("w:comments");
    croot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const bool threaded = std::any_of(w->comments.begin(), w->comments.end(), [](const OfficeComment& c) {
      return c.resolved || !c.replies.empty();
    });
    pugi::xml_document extended;
    pugi::xml_node extensions;
    if (threaded) {
      add_drel("rCommentsEx", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
               "commentsExtended.xml");
      add_ovr("/word/commentsExtended.xml", "application/vnd.ms-word.commentsExtended+xml");
      croot.append_attribute("xmlns:mc") = "http://schemas.openxmlformats.org/markup-compatibility/2006";
      croot.append_attribute("xmlns:w14") = "http://schemas.microsoft.com/office/word/2010/wordml";
      croot.append_attribute("mc:Ignorable") = "w14";
      AddXmlDecl(extended);
      extensions = extended.append_child("w15:commentsEx");
      extensions.append_attribute("xmlns:w15") = "http://schemas.microsoft.com/office/word/2012/wordml";
    }
    unsigned int paragraph_id = 0;
    auto write_message = [&](const OfficeComment& c, const std::string& id, const std::string& parent) {
      auto cn = croot.append_child("w:comment");
      cn.append_attribute("w:id") = id.c_str();
      cn.append_attribute("w:author") = c.author.c_str();
      if (!c.date.empty()) cn.append_attribute("w:date") = c.date.c_str();
      if (!c.initials.empty()) cn.append_attribute("w:initials") = c.initials.c_str();
      auto p = cn.append_child("w:p");
      auto text = p.append_child("w:r").append_child("w:t");
      text.append_attribute("xml:space") = "preserve";
      text.text().set(c.text.c_str());
      if (!threaded) return std::string{};
      char key[9];
      std::snprintf(key, sizeof(key), "%08X", ++paragraph_id);
      p.append_attribute("w14:paraId") = key;
      auto ex = extensions.append_child("w15:commentEx");
      ex.append_attribute("w15:paraId") = key;
      if (!parent.empty()) ex.append_attribute("w15:paraIdParent") = parent.c_str();
      ex.append_attribute("w15:done") = c.resolved ? "1" : "0";
      return std::string(key);
    };
    for (std::size_t i = 0; i < w->comments.size(); ++i) {
      const auto& c = w->comments[i];
      const auto parent = write_message(c, comment_ids[i], {});
      for (const auto& reply : c.replies) {
        std::string id;
        do { id = std::to_string(next_id++); } while (!used_ids.insert(id).second);
        OfficeComment message{.author = c.author, .text = reply};
        const auto sep = reply.find(": ");
        if (sep != std::string::npos && sep && reply.substr(0, sep) != c.author) {
          message.author = reply.substr(0, sep);
          message.text = reply.substr(sep + 2);
        }
        write_message(message, id, parent);
      }
    }
    if (threaded) entries.push_back(MakeXmlEntry("word/commentsExtended.xml", extended, opts.compress));
    entries.push_back(MakeXmlEntry("word/comments.xml", cdoc, opts.compress));
  }

  if (!w->footnotes.empty()) {
    add_drel("rFootnotes", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes", "footnotes.xml");
    add_ovr("/word/footnotes.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml");
    pugi::xml_document fndoc;
    AddXmlDecl(fndoc);
    auto fnroot = fndoc.append_child("w:footnotes");
    fnroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    fnroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    std::vector<std::pair<std::string, std::string>> fn_links;
    {
      auto sep = fnroot.append_child("w:footnote");
      sep.append_attribute("w:type") = "separator";
      sep.append_attribute("w:id") = "-1";
      sep.append_child("w:p").append_child("w:r").append_child("w:separator");
      auto csep = fnroot.append_child("w:footnote");
      csep.append_attribute("w:type") = "continuationSeparator";
      csep.append_attribute("w:id") = "0";
      csep.append_child("w:p").append_child("w:r").append_child("w:continuationSeparator");
    }
    for (std::size_t i = 0; i < w->footnotes.size(); ++i) {
      const auto& fn = w->footnotes[i];
      auto node = fnroot.append_child("w:footnote");
      const std::string fid = fn.id.empty() ? std::to_string(i + 1) : fn.id;
      node.append_attribute("w:id") = fid.c_str();
      for (std::size_t pi = 0; pi < fn.paragraphs.size(); ++pi) {
        auto pn = AppendDocxParagraph(node, fn.paragraphs[pi], fn_links);
        if (pi == 0) {
          pugi::xml_node ins_before = pn.first_child();
          if (ins_before && std::string_view(ins_before.name()) == "w:pPr") ins_before = ins_before.next_sibling();
          auto ref_r = ins_before ? pn.insert_child_before("w:r", ins_before) : pn.append_child("w:r");
          auto rpr = ref_r.append_child("w:rPr");
          rpr.append_child("w:rStyle").append_attribute("w:val") = "FootnoteReference";
          rpr.append_child("w:vertAlign").append_attribute("w:val") = "superscript";
          ref_r.append_child("w:footnoteRef");
        }
      }
    }
    emit_part_link_rels("footnotes.xml", fn_links);
    entries.push_back(MakeXmlEntry("word/footnotes.xml", fndoc, opts.compress));
  }

  if (!w->endnotes.empty()) {
    add_drel("rEndnotes", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes", "endnotes.xml");
    add_ovr("/word/endnotes.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml");
    pugi::xml_document enddoc;
    AddXmlDecl(enddoc);
    auto enroot = enddoc.append_child("w:endnotes");
    enroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    enroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    std::vector<std::pair<std::string, std::string>> en_links;
    {
      auto sep = enroot.append_child("w:endnote");
      sep.append_attribute("w:type") = "separator";
      sep.append_attribute("w:id") = "-1";
      sep.append_child("w:p").append_child("w:r").append_child("w:separator");
      auto csep = enroot.append_child("w:endnote");
      csep.append_attribute("w:type") = "continuationSeparator";
      csep.append_attribute("w:id") = "0";
      csep.append_child("w:p").append_child("w:r").append_child("w:continuationSeparator");
    }
    for (std::size_t i = 0; i < w->endnotes.size(); ++i) {
      const auto& en = w->endnotes[i];
      auto node = enroot.append_child("w:endnote");
      const std::string eid = en.id.empty() ? std::to_string(i + 1) : en.id;
      node.append_attribute("w:id") = eid.c_str();
      for (std::size_t pi = 0; pi < en.paragraphs.size(); ++pi) {
        auto pn = AppendDocxParagraph(node, en.paragraphs[pi], en_links);
        if (pi == 0) {
          pugi::xml_node ins_before = pn.first_child();
          if (ins_before && std::string_view(ins_before.name()) == "w:pPr") ins_before = ins_before.next_sibling();
          auto ref_r = ins_before ? pn.insert_child_before("w:r", ins_before) : pn.append_child("w:r");
          auto rpr = ref_r.append_child("w:rPr");
          rpr.append_child("w:rStyle").append_attribute("w:val") = "EndnoteReference";
          rpr.append_child("w:vertAlign").append_attribute("w:val") = "superscript";
          ref_r.append_child("w:endnoteRef");
        }
      }
    }
    emit_part_link_rels("endnotes.xml", en_links);
    entries.push_back(MakeXmlEntry("word/endnotes.xml", enddoc, opts.compress));
  }

  for (const auto& [rid, url] : ext_links) {
    add_drel(rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", url, true);
  }

  pugi::xml_document root_rels = BuildRootRels("word/document.xml");
  PreserveUnknownSourceParts(source_pkg, DocumentFormat::Docx, "word/document.xml",
                             entries, ct, root_rels, drels, opts.compress);

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", root_rels, opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("word/document.xml", body_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/styles.xml", styles_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/numbering.xml", num_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/_rels/document.xml.rels", drels, opts.compress));
  return BuildZipArchive(entries);
}

} // namespace huxerui::office::internal
