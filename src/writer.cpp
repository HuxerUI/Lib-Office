#include <huxerui/office/model.h>

#include "internal/zip.h"

#include <pugixml.hpp>

#include <cmath>
#include <cstdio>
#include <cstring>
#include <sstream>
#include <unordered_map>

namespace huxerui::office {

namespace {

std::string SerializeXml(const pugi::xml_document& doc) {
  std::ostringstream oss;
  doc.save(oss, "", pugi::format_raw, pugi::encoding_utf8);
  return oss.str();
}

std::vector<std::byte> StrToBytes(std::string_view s) {
  std::vector<std::byte> out(s.size());
  if (!s.empty()) std::memcpy(out.data(), s.data(), s.size());
  return out;
}

internal::ZipWriteEntry MakeXmlEntry(std::string path, const pugi::xml_document& xml, bool compress) {
  return internal::ZipWriteEntry{std::move(path), StrToBytes(SerializeXml(xml)), compress};
}

void AddXmlDecl(pugi::xml_document& doc) {
  auto decl = doc.prepend_child(pugi::node_declaration);
  decl.append_attribute("version") = "1.0";
  decl.append_attribute("encoding") = "UTF-8";
  decl.append_attribute("standalone") = "yes";
}

pugi::xml_document BuildCoreXml(const DocumentMetadata& m) {
  pugi::xml_document doc;
  AddXmlDecl(doc);
  auto root = doc.append_child("cp:coreProperties");
  root.append_attribute("xmlns:cp") = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
  root.append_attribute("xmlns:dc") = "http://purl.org/dc/elements/1.1/";
  root.append_attribute("xmlns:dcterms") = "http://purl.org/dc/terms/";
  root.append_attribute("xmlns:xsi") = "http://www.w3.org/2001/XMLSchema-instance";

  auto add_text = [&](const char* tag, const std::string& val) {
    if (!val.empty()) root.append_child(tag).text().set(val.c_str());
  };
  add_text("dc:title", m.title);
  add_text("dc:subject", m.subject);
  add_text("dc:creator", m.creator);
  add_text("dc:description", m.description);
  add_text("cp:keywords", m.keywords);
  add_text("cp:lastModifiedBy", m.last_modified_by);
  return doc;
}

pugi::xml_document BuildAppXml(const DocumentMetadata& m, const WriteOptions& opts) {
  pugi::xml_document doc;
  AddXmlDecl(doc);
  auto root = doc.append_child("Properties");
  root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
  const std::string app = (!m.application.empty() || !opts.set_default_producer)
                              ? m.application
                              : std::string("HuxerUI Lib-Office");
  const std::string ver = (!m.app_version.empty() || !opts.set_default_producer)
                              ? m.app_version
                              : std::string("0.2.0");
  if (!app.empty()) root.append_child("Application").text().set(app.c_str());
  if (!ver.empty()) root.append_child("AppVersion").text().set(ver.c_str());
  if (!m.company.empty()) root.append_child("Company").text().set(m.company.c_str());
  return doc;
}

pugi::xml_document BuildRootRels(const char* main_target) {
  pugi::xml_document doc;
  AddXmlDecl(doc);
  auto root = doc.append_child("Relationships");
  root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  auto add_rel = [&](const char* id, const char* type, const char* target) {
    auto r = root.append_child("Relationship");
    r.append_attribute("Id") = id;
    r.append_attribute("Type") = type;
    r.append_attribute("Target") = target;
  };
  add_rel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", main_target);
  add_rel("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml");
  add_rel("rId3", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties", "docProps/app.xml");
  return doc;
}

void AppendDocxParagraph(pugi::xml_node parent,
                         const OfficeParagraph& p,
                         std::vector<std::pair<std::string, std::string>>& ext_links) {
  auto pnode = parent.append_child("w:p");
  if (p.heading_level > 0 || !p.style_id.empty() || p.align != ParagraphAlign::Default || p.list.has_value()) {
    auto ppr = pnode.append_child("w:pPr");
    if (p.heading_level >= 1 && p.heading_level <= 6) {
      ppr.append_child("w:pStyle").append_attribute("w:val") =
          ("Heading" + std::to_string(p.heading_level)).c_str();
      ppr.append_child("w:outlineLvl").append_attribute("w:val") =
          static_cast<unsigned>(p.heading_level - 1);
    } else if (!p.style_id.empty()) {
      ppr.append_child("w:pStyle").append_attribute("w:val") = p.style_id.c_str();
    }
    if (p.align != ParagraphAlign::Default) {
      const char* jc = "left";
      if (p.align == ParagraphAlign::Center) jc = "center";
      else if (p.align == ParagraphAlign::Right) jc = "right";
      else if (p.align == ParagraphAlign::Justify) jc = "both";
      ppr.append_child("w:jc").append_attribute("w:val") = jc;
    }
    if (p.list.has_value()) {
      auto np = ppr.append_child("w:numPr");
      np.append_child("w:ilvl").append_attribute("w:val") = p.list->level;
      np.append_child("w:numId").append_attribute("w:val") = p.list->is_ordered ? "2" : "1";
    }
  }

  for (const auto& run : p.runs) {
    pugi::xml_node container = pnode;
    if (!run.hyperlink.empty()) {
      const std::string rid = "rLink" + std::to_string(ext_links.size() + 1);
      ext_links.emplace_back(rid, run.hyperlink);
      container = pnode.append_child("w:hyperlink");
      container.append_attribute("r:id") = rid.c_str();
    }
    if (run.is_insertion) {
      auto ins = container.append_child("w:ins");
      ins.append_attribute("w:id") = "1";
      ins.append_attribute("w:author") = run.revision_author.c_str();
      ins.append_attribute("w:date") = run.revision_date.c_str();
      container = ins;
    } else if (run.is_deletion) {
      auto del = container.append_child("w:del");
      del.append_attribute("w:id") = "2";
      del.append_attribute("w:author") = run.revision_author.c_str();
      del.append_attribute("w:date") = run.revision_date.c_str();
      container = del;
    }

    auto rnode = container.append_child("w:r");
    if (run.bold || run.italic || run.underline || run.strikethrough || run.hidden ||
        run.font_size_pt.has_value() || !run.color_rgb.empty() || !run.font_family.empty() ||
        !run.east_asia_font.empty()) {
      auto rpr = rnode.append_child("w:rPr");
      if (run.bold) rpr.append_child("w:b");
      if (run.italic) rpr.append_child("w:i");
      if (run.underline) rpr.append_child("w:u").append_attribute("w:val") = "single";
      if (run.strikethrough) rpr.append_child("w:strike");
      if (run.hidden) rpr.append_child("w:vanish");
      if (run.font_size_pt) {
        rpr.append_child("w:sz").append_attribute("w:val") =
            static_cast<int>(std::llround(*run.font_size_pt * 2.0));
      }
      if (!run.color_rgb.empty()) {
        rpr.append_child("w:color").append_attribute("w:val") = run.color_rgb.c_str();
      }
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
    }
    auto tnode = rnode.append_child(run.is_deletion ? "w:delText" : "w:t");
    tnode.append_attribute("xml:space") = "preserve";
    tnode.text().set(run.text.c_str());
  }
}

OfficeResult<huxerui::Bytes> SerializeDocx(const OfficeDocument& doc, const WriteOptions& opts) {
  const WordDocument* w = doc.Word();
  if (!w) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document does not contain Word content", {}, std::nullopt});
  }

  std::vector<std::pair<std::string, std::string>> ext_links;
  pugi::xml_document body_doc;
  AddXmlDecl(body_doc);
  auto root = body_doc.append_child("w:document");
  root.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  root.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  auto body = root.append_child("w:body");

  for (const auto& blk : w->blocks) {
    if (blk.kind == BlockKind::Paragraph) {
      AppendDocxParagraph(body, blk.paragraph, ext_links);
    } else if (blk.kind == BlockKind::Table) {
      auto tbl = body.append_child("w:tbl");
      if (!blk.table.caption.empty()) {
        tbl.append_child("w:tblPr").append_child("w:tblCaption").append_attribute("w:val") =
            blk.table.caption.c_str();
      }
      if (!blk.table.col_widths_pt.empty()) {
        auto grid = tbl.append_child("w:tblGrid");
        for (double w_pt : blk.table.col_widths_pt) {
          grid.append_child("w:gridCol").append_attribute("w:w") = static_cast<int>(std::round(w_pt * 20.0));
        }
      }
      for (const auto& row : blk.table.rows) {
        auto tr = tbl.append_child("w:tr");
        if (row.is_header_row || row.min_height_pt > 0.0) {
          auto trpr = tr.append_child("w:trPr");
          if (row.is_header_row) trpr.append_child("w:tblHeader");
          if (row.min_height_pt > 0.0) {
            trpr.append_child("w:trHeight").append_attribute("w:val") =
                static_cast<int>(std::round(row.min_height_pt * 20.0));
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
          if (cell.vertical_align == TableVerticalAlign::Center) {
            tcpr.append_child("w:vAlign").append_attribute("w:val") = "center";
          } else if (cell.vertical_align == TableVerticalAlign::Bottom) {
            tcpr.append_child("w:vAlign").append_attribute("w:val") = "bottom";
          }
          if (cell.paragraphs.empty()) tc.append_child("w:p");
          else for (const auto& p : cell.paragraphs) AppendDocxParagraph(tc, p, ext_links);
        }
      }
    } else if (blk.kind == BlockKind::PageBreak) {
      body.append_child("w:p").append_child("w:r").append_child("w:br").append_attribute("w:type") = "page";
    } else if (blk.kind == BlockKind::TextBox) {
      for (const auto& p : blk.textbox_paragraphs) AppendDocxParagraph(body, p, ext_links);
    }
  }
  auto sect = body.append_child("w:sectPr");
  auto pgsz = sect.append_child("w:pgSz");
  pgsz.append_attribute("w:w") = 11906;
  pgsz.append_attribute("w:h") = 16838;
  auto pgmar = sect.append_child("w:pgMar");
  pgmar.append_attribute("w:top") = 1440;
  pgmar.append_attribute("w:right") = 1800;
  pgmar.append_attribute("w:bottom") = 1440;
  pgmar.append_attribute("w:left") = 1800;

  pugi::xml_document styles_doc;
  AddXmlDecl(styles_doc);
  auto sroot = styles_doc.append_child("w:styles");
  sroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  for (int h = 1; h <= 3; ++h) {
    auto st = sroot.append_child("w:style");
    st.append_attribute("w:type") = "paragraph";
    st.append_attribute("w:styleId") = ("Heading" + std::to_string(h)).c_str();
    st.append_child("w:name").append_attribute("w:val") = ("heading " + std::to_string(h)).c_str();
    st.append_child("w:pPr").append_child("w:outlineLvl").append_attribute("w:val") = h - 1;
  }

  pugi::xml_document num_doc;
  AddXmlDecl(num_doc);
  auto nroot = num_doc.append_child("w:numbering");
  nroot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  auto add_abs = [&](const char* id, const char* fmt, const char* txt) {
    auto a = nroot.append_child("w:abstractNum");
    a.append_attribute("w:abstractNumId") = id;
    auto lv = a.append_child("w:lvl");
    lv.append_attribute("w:ilvl") = "0";
    lv.append_child("w:numFmt").append_attribute("w:val") = fmt;
    lv.append_child("w:lvlText").append_attribute("w:val") = txt;
  };
  add_abs("1", "bullet", "•");
  add_abs("2", "decimal", "%1.");
  auto n1 = nroot.append_child("w:num");
  n1.append_attribute("w:numId") = "1";
  n1.append_child("w:abstractNumId").append_attribute("w:val") = "1";
  auto n2 = nroot.append_child("w:num");
  n2.append_attribute("w:numId") = "2";
  n2.append_child("w:abstractNumId").append_attribute("w:val") = "2";

  pugi::xml_document drels;
  AddXmlDecl(drels);
  auto dr = drels.append_child("Relationships");
  dr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  auto add_drel = [&](const char* id, const char* type, const char* target, bool ext = false) {
    auto r = dr.append_child("Relationship");
    r.append_attribute("Id") = id;
    r.append_attribute("Type") = type;
    r.append_attribute("Target") = target;
    if (ext) r.append_attribute("TargetMode") = "External";
  };
  add_drel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
  add_drel("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", "numbering.xml");
  if (!w->comments.empty()) {
    add_drel("rId3", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments", "comments.xml");
  }
  for (const auto& [rid, url] : ext_links) {
    add_drel(rid.c_str(), "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
             url.c_str(), true);
  }

  pugi::xml_document ct;
  AddXmlDecl(ct);
  auto troot = ct.append_child("Types");
  troot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/content-types";
  auto add_def = [&](const char* ext, const char* mime) {
    auto d = troot.append_child("Default");
    d.append_attribute("Extension") = ext;
    d.append_attribute("ContentType") = mime;
  };
  auto add_ovr = [&](const char* part, const char* mime) {
    auto o = troot.append_child("Override");
    o.append_attribute("PartName") = part;
    o.append_attribute("ContentType") = mime;
  };
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
  add_ovr("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
  add_ovr("/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");

  std::vector<internal::ZipWriteEntry> entries;
  if (!w->comments.empty()) {
    add_ovr("/word/comments.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml");
    pugi::xml_document cdoc;
    AddXmlDecl(cdoc);
    auto croot = cdoc.append_child("w:comments");
    croot.append_attribute("xmlns:w") = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    for (std::size_t i = 0; i < w->comments.size(); ++i) {
      const auto& c = w->comments[i];
      auto cn = croot.append_child("w:comment");
      cn.append_attribute("w:id") = c.id.empty() ? std::to_string(i + 1).c_str() : c.id.c_str();
      cn.append_attribute("w:author") = c.author.c_str();
      cn.append_attribute("w:date") = c.date.c_str();
      cn.append_child("w:p").append_child("w:r").append_child("w:t").text().set(c.text.c_str());
    }
    entries.push_back(MakeXmlEntry("word/comments.xml", cdoc, opts.compress));
  }

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", BuildRootRels("word/document.xml"), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("word/document.xml", body_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/styles.xml", styles_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/numbering.xml", num_doc, opts.compress));
  entries.push_back(MakeXmlEntry("word/_rels/document.xml.rels", drels, opts.compress));
  return internal::BuildZipArchive(entries);
}

OfficeResult<huxerui::Bytes> SerializeXlsx(const OfficeDocument& doc, const WriteOptions& opts) {
  const Workbook* wb = doc.WorkbookData();
  if (!wb || wb->sheets.empty()) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document must contain at least one Worksheet", {}, std::nullopt});
  }

  std::vector<std::string> sst;
  std::unordered_map<std::string, std::size_t> sst_map;
  auto intern = [&](const std::string& s) -> std::size_t {
    if (auto it = sst_map.find(s); it != sst_map.end()) return it->second;
    const std::size_t id = sst.size();
    sst.push_back(s);
    sst_map.emplace(s, id);
    return id;
  };

  std::vector<internal::ZipWriteEntry> entries;
  pugi::xml_document ct;
  AddXmlDecl(ct);
  auto troot = ct.append_child("Types");
  troot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/content-types";
  auto add_def = [&](const char* ext, const char* mime) {
    auto d = troot.append_child("Default");
    d.append_attribute("Extension") = ext;
    d.append_attribute("ContentType") = mime;
  };
  auto add_ovr = [&](const std::string& part, const char* mime) {
    auto o = troot.append_child("Override");
    o.append_attribute("PartName") = part.c_str();
    o.append_attribute("ContentType") = mime;
  };
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
  add_ovr("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
  add_ovr("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");

  pugi::xml_document wb_doc;
  AddXmlDecl(wb_doc);
  auto wroot = wb_doc.append_child("workbook");
  wroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  wroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  auto wpr = wroot.append_child("workbookPr");
  if (wb->date_system_1904) wpr.append_attribute("date1904") = "1";
  auto sheets_node = wroot.append_child("sheets");

  pugi::xml_document wrels;
  AddXmlDecl(wrels);
  auto wr = wrels.append_child("Relationships");
  wr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
  auto add_wrel = [&](const std::string& id, const char* type, const std::string& target) {
    auto r = wr.append_child("Relationship");
    r.append_attribute("Id") = id.c_str();
    r.append_attribute("Type") = type;
    r.append_attribute("Target") = target.c_str();
  };
  add_wrel("rStyles", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
  add_wrel("rSst", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings", "sharedStrings.xml");

  for (std::size_t si = 0; si < wb->sheets.size(); ++si) {
    const auto& sheet = wb->sheets[si];
    const std::string num = std::to_string(si + 1);
    const std::string rid = "rId" + num;
    const std::string spath = "xl/worksheets/sheet" + num + ".xml";
    add_ovr("/" + spath, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
    add_wrel(rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
             "worksheets/sheet" + num + ".xml");

    auto sn = sheets_node.append_child("sheet");
    sn.append_attribute("name") = sheet.name.empty() ? ("Sheet" + num).c_str() : sheet.name.c_str();
    sn.append_attribute("sheetId") = num.c_str();
    if (sheet.visibility == SheetVisibility::Hidden) sn.append_attribute("state") = "hidden";
    else if (sheet.visibility == SheetVisibility::VeryHidden) sn.append_attribute("state") = "veryHidden";
    sn.append_attribute("r:id") = rid.c_str();

    pugi::xml_document sdoc;
    AddXmlDecl(sdoc);
    auto sroot = sdoc.append_child("worksheet");
    sroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    if (sheet.frozen_rows > 0 || sheet.frozen_cols > 0) {
      auto pane = sroot.append_child("sheetViews").append_child("sheetView").append_child("pane");
      pane.append_attribute("xSplit") = sheet.frozen_cols;
      pane.append_attribute("ySplit") = sheet.frozen_rows;
      pane.append_attribute("state") = "frozen";
    }
    auto sdata = sroot.append_child("sheetData");
    for (const auto& row : sheet.rows) {
      auto rn = sdata.append_child("row");
      rn.append_attribute("r") = row.row_index;
      if (row.hidden) rn.append_attribute("hidden") = "1";
      for (const auto& c : row.cells) {
        const std::string ref = !c.ref.empty() ? c.ref : CellAddress::Format(c.row, c.col);
        auto cn = rn.append_child("c");
        cn.append_attribute("r") = ref.c_str();
        if (!c.formula.empty()) {
          if (c.type == CellValueType::Error) cn.append_attribute("t") = "e";
          else if (c.type == CellValueType::String) cn.append_attribute("t") = "str";
          cn.append_child("f").text().set(c.formula.c_str());
          if (!c.raw_value.empty()) cn.append_child("v").text().set(c.raw_value.c_str());
        } else if (c.type == CellValueType::Number && c.numeric_value.has_value()) {
          char buf[64];
          std::snprintf(buf, sizeof(buf), "%.12g", *c.numeric_value);
          cn.append_child("v").text().set(buf);
        } else if (c.type == CellValueType::Boolean && c.bool_value.has_value()) {
          cn.append_attribute("t") = "b";
          cn.append_child("v").text().set(*c.bool_value ? "1" : "0");
        } else if (c.type == CellValueType::Error) {
          cn.append_attribute("t") = "e";
          cn.append_child("v").text().set(c.raw_value.c_str());
        } else {
          cn.append_attribute("t") = "s";
          cn.append_child("v").text().set(static_cast<unsigned long long>(intern(std::string(c.DisplayText()))));
        }
      }
    }
    if (!sheet.merged_ranges.empty()) {
      auto mcs = sroot.append_child("mergeCells");
      mcs.append_attribute("count") = static_cast<unsigned long long>(sheet.merged_ranges.size());
      for (const auto& mr : sheet.merged_ranges) {
        mcs.append_child("mergeCell").append_attribute("ref") = mr.ref.c_str();
      }
    }
    entries.push_back(MakeXmlEntry(spath, sdoc, opts.compress));
  }

  pugi::xml_document sst_doc;
  AddXmlDecl(sst_doc);
  auto sst_root = sst_doc.append_child("sst");
  sst_root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  sst_root.append_attribute("count") = static_cast<unsigned long long>(sst.size());
  sst_root.append_attribute("uniqueCount") = static_cast<unsigned long long>(sst.size());
  for (const auto& s : sst) {
    auto t = sst_root.append_child("si").append_child("t");
    t.append_attribute("xml:space") = "preserve";
    t.text().set(s.c_str());
  }

  pugi::xml_document styles_doc;
  AddXmlDecl(styles_doc);
  auto stroot = styles_doc.append_child("styleSheet");
  stroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  auto fn = stroot.append_child("fonts").append_child("font");
  fn.append_child("sz").append_attribute("val") = "11";
  fn.append_child("name").append_attribute("val") = "Calibri";
  stroot.append_child("fills").append_child("fill").append_child("patternFill").append_attribute("patternType") = "none";
  stroot.append_child("borders").append_child("border");
  auto xf = stroot.append_child("cellXfs").append_child("xf");
  xf.append_attribute("numFmtId") = "0";
  xf.append_attribute("fontId") = "0";
  xf.append_attribute("fillId") = "0";
  xf.append_attribute("borderId") = "0";

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", BuildRootRels("xl/workbook.xml"), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("xl/workbook.xml", wb_doc, opts.compress));
  entries.push_back(MakeXmlEntry("xl/_rels/workbook.xml.rels", wrels, opts.compress));
  entries.push_back(MakeXmlEntry("xl/sharedStrings.xml", sst_doc, opts.compress));
  entries.push_back(MakeXmlEntry("xl/styles.xml", styles_doc, opts.compress));
  return internal::BuildZipArchive(entries);
}

OfficeResult<huxerui::Bytes> SerializePptx(const OfficeDocument& doc, const WriteOptions& opts) {
  const Presentation* pres = doc.PresentationData();
  if (!pres || pres->slides.empty()) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document must contain at least one Slide", {}, std::nullopt});
  }

  std::vector<internal::ZipWriteEntry> entries;
  pugi::xml_document ct;
  AddXmlDecl(ct);
  auto troot = ct.append_child("Types");
  troot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/content-types";
  auto add_def = [&](const char* ext, const char* mime) {
    auto d = troot.append_child("Default");
    d.append_attribute("Extension") = ext;
    d.append_attribute("ContentType") = mime;
  };
  auto add_ovr = [&](const std::string& part, const char* mime) {
    auto o = troot.append_child("Override");
    o.append_attribute("PartName") = part.c_str();
    o.append_attribute("ContentType") = mime;
  };
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml");
  add_ovr("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  add_ovr("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml");

  pugi::xml_document pdoc;
  AddXmlDecl(pdoc);
  auto proot = pdoc.append_child("p:presentation");
  proot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
  proot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  auto sld_list = proot.append_child("p:sldIdLst");

  pugi::xml_document prels;
  AddXmlDecl(prels);
  auto pr = prels.append_child("Relationships");
  pr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";

  for (std::size_t i = 0; i < pres->slides.size(); ++i) {
    const auto& slide = pres->slides[i];
    const std::string num = std::to_string(i + 1);
    const std::string rid = "rId" + num;
    const std::string spath = "ppt/slides/slide" + num + ".xml";
    add_ovr("/" + spath, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml");

    auto sid = sld_list.append_child("p:sldId");
    sid.append_attribute("id") = static_cast<unsigned long long>(256 + i);
    sid.append_attribute("r:id") = rid.c_str();

    auto r = pr.append_child("Relationship");
    r.append_attribute("Id") = rid.c_str();
    r.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
    r.append_attribute("Target") = ("slides/slide" + num + ".xml").c_str();

    pugi::xml_document sdoc;
    AddXmlDecl(sdoc);
    auto sroot = sdoc.append_child("p:sld");
    sroot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
    sroot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
    sroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    if (slide.hidden) sroot.append_attribute("show") = "0";

    auto tree = sroot.append_child("p:cSld").append_child("p:spTree");
    auto nvgrp = tree.append_child("p:nvGrpSpPr");
    auto gcnv = nvgrp.append_child("p:cNvPr");
    gcnv.append_attribute("id") = "1";
    gcnv.append_attribute("name") = "";
    nvgrp.append_child("p:cNvGrpSpPr");
    nvgrp.append_child("p:nvPr");
    tree.append_child("p:grpSpPr");

    std::size_t shape_id = 2;
    if (!slide.title.empty()) {
      auto sp = tree.append_child("p:sp");
      auto nv = sp.append_child("p:nvSpPr");
      auto cnv = nv.append_child("p:cNvPr");
      cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
      cnv.append_attribute("name") = "Title";
      nv.append_child("p:cNvSpPr");
      nv.append_child("p:nvPr").append_child("p:ph").append_attribute("type") = "title";
      sp.append_child("p:spPr");
      auto txb = sp.append_child("p:txBody");
      txb.append_child("a:bodyPr");
      txb.append_child("a:lstStyle");
      txb.append_child("a:p").append_child("a:r").append_child("a:t").text().set(slide.title.c_str());
    }

    for (const auto& el : slide.elements) {
      if (el.kind == SlideElementKind::Title) continue;
      if (el.kind == SlideElementKind::Table && el.table.has_value()) {
        auto gf = tree.append_child("p:graphicFrame");
        auto nv = gf.append_child("p:nvGraphicFramePr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = "Table";
        nv.append_child("p:cNvGraphicFramePr");
        nv.append_child("p:nvPr");
        auto tbl = gf.append_child("a:graphic").append_child("a:graphicData").append_child("a:tbl");
        for (const auto& row : el.table->rows) {
          auto tr = tbl.append_child("a:tr");
          tr.append_attribute("h") = "370840";
          for (const auto& cell : row.cells) {
            auto txb = tr.append_child("a:tc").append_child("a:txBody");
            txb.append_child("a:bodyPr");
            txb.append_child("a:lstStyle");
            txb.append_child("a:p").append_child("a:r").append_child("a:t").text().set(
                cell.PlainText().c_str());
          }
        }
      } else if (!el.paragraphs.empty()) {
        auto sp = tree.append_child("p:sp");
        auto nv = sp.append_child("p:nvSpPr");
        auto cnv = nv.append_child("p:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(shape_id++);
        cnv.append_attribute("name") = el.name.empty() ? "Body" : el.name.c_str();
        nv.append_child("p:cNvSpPr");
        nv.append_child("p:nvPr").append_child("p:ph").append_attribute("type") = "body";
        sp.append_child("p:spPr");
        auto txb = sp.append_child("p:txBody");
        txb.append_child("a:bodyPr");
        txb.append_child("a:lstStyle");
        for (const auto& p : el.paragraphs) {
          auto ap = txb.append_child("a:p");
          for (const auto& run : p.runs) {
            ap.append_child("a:r").append_child("a:t").text().set(run.text.c_str());
          }
        }
      }
    }
    entries.push_back(MakeXmlEntry(spath, sdoc, opts.compress));

    if (!slide.notes.empty()) {
      const std::string npath = "ppt/notesSlides/notesSlide" + num + ".xml";
      add_ovr("/" + npath, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml");

      pugi::xml_document srels;
      AddXmlDecl(srels);
      auto sr = srels.append_child("Relationships");
      sr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
      auto nr = sr.append_child("Relationship");
      nr.append_attribute("Id") = "rNotes";
      nr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
      nr.append_attribute("Target") = ("../notesSlides/notesSlide" + num + ".xml").c_str();
      entries.push_back(MakeXmlEntry("ppt/slides/_rels/slide" + num + ".xml.rels", srels, opts.compress));

      pugi::xml_document ndoc;
      AddXmlDecl(ndoc);
      auto nroot = ndoc.append_child("p:notes");
      nroot.append_attribute("xmlns:p") = "http://schemas.openxmlformats.org/presentationml/2006/main";
      nroot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
      auto sp = nroot.append_child("p:cSld").append_child("p:spTree").append_child("p:sp");
      auto nv = sp.append_child("p:nvSpPr");
      auto cnv = nv.append_child("p:cNvPr");
      cnv.append_attribute("id") = "2";
      cnv.append_attribute("name") = "Notes";
      nv.append_child("p:cNvSpPr");
      nv.append_child("p:nvPr").append_child("p:ph").append_attribute("type") = "body";
      auto txb = sp.append_child("p:txBody");
      txb.append_child("a:bodyPr");
      txb.append_child("a:lstStyle");
      for (const auto& p : slide.notes) {
        txb.append_child("a:p").append_child("a:r").append_child("a:t").text().set(p.PlainText().c_str());
      }
      entries.push_back(MakeXmlEntry(npath, ndoc, opts.compress));
    }
  }

  auto sld_sz = proot.append_child("p:sldSz");
  sld_sz.append_attribute("cx") = static_cast<long long>(std::llround(pres->slide_width_pt * 12700.0));
  sld_sz.append_attribute("cy") = static_cast<long long>(std::llround(pres->slide_height_pt * 12700.0));

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", BuildRootRels("ppt/presentation.xml"), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("ppt/presentation.xml", pdoc, opts.compress));
  entries.push_back(MakeXmlEntry("ppt/_rels/presentation.xml.rels", prels, opts.compress));
  return internal::BuildZipArchive(entries);
}

} // namespace

OfficeResult<huxerui::Bytes> OfficeDocument::SaveToBytes(WriteOptions options) const {
  switch (format_) {
    case DocumentFormat::Docx: return SerializeDocx(*this, options);
    case DocumentFormat::Xlsx: return SerializeXlsx(*this, options);
    case DocumentFormat::Pptx: return SerializePptx(*this, options);
    case DocumentFormat::Unknown:
      return OfficeResult<huxerui::Bytes>::Failure(
          {OfficeErrorCode::UnsupportedFormat, "Cannot save document with Unknown format", {}, std::nullopt});
  }
  return OfficeResult<huxerui::Bytes>::Failure(
      {OfficeErrorCode::UnsupportedFormat, "Unsupported format", {}, std::nullopt});
}

} // namespace huxerui::office
