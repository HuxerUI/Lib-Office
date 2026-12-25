#include "spreadsheet/cell_value.h"
#include "ooxml/format_writers.h"
#include "core/comments.h"
#include "ooxml/drawing_theme.h"
#include "ooxml/opc.h"
#include "output/print_area.h"
#include "spreadsheet/worksheet_geometry.h"

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <map>
#include <optional>
#include <set>
#include <unordered_map>
#include <utility>

namespace huxerui::office::internal {

namespace {

std::string ToArgb8(std::string_view rgb6) {
  const std::string n = NormalizeRgb6(rgb6);
  return n.empty() ? std::string{} : ("FF" + n);
}

const char* BorderStyleXmlName(CellBorderStyle s) {
  switch (s) {
    case CellBorderStyle::Thin: return "thin";
    case CellBorderStyle::Medium: return "medium";
    case CellBorderStyle::Thick: return "thick";
    case CellBorderStyle::Dashed: return "dashed";
    case CellBorderStyle::Double: return "double";
    case CellBorderStyle::None: break;
  }
  return nullptr;
}

} // namespace

OfficeResult<Bytes> SerializeXlsx(const OfficeDocument& doc, const WriteOptions& opts) {
  const Workbook* wb = doc.AsWorkbook();
  if (!wb || wb->sheets.empty()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Document must contain at least one Worksheet", {}, std::nullopt});
  }

  struct SstEntry {
    std::string plain;
    std::vector<OfficeRun> runs;
  };
  std::vector<SstEntry> sst;
  std::unordered_map<std::string, std::size_t> sst_map;
  auto intern = [&](const std::string& s) -> std::size_t {
    if (auto it = sst_map.find(s); it != sst_map.end()) return it->second;
    const std::size_t id = sst.size();
    sst.push_back(SstEntry{s, {}});
    sst_map.emplace(s, id);
    return id;
  };
  auto intern_rich = [&](const OfficeCell& cell) -> std::size_t {
    if (!internal::HasCellRichText(cell)) return intern(std::string(cell.DisplayText()));
    const std::size_t id = sst.size();
    sst.push_back(SstEntry{cell.raw_value, cell.rich_runs});
    return id;
  };

  struct FontDef {
    bool bold = false;
    bool italic = false;
    bool underline = false;
    std::string family = "Calibri";
    double size_pt = 11.0;
    std::string color_rgb;
    bool operator==(const FontDef&) const = default;
  };
  struct BorderDef {
    CellBorderStyle top = CellBorderStyle::None;
    CellBorderStyle bottom = CellBorderStyle::None;
    CellBorderStyle left = CellBorderStyle::None;
    CellBorderStyle right = CellBorderStyle::None;
    CellBorderStyle diag_down = CellBorderStyle::None;
    CellBorderStyle diag_up = CellBorderStyle::None;
    std::string color_rgb;
    bool operator==(const BorderDef&) const = default;
  };
  struct XfDef {
    std::uint32_t num_fmt_id = 0;
    std::uint32_t font_id = 0;
    std::uint32_t fill_id = 0;
    std::uint32_t border_id = 0;
    ParagraphAlign align = ParagraphAlign::Default;
    TableVerticalAlign valign = TableVerticalAlign::Center;
    bool wrap_text = false;
    bool shrink_to_fit = false;
    int text_rotation_deg = 0;
    std::uint8_t indent_level = 0;
    bool locked = true;
    bool formula_hidden = false;
    bool operator==(const XfDef&) const = default;
  };
  struct DxfDef {
    std::string fill_rgb;
    std::string text_rgb;
    bool bold = false;
    bool operator==(const DxfDef&) const = default;
  };

  std::vector<std::pair<std::uint32_t, std::string>> custom_num_fmts;
  std::unordered_map<std::string, std::uint32_t> num_fmt_map;
  auto intern_num_fmt = [&](const std::string& fmt) -> std::uint32_t {
    if (fmt.empty() || fmt == "General") return 0;
    if (auto it = num_fmt_map.find(fmt); it != num_fmt_map.end()) return it->second;
    const std::uint32_t id = 164U + static_cast<std::uint32_t>(custom_num_fmts.size());
    custom_num_fmts.emplace_back(id, fmt);
    num_fmt_map.emplace(fmt, id);
    return id;
  };

  std::vector<FontDef> fonts;
  fonts.push_back(FontDef{.family = wb->sheets.front().normal_font_family, .size_pt = wb->sheets.front().normal_font_size_pt});
  auto intern_font = [&](const FontDef& f) -> std::uint32_t {
    for (std::size_t i = 0; i < fonts.size(); ++i) {
      if (fonts[i] == f) return static_cast<std::uint32_t>(i);
    }
    fonts.push_back(f);
    return static_cast<std::uint32_t>(fonts.size() - 1);
  };

  // Excel reserves fillId 0 (none) and fillId 1 (gray125); custom solid fills start at index 2.
  std::vector<std::string> solid_fills;
  auto intern_fill = [&](const std::string& rgb) -> std::uint32_t {
    const std::string norm = NormalizeRgb6(rgb);
    if (norm.empty()) return 0;
    for (std::size_t i = 0; i < solid_fills.size(); ++i) {
      if (solid_fills[i] == norm) return static_cast<std::uint32_t>(i + 2);
    }
    solid_fills.push_back(norm);
    return static_cast<std::uint32_t>(solid_fills.size() + 1);
  };

  std::vector<BorderDef> borders;
  borders.push_back(BorderDef{});
  auto intern_border = [&](const BorderDef& b) -> std::uint32_t {
    for (std::size_t i = 0; i < borders.size(); ++i) {
      if (borders[i] == b) return static_cast<std::uint32_t>(i);
    }
    borders.push_back(b);
    return static_cast<std::uint32_t>(borders.size() - 1);
  };

  std::vector<XfDef> xfs;
  xfs.push_back(XfDef{});
  auto intern_xf = [&](const OfficeCell& c) -> std::uint32_t {
    FontDef fd;
    fd.bold = c.bold;
    fd.italic = c.italic;
    fd.underline = c.underline;
    fd.family = c.font_family.empty() ? fonts.front().family : c.font_family;
    fd.size_pt = c.font_size_pt.value_or(fonts.front().size_pt);
    fd.color_rgb = NormalizeRgb6(c.text_rgb);

    BorderDef bd;
    bd.top = c.EffectiveBorderTop();
    bd.bottom = c.EffectiveBorderBottom();
    bd.left = c.EffectiveBorderLeft();
    bd.right = c.EffectiveBorderRight();
    bd.diag_down = c.border_diag_down_style;
    bd.diag_up = c.border_diag_up_style;
    if (bd.top != CellBorderStyle::None || bd.bottom != CellBorderStyle::None ||
        bd.left != CellBorderStyle::None || bd.right != CellBorderStyle::None ||
        bd.diag_down != CellBorderStyle::None || bd.diag_up != CellBorderStyle::None) {
      bd.color_rgb = NormalizeRgb6(c.border_rgb);
    }

    XfDef xf;
    xf.num_fmt_id = intern_num_fmt(c.number_format);
    xf.font_id = intern_font(fd);
    xf.fill_id = intern_fill(c.fill_rgb);
    xf.border_id = intern_border(bd);
    xf.align = c.align;
    xf.valign = c.vertical_align;
    xf.wrap_text = c.wrap_text;
    xf.shrink_to_fit = c.shrink_to_fit;
    xf.text_rotation_deg = c.text_rotation_deg;
    xf.indent_level = c.indent_level;
    xf.locked = c.locked;
    xf.formula_hidden = c.formula_hidden;

    for (std::size_t i = 0; i < xfs.size(); ++i) {
      if (xfs[i] == xf) return static_cast<std::uint32_t>(i);
    }
    xfs.push_back(xf);
    return static_cast<std::uint32_t>(xfs.size() - 1);
  };

  const auto* source = PackageImpl::Source(doc);
  SpreadsheetPalette palette;
  pugi::xml_document theme;
  pugi::xml_document original_styles;
  if (source) {
    std::string styles_part = "xl/styles.xml";
    for (const auto& [id, rel] : source->LoadRelationships(source->MainPartPath())) {
      if (rel.is_external) continue;
      if (rel.type.ends_with("/styles")) styles_part = rel.resolved_target;
      if (rel.type.ends_with("/theme")) {
        auto xml = source->ReadXmlPart(rel.resolved_target);
        if (xml.Succeeded()) {
          theme = std::move(xml.Value());
          palette.theme.Load(theme.document_element());
        }
      }
    }
    auto original = source->ReadXmlPart(styles_part);
    if (original.Succeeded()) original_styles = std::move(original.Value());
  }
  auto original_root = original_styles.document_element();
  auto original_dxfs = FindChildLocal(original_root, "dxfs");
  palette.LoadIndexed(original_root);
  std::vector<DxfDef> source_dxfs;
  for (auto node : original_dxfs.children()) {
    if (NodeLocalName(node) != "dxf") continue;
    auto font = FindChildLocal(node, "font");
    auto bold = FindChildLocal(font, "b");
    auto pattern = FindChildLocal(FindChildLocal(node, "fill"), "patternFill");
    auto fill = palette.Resolve(FindChildLocal(pattern, "bgColor"));
    if (fill.empty()) fill = palette.Resolve(FindChildLocal(pattern, "fgColor"));
    source_dxfs.push_back({fill, palette.Resolve(FindChildLocal(font, "color")),
                           bold && bold.attribute("val").as_bool(true)});
  }
  const auto dxf_offset = static_cast<std::uint32_t>(source_dxfs.size());
  std::vector<DxfDef> dxfs;
  auto intern_dxf = [&](const std::string& fill_rgb, const std::string& text_rgb, bool bold) -> std::uint32_t {
    DxfDef d{NormalizeRgb6(fill_rgb), NormalizeRgb6(text_rgb), bold};
    auto found = std::find(source_dxfs.begin(), source_dxfs.end(), d);
    if (found != source_dxfs.end()) return static_cast<std::uint32_t>(found - source_dxfs.begin());
    for (std::size_t i = 0; i < dxfs.size(); ++i) {
      if (dxfs[i] == d) return dxf_offset + static_cast<std::uint32_t>(i);
    }
    dxfs.push_back(std::move(d));
    return dxf_offset + static_cast<std::uint32_t>(dxfs.size() - 1);
  };

  std::vector<ZipWriteEntry> entries;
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
  const bool has_vba = source && source->Store().FindEntry("xl/vbaProject.bin", true) != nullptr;
  add_def("rels", "application/vnd.openxmlformats-package.relationships+xml");
  add_def("xml", "application/xml");
  add_ovr("/xl/workbook.xml",
          has_vba ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
                  : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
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
  if (has_vba) {
    add_def("bin", "application/vnd.ms-office.vbaProject");
    add_wrel("rVbaProject", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin");
    auto copy_vba_part = [&](const char* part_path) {
      if (const ZipEntryMeta* ent = source->Store().FindEntry(part_path, true)) {
        if (auto raw = source->Store().ReadEntry(*ent, source->Options().max_part_bytes); raw.Succeeded()) {
          entries.push_back(ZipWriteEntry{.path = part_path, .data = std::move(raw.Value()), .compress = opts.compress});
        }
      }
    };
    copy_vba_part("xl/vbaProject.bin");
    copy_vba_part("xl/_rels/vbaProject.bin.rels");
  }
  {
    DrawingTheme custom_theme = theme.document_element() ? palette.theme : DrawingTheme{};
    bool has_custom_accent = false;
    for (const auto& sheet : wb->sheets) {
      for (const auto& table : sheet.tables) {
        const std::string rgb = NormalizeRgb6(table.accent_rgb);
        if (rgb.empty()) continue;
        for (std::string_view prefix : {"TableStyleLight", "TableStyleMedium", "TableStyleDark"}) {
          if (!table.style_name.starts_with(prefix)) continue;
          const std::string_view suffix = std::string_view(table.style_name).substr(prefix.size());
          unsigned int n = 0;
          const auto [ptr, ec] = std::from_chars(suffix.data(), suffix.data() + suffix.size(), n);
          if (ec != std::errc{} || ptr != suffix.data() + suffix.size()) n = 0;
          const std::size_t slot = (n && (n - 1) % 7 != 0) ? (3 + (n - 1) % 7) : 1;
          if (custom_theme.colors[slot] != rgb) {
            custom_theme.colors[slot] = rgb;
            has_custom_accent = true;
          }
          break;
        }
      }
    }
    if (has_custom_accent) {
      if (theme.document_element()) {
        if (auto cs = FindDescendantLocal(theme.document_element(), "clrScheme")) {
          for (std::size_t i = 0; i < DrawingTheme::keys.size(); ++i) {
            if (custom_theme.colors[i] == palette.theme.colors[i]) continue;
            if (auto slot_node = FindChildLocal(cs, DrawingTheme::keys[i])) {
              while (slot_node.first_child()) slot_node.remove_child(slot_node.first_child());
              slot_node.append_child("a:srgbClr").append_attribute("val") = custom_theme.colors[i].c_str();
            }
          }
        }
      } else {
        AddXmlDecl(theme);
        auto tr = theme.append_child("a:theme");
        tr.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
        tr.append_attribute("name") = "HuxerUI";
        auto te = tr.append_child("a:themeElements");
        auto cs = te.append_child("a:clrScheme");
        cs.append_attribute("name") = "Office";
        for (std::size_t i = 0; i < DrawingTheme::keys.size(); ++i) {
          const std::string tag = "a:" + std::string(DrawingTheme::keys[i]);
          cs.append_child(tag.c_str()).append_child("a:srgbClr").append_attribute("val") =
              custom_theme.colors[i].c_str();
        }
        auto fs = te.append_child("a:fontScheme");
        fs.append_attribute("name") = "Office";
        for (const char* ftag : {"a:majorFont", "a:minorFont"}) {
          auto fn = fs.append_child(ftag);
          fn.append_child("a:latin").append_attribute("typeface") = "Calibri";
          fn.append_child("a:ea").append_attribute("typeface") = "";
          fn.append_child("a:cs").append_attribute("typeface") = "";
        }
        auto fmt = te.append_child("a:fmtScheme");
        fmt.append_attribute("name") = "Office";
        auto fills_lst = fmt.append_child("a:fillStyleLst");
        for (int i = 0; i < 3; ++i) {
          fills_lst.append_child("a:solidFill").append_child("a:schemeClr").append_attribute("val") = "phClr";
        }
        auto ln_lst = fmt.append_child("a:lnStyleLst");
        for (int i = 0; i < 3; ++i) {
          auto ln = ln_lst.append_child("a:ln");
          ln.append_attribute("w") = "9525";
          ln.append_child("a:solidFill").append_child("a:schemeClr").append_attribute("val") = "phClr";
        }
        auto ef_lst = fmt.append_child("a:effectStyleLst");
        for (int i = 0; i < 3; ++i) {
          ef_lst.append_child("a:effectStyle").append_child("a:effectLst");
        }
        auto bg_lst = fmt.append_child("a:bgFillStyleLst");
        for (int i = 0; i < 3; ++i) {
          bg_lst.append_child("a:solidFill").append_child("a:schemeClr").append_attribute("val") = "phClr";
        }
      }
    }
  }
  if (theme.document_element()) {
    add_ovr("/xl/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
    add_wrel("rTheme", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme", "theme/theme1.xml");
    entries.push_back(MakeXmlEntry("xl/theme/theme1.xml", theme, opts.compress));
  }
  add_wrel("rStyles", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
  add_wrel("rSst", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings", "sharedStrings.xml");

  std::size_t next_chart_id = 1;
  CommentAuthors people(false);
  std::size_t next_drawing_id = 1;
  std::size_t next_table_id = 1;
  std::size_t next_picture_id = 1;

  for (std::size_t si = 0; si < wb->sheets.size(); ++si) {
    const auto& sheet = wb->sheets[si];
    const std::string num = std::to_string(si + 1);
    const std::string rid = "rId" + num;
    const std::string folder = sheet.chart_sheet ? "chartsheets" : "worksheets";
    const std::string spath = "xl/" + folder + "/sheet" + num + ".xml";
    add_ovr("/" + spath, sheet.chart_sheet ? "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
                                         : "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
    add_wrel(rid, sheet.chart_sheet ? "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet"
                                  : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
             folder + "/sheet" + num + ".xml");

    auto sn = sheets_node.append_child("sheet");
    sn.append_attribute("name") = sheet.name.empty() ? ("Sheet" + num).c_str() : sheet.name.c_str();
    sn.append_attribute("sheetId") = num.c_str();
    if (sheet.visibility == SheetVisibility::Hidden) sn.append_attribute("state") = "hidden";
    else if (sheet.visibility == SheetVisibility::VeryHidden) sn.append_attribute("state") = "veryHidden";
    sn.append_attribute("r:id") = rid.c_str();

    pugi::xml_document sdoc;
    AddXmlDecl(sdoc);
    auto sroot = sdoc.append_child(sheet.chart_sheet ? "chartsheet" : "worksheet");
    sroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    sroot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    if (const std::string tab_argb = ToArgb8(sheet.tab_color_rgb); !tab_argb.empty()) {
      sroot.append_child("sheetPr").append_child("tabColor").append_attribute("rgb") = tab_argb.c_str();
    }

    auto sv = sroot.append_child("sheetViews").append_child("sheetView");
    sv.append_attribute("workbookViewId") = "0";
    if (!sheet.show_grid_lines) sv.append_attribute("showGridLines") = "0";
    if (!sheet.show_zeros) sv.append_attribute("showZeros") = "0";
    if (!sheet.view_mode.empty()) sv.append_attribute("view") = sheet.view_mode.c_str();
    if (sheet.zoom_percent != 100) sv.append_attribute("zoomScale") = sheet.zoom_percent;
    if (sheet.frozen_rows > 0 || sheet.frozen_cols > 0) {
      auto pane = sv.append_child("pane");
      if (sheet.frozen_cols > 0) pane.append_attribute("xSplit") = sheet.frozen_cols;
      if (sheet.frozen_rows > 0) pane.append_attribute("ySplit") = sheet.frozen_rows;
      const std::string top_left = CellAddress::Format(sheet.frozen_rows + 1, sheet.frozen_cols + 1);
      pane.append_attribute("topLeftCell") = top_left.c_str();
      pane.append_attribute("activePane") =
          (sheet.frozen_rows > 0 && sheet.frozen_cols > 0) ? "bottomRight"
                                                           : (sheet.frozen_rows > 0 ? "bottomLeft" : "topRight");
      pane.append_attribute("state") = "frozen";
    }

    const double digit = DigitWidthPx(wb->sheets.front());
    if (sheet.default_row_height_pt || sheet.default_col_width_px) {
      auto format = sroot.append_child("sheetFormatPr");
      if (sheet.default_row_height_pt) format.append_attribute("defaultRowHeight") = *sheet.default_row_height_pt;
      if (sheet.default_col_width_px) format.append_attribute("defaultColWidth") = *sheet.default_col_width_px / digit;
    }
    if (!sheet.col_widths_pt.empty() || !sheet.hidden_cols.empty() || !sheet.col_outline_levels.empty() ||
        !sheet.col_collapsed.empty()) {
      std::map<std::uint32_t, double> widths(sheet.col_widths_pt.begin(), sheet.col_widths_pt.end());
      const std::set<std::uint32_t> hidden(sheet.hidden_cols.begin(), sheet.hidden_cols.end());
      for (const auto c : hidden) widths.try_emplace(c, 0.0);
      for (const auto& [c, lvl] : sheet.col_outline_levels) {
        if (lvl > 0) widths.try_emplace(c, 0.0);
      }
      for (const auto& [c, col_flag] : sheet.col_collapsed) {
        if (col_flag) widths.try_emplace(c, 0.0);
      }
      auto cols_node = sroot.append_child("cols");
      for (const auto& [col_idx, w_px] : widths) {
        if (col_idx == 0) continue;
        auto cn = cols_node.append_child("col");
        cn.append_attribute("min") = col_idx;
        cn.append_attribute("max") = col_idx;
        if (hidden.contains(col_idx)) cn.append_attribute("hidden") = "1";
        if (w_px > 0) {
          cn.append_attribute("width") = w_px / digit;
          cn.append_attribute("customWidth") = "1";
        }
        if (auto it = sheet.col_outline_levels.find(col_idx); it != sheet.col_outline_levels.end() && it->second > 0) {
          cn.append_attribute("outlineLevel") = static_cast<unsigned int>(it->second);
        }
        if (auto it = sheet.col_collapsed.find(col_idx); it != sheet.col_collapsed.end() && it->second) {
          cn.append_attribute("collapsed") = "1";
        }
      }
    }

    std::vector<std::pair<std::string, std::string>> sheet_links;
    std::vector<std::pair<std::string, OfficeComment>> cell_comments;
    VisitSheetComments(sheet, [&](std::optional<std::size_t> index, CellPosition pos, const std::string& text) {
      if (pos.row && pos.col) {
        cell_comments.emplace_back(CellAddress::Format(pos.row, pos.col),
                                   index ? sheet.comments[*index] : OfficeComment{.text = text});
      }
      return true;
    });

    std::vector<std::string> spilled_refs;
    auto sdata = sroot.append_child("sheetData");
    for (const auto& row : sheet.rows) {
      auto rn = sdata.append_child("row");
      rn.append_attribute("r") = row.row_index;
      if (row.height_pt.has_value() && *row.height_pt > 0.0) {
        char hbuf[32];
        std::snprintf(hbuf, sizeof(hbuf), "%.2f", *row.height_pt);
        rn.append_attribute("ht") = hbuf;
        rn.append_attribute("customHeight") = "1";
      }
      if (row.hidden) rn.append_attribute("hidden") = "1";
      if (row.outline_level > 0) rn.append_attribute("outlineLevel") = static_cast<unsigned int>(row.outline_level);
      if (row.collapsed) rn.append_attribute("collapsed") = "1";
      for (const auto& c : row.cells) {
        const std::string ref = !c.ref.empty() ? c.ref : CellAddress::Format(c.row, c.col);
        const std::uint32_t xf_idx = intern_xf(c);
        const bool is_empty_val = c.formula.empty() && c.type == CellValueType::Empty &&
                                  c.raw_value.empty() && c.formatted_value.empty();
        if (is_empty_val && xf_idx == 0 && c.hyperlink.empty() && c.comment.empty()) {
          continue;
        }
        auto cn = rn.append_child("c");
        cn.append_attribute("r") = ref.c_str();
        if (xf_idx > 0) cn.append_attribute("s") = xf_idx;

        if (!c.formula.empty()) {
          if (c.type == CellValueType::Error) cn.append_attribute("t") = "e";
          else if (c.bool_value) cn.append_attribute("t") = "b";
          else if (c.has_cached_value &&
                   (c.type == CellValueType::String || (c.type == CellValueType::Formula && !c.numeric_value))) {
            cn.append_attribute("t") = "str";
          }
          cn.append_child("f").text().set(c.formula.c_str());
          if (c.bool_value) {
            cn.append_child("v").text().set(*c.bool_value ? "1" : "0");
          } else if (c.numeric_value.has_value()) {
            if (!c.raw_value.empty()) {
              cn.append_child("v").text().set(c.raw_value.c_str());
            } else {
              char buf[64];
              std::snprintf(buf, sizeof(buf), "%.15g", *c.numeric_value);
              cn.append_child("v").text().set(buf);
            }
          } else if (c.type == CellValueType::Error || !c.raw_value.empty() || c.has_cached_value) {
            cn.append_child("v").text().set(c.raw_value.c_str());
          }
        } else {
          if (c.is_spilled) spilled_refs.push_back(ref);
          if (c.type == CellValueType::Error) {
            cn.append_attribute("t") = "e";
            cn.append_child("v").text().set(c.raw_value.c_str());
          } else if (c.bool_value.has_value()) {
            cn.append_attribute("t") = "b";
            cn.append_child("v").text().set(*c.bool_value ? "1" : "0");
          } else if (c.numeric_value.has_value()) {
            char buf[64];
            std::snprintf(buf, sizeof(buf), "%.15g", *c.numeric_value);
            cn.append_child("v").text().set(buf);
          } else if (c.type == CellValueType::Date && !c.raw_value.empty()) {
            cn.append_attribute("t") = "d";
            cn.append_child("v").text().set(c.raw_value.c_str());
          } else if (!is_empty_val) {
            cn.append_attribute("t") = "s";
            cn.append_child("v").text().set(static_cast<unsigned long long>(intern_rich(c)));
          }
        }
        if (!c.hyperlink.empty()) sheet_links.emplace_back(ref, c.hyperlink);
      }
    }

    if (sheet.protection.enabled) {
      auto sp = sroot.append_child("sheetProtection");
      sp.append_attribute("sheet") = "1";
      sp.append_attribute("objects") = "1";
      sp.append_attribute("scenarios") = "1";
      if (!sheet.protection.password_hash.empty()) {
        sp.append_attribute("algorithmName") = "SHA-256";
        sp.append_attribute("hashValue") = sheet.protection.password_hash.c_str();
      }
      sp.append_attribute("sort") = sheet.protection.allow_sort ? "0" : "1";
      sp.append_attribute("autoFilter") = sheet.protection.allow_filter ? "0" : "1";
      sp.append_attribute("selectLockedCells") = sheet.protection.allow_select_locked ? "0" : "1";
      sp.append_attribute("selectUnlockedCells") = sheet.protection.allow_select_unlocked ? "0" : "1";
      sp.append_attribute("formatCells") = sheet.protection.allow_format_cells ? "0" : "1";
    }

    if (!sheet.auto_filter_ref.empty()) {
      auto af = sroot.append_child("autoFilter");
      af.append_attribute("ref") = sheet.auto_filter_ref.c_str();
      if (!sheet.active_column_filters.empty()) {
        std::uint32_t af_start_col = 1;
        if (auto rng = CellAddress::ParseRange(sheet.auto_filter_ref)) {
          af_start_col = std::min(rng->start.col, rng->end.col);
        }
        std::vector<std::uint32_t> fcols;
        fcols.reserve(sheet.active_column_filters.size());
        for (const auto& [col, vals] : sheet.active_column_filters) {
          if (!vals.empty() && col >= af_start_col) fcols.push_back(col);
        }
        std::sort(fcols.begin(), fcols.end());
        for (std::uint32_t col : fcols) {
          const auto& vals = sheet.active_column_filters.at(col);
          auto fc = af.append_child("filterColumn");
          fc.append_attribute("colId") = col - af_start_col;
          auto flts = fc.append_child("filters");
          for (const auto& v : vals) {
            flts.append_child("filter").append_attribute("val") = v.c_str();
          }
        }
      }
    }

    if (!sheet.merged_ranges.empty()) {
      auto mcs = sroot.append_child("mergeCells");
      mcs.append_attribute("count") = static_cast<unsigned long long>(sheet.merged_ranges.size());
      for (const auto& mr : sheet.merged_ranges) {
        const std::string mref = !mr.ref.empty()
                                     ? mr.ref
                                     : (CellAddress::Format(mr.start_row, mr.start_col) + ":" +
                                        CellAddress::Format(mr.end_row, mr.end_col));
        mcs.append_child("mergeCell").append_attribute("ref") = mref.c_str();
      }
    }

    std::uint32_t cf_priority = 1;
    for (const auto& rule : sheet.conditional_rules) {
      const std::string sqref = CellAddress::Format(rule.start_row, rule.start_col) + ":" +
                                CellAddress::Format(rule.end_row, rule.end_col);
      auto cf = sroot.append_child("conditionalFormatting");
      cf.append_attribute("sqref") = sqref.c_str();
      auto cfr = cf.append_child("cfRule");
      cfr.append_attribute("priority") = cf_priority++;
      if (rule.kind == ConditionalRuleKind::DataBar) {
        cfr.append_attribute("type") = "dataBar";
        auto db = cfr.append_child("dataBar");
        db.append_child("cfvo").append_attribute("type") = "min";
        db.append_child("cfvo").append_attribute("type") = "max";
        const std::string bar_argb = ToArgb8(rule.fill_rgb.empty() ? "63C384" : rule.fill_rgb);
        db.append_child("color").append_attribute("rgb") = bar_argb.c_str();
      } else if (rule.kind == ConditionalRuleKind::ColorScale) {
        cfr.append_attribute("type") = "colorScale";
        auto cs = cfr.append_child("colorScale");
        cs.append_child("cfvo").append_attribute("type") = "min";
        auto mid = cs.append_child("cfvo");
        mid.append_attribute("type") = "percentile";
        mid.append_attribute("val") = "50";
        cs.append_child("cfvo").append_attribute("type") = "max";
        cs.append_child("color").append_attribute("rgb") = "FFF8696B";
        cs.append_child("color").append_attribute("rgb") = "FFFFEB84";
        cs.append_child("color").append_attribute("rgb") = "FF63BE7B";
      } else if (rule.kind == ConditionalRuleKind::DuplicateValues) {
        cfr.append_attribute("type") = "duplicateValues";
        const std::uint32_t dxf_id = intern_dxf(rule.fill_rgb.empty() ? "FFDDE0" : rule.fill_rgb,
                                                rule.text_rgb.empty() ? "9C0006" : rule.text_rgb, rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
      } else if (rule.kind == ConditionalRuleKind::IconSet) {
        cfr.append_attribute("type") = "iconSet";
        auto iset = cfr.append_child("iconSet");
        iset.append_attribute("iconSet") = "3TrafficLights1";
        auto v0 = iset.append_child("cfvo"); v0.append_attribute("type") = "percent"; v0.append_attribute("val") = "0";
        auto v1 = iset.append_child("cfvo"); v1.append_attribute("type") = "percent"; v1.append_attribute("val") = "33";
        auto v2 = iset.append_child("cfvo"); v2.append_attribute("type") = "percent"; v2.append_attribute("val") = "67";
      } else if (rule.kind == ConditionalRuleKind::Formula) {
        cfr.append_attribute("type") = "expression";
        const std::uint32_t dxf_id = intern_dxf(rule.fill_rgb.empty() ? "DCFCE7" : rule.fill_rgb,
                                                rule.text_rgb.empty() ? "166534" : rule.text_rgb, rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
        cfr.append_child("formula").text().set(rule.formula_expr.c_str());
      } else if (rule.kind == ConditionalRuleKind::TopN || rule.kind == ConditionalRuleKind::BottomN) {
        cfr.append_attribute("type") = "top10";
        const int rank = std::max(1, static_cast<int>(std::llround(rule.threshold > 0.0 ? rule.threshold : 10.0)));
        cfr.append_attribute("rank") = rank;
        if (rule.kind == ConditionalRuleKind::BottomN) cfr.append_attribute("bottom") = "1";
        const std::uint32_t dxf_id = intern_dxf(
            rule.fill_rgb.empty() ? (rule.kind == ConditionalRuleKind::TopN ? "DCFCE7" : "FEE2E2") : rule.fill_rgb,
            rule.text_rgb.empty() ? (rule.kind == ConditionalRuleKind::TopN ? "166534" : "991B1B") : rule.text_rgb,
            rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
      } else if (rule.kind == ConditionalRuleKind::AboveAverage) {
        cfr.append_attribute("type") = "aboveAverage";
        const std::uint32_t dxf_id = intern_dxf(rule.fill_rgb.empty() ? "DCFCE7" : rule.fill_rgb,
                                                rule.text_rgb.empty() ? "166534" : rule.text_rgb, rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
      } else if (rule.kind == ConditionalRuleKind::TextContains) {
        cfr.append_attribute("type") = "containsText";
        cfr.append_attribute("operator") = "containsText";
        cfr.append_attribute("text") = rule.text_match.c_str();
        const std::uint32_t dxf_id = intern_dxf(rule.fill_rgb.empty() ? "FEF3C7" : rule.fill_rgb,
                                                rule.text_rgb.empty() ? "92400E" : rule.text_rgb, rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
        std::string escaped;
        for (char ch : rule.text_match) {
          if (ch == '"') escaped += "\"\"";
          else escaped.push_back(ch);
        }
        const std::string anchor = CellAddress::Format(rule.start_row, rule.start_col);
        cfr.append_child("formula").text().set(("NOT(ISERROR(SEARCH(\"" + escaped + "\"," + anchor + ")))").c_str());
      } else {
        cfr.append_attribute("type") = "cellIs";
        cfr.append_attribute("operator") =
            (rule.kind == ConditionalRuleKind::GreaterThan) ? "greaterThan" : "lessThan";
        const std::uint32_t dxf_id = intern_dxf(rule.fill_rgb, rule.text_rgb, rule.bold);
        cfr.append_attribute("dxfId") = dxf_id;
        char tbuf[64];
        std::snprintf(tbuf, sizeof(tbuf), "%.12g", rule.threshold);
        cfr.append_child("formula").text().set(tbuf);
      }
    }

    if (!sheet.validations.empty()) {
      std::vector<const DataValidationRule*> valid_rules;
      for (const auto& dv : sheet.validations) {
        if (dv.kind != ValidationKind::List || !dv.allowed_values.empty() || !dv.formula1.empty()) {
          valid_rules.push_back(&dv);
        }
      }
      if (!valid_rules.empty()) {
        auto dvs = sroot.append_child("dataValidations");
        dvs.append_attribute("count") = static_cast<unsigned long long>(valid_rules.size());
        auto op_name = [](ValidationOperator op) -> const char* {
          switch (op) {
            case ValidationOperator::Between: return "between";
            case ValidationOperator::NotBetween: return "notBetween";
            case ValidationOperator::Equal: return "equal";
            case ValidationOperator::NotEqual: return "notEqual";
            case ValidationOperator::GreaterThan: return "greaterThan";
            case ValidationOperator::LessThan: return "lessThan";
            case ValidationOperator::GreaterOrEqual: return "greaterThanOrEqual";
            case ValidationOperator::LessOrEqual: return "lessThanOrEqual";
          }
          return "between";
        };
        for (const auto* dv : valid_rules) {
          auto dvn = dvs.append_child("dataValidation");
          const char* tp = "list";
          if (dv->kind == ValidationKind::WholeNumber) tp = "whole";
          else if (dv->kind == ValidationKind::Decimal) tp = "decimal";
          else if (dv->kind == ValidationKind::Date) tp = "date";
          else if (dv->kind == ValidationKind::TextLength) tp = "textLength";
          else if (dv->kind == ValidationKind::CustomFormula) tp = "custom";
          dvn.append_attribute("type") = tp;
          if (dv->kind != ValidationKind::List && dv->kind != ValidationKind::CustomFormula) {
            dvn.append_attribute("operator") = op_name(dv->op);
          }
          dvn.append_attribute("allowBlank") = "1";
          if (!dv->input_title.empty() || !dv->input_prompt.empty()) {
            dvn.append_attribute("showInputMessage") = "1";
            if (!dv->input_title.empty()) dvn.append_attribute("promptTitle") = dv->input_title.c_str();
            if (!dv->input_prompt.empty()) dvn.append_attribute("prompt") = dv->input_prompt.c_str();
          }
          if (!dv->error_title.empty() || !dv->error_message.empty()) {
            dvn.append_attribute("showErrorMessage") = "1";
            if (!dv->error_title.empty()) dvn.append_attribute("errorTitle") = dv->error_title.c_str();
            if (!dv->error_message.empty()) dvn.append_attribute("error") = dv->error_message.c_str();
          }
          const std::string sqref =
              (dv->start_row == dv->end_row && dv->start_col == dv->end_col)
                  ? CellAddress::Format(dv->start_row, dv->start_col)
                  : (CellAddress::Format(dv->start_row, dv->start_col) + ":" +
                     CellAddress::Format(dv->end_row, dv->end_col));
          dvn.append_attribute("sqref") = sqref.c_str();
          const bool has_range_formula =
              !dv->formula1.empty() &&
              !(dv->formula1.size() >= 2 && dv->formula1.front() == '"' && dv->formula1.back() == '"');
          if (dv->kind == ValidationKind::List && !has_range_formula && !dv->allowed_values.empty()) {
            std::string csv = "\"";
            for (std::size_t vi = 0; vi < dv->allowed_values.size(); ++vi) {
              if (vi > 0) csv += ',';
              csv += dv->allowed_values[vi];
            }
            csv += "\"";
            dvn.append_child("formula1").text().set(csv.c_str());
          } else {
            if (!dv->formula1.empty()) dvn.append_child("formula1").text().set(dv->formula1.c_str());
            if (!dv->formula2.empty()) dvn.append_child("formula2").text().set(dv->formula2.c_str());
          }
        }
      }
    }

    pugi::xml_document srels;
    AddXmlDecl(srels);
    auto sr = srels.append_child("Relationships");
    sr.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";
    bool has_sheet_rels = false;
    std::uint32_t next_hl_id = 1;

    if (!sheet_links.empty()) {
      auto hls = sroot.append_child("hyperlinks");
      for (const auto& [ref, target] : sheet_links) {
        auto hl = hls.append_child("hyperlink");
        hl.append_attribute("ref") = ref.c_str();
        if (!target.empty() && target.front() == '#') {
          hl.append_attribute("location") = target.substr(1).c_str();
        } else {
          const std::string hl_rid = "rHl" + std::to_string(next_hl_id++);
          hl.append_attribute("r:id") = hl_rid.c_str();
          auto r = sr.append_child("Relationship");
          r.append_attribute("Id") = hl_rid.c_str();
          r.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
          r.append_attribute("Target") = target.c_str();
          r.append_attribute("TargetMode") = "External";
          has_sheet_rels = true;
        }
      }
    }

    if (!cell_comments.empty()) {
      const std::string cpath = "xl/comments" + num + ".xml";
      add_ovr("/" + cpath, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml");
      auto cr = sr.append_child("Relationship");
      cr.append_attribute("Id") = "rComments";
      cr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
      cr.append_attribute("Target") = ("../comments" + num + ".xml").c_str();
      has_sheet_rels = true;

      pugi::xml_document cdoc;
      AddXmlDecl(cdoc);
      auto croot = cdoc.append_child("comments");
      croot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
      auto authors = croot.append_child("authors");
      std::unordered_map<std::string, unsigned> author_index;
      auto clist = croot.append_child("commentList");
      pugi::xml_document threaded;
      AddXmlDecl(threaded);
      auto threads = threaded.append_child("ThreadedComments");
      threads.append_attribute("xmlns") = kThreadedCommentsNs;
      for (const auto& [ref, comment] : cell_comments) {
        const auto [author, added] = author_index.emplace(comment.author.empty() ? "Reviewer" : comment.author,
                                                          static_cast<unsigned>(author_index.size()));
        if (added) authors.append_child("author").text().set(author->first.c_str());
        auto cn = clist.append_child("comment");
        cn.append_attribute("ref") = ref.c_str();
        cn.append_attribute("authorId") = author->second;
        auto tn = cn.append_child("text").append_child("t");
        tn.append_attribute("xml:space") = "preserve";
        tn.text().set(comment.text.c_str());
        if (comment.replies.empty() && !comment.resolved) continue;
        auto message = [&](const std::string& author_name, const std::string& text, const std::string& parent) {
          const auto id = CommentGuid();
          auto node = threads.append_child("threadedComment");
          node.append_attribute("ref") = ref.c_str();
          node.append_attribute("id") = id.c_str();
          node.append_attribute("personId") = people.Id(author_name).c_str();
          if (!parent.empty()) node.append_attribute("parentId") = parent.c_str();
          else {
            if (!comment.date.empty()) node.append_attribute("dT") = comment.date.c_str();
            node.append_attribute("done") = comment.resolved;
          }
          node.append_child("text").text().set(text.c_str());
          return id;
        };
        const auto parent = message(comment.author, comment.text, {});
        for (const auto& reply : comment.replies) {
          std::string reply_author = comment.author;
          std::string reply_text = reply;
          const auto sep = reply.find(": ");
          if (sep != std::string::npos && sep > 0 && reply.substr(0, sep) != comment.author) {
            reply_author = reply.substr(0, sep);
            reply_text = reply.substr(sep + 2);
          }
          message(reply_author, reply_text, parent);
        }
      }
      if (threads.first_child()) {
        const auto part = "threadedComments/threadedComment" + num + ".xml";
        add_ovr("/xl/" + part, "application/vnd.ms-excel.threadedcomments+xml");
        auto rel = sr.append_child("Relationship");
        rel.append_attribute("Id") = "rThreadedComments";
        rel.append_attribute("Type") = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
        rel.append_attribute("Target") = ("../" + part).c_str();
        entries.push_back(MakeXmlEntry("xl/" + part, threaded, opts.compress));
      }
      entries.push_back(MakeXmlEntry(cpath, cdoc, opts.compress));
    }

    if (sheet.chart_sheet) {
      while (sroot.first_child()) sroot.remove_child(sroot.first_child());
      if (const std::string tab_argb = ToArgb8(sheet.tab_color_rgb); !tab_argb.empty()) {
        sroot.append_child("sheetPr").append_child("tabColor").append_attribute("rgb") = tab_argb.c_str();
      }
      auto csv = sroot.append_child("sheetViews").append_child("sheetView");
      csv.append_attribute("workbookViewId") = "0";
      if (sheet.zoom_percent != 100) csv.append_attribute("zoomScale") = sheet.zoom_percent;
      if (sheet.protection.enabled) {
        auto csp = sroot.append_child("sheetProtection");
        csp.append_attribute("content") = "1";
        csp.append_attribute("objects") = "1";
      }
    }
    if (!sheet.charts.empty() || !sheet.drawings.empty()) {
      const std::string dnum = std::to_string(next_drawing_id++);
      const std::string dpath = "xl/drawings/drawing" + dnum + ".xml";
      add_ovr("/" + dpath, "application/vnd.openxmlformats-officedocument.drawing+xml");
      auto dr = sr.append_child("Relationship");
      dr.append_attribute("Id") = "rDrawing";
      dr.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
      dr.append_attribute("Target") = ("../drawings/drawing" + dnum + ".xml").c_str();
      has_sheet_rels = true;
      sroot.append_child("drawing").append_attribute("r:id") = "rDrawing";

      pugi::xml_document ddoc;
      AddXmlDecl(ddoc);
      auto droot = ddoc.append_child("xdr:wsDr");
      droot.append_attribute("xmlns:xdr") = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
      droot.append_attribute("xmlns:a") = "http://schemas.openxmlformats.org/drawingml/2006/main";
      droot.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

      pugi::xml_document drels;
      AddXmlDecl(drels);
      auto dr_root = drels.append_child("Relationships");
      dr_root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/package/2006/relationships";

      for (std::size_t ci = 0; ci < sheet.charts.size(); ++ci) {
        const auto& ch = sheet.charts[ci];
        const std::string cnum = std::to_string(next_chart_id++);
        const std::string cpath = "xl/charts/chart" + cnum + ".xml";
        const std::string crid = "rChart" + std::to_string(ci + 1);
        add_ovr("/" + cpath, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");

        auto rel = dr_root.append_child("Relationship");
        rel.append_attribute("Id") = crid.c_str();
        rel.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
        rel.append_attribute("Target") = ("../charts/chart" + cnum + ".xml").c_str();

        auto anchor = droot.append_child("xdr:absoluteAnchor");
        auto pos = anchor.append_child("xdr:pos");
        pos.append_attribute("x") = std::llround(ch.anchor_x_pt * 12700);
        pos.append_attribute("y") = std::llround(ch.anchor_y_pt * 12700);
        auto ext = anchor.append_child("xdr:ext");
        ext.append_attribute("cx") = std::llround(ch.width_pt * 12700);
        ext.append_attribute("cy") = std::llround(ch.height_pt * 12700);

        auto gf = anchor.append_child("xdr:graphicFrame");
        gf.append_attribute("macro") = "";
        auto nv = gf.append_child("xdr:nvGraphicFramePr");
        auto cnv = nv.append_child("xdr:cNvPr");
        cnv.append_attribute("id") = static_cast<unsigned long long>(ci + 2);
        cnv.append_attribute("name") = ("Chart " + std::to_string(ci + 1)).c_str();
        nv.append_child("xdr:cNvGraphicFramePr");
        auto xf = gf.append_child("xdr:xfrm");
        auto xoff = xf.append_child("a:off");
        xoff.append_attribute("x") = "0";
        xoff.append_attribute("y") = "0";
        auto xext = xf.append_child("a:ext");
        xext.append_attribute("cx") = ext.attribute("cx").value();
        xext.append_attribute("cy") = ext.attribute("cy").value();
        auto gd = gf.append_child("a:graphic").append_child("a:graphicData");
        gd.append_attribute("uri") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        auto cref = gd.append_child("c:chart");
        cref.append_attribute("xmlns:c") = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        cref.append_attribute("xmlns:r") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        cref.append_attribute("r:id") = crid.c_str();
        anchor.append_child("xdr:clientData");

        const pugi::xml_document chdoc = BuildChartSpaceXml(ch, true);
        entries.push_back(MakeXmlEntry(cpath, chdoc, opts.compress));
      }

      for (const auto& drawing : sheet.drawings) {
        const auto id = std::to_string(next_picture_id++);
        const bool picture = !drawing.image_id.empty();
        auto anchor = droot.append_child("xdr:absoluteAnchor");
        auto pos = anchor.append_child("xdr:pos");
        pos.append_attribute("x") = std::llround(drawing.x_pt * 12700);
        pos.append_attribute("y") = std::llround(drawing.y_pt * 12700);
        auto ext = anchor.append_child("xdr:ext");
        ext.append_attribute("cx") = std::llround(drawing.width_pt * 12700);
        ext.append_attribute("cy") = std::llround(drawing.height_pt * 12700);
        auto object = anchor.append_child(picture ? "xdr:pic" : "xdr:sp");
        auto nv = object.append_child(picture ? "xdr:nvPicPr" : "xdr:nvSpPr");
        auto prop = nv.append_child("xdr:cNvPr");
        prop.append_attribute("id") = static_cast<unsigned long long>(sheet.charts.size() + next_picture_id);
        prop.append_attribute("name") = ("Drawing " + id).c_str();
        prop.append_attribute("descr") = drawing.text.c_str();
        nv.append_child(picture ? "xdr:cNvPicPr" : "xdr:cNvSpPr");
        if (picture) {
          auto data = PackageImpl::ReadMedia(doc, drawing.image_id);
          if (!data.Succeeded()) return OfficeResult<Bytes>::Failure(data.Error());
          const auto* asset = doc.FindMedia(drawing.image_id);
          const auto file = "media/image" + id + "." + MediaExtFromMimeOrPath(*asset);
          entries.push_back({"xl/" + file, std::move(data.Value()), opts.compress});
          add_ovr("/xl/" + file, asset->content_type.c_str());
          auto rel = dr_root.append_child("Relationship");
          rel.append_attribute("Id") = ("rImg" + id).c_str();
          rel.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
          rel.append_attribute("Target") = ("../" + file).c_str();
          auto fill = object.append_child("xdr:blipFill");
          fill.append_child("a:blip").append_attribute("r:embed") = ("rImg" + id).c_str();
          fill.append_child("a:stretch").append_child("a:fillRect");
        }
        auto sp = object.append_child("xdr:spPr");
        auto geom = sp.append_child("a:prstGeom");
        geom.append_attribute("prst") = "rect";
        geom.append_child("a:avLst");
        if (!picture) {
          if (const std::string frgb = NormalizeRgb6(drawing.fill_rgb); !frgb.empty()) {
            sp.append_child("a:solidFill").append_child("a:srgbClr").append_attribute("val") = frgb.c_str();
          }
          auto body = object.append_child("xdr:txBody");
          body.append_child("a:bodyPr");
          body.append_child("a:p").append_child("a:r").append_child("a:t").text().set(drawing.text.c_str());
        }
        anchor.append_child("xdr:clientData");
      }
      entries.push_back(MakeXmlEntry("xl/drawings/_rels/drawing" + dnum + ".xml.rels", drels, opts.compress));
      entries.push_back(MakeXmlEntry(dpath, ddoc, opts.compress));
    }

    if (!sheet.tables.empty()) {
      auto parts = sroot.append_child("tableParts");
      parts.append_attribute("count") = static_cast<unsigned>(sheet.tables.size());
      for (const auto& table : sheet.tables) {
        const auto id = std::to_string(next_table_id++);
        const auto path = "tables/table" + id + ".xml";
        auto rel = sr.append_child("Relationship");
        rel.append_attribute("Id") = ("rTable" + id).c_str();
        rel.append_attribute("Target") = ("../" + path).c_str();
        rel.append_attribute("Type") = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
        has_sheet_rels = true;
        parts.append_child("tablePart").append_attribute("r:id") = ("rTable" + id).c_str();
        pugi::xml_document xml;
        if (source && !table.source_part.empty()) {
          auto orig = source->ReadXmlPart(table.source_part);
          if (orig.Succeeded() && NodeLocalName(orig->document_element()) == "table") xml = std::move(orig.Value());
        }
        auto t = xml.document_element();
        if (!t) {
          t = xml.append_child("table");
          t.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        }
        auto set = [](pugi::xml_node node, const char* key, const std::string& value) {
          auto attr = node.attribute(key);
          if (!attr) attr = node.append_attribute(key);
          attr.set_value(value.c_str());
        };
        set(t, "id", id);
        set(t, "name", table.name);
        set(t, "displayName", table.display_name.empty() ? table.name : table.display_name);
        set(t, "ref", PrintAreaRef(table.range));
        if (auto taf = FindChildLocal(t, "autoFilter")) {
          set(taf, "ref", PrintAreaRef(table.range));
        }
        set(t, "headerRowCount", table.header ? "1" : "0");
        set(t, "totalsRowCount", table.totals ? "1" : "0");
        auto cols = FindChildLocal(t, "tableColumns");
        if (!cols) cols = t.append_child("tableColumns");
        set(cols, "count", std::to_string(table.columns.size()));
        auto col = cols.first_child();
        for (std::size_t i = 0; i < table.columns.size(); ++i) {
          if (!col) col = cols.append_child("tableColumn");
          if (!col.attribute("id")) set(col, "id", std::to_string(i + 1));
          set(col, "name", table.columns[i]);
          col = col.next_sibling();
        }
        while (col) {
          auto next = col.next_sibling();
          cols.remove_child(col);
          col = next;
        }
        auto style = FindChildLocal(t, "tableStyleInfo");
        if (!style) style = t.append_child("tableStyleInfo");
        set(style, "name", table.style_name);
        set(style, "showRowStripes", table.banded_rows ? "1" : "0");
        set(style, "showColumnStripes", table.banded_columns ? "1" : "0");
        add_ovr("/xl/" + path, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
        entries.push_back(MakeXmlEntry("xl/" + path, xml, opts.compress));
      }
    }
    auto quote_sheet_name = [](std::string_view nm) -> std::string {
      bool need_quote = nm.empty() || std::isdigit(static_cast<unsigned char>(nm.front()));
      for (unsigned char ch : nm) {
        if (!(std::isalnum(ch) || ch == '_')) {
          need_quote = true;
          break;
        }
      }
      if (!need_quote) return std::string(nm);
      std::string out;
      out.reserve(nm.size() + 2);
      out.push_back('\'');
      for (char ch : nm) {
        if (ch == '\'') out.push_back('\'');
        out.push_back(ch);
      }
      out.push_back('\'');
      return out;
    };
    if (!sheet.sparklines.empty() || !sheet.pivot_tables.empty() || !spilled_refs.empty()) {
      auto ext_lst = sroot.append_child("extLst");
      if (!sheet.sparklines.empty()) {
        auto ext = ext_lst.append_child("ext");
        ext.append_attribute("uri") = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
        ext.append_attribute("xmlns:x14") = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        auto sgs = ext.append_child("x14:sparklineGroups");
        sgs.append_attribute("xmlns:xm") = "http://schemas.microsoft.com/office/excel/2006/main";
        const std::string qsheet = quote_sheet_name(sheet.name.empty() ? ("Sheet" + num) : sheet.name);
        for (const auto& sg : sheet.sparklines) {
          auto g = sgs.append_child("x14:sparklineGroup");
          if (sg.kind == SparklineKind::Column) g.append_attribute("type") = "column";
          else if (sg.kind == SparklineKind::WinLoss) g.append_attribute("type") = "stacked";
          else g.append_attribute("type") = "line";
          if (sg.show_markers) g.append_attribute("markers") = "1";
          g.append_child("x14:colorSeries").append_attribute("rgb") =
              ("FF" + (NormalizeRgb6(sg.color_rgb).empty() ? std::string("2563EB") : NormalizeRgb6(sg.color_rgb))).c_str();
          g.append_child("x14:colorNegative").append_attribute("rgb") =
              ("FF" + (NormalizeRgb6(sg.negative_color_rgb).empty() ? std::string("DC2626") : NormalizeRgb6(sg.negative_color_rgb))).c_str();
          auto spks = g.append_child("x14:sparklines");
          auto spk = spks.append_child("x14:sparkline");
          spk.append_child("xm:f").text().set((qsheet + "!" + sg.data_range).c_str());
          spk.append_child("xm:sqref").text().set(sg.target_cell.c_str());
        }
      }
      if (!sheet.pivot_tables.empty()) {
        auto ext = ext_lst.append_child("ext");
        ext.append_attribute("uri") = "{8F4E2B6C-5C9A-4E12-B14B-3D9D68A7C4F1}";
        ext.append_attribute("xmlns:hxp") = "http://huxerui.dev/office/spreadsheet/pivot/2026";
        auto pts = ext.append_child("hxp:pivotTables");
        for (const auto& pt : sheet.pivot_tables) {
          auto pn = pts.append_child("hxp:pivotTable");
          pn.append_attribute("name") = pt.name.c_str();
          pn.append_attribute("sourceSheet") = static_cast<unsigned long long>(pt.source_sheet_index);
          pn.append_attribute("sourceRange") = pt.source_range.c_str();
          pn.append_attribute("targetRow") = pt.target_row;
          pn.append_attribute("targetCol") = pt.target_col;
          pn.append_attribute("grandTotals") = pt.show_grand_totals ? "1" : "0";
          pn.append_attribute("lastRows") = pt.last_row_count;
          pn.append_attribute("lastCols") = pt.last_col_count;
          for (const auto& rf : pt.row_fields) pn.append_child("hxp:rowField").append_attribute("name") = rf.c_str();
          for (const auto& cf : pt.col_fields) pn.append_child("hxp:colField").append_attribute("name") = cf.c_str();
          for (const auto& vf : pt.value_fields) {
            auto vn = pn.append_child("hxp:valueField");
            vn.append_attribute("name") = vf.field_name.c_str();
            if (!vf.display_name.empty()) vn.append_attribute("displayName") = vf.display_name.c_str();
            const char* ag = "sum";
            if (vf.aggregation == PivotAggregation::Count) ag = "count";
            else if (vf.aggregation == PivotAggregation::Average) ag = "average";
            else if (vf.aggregation == PivotAggregation::Min) ag = "min";
            else if (vf.aggregation == PivotAggregation::Max) ag = "max";
            vn.append_attribute("agg") = ag;
          }
          for (const auto& [field, vals] : pt.filter_selections) {
            if (vals.empty()) continue;
            auto sf = pn.append_child("hxp:slicerFilter");
            sf.append_attribute("field") = field.c_str();
            for (const auto& v : vals) sf.append_child("hxp:val").text().set(v.c_str());
          }
        }
      }
      if (!spilled_refs.empty()) {
        auto ext = ext_lst.append_child("ext");
        ext.append_attribute("uri") = "{A7C9E1B4-3D82-4F56-91E0-2B4C8D6F3A19}";
        ext.append_attribute("xmlns:hxp") = "http://huxerui.dev/office/spreadsheet/pivot/2026";
        std::string joined;
        for (std::size_t si_r = 0; si_r < spilled_refs.size(); ++si_r) {
          if (si_r > 0) joined.push_back(' ');
          joined += spilled_refs[si_r];
        }
        ext.append_child("hxp:spilledCells").append_attribute("refs") = joined.c_str();
      }
    }
    if (has_sheet_rels) {
      entries.push_back(MakeXmlEntry("xl/" + folder + "/_rels/sheet" + num + ".xml.rels", srels, opts.compress));
    }
    entries.push_back(MakeXmlEntry(spath, sdoc, opts.compress));
  }

  if (!people.ids.empty()) {
    add_wrel("rPersons", "http://schemas.microsoft.com/office/2017/10/relationships/person", "persons/person.xml");
    add_ovr("/xl/persons/person.xml", "application/vnd.ms-excel.person+xml");
    entries.push_back(MakeXmlEntry("xl/persons/person.xml", people.xml, opts.compress));
  }

  auto defined_names = wb->defined_names;
  for (std::size_t i = 0; i < wb->sheets.size(); ++i) {
    const auto& sheet = wb->sheets[i];
    if (!sheet.print_area_ref.empty()) {
      auto area = PrintAreaRange(sheet.print_area_ref);
      if (!area) {
        return OfficeResult<Bytes>::Failure(
            {OfficeErrorCode::InvalidArgument, "Invalid worksheet print area", sheet.name, std::nullopt});
      }
      std::erase_if(defined_names, [i](const DefinedName& item) {
        return item.name == kPrintAreaName && item.local_sheet_id == i;
      });
      defined_names.push_back(DefinedName{std::string(kPrintAreaName),
                                         PrintAreaFormula(sheet.name, *area), static_cast<std::uint32_t>(i)});
    }
    if (!sheet.print_title_rows.empty() || !sheet.print_title_cols.empty()) {
      std::erase_if(defined_names, [i](const DefinedName& item) {
        return item.name == "_xlnm.Print_Titles" && item.local_sheet_id == i;
      });
      auto quote_title_sheet = [](std::string_view nm) -> std::string {
        bool need_quote = nm.empty() || std::isdigit(static_cast<unsigned char>(nm.front()));
        for (unsigned char ch : nm) {
          if (!(std::isalnum(ch) || ch == '_')) { need_quote = true; break; }
        }
        if (!need_quote) return std::string(nm);
        std::string out = "'";
        for (char ch : nm) {
          if (ch == '\'') out.push_back('\'');
          out.push_back(ch);
        }
        out.push_back('\'');
        return out;
      };
      const std::string qname = quote_title_sheet(sheet.name);
      std::string formula;
      if (!sheet.print_title_cols.empty()) formula += qname + "!" + sheet.print_title_cols;
      if (!sheet.print_title_rows.empty()) {
        if (!formula.empty()) formula += ",";
        formula += qname + "!" + sheet.print_title_rows;
      }
      defined_names.push_back(DefinedName{"_xlnm.Print_Titles", std::move(formula), static_cast<std::uint32_t>(i)});
    }
  }
  if (!defined_names.empty()) {
    auto dns = wroot.append_child("definedNames");
    for (const auto& dn : defined_names) {
      auto n = dns.append_child("definedName");
      n.append_attribute("name") = dn.name.c_str();
      if (dn.local_sheet_id.has_value()) n.append_attribute("localSheetId") = *dn.local_sheet_id;
      n.text().set(dn.formula.c_str());
    }
  }

  pugi::xml_document sst_doc;
  AddXmlDecl(sst_doc);
  auto sst_root = sst_doc.append_child("sst");
  sst_root.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  sst_root.append_attribute("count") = static_cast<unsigned long long>(sst.size());
  sst_root.append_attribute("uniqueCount") = static_cast<unsigned long long>(sst.size());
  for (const auto& entry : sst) {
    auto si = sst_root.append_child("si");
    if (entry.runs.empty()) {
      auto t = si.append_child("t");
      t.append_attribute("xml:space") = "preserve";
      t.text().set(entry.plain.c_str());
    } else {
      for (const auto& run : entry.runs) {
        auto rn = si.append_child("r");
        auto rpr = rn.append_child("rPr");
        if (run.bold) rpr.append_child("b");
        if (run.italic) rpr.append_child("i");
        if (run.underline) rpr.append_child("u");
        if (run.strikethrough) rpr.append_child("strike");
        if (run.font_size_pt.has_value()) {
          char sbuf[32];
          std::snprintf(sbuf, sizeof(sbuf), "%.4g", *run.font_size_pt);
          rpr.append_child("sz").append_attribute("val") = sbuf;
        }
        if (const std::string rgb = NormalizeRgb6(run.color_rgb); !rgb.empty()) {
          rpr.append_child("color").append_attribute("rgb") = ("FF" + rgb).c_str();
        }
        if (!run.font_family.empty()) {
          rpr.append_child("rFont").append_attribute("val") = run.font_family.c_str();
        }
        auto t = rn.append_child("t");
        t.append_attribute("xml:space") = "preserve";
        t.text().set(run.text.c_str());
      }
    }
  }

  pugi::xml_document styles_doc;
  AddXmlDecl(styles_doc);
  auto stroot = styles_doc.append_child("styleSheet");
  stroot.append_attribute("xmlns") = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

  if (!custom_num_fmts.empty()) {
    auto nfs = stroot.append_child("numFmts");
    nfs.append_attribute("count") = static_cast<unsigned long long>(custom_num_fmts.size());
    for (const auto& [id, code] : custom_num_fmts) {
      auto nf = nfs.append_child("numFmt");
      nf.append_attribute("numFmtId") = id;
      nf.append_attribute("formatCode") = code.c_str();
    }
  }

  auto fonts_node = stroot.append_child("fonts");
  fonts_node.append_attribute("count") = static_cast<unsigned long long>(fonts.size());
  for (const auto& f : fonts) {
    auto fn = fonts_node.append_child("font");
    if (f.bold) fn.append_child("b");
    if (f.italic) fn.append_child("i");
    if (f.underline) fn.append_child("u");
    char sbuf[32];
    std::snprintf(sbuf, sizeof(sbuf), "%.4g", f.size_pt);
    fn.append_child("sz").append_attribute("val") = sbuf;
    if (!f.color_rgb.empty()) {
      fn.append_child("color").append_attribute("rgb") = ("FF" + f.color_rgb).c_str();
    }
    fn.append_child("name").append_attribute("val") = f.family.c_str();
  }

  auto fills_node = stroot.append_child("fills");
  fills_node.append_attribute("count") = static_cast<unsigned long long>(solid_fills.size() + 2);
  fills_node.append_child("fill").append_child("patternFill").append_attribute("patternType") = "none";
  fills_node.append_child("fill").append_child("patternFill").append_attribute("patternType") = "gray125";
  for (const auto& rgb : solid_fills) {
    auto pf = fills_node.append_child("fill").append_child("patternFill");
    pf.append_attribute("patternType") = "solid";
    pf.append_child("fgColor").append_attribute("rgb") = ("FF" + rgb).c_str();
    pf.append_child("bgColor").append_attribute("indexed") = "64";
  }

  auto borders_node = stroot.append_child("borders");
  borders_node.append_attribute("count") = static_cast<unsigned long long>(borders.size());
  for (const auto& b : borders) {
    auto bn = borders_node.append_child("border");
    if (b.diag_down != CellBorderStyle::None) bn.append_attribute("diagonalDown") = "1";
    if (b.diag_up != CellBorderStyle::None) bn.append_attribute("diagonalUp") = "1";
    auto emit_side = [&](const char* name, CellBorderStyle st) {
      auto side = bn.append_child(name);
      if (const char* sname = BorderStyleXmlName(st)) {
        side.append_attribute("style") = sname;
        if (!b.color_rgb.empty()) {
          side.append_child("color").append_attribute("rgb") = ("FF" + b.color_rgb).c_str();
        }
      }
    };
    emit_side("left", b.left);
    emit_side("right", b.right);
    emit_side("top", b.top);
    emit_side("bottom", b.bottom);
    const CellBorderStyle diag_st = (b.diag_down != CellBorderStyle::None) ? b.diag_down : b.diag_up;
    emit_side("diagonal", diag_st);
  }

  auto style_xfs = stroot.append_child("cellStyleXfs");
  style_xfs.append_attribute("count") = "1";
  auto sxf0 = style_xfs.append_child("xf");
  sxf0.append_attribute("numFmtId") = "0";
  sxf0.append_attribute("fontId") = "0";
  sxf0.append_attribute("fillId") = "0";
  sxf0.append_attribute("borderId") = "0";

  auto xfs_node = stroot.append_child("cellXfs");
  xfs_node.append_attribute("count") = static_cast<unsigned long long>(xfs.size());
  for (const auto& xf : xfs) {
    auto xn = xfs_node.append_child("xf");
    xn.append_attribute("numFmtId") = xf.num_fmt_id;
    xn.append_attribute("fontId") = xf.font_id;
    xn.append_attribute("fillId") = xf.fill_id;
    xn.append_attribute("borderId") = xf.border_id;
    xn.append_attribute("xfId") = "0";
    if (xf.num_fmt_id > 0) xn.append_attribute("applyNumberFormat") = "1";
    if (xf.font_id > 0) xn.append_attribute("applyFont") = "1";
    if (xf.fill_id > 0) xn.append_attribute("applyFill") = "1";
    if (xf.border_id > 0) xn.append_attribute("applyBorder") = "1";
    const bool has_align = (xf.align != ParagraphAlign::Default || xf.valign != TableVerticalAlign::Center ||
                            xf.wrap_text || xf.shrink_to_fit || xf.text_rotation_deg != 0 || xf.indent_level > 0);
    if (has_align) {
      xn.append_attribute("applyAlignment") = "1";
      auto al = xn.append_child("alignment");
      if (xf.align == ParagraphAlign::Left) al.append_attribute("horizontal") = "left";
      else if (xf.align == ParagraphAlign::Center) al.append_attribute("horizontal") = "center";
      else if (xf.align == ParagraphAlign::Right) al.append_attribute("horizontal") = "right";
      else if (xf.align == ParagraphAlign::Justify) al.append_attribute("horizontal") = "justify";
      if (xf.valign == TableVerticalAlign::Top) al.append_attribute("vertical") = "top";
      else if (xf.valign == TableVerticalAlign::Bottom) al.append_attribute("vertical") = "bottom";
      else al.append_attribute("vertical") = "center";
      if (xf.wrap_text) al.append_attribute("wrapText") = "1";
      if (xf.shrink_to_fit) al.append_attribute("shrinkToFit") = "1";
      if (xf.indent_level > 0) al.append_attribute("indent") = static_cast<unsigned int>(xf.indent_level);
      if (xf.text_rotation_deg != 0) {
        unsigned int ooxml_rot = 0;
        if (xf.text_rotation_deg == 255) ooxml_rot = 255;
        else if (xf.text_rotation_deg > 0) ooxml_rot = static_cast<unsigned int>(std::clamp(xf.text_rotation_deg, 0, 90));
        else ooxml_rot = static_cast<unsigned int>(90 + std::clamp(-xf.text_rotation_deg, 1, 90));
        al.append_attribute("textRotation") = ooxml_rot;
      }
    }
    if (!xf.locked || xf.formula_hidden) {
      xn.append_attribute("applyProtection") = "1";
      auto pr = xn.append_child("protection");
      if (!xf.locked) pr.append_attribute("locked") = "0";
      if (xf.formula_hidden) pr.append_attribute("hidden") = "1";
    }
  }

  if (!dxfs.empty() || dxf_offset) {
    auto dxfs_node = stroot.append_child("dxfs");
    dxfs_node.append_attribute("count") = static_cast<unsigned long long>(dxf_offset + dxfs.size());
    for (auto node : original_dxfs.children()) {
      if (NodeLocalName(node) == "dxf") dxfs_node.append_copy(node);
    }
    for (const auto& d : dxfs) {
      auto dn = dxfs_node.append_child("dxf");
      if (d.bold || !d.text_rgb.empty()) {
        auto font = dn.append_child("font");
        if (d.bold) font.append_child("b");
        if (!d.text_rgb.empty()) font.append_child("color").append_attribute("rgb") = ("FF" + d.text_rgb).c_str();
      }
      if (!d.fill_rgb.empty()) {
        auto pf = dn.append_child("fill").append_child("patternFill");
        pf.append_attribute("patternType") = "solid";
        pf.append_child("bgColor").append_attribute("rgb") = ("FF" + d.fill_rgb).c_str();
      }
    }
  }

  if (auto styles = FindChildLocal(original_root, "tableStyles")) stroot.append_copy(styles);
  if (auto colors = FindChildLocal(original_root, "colors")) stroot.append_copy(colors);
  for (auto attr : original_root.attributes()) {
    if (std::string_view(attr.name()).starts_with("xmlns:") && !stroot.attribute(attr.name())) stroot.append_copy(attr);
  }
  pugi::xml_document root_rels = BuildRootRels("xl/workbook.xml");
  PreserveUnknownSourceParts(source, DocumentFormat::Xlsx, "xl/workbook.xml",
                             entries, ct, root_rels, wrels, opts.compress);

  entries.push_back(MakeXmlEntry("[Content_Types].xml", ct, opts.compress));
  entries.push_back(MakeXmlEntry("_rels/.rels", root_rels, opts.compress));
  entries.push_back(MakeXmlEntry("docProps/core.xml", BuildCoreXml(doc.Metadata()), opts.compress));
  entries.push_back(MakeXmlEntry("docProps/app.xml", BuildAppXml(doc.Metadata(), opts), opts.compress));
  entries.push_back(MakeXmlEntry("xl/workbook.xml", wb_doc, opts.compress));
  entries.push_back(MakeXmlEntry("xl/_rels/workbook.xml.rels", wrels, opts.compress));
  entries.push_back(MakeXmlEntry("xl/sharedStrings.xml", sst_doc, opts.compress));
  entries.push_back(MakeXmlEntry("xl/styles.xml", styles_doc, opts.compress));
  return BuildZipArchive(entries);
}

} // namespace huxerui::office::internal
