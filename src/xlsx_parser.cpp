#include "internal/drawing_theme.h"
#include "internal/worksheet_geometry.h"
#include "internal/format_parsers.h"
#include "internal/comment_threads.h"

#include "internal/number_format.h"
#include "internal/print_area.h"
#include "internal/text_util.h"

#include <algorithm>
#include <charconv>
#include <cstdlib>
#include <unordered_map>
#include <unordered_set>

namespace huxerui::office::internal {

namespace {

std::optional<std::uint32_t> ParseU32(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t')) s.remove_prefix(1);
  if (s.empty()) return std::nullopt;
  std::uint32_t v = 0;
  const auto res = std::from_chars(s.data(), s.data() + s.size(), v);
  if (res.ec == std::errc{}) return v;
  return std::nullopt;
}

std::optional<double> ParseDouble(std::string_view s) {
  std::string tmp(s);
  char* end = nullptr;
  const double v = std::strtod(tmp.c_str(), &end);
  if (end != tmp.c_str()) return v;
  return std::nullopt;
}

void AddUnique(std::vector<std::string>& vec, std::string_view val) {
  if (val.empty()) return;
  if (std::find(vec.begin(), vec.end(), val) == vec.end()) vec.emplace_back(val);
}

struct XlsxSharedString {
  std::string plain;
  std::vector<OfficeRun> runs;
};

XlsxSharedString ExtractSharedString(pugi::xml_node si, const SpreadsheetPalette& palette) {
  XlsxSharedString res;
  bool has_r = false;
  for (pugi::xml_node c : si.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ln == "t") {
      res.plain.append(InnerText(c));
    } else if (ln == "r") {
      has_r = true;
      OfficeRun run;
      if (auto t = FindChildLocal(c, "t")) run.text = InnerText(t);
      res.plain.append(run.text);
      if (auto rpr = FindChildLocal(c, "rPr")) {
        if (auto b = FindChildLocal(rpr, "b")) {
          auto v = AttrLocal(b, "val");
          run.bold = (!v || (*v != "0" && *v != "false"));
        }
        if (auto it = FindChildLocal(rpr, "i")) {
          auto v = AttrLocal(it, "val");
          run.italic = (!v || (*v != "0" && *v != "false"));
        }
        if (auto u = FindChildLocal(rpr, "u")) {
          auto v = AttrLocal(u, "val");
          run.underline = (!v || *v != "none");
        }
        if (auto st = FindChildLocal(rpr, "strike")) {
          auto v = AttrLocal(st, "val");
          run.strikethrough = (!v || (*v != "0" && *v != "false"));
        }
        if (auto sz = FindChildLocal(rpr, "sz")) {
          if (auto v = AttrLocal(sz, "val")) run.font_size_pt = ParseDouble(*v);
        }
        if (auto col = FindChildLocal(rpr, "color")) {
          run.color_rgb = palette.Resolve(col);
        }
        if (auto rf = FindChildLocal(rpr, "rFont")) {
          if (auto v = AttrLocal(rf, "val")) run.font_family = std::string(*v);
        }
      }
      res.runs.push_back(std::move(run));
    }
  }
  if (!has_r) res.runs.clear();
  return res;
}

CellBorderStyle ParseBorderStyleAttr(std::string_view st) {
  if (st.empty() || st == "none") return CellBorderStyle::None;
  if (st == "medium" || st == "mediumDashed" || st == "mediumDashDot" || st == "mediumDashDotDot") {
    return CellBorderStyle::Medium;
  }
  if (st == "thick") return CellBorderStyle::Thick;
  if (st == "double") return CellBorderStyle::Double;
  if (st == "dashed" || st == "dotted" || st == "dashDot" || st == "dashDotDot" || st == "slantDashDot") {
    return CellBorderStyle::Dashed;
  }
  return CellBorderStyle::Thin;
}

bool IsExcelErrorLiteral(std::string_view v) noexcept {
  return !v.empty() && v.front() == '#' &&
         (v == "#DIV/0!" || v == "#N/A" || v == "#NAME?" || v == "#NULL!" || v == "#NUM!" ||
          v == "#REF!" || v == "#VALUE!" || v == "#SPILL!" || v == "#CALC!");
}

struct XlsxFontInfo {
  bool bold = false;
  bool italic = false;
  bool underline = false;
  std::string family;
  std::optional<double> size_pt;
  std::string color_rgb;
};

struct XlsxBorderInfo {
  CellBorderStyle top = CellBorderStyle::None;
  CellBorderStyle bottom = CellBorderStyle::None;
  CellBorderStyle left = CellBorderStyle::None;
  CellBorderStyle right = CellBorderStyle::None;
  CellBorderStyle diag_down = CellBorderStyle::None;
  CellBorderStyle diag_up = CellBorderStyle::None;
  std::string color_rgb;
};

struct XlsxXfInfo {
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
};

struct XlsxDxfInfo {
  bool bold = false;
  std::string fill_rgb;
  std::string text_rgb;
};

struct XlsxStyleTable {
  std::unordered_map<std::uint32_t, std::string> custom_num_fmts;
  std::vector<XlsxFontInfo> fonts;
  std::vector<std::string> fills;
  std::vector<XlsxBorderInfo> borders;
  std::vector<XlsxXfInfo> xfs;
  std::vector<XlsxDxfInfo> dxfs;
  std::vector<std::string> fonts_used;
};

struct XlsxSharedContext {
  std::shared_ptr<PackageImpl> pkg;
  bool date_system_1904 = false;
  std::vector<XlsxSharedString> shared_strings;
  XlsxStyleTable styles;
  SpreadsheetPalette palette;
  std::vector<SheetSummary> sheets;
  std::unordered_map<std::string, std::string> people;
  std::vector<DefinedName> defined_names;
  std::unordered_map<std::size_t, std::string> print_areas;
  std::unordered_map<std::size_t, std::pair<std::string, std::string>> print_titles;
};

OfficeResult<std::shared_ptr<XlsxSharedContext>> LoadXlsxContext(std::shared_ptr<PackageImpl> pkg) {
  const std::string main_path = pkg->MainPartPath();
  auto wb_xml = pkg->ReadXmlPart(main_path);
  if (!wb_xml.Succeeded()) {
    return OfficeResult<std::shared_ptr<XlsxSharedContext>>::Failure(std::move(wb_xml.Error()));
  }

  auto ctx = std::make_shared<XlsxSharedContext>();
  ctx->pkg = std::move(pkg);
  const RelationshipMap wb_rels = ctx->pkg->LoadRelationships(main_path);

  pugi::xml_node root = wb_xml.Value().document_element();
  if (auto pr = FindChildLocal(root, "workbookPr")) {
    if (auto d = AttrLocal(pr, "date1904")) ctx->date_system_1904 = (*d == "1" || *d == "true");
  }

  std::string sst_path = "xl/sharedStrings.xml";
  std::string styles_path = "xl/styles.xml";
  for (const auto& [rid, rel] : wb_rels) {
    if (rel.is_external) continue;
    const std::string lt = ToLowerAscii(rel.type);
    if (lt.ends_with("/sharedstrings")) sst_path = rel.resolved_target;
    else if (lt.ends_with("/theme")) {
      auto theme = ctx->pkg->ReadXmlPart(rel.resolved_target);
      if (theme.Succeeded()) ctx->palette.theme.Load(theme.Value().document_element());
    } else if (lt.ends_with("/styles")) styles_path = rel.resolved_target;
    else if (lt.ends_with("/person")) ReadCommentAuthors(*ctx->pkg, rel.resolved_target, "displayName", ctx->people);
  }

  // Load styles.xml first so palette indexed colors are available for sharedStrings rich-text runs
  if (ctx->pkg->Store().FindEntry(styles_path, ctx->pkg->Options().wps_compatibility_mode)) {
    if (auto xml = ctx->pkg->ReadXmlPart(styles_path); xml.Succeeded()) {
      pugi::xml_node sroot = xml.Value().document_element();
      ctx->palette.LoadIndexed(sroot);
      if (auto nfs = FindChildLocal(sroot, "numFmts")) {
        for (pugi::xml_node nf : nfs.children()) {
          if (nf.type() != pugi::node_element || NodeLocalName(nf) != "numFmt") continue;
          auto id_s = AttrLocal(nf, "numFmtId");
          auto code = AttrLocal(nf, "formatCode");
          if (id_s && code) {
            if (auto id = ParseU32(*id_s)) ctx->styles.custom_num_fmts[*id] = std::string(*code);
          }
        }
      }
      if (auto fonts = FindChildLocal(sroot, "fonts")) {
        for (pugi::xml_node f : fonts.children()) {
          if (f.type() != pugi::node_element || NodeLocalName(f) != "font") continue;
          XlsxFontInfo fi;
          if (auto b = FindChildLocal(f, "b")) {
            auto v = AttrLocal(b, "val");
            fi.bold = (!v || (*v != "0" && *v != "false"));
          }
          if (auto it = FindChildLocal(f, "i")) {
            auto v = AttrLocal(it, "val");
            fi.italic = (!v || (*v != "0" && *v != "false"));
          }
          if (auto u = FindChildLocal(f, "u")) {
            auto v = AttrLocal(u, "val");
            fi.underline = (!v || *v != "none");
          }
          if (auto sz = FindChildLocal(f, "sz")) {
            if (auto v = AttrLocal(sz, "val")) {
              if (auto d = ParseDouble(*v); d && std::isfinite(*d) && *d > 0.0) {
                fi.size_pt = std::clamp(*d, 1.0, 409.0);
              }
            }
          }
          if (auto col = FindChildLocal(f, "color")) {
            fi.color_rgb = ctx->palette.Resolve(col);
          }
          if (auto nm = FindChildLocal(f, "name")) {
            if (auto v = AttrLocal(nm, "val")) {
              fi.family = std::string(*v);
              AddUnique(ctx->styles.fonts_used, *v);
            }
          }
          ctx->styles.fonts.push_back(std::move(fi));
        }
      }
      if (auto fills = FindChildLocal(sroot, "fills")) {
        for (pugi::xml_node fl : fills.children()) {
          if (fl.type() != pugi::node_element || NodeLocalName(fl) != "fill") continue;
          std::string rgb;
          if (auto pf = FindChildLocal(fl, "patternFill")) {
            if (auto pt = AttrLocal(pf, "patternType"); pt && *pt == "solid") {
              if (auto fg = FindChildLocal(pf, "fgColor")) {
                rgb = ctx->palette.Resolve(fg);
              }
              if (rgb.empty()) {
                if (auto bg = FindChildLocal(pf, "bgColor")) {
                  rgb = ctx->palette.Resolve(bg);
                }
              }
            }
          }
          ctx->styles.fills.push_back(std::move(rgb));
        }
      }
      if (auto borders = FindChildLocal(sroot, "borders")) {
        for (pugi::xml_node br : borders.children()) {
          if (br.type() != pugi::node_element || NodeLocalName(br) != "border") continue;
          XlsxBorderInfo bi;
          auto read_side = [&](const char* side_name) -> CellBorderStyle {
            pugi::xml_node sn = FindChildLocal(br, side_name);
            if (!sn) return CellBorderStyle::None;
            auto st = AttrLocal(sn, "style");
            if (!st) return CellBorderStyle::None;
            const CellBorderStyle bs = ParseBorderStyleAttr(*st);
            if (bs == CellBorderStyle::None) return CellBorderStyle::None;
            if (bi.color_rgb.empty()) {
              if (auto col = FindChildLocal(sn, "color")) {
                bi.color_rgb = ctx->palette.Resolve(col);
              }
            }
            return bs;
          };
          bi.top = read_side("top");
          bi.bottom = read_side("bottom");
          bi.left = read_side("left");
          bi.right = read_side("right");
          const CellBorderStyle diag_st = read_side("diagonal");
          if (diag_st != CellBorderStyle::None) {
            if (auto dd = AttrLocal(br, "diagonalDown"); dd && (*dd == "1" || *dd == "true")) {
              bi.diag_down = diag_st;
            }
            if (auto du = AttrLocal(br, "diagonalUp"); du && (*du == "1" || *du == "true")) {
              bi.diag_up = diag_st;
            }
          }
          ctx->styles.borders.push_back(std::move(bi));
        }
      }
      std::vector<pugi::xml_node> bases;
      for (auto xf : FindChildLocal(sroot, "cellStyleXfs").children()) {
        if (NodeLocalName(xf) == "xf") bases.push_back(xf);
      }
      if (auto xfs = FindChildLocal(sroot, "cellXfs")) {
        for (pugi::xml_node xf : xfs.children()) {
          if (xf.type() != pugi::node_element || NodeLocalName(xf) != "xf") continue;
          XlsxXfInfo xi;
          const auto id = xf.attribute("xfId").as_uint();
          auto base = id < bases.size() ? bases[id] : pugi::xml_node{};
          auto effective = [&](const char* key, const char* flag) {
            auto value = xf.attribute(key);
            if (!value || (base && !xf.attribute(flag).as_bool(true))) value = base.attribute(key);
            return value.as_uint();
          };
          xi.num_fmt_id = effective("numFmtId", "applyNumberFormat");
          xi.font_id = effective("fontId", "applyFont");
          xi.fill_id = effective("fillId", "applyFill");
          xi.border_id = effective("borderId", "applyBorder");
          auto al = FindChildLocal(xf, "alignment");
          if (!al || !xf.attribute("applyAlignment").as_bool(true)) al = FindChildLocal(base, "alignment");
          if (al) {
            if (auto h = AttrLocal(al, "horizontal")) {
              if (*h == "left") xi.align = ParagraphAlign::Left;
              else if (*h == "center") xi.align = ParagraphAlign::Center;
              else if (*h == "right") xi.align = ParagraphAlign::Right;
              else if (*h == "justify") xi.align = ParagraphAlign::Justify;
            }
            if (auto v = AttrLocal(al, "vertical")) {
              if (*v == "top") xi.valign = TableVerticalAlign::Top;
              else if (*v == "bottom") xi.valign = TableVerticalAlign::Bottom;
              else if (*v == "center") xi.valign = TableVerticalAlign::Center;
            }
            if (auto wt = AttrLocal(al, "wrapText")) xi.wrap_text = (*wt == "1" || *wt == "true");
            if (auto sf = AttrLocal(al, "shrinkToFit")) xi.shrink_to_fit = (*sf == "1" || *sf == "true");
            if (auto ind = AttrLocal(al, "indent")) {
              if (auto iv = ParseU32(*ind)) xi.indent_level = static_cast<std::uint8_t>(std::min<std::uint32_t>(*iv, 15U));
            }
            if (auto rot = AttrLocal(al, "textRotation")) {
              if (auto rv = ParseU32(*rot)) {
                if (*rv == 255U) xi.text_rotation_deg = 255;
                else if (*rv <= 90U) xi.text_rotation_deg = static_cast<int>(*rv);
                else if (*rv <= 180U) xi.text_rotation_deg = -static_cast<int>(*rv - 90U);
              }
            }
          }
          auto prot = FindChildLocal(xf, "protection");
          if (!prot || !xf.attribute("applyProtection").as_bool(true)) prot = FindChildLocal(base, "protection");
          if (prot) {
            if (auto lk = AttrLocal(prot, "locked")) xi.locked = (*lk == "1" || *lk == "true");
            if (auto hd = AttrLocal(prot, "hidden")) xi.formula_hidden = (*hd == "1" || *hd == "true");
          }
          ctx->styles.xfs.push_back(std::move(xi));
        }
      }
      if (auto dxfs = FindChildLocal(sroot, "dxfs")) {
        for (pugi::xml_node dn : dxfs.children()) {
          if (dn.type() != pugi::node_element || NodeLocalName(dn) != "dxf") continue;
          XlsxDxfInfo di;
          if (auto b = FindChildLocal(FindChildLocal(dn, "font"), "b")) di.bold = b.attribute("val").as_bool(true);
          if (auto f = FindChildLocal(dn, "font")) {
            if (auto col = FindChildLocal(f, "color")) {
              di.text_rgb = ctx->palette.Resolve(col);
            }
          }
          if (auto fl = FindChildLocal(dn, "fill")) {
            if (auto pf = FindChildLocal(fl, "patternFill")) {
              if (auto bg = FindChildLocal(pf, "bgColor")) {
                di.fill_rgb = ctx->palette.Resolve(bg);
              }
              if (di.fill_rgb.empty()) {
                if (auto fg = FindChildLocal(pf, "fgColor")) {
                  di.fill_rgb = ctx->palette.Resolve(fg);
                }
              }
            }
          }
          ctx->styles.dxfs.push_back(std::move(di));
        }
      }
    }
  }

  // Load sharedStrings.xml (after styles palette so rich-text run colors resolve cleanly)
  if (const ZipEntryMeta* sst_entry =
          ctx->pkg->Store().FindEntry(sst_path, ctx->pkg->Options().wps_compatibility_mode)) {
    if (auto xml = ctx->pkg->ReadXmlPart(sst_path); xml.Succeeded()) {
      for (pugi::xml_node si : xml.Value().document_element().children()) {
        if (si.type() == pugi::node_element && NodeLocalName(si) == "si") {
          ctx->shared_strings.push_back(ExtractSharedString(si, ctx->palette));
        }
      }
    }
    (void)sst_entry;
  }

  if (auto names = FindChildLocal(root, "definedNames")) {
    for (pugi::xml_node dn : names.children()) {
      if (dn.type() != pugi::node_element || NodeLocalName(dn) != "definedName") continue;
      if (auto nm = AttrLocal(dn, "name")) {
        DefinedName item;
        item.name = std::string(*nm);
        item.formula = InnerText(dn);
        if (auto lid = AttrLocal(dn, "localSheetId")) item.local_sheet_id = ParseU32(*lid);
        if (item.name == kPrintAreaName && item.local_sheet_id) {
          std::string_view ref = item.formula;
          bool quoted = false;
          for (std::size_t i = 0; i < ref.size(); ++i) {
            if (ref[i] == '\'') quoted = !quoted;
            if (!quoted && ref[i] == '!') {
              ref.remove_prefix(i + 1);
              break;
            }
          }
          if (auto area = PrintAreaRange(ref)) {
            ctx->print_areas[*item.local_sheet_id] = PrintAreaRef(*area);
            continue;
          }
        } else if (item.name == "_xlnm.Print_Titles" && item.local_sheet_id) {
          std::string rows_part;
          std::string cols_part;
          std::string_view sv = item.formula;
          auto clean_tok = [](std::string_view tok) -> std::string {
            bool q = false;
            for (std::size_t k = 0; k < tok.size(); ++k) {
              if (tok[k] == '\'') q = !q;
              if (!q && tok[k] == '!') {
                tok.remove_prefix(k + 1);
                break;
              }
            }
            std::string out;
            for (char ch : tok) {
              if (ch != '$' && ch != ' ') out.push_back(ch);
            }
            return out;
          };
          std::size_t start = 0;
          bool in_q = false;
          for (std::size_t k = 0; k <= sv.size(); ++k) {
            if (k < sv.size() && sv[k] == '\'') in_q = !in_q;
            if (k == sv.size() || (!in_q && sv[k] == ',')) {
              std::string part = clean_tok(sv.substr(start, k - start));
              if (!part.empty()) {
                if (std::isdigit(static_cast<unsigned char>(part.front()))) rows_part = std::move(part);
                else if (std::isalpha(static_cast<unsigned char>(part.front()))) cols_part = std::move(part);
              }
              start = k + 1;
            }
          }
          ctx->print_titles[*item.local_sheet_id] = {std::move(rows_part), std::move(cols_part)};
          continue;
        }
        ctx->defined_names.push_back(std::move(item));
      }
    }
  }

  if (auto sheets = FindChildLocal(root, "sheets")) {
    for (pugi::xml_node snode : sheets.children()) {
      if (snode.type() != pugi::node_element || NodeLocalName(snode) != "sheet") continue;
      SheetSummary sum;
      sum.index = ctx->sheets.size();
      if (auto n = AttrLocal(snode, "name")) sum.name = std::string(*n);
      if (auto sid = AttrLocal(snode, "sheetId")) sum.sheet_id = std::string(*sid);
      if (auto st = AttrLocal(snode, "state")) {
        if (*st == "hidden") sum.visibility = SheetVisibility::Hidden;
        else if (*st == "veryHidden") sum.visibility = SheetVisibility::VeryHidden;
      }
      if (auto rid = AttrRelId(snode)) {
        if (auto it = wb_rels.find(std::string(*rid)); it != wb_rels.end() && !it->second.is_external) {
          sum.part_path = it->second.resolved_target;
        }
      }
      ctx->sheets.push_back(std::move(sum));
    }
  }

  return OfficeResult<std::shared_ptr<XlsxSharedContext>>::Success(std::move(ctx));
}

struct SharedFormula {
  std::uint32_t row;
  std::uint32_t col;
  std::string formula;
};

using SharedFormulas = std::unordered_map<std::uint32_t, SharedFormula>;

SheetRow ParseRowNode(const XlsxSharedContext& ctx, SharedFormulas& formulas,
                      pugi::xml_node rnode,
                      std::uint32_t& implicit_row,
                      bool evaluate_number_formats,
                      const std::unordered_map<std::string, std::string>* hyperlinks,
                      const std::unordered_map<std::string, OfficeComment>* comments,
                      const std::unordered_map<unsigned, unsigned>* column_styles = nullptr) {
  SheetRow row;
  if (auto r_attr = AttrLocal(rnode, "r")) {
    if (auto parsed = ParseU32(*r_attr)) {
      row.row_index = *parsed;
      implicit_row = *parsed;
    }
  }
  if (row.row_index == 0) row.row_index = ++implicit_row;
  if (auto ht = AttrLocal(rnode, "ht")) row.height_pt = ParseDouble(*ht);
  if (auto hid = AttrLocal(rnode, "hidden")) row.hidden = (*hid == "1" || *hid == "true");
  if (auto ol = AttrLocal(rnode, "outlineLevel")) {
    if (auto v = ParseU32(*ol)) row.outline_level = static_cast<std::uint8_t>(std::min<std::uint32_t>(*v, 7U));
  }
  if (auto colap = AttrLocal(rnode, "collapsed")) row.collapsed = (*colap == "1" || *colap == "true");

  std::uint32_t implicit_col = 0;
  for (pugi::xml_node cnode : rnode.children()) {
    if (cnode.type() != pugi::node_element || NodeLocalName(cnode) != "c") continue;

    OfficeCell cell;
    if (auto ref_attr = AttrLocal(cnode, "r")) {
      cell.ref = std::string(*ref_attr);
      if (auto rc = CellAddress::Parse(*ref_attr)) {
        cell.row = rc->row;
        cell.col = rc->col;
        implicit_col = cell.col;
      }
    }
    if (cell.row == 0 || cell.col == 0) {
      cell.row = row.row_index;
      cell.col = ++implicit_col;
      cell.ref = CellAddress::Format(cell.row, cell.col);
    }

    std::uint32_t num_fmt_id = 0;
    bool has_visual_style = false;
    {
      auto s_idx = ParseU32(AttrLocal(cnode, "s").value_or(""));
      if (!s_idx) s_idx = ParseU32(AttrLocal(rnode, "s").value_or(""));
      if (!s_idx && column_styles && column_styles->contains(cell.col)) s_idx = column_styles->at(cell.col);
      if (!s_idx && !ctx.styles.xfs.empty()) s_idx = 0;
      if (s_idx) {
        cell.style_index = *s_idx;
        if (*s_idx < ctx.styles.xfs.size()) {
          const XlsxXfInfo& xi = ctx.styles.xfs[*s_idx];
          num_fmt_id = xi.num_fmt_id;
          if (auto it = ctx.styles.custom_num_fmts.find(num_fmt_id);
              it != ctx.styles.custom_num_fmts.end()) {
            cell.number_format = it->second;
          } else {
            cell.number_format = BuiltInNumberFormat(num_fmt_id);
          }
          if (xi.font_id < ctx.styles.fonts.size()) {
            const XlsxFontInfo& fi = ctx.styles.fonts[xi.font_id];
            cell.bold = fi.bold;
            cell.italic = fi.italic;
            cell.underline = fi.underline;
            if (!fi.family.empty()) cell.font_family = fi.family;
            if (fi.size_pt.has_value()) cell.font_size_pt = fi.size_pt;
            if (!fi.color_rgb.empty()) cell.text_rgb = fi.color_rgb;
          }
          if (xi.fill_id >= 2 && xi.fill_id < ctx.styles.fills.size()) {
            if (!ctx.styles.fills[xi.fill_id].empty()) {
              cell.fill_rgb = ctx.styles.fills[xi.fill_id];
              has_visual_style = true;
            }
          }
          if (xi.border_id > 0 && xi.border_id < ctx.styles.borders.size()) {
            const XlsxBorderInfo& bi = ctx.styles.borders[xi.border_id];
            cell.border_top_style = bi.top;
            cell.border_bottom_style = bi.bottom;
            cell.border_left_style = bi.left;
            cell.border_right_style = bi.right;
            cell.border_diag_down_style = bi.diag_down;
            cell.border_diag_up_style = bi.diag_up;
            cell.border_top = (bi.top != CellBorderStyle::None);
            cell.border_bottom = (bi.bottom != CellBorderStyle::None);
            cell.border_left = (bi.left != CellBorderStyle::None);
            cell.border_right = (bi.right != CellBorderStyle::None);
            cell.border_rgb = bi.color_rgb;
            if (cell.border_top || cell.border_bottom || cell.border_left || cell.border_right ||
                bi.diag_down != CellBorderStyle::None || bi.diag_up != CellBorderStyle::None) {
              has_visual_style = true;
            }
          }
          cell.align = xi.align;
          cell.vertical_align = xi.valign;
          cell.wrap_text = xi.wrap_text;
          cell.shrink_to_fit = xi.shrink_to_fit;
          cell.text_rotation_deg = xi.text_rotation_deg;
          cell.indent_level = xi.indent_level;
          cell.locked = xi.locked;
          cell.formula_hidden = xi.formula_hidden;
          if (!cell.locked || cell.formula_hidden) has_visual_style = true;
        }
      }
    }

    pugi::xml_node f_node = FindChildLocal(cnode, "f");
    pugi::xml_node v_node = FindChildLocal(cnode, "v");
    pugi::xml_node is_node = FindChildLocal(cnode, "is");
    const std::string_view t_attr = AttrLocal(cnode, "t").value_or("");

    if (f_node) {
      cell.formula = InnerText(f_node);
      if (AttrLocal(f_node, "t") == "shared") {
        if (auto id = ParseU32(AttrLocal(f_node, "si").value_or(""))) {
          if (!cell.formula.empty()) {
            formulas[*id] = {cell.row, cell.col, cell.formula};
          } else if (auto it = formulas.find(*id); it != formulas.end()) {
            const auto& master = it->second;
            const std::int64_t dr64 = static_cast<std::int64_t>(cell.row) - static_cast<std::int64_t>(master.row);
            const std::int64_t dc64 = static_cast<std::int64_t>(cell.col) - static_cast<std::int64_t>(master.col);
            const int dr = static_cast<int>(std::clamp<std::int64_t>(dr64, -1048576, 1048576));
            const int dc = static_cast<int>(std::clamp<std::int64_t>(dc64, -16384, 16384));
            cell.formula = ShiftFormulaReferences(master.formula, dr, dc);
          } else {
            cell.formula = "#REF!";
          }
        }
      }
      cell.has_cached_value = static_cast<bool>(v_node) && !InnerText(v_node).empty();
    }

    if (t_attr == "s") {
      cell.type = CellValueType::String;
      if (v_node) {
        if (auto idx = ParseU32(InnerText(v_node)); idx && *idx < ctx.shared_strings.size()) {
          cell.raw_value = ctx.shared_strings[*idx].plain;
          cell.formatted_value = cell.raw_value;
          if (!ctx.shared_strings[*idx].runs.empty()) {
            cell.rich_runs = ctx.shared_strings[*idx].runs;
          }
        }
      }
    } else if (t_attr == "inlineStr") {
      cell.type = CellValueType::String;
      if (is_node) {
        auto ss = ExtractSharedString(is_node, ctx.palette);
        cell.raw_value = std::move(ss.plain);
        cell.formatted_value = cell.raw_value;
        if (!ss.runs.empty()) cell.rich_runs = std::move(ss.runs);
      }
    } else if (t_attr == "str") {
      cell.type = f_node ? CellValueType::Formula : CellValueType::String;
      if (v_node) {
        cell.raw_value = InnerText(v_node);
        cell.formatted_value = cell.raw_value;
      }
    } else if (t_attr == "b") {
      cell.type = CellValueType::Boolean;
      if (v_node) {
        const std::string v = InnerText(v_node);
        const bool bval = (v == "1" || v == "true" || v == "TRUE");
        cell.bool_value = bval;
        cell.raw_value = bval ? "TRUE" : "FALSE";
        cell.formatted_value = cell.raw_value;
      }
    } else if (t_attr == "e") {
      cell.type = CellValueType::Error;
      if (v_node) {
        cell.raw_value = InnerText(v_node);
        cell.formatted_value = cell.raw_value;
      }
    } else if (t_attr == "d") {
      cell.type = CellValueType::Date;
      if (v_node) {
        cell.raw_value = InnerText(v_node);
        cell.formatted_value = cell.raw_value;
      }
    } else if (v_node) {
      cell.raw_value = InnerText(v_node);
      if (IsExcelErrorLiteral(cell.raw_value)) {
        cell.type = CellValueType::Error;
        cell.formatted_value = cell.raw_value;
      } else if (auto num = ParseDouble(cell.raw_value)) {
        cell.numeric_value = *num;
        const bool is_date = IsDateTimeFormat(num_fmt_id, cell.number_format);
        cell.type = is_date ? CellValueType::Date
                            : (f_node ? CellValueType::Formula : CellValueType::Number);
        cell.formatted_value = evaluate_number_formats
                                   ? FormatExcelNumber(*num, num_fmt_id, cell.number_format,
                                                       ctx.date_system_1904)
                                   : cell.raw_value;
      } else {
        cell.type = f_node ? CellValueType::Formula : CellValueType::String;
        cell.formatted_value = cell.raw_value;
      }
    } else if (f_node) {
      cell.type = CellValueType::Formula;
      cell.formatted_value = "=" + cell.formula;
    } else if (has_visual_style) {
      cell.type = CellValueType::Empty;
    } else {
      continue;
    }

    if (hyperlinks) {
      if (auto it = hyperlinks->find(cell.ref); it != hyperlinks->end()) cell.hyperlink = it->second;
    }
    if (comments) {
      if (auto it = comments->find(cell.ref); it != comments->end()) cell.comment = it->second.text;
    }
    row.cells.push_back(std::move(cell));
  }
  if (!std::is_sorted(row.cells.begin(), row.cells.end(),
                      [](const OfficeCell& a, const OfficeCell& b) { return a.col < b.col; })) {
    std::stable_sort(row.cells.begin(), row.cells.end(),
                     [](const OfficeCell& a, const OfficeCell& b) { return a.col < b.col; });
  }
  return row;
}

// Constant-memory streaming <row ...>...</row> XML scanner over chunked miniz inflate!
using ColumnStyles = std::unordered_map<unsigned, unsigned>;

ColumnStyles ReadColumnStyles(pugi::xml_node root) {
  ColumnStyles styles;
  for (auto col : FindChildLocal(root, "cols").children()) {
    auto style = col.attribute("style");
    const auto first = col.attribute("min").as_uint();
    const auto last = std::min(16384U, col.attribute("max").as_uint());
    if (!style || !first || first > last) continue;
    for (auto c = first; c <= last; ++c) styles[c] = style.as_uint();
  }
  return styles;
}

OfficeResult<void> StreamWorksheetRowsImpl(const XlsxSharedContext& ctx,
                                           std::size_t sheet_index,
                                           bool evaluate_number_formats,
                                           const std::function<bool(const SheetRow&)>& on_row,
                                           pugi::xml_document* metadata = nullptr) {
  if (sheet_index >= ctx.sheets.size()) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidArgument, "Sheet index out of range", {}, std::nullopt});
  }
  const auto& sum = ctx.sheets[sheet_index];
  const ZipEntryMeta* entry =
      ctx.pkg->Store().FindEntry(sum.part_path, ctx.pkg->Options().wps_compatibility_mode);
  if (!entry) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::MissingRequiredPart, "Worksheet part missing: " + sum.part_path,
         sum.part_path, std::nullopt});
  }

  std::string buf;
  buf.reserve(131072);
  std::uint32_t implicit_row = 0;
  SharedFormulas formulas;
  bool keep_going = true;
  ColumnStyles styles;
  std::string markup;
  bool saw_row = false;
  bool overflow = false;
  auto retain = [&](std::string_view bytes) {
    if (saw_row && !metadata) return;
    if (saw_row && bytes.find_first_not_of(" \t\r\n") == std::string_view::npos) return;
    if (markup.size() + bytes.size() > ctx.pkg->Options().max_part_bytes) {
      overflow = true;
      return;
    }
    markup.append(bytes);
  };

  auto find_row_open = [](std::string_view s, std::size_t from) -> std::size_t {
    std::size_t pos = from;
    while (pos < s.size()) {
      const std::size_t lt = s.find('<', pos);
      if (lt == std::string_view::npos) return std::string_view::npos;
      // Match "<row " or "<row>" or "<x:row " or "<x:row>"
      std::size_t p = lt + 1;
      if (p < s.size() && s[p] != '/' && s[p] != '!' && s[p] != '?') {
        std::size_t colon = p;
        while (colon < s.size() && s[colon] != ':' && s[colon] != ' ' && s[colon] != '>' &&
               s[colon] != '/') {
          ++colon;
        }
        std::size_t name_start = (colon < s.size() && s[colon] == ':') ? (colon + 1) : p;
        if (name_start + 3 < s.size() && s.substr(name_start, 3) == "row" &&
            (s[name_start + 3] == ' ' || s[name_start + 3] == '>' || s[name_start + 3] == '/' ||
             s[name_start + 3] == '\t' || s[name_start + 3] == '\r' || s[name_start + 3] == '\n')) {
          return lt;
        }
      }
      pos = lt + 1;
    }
    return std::string_view::npos;
  };

  auto stream_res = ctx.pkg->Store().StreamEntry(*entry, [&](std::string_view chunk) -> bool {
    buf.append(chunk);

    std::size_t cursor = 0;
    while (true) {
      if (!keep_going && !metadata) return false;
      const std::size_t start = find_row_open(buf, cursor);
      if (start == std::string_view::npos) {
        // Keep a partial row tag for the next ZIP chunk without replaying completed rows.
        const auto tail = buf.size() - std::min<std::size_t>(32, buf.size() - cursor);
        retain(std::string_view(buf).substr(cursor, tail - cursor));
        buf.erase(0, tail);
        return !overflow;
      }
      retain(std::string_view(buf).substr(cursor, start - cursor));
      if (overflow) return false;
      if (!saw_row) {
        // The XML is still open at sheetData. Pugixml exposes the already completed cols subtree.
        pugi::xml_document prefix;
        prefix.load_buffer(markup.data(), markup.size());
        styles = ReadColumnStyles(prefix.document_element());
        if (metadata) metadata->reset(prefix);
        else markup.clear();
        saw_row = true;
      }

      // Check self-closing <row .../> vs </row> or </x:row>
      const std::size_t gt = buf.find('>', start);
      if (gt == std::string::npos) {
        if (start > 0) buf.erase(0, start);
        return true;
      }

      std::size_t end_pos = std::string::npos;
      if (gt > start && buf[gt - 1] == '/') {
        end_pos = gt + 1;
      } else {
        // Find matching </row> or </prefix:row>
        std::size_t search = gt + 1;
        while (search < buf.size()) {
          const std::size_t close_lt = buf.find("</", search);
          if (close_lt == std::string::npos) break;
          const std::size_t close_gt = buf.find('>', close_lt + 2);
          if (close_gt == std::string::npos) break;
          const std::string_view tag =
              std::string_view(buf).substr(close_lt + 2, close_gt - (close_lt + 2));
          if (XmlLocalName(tag) == "row") {
            end_pos = close_gt + 1;
            break;
          }
          search = close_gt + 1;
        }
      }

      if (end_pos == std::string::npos) {
        if (start > 0) buf.erase(0, start);
        return true;
      }

      if (keep_going) {
        pugi::xml_document row_doc;
        if (row_doc.load_buffer(buf.data() + start, end_pos - start,
                                pugi::parse_default | pugi::parse_ws_pcdata_single)) {
          SheetRow row = ParseRowNode(ctx, formulas, row_doc.document_element(), implicit_row,
                                      evaluate_number_formats, nullptr, nullptr, &styles);
          if (!row.cells.empty() || (metadata && (row.hidden || row.height_pt))) {
            keep_going = on_row(row);
          }
        }
      }
      cursor = end_pos;
    }
    return keep_going || metadata != nullptr;
  });

  if (!stream_res.Succeeded()) return stream_res;
  if (metadata) retain(buf);
  if (overflow) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::LimitExceeded, "Sheet metadata exceeds the configured part limit", sum.part_path, std::nullopt});
  }
  if (metadata && !metadata->load_buffer(markup.data(), markup.size())) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidXml, "Invalid sheet metadata", sum.part_path, std::nullopt});
  }
  return stream_res;
}

std::unordered_map<std::string, OfficeComment> LoadSheetComments(const PackageImpl& pkg,
                                                                 const std::string& path,
                                                                 const std::string& sheet_name) {
  std::unordered_map<std::string, OfficeComment> map;
  if (!pkg.Store().FindEntry(path, pkg.Options().wps_compatibility_mode)) return map;
  auto xml = pkg.ReadXmlPart(path);
  if (!xml.Succeeded()) return map;
  std::vector<std::string> authors;
  if (auto al = FindChildLocal(xml.Value().document_element(), "authors")) {
    for (pugi::xml_node a : al.children()) {
      if (a.type() == pugi::node_element && NodeLocalName(a) == "author") {
        authors.push_back(InnerText(a));
      }
    }
  }
  if (auto cl = FindChildLocal(xml.Value().document_element(), "commentList")) {
    for (pugi::xml_node c : cl.children()) {
      if (c.type() != pugi::node_element || NodeLocalName(c) != "comment") continue;
      auto ref = AttrLocal(c, "ref");
      if (!ref) continue;
      OfficeComment cm;
      cm.anchor = sheet_name + "!" + std::string(*ref);
      if (auto aid = AttrLocal(c, "authorId")) {
        if (auto idx = ParseU32(*aid); idx && *idx < authors.size()) cm.author = authors[*idx];
      }
      if (auto txt = FindChildLocal(c, "text")) cm.text = ExtractSharedString(txt, SpreadsheetPalette{}).plain;
      map[std::string(*ref)] = std::move(cm);
    }
  }
  return map;
}

std::unordered_map<std::string, OfficeComment> SheetCommentMap(const XlsxSharedContext& ctx,
                                                             const RelationshipMap& rels,
                                                             const std::string& name) {
  std::unordered_map<std::string, OfficeComment> result;
  std::vector<CommentMessage> messages;
  for (const auto& [rid, rel] : rels) {
    if (rel.is_external) continue;
    const auto type = ToLowerAscii(rel.type);
    if (type.ends_with("/comments")) result = LoadSheetComments(*ctx.pkg, rel.resolved_target, name);
    if (!type.ends_with("/threadedcomment")) continue;
    auto xml = ctx.pkg->ReadXmlPart(rel.resolved_target);
    if (!xml.Succeeded()) continue;
    for (auto node : xml.Value().document_element().children()) {
      if (NodeLocalName(node) != "threadedComment") continue;
      auto& message = messages.emplace_back();
      auto& cm = message.comment;
      cm.id = message.key = AttrLocal(node, "id").value_or("");
      message.parent = AttrLocal(node, "parentId").value_or("");
      cm.anchor = AttrLocal(node, "ref").value_or("");
      cm.date = AttrLocal(node, "dT").value_or("");
      cm.text = InnerText(FindChildLocal(node, "text"));
      const auto done = AttrLocal(node, "done").value_or("");
      cm.resolved = done == "true" || done == "1";
      const auto person = std::string(AttrLocal(node, "personId").value_or(""));
      if (auto it = ctx.people.find(person); it != ctx.people.end()) cm.author = it->second;
    }
  }
  // A legacy note at the same cell is the fallback text for older Excel readers.
  for (auto& cm : GroupCommentMessages(std::move(messages))) {
    if (cm.anchor.empty()) continue;
    const auto ref = cm.anchor;
    cm.anchor = name + "!" + ref;
    result[ref] = std::move(cm);
  }
  return result;
}

std::vector<OfficeComment> OrderedComments(const std::unordered_map<std::string, OfficeComment>& comments) {
  std::vector<OfficeComment> result;
  result.reserve(comments.size());
  for (const auto& [ref, comment] : comments) result.push_back(comment);
  std::sort(result.begin(), result.end(), [](const auto& a, const auto& b) { return a.anchor < b.anchor; });
  return result;
}

OfficeResult<Worksheet> ReadWorksheetSlice(const XlsxSharedContext& ctx,
                                           std::size_t sheet_index,
                                           const SheetReadOptions& opts,
                                           std::size_t max_cells,
                                           bool include_comments, std::vector<MediaAsset>* media = nullptr,
                                           bool extract_media = false) {
  if (sheet_index >= ctx.sheets.size()) {
    return OfficeResult<Worksheet>::Failure(
        {OfficeErrorCode::InvalidArgument, "Sheet index out of range", {}, std::nullopt});
  }
  const auto& sum = ctx.sheets[sheet_index];
  Worksheet sheet;
  sheet.name = sum.name;
  sheet.sheet_id = sum.sheet_id;
  sheet.visibility = sum.visibility;
  if (auto it = ctx.print_areas.find(sheet_index); it != ctx.print_areas.end()) {
    sheet.print_area_ref = it->second;
  }
  if (auto it = ctx.print_titles.find(sheet_index); it != ctx.print_titles.end()) {
    sheet.print_title_rows = it->second.first;
    sheet.print_title_cols = it->second.second;
  }

  const ZipEntryMeta* entry =
      ctx.pkg->Store().FindEntry(sum.part_path, ctx.pkg->Options().wps_compatibility_mode);
  if (!entry) {
    return OfficeResult<Worksheet>::Success(std::move(sheet));
  }

  const RelationshipMap sheet_rels = ctx.pkg->LoadRelationships(sum.part_path);
  std::unordered_map<std::string, OfficeComment> comment_map;
  if (include_comments) {
    comment_map = SheetCommentMap(ctx, sheet_rels, sheet.name);
    sheet.comments = OrderedComments(comment_map);
  }

  pugi::xml_document markup;
  const bool stream = entry->uncompressed_size > (16ull << 20) || opts.max_rows > 0 || opts.start_row > 1;
  if (stream) {
    std::size_t cell_count = 0;
    auto sres = StreamWorksheetRowsImpl(ctx, sheet_index, opts.evaluate_number_formats,
                                        [&](const SheetRow& row) -> bool {
      if (row.hidden && !opts.include_hidden_rows) return true;
      if (row.row_index < opts.start_row) return true;
      if (opts.max_rows > 0 && sheet.rows.size() >= opts.max_rows) return false;
      for (const auto& c : row.cells) {
        if (!c.formula.empty()) ++sheet.formula_count;
        if (c.type == CellValueType::Error) ++sheet.formula_error_count;
        sheet.max_row = std::max(sheet.max_row, c.row);
        sheet.max_col = std::max(sheet.max_col, c.col);
        if (++cell_count > max_cells) return false;
      }
      sheet.rows.push_back(row);
      if (!comment_map.empty()) {
        for (auto& cell : sheet.rows.back().cells) {
          auto it = comment_map.find(cell.ref);
          if (it != comment_map.end()) cell.comment = it->second.text;
        }
      }
      return true;
    }, &markup);
    if (!sres.Succeeded()) return OfficeResult<Worksheet>::Failure(std::move(sres.Error()));
  } else {
    auto sheet_xml = ctx.pkg->ReadXmlPart(sum.part_path);
    if (!sheet_xml.Succeeded()) return OfficeResult<Worksheet>::Failure(std::move(sheet_xml.Error()));
    markup = std::move(sheet_xml.Value());
  }
  auto root = markup.document_element();
  sheet.chart_sheet = NodeLocalName(root) == "chartsheet";
  for (auto part : FindChildLocal(root, "tableParts").children()) {
    const auto id = AttrRelId(part);
    if (!id) continue;
    const auto rel = sheet_rels.find(std::string(*id));
    if (rel == sheet_rels.end() || rel->second.is_external || !rel->second.type.ends_with("/table")) continue;
    auto xml = ctx.pkg->ReadXmlPart(rel->second.resolved_target);
    if (!xml.Succeeded()) continue;
    const auto table = xml.Value().document_element();
    auto range = PrintAreaRange(AttrLocal(table, "ref").value_or(""));
    if (!range) continue;
    SheetTable t;
    t.source_part = rel->second.resolved_target;
    t.range = *range;
    t.name = AttrLocal(table, "name").value_or("");
    t.display_name = AttrLocal(table, "displayName").value_or(t.name);
    t.header = table.attribute("headerRowCount").as_bool(true);
    t.totals = table.attribute("totalsRowCount").as_bool(false);
    for (auto col : FindChildLocal(table, "tableColumns").children()) {
      if (NodeLocalName(col) == "tableColumn") t.columns.emplace_back(AttrLocal(col, "name").value_or(""));
    }
    const auto style = FindChildLocal(table, "tableStyleInfo");
    t.style_name = AttrLocal(style, "name").value_or("");
    for (std::string_view prefix : {"TableStyleLight", "TableStyleMedium", "TableStyleDark"}) {
      if (!t.style_name.starts_with(prefix)) continue;
      const auto n = ParseU32(std::string_view(t.style_name).substr(prefix.size())).value_or(0);
      if (n && (n - 1) % 7 != 0) t.accent_rgb = ctx.palette.theme.colors[3 + (n - 1) % 7];
      else t.accent_rgb = ctx.palette.theme.colors[1];
    }
    t.banded_rows = style.attribute("showRowStripes").as_bool(false);
    t.banded_columns = style.attribute("showColumnStripes").as_bool(false);
    sheet.tables.push_back(std::move(t));
  }
  std::unordered_map<std::string, std::string> hyperlink_map;
  if (auto hls = FindChildLocal(root, "hyperlinks")) {
    for (pugi::xml_node hl : hls.children()) {
      if (hl.type() != pugi::node_element || NodeLocalName(hl) != "hyperlink") continue;
      auto ref = AttrLocal(hl, "ref");
      if (!ref) continue;
      std::string target;
      if (auto rid = AttrRelId(hl)) {
        if (auto it = sheet_rels.find(std::string(*rid)); it != sheet_rels.end()) {
          target = it->second.resolved_target;
        }
      }
      if (target.empty()) {
        if (auto loc = AttrLocal(hl, "location")) target = "#" + std::string(*loc);
      }
      if (!target.empty()) hyperlink_map[std::string(*ref)] = std::move(target);
    }
  }

  if (stream && !hyperlink_map.empty()) {
    for (auto& row : sheet.rows) {
      for (auto& cell : row.cells) {
        if (auto link = hyperlink_map.find(cell.ref); link != hyperlink_map.end()) cell.hyperlink = link->second;
      }
    }
  }
  if (auto spr = FindChildLocal(root, "sheetPr")) {
    if (auto tc = FindChildLocal(spr, "tabColor")) {
      sheet.tab_color_rgb = ctx.palette.Resolve(tc);
    }
  }
  if (!ctx.styles.fonts.empty()) {
    const auto& font = ctx.styles.fonts.front();
    if (!font.family.empty()) sheet.normal_font_family = font.family;
    sheet.normal_font_size_pt = font.size_pt.value_or(11.0);
  }
  auto column_styles = stream ? ColumnStyles{} : ReadColumnStyles(root);
  const double raw_digit = DigitWidthPx(sheet);
  const double digit = (std::isfinite(raw_digit) && raw_digit > 0.5) ? std::clamp(raw_digit, 1.0, 64.0) : 7.0;
  const auto format = FindChildLocal(root, "sheetFormatPr");
  const double raw_rh = format.attribute("defaultRowHeight").as_double(15);
  sheet.default_row_height_pt = std::isfinite(raw_rh) ? std::clamp(raw_rh, 1.0, 409.5) : 15.0;
  const double raw_dcw = format.attribute("defaultColWidth").as_double(8.0);
  const double raw_bcw = format.attribute("baseColWidth").as_double(8.0);
  sheet.default_col_width_px = format.attribute("defaultColWidth")
      ? (std::isfinite(raw_dcw) ? std::clamp(raw_dcw * digit, 1.0, 255.0 * digit) : 64.0)
      : (std::isfinite(raw_bcw) ? std::clamp(std::round(raw_bcw * digit + 5.0), 1.0, 255.0 * digit) : 64.0);
  if (auto cols = FindChildLocal(root, "cols")) {
    for (pugi::xml_node cn : cols.children()) {
      if (NodeLocalName(cn) != "col") continue;
      const auto first = cn.attribute("min").as_uint();
      const auto last = std::min(16384U, cn.attribute("max").as_uint());
      if (first == 0 || first > last) continue;
      const double width = cn.attribute("width").as_double(-1);
      const bool hidden = cn.attribute("hidden").as_bool() || width == 0;
      const auto outline_lvl = static_cast<std::uint8_t>(std::min<unsigned int>(cn.attribute("outlineLevel").as_uint(0), 7U));
      const bool collapsed = cn.attribute("collapsed").as_bool(false);
      for (auto c = first; c <= last; ++c) {
        if (width > 0) sheet.col_widths_pt[c] = std::min(width, 255.0) * digit;
        if (hidden) sheet.hidden_cols.push_back(c);
        if (outline_lvl > 0) sheet.col_outline_levels[c] = outline_lvl;
        if (collapsed) sheet.col_collapsed[c] = true;
      }
    }
    auto& hidden = sheet.hidden_cols;
    std::sort(hidden.begin(), hidden.end());
    hidden.erase(std::unique(hidden.begin(), hidden.end()), hidden.end());
  }
  if (auto views = FindChildLocal(root, "sheetViews")) {
    if (auto sv = FindChildLocal(views, "sheetView")) {
      sheet.show_grid_lines = sv.attribute("showGridLines").as_bool(true);
      sheet.show_zeros = sv.attribute("showZeros").as_bool(true);
      sheet.zoom_percent = std::clamp(sv.attribute("zoomScale").as_uint(100), 10U, 400U);
      sheet.view_mode = sv.attribute("view").as_string();
      if (auto pane = FindChildLocal(sv, "pane")) {
        auto st = AttrLocal(pane, "state");
        if (st && (*st == "frozen" || *st == "frozenSplit")) {
          if (auto ys = AttrLocal(pane, "ySplit")) if (auto n = ParseU32(*ys)) sheet.frozen_rows = *n;
          if (auto xs = AttrLocal(pane, "xSplit")) if (auto n = ParseU32(*xs)) sheet.frozen_cols = *n;
        }
      }
    }
  }
  if (auto af = FindChildLocal(root, "autoFilter")) {
    if (auto ref = AttrLocal(af, "ref")) sheet.auto_filter_ref = std::string(*ref);
    std::uint32_t af_start_col = 1;
    if (!sheet.auto_filter_ref.empty()) {
      if (auto rng = CellAddress::ParseRange(sheet.auto_filter_ref)) {
        af_start_col = std::min(rng->start.col, rng->end.col);
      }
    }
    for (pugi::xml_node fc : af.children()) {
      if (fc.type() != pugi::node_element || NodeLocalName(fc) != "filterColumn") continue;
      auto cid_s = AttrLocal(fc, "colId");
      if (!cid_s) continue;
      auto cid = ParseU32(*cid_s);
      if (!cid) continue;
      const std::uint32_t target_col = af_start_col + *cid;
      if (auto flts = FindChildLocal(fc, "filters")) {
        std::vector<std::string> vals;
        for (pugi::xml_node flt : flts.children()) {
          if (flt.type() != pugi::node_element || NodeLocalName(flt) != "filter") continue;
          if (auto v = AttrLocal(flt, "val")) vals.emplace_back(*v);
        }
        if (!vals.empty()) sheet.active_column_filters[target_col] = std::move(vals);
      }
    }
  }
  if (auto mcs = FindChildLocal(root, "mergeCells")) {
    for (pugi::xml_node mc : mcs.children()) {
      if (mc.type() != pugi::node_element || NodeLocalName(mc) != "mergeCell") continue;
      auto ref = AttrLocal(mc, "ref");
      if (!ref) continue;
      MergedRange mr;
      mr.ref = std::string(*ref);
      if (const std::size_t colon = ref->find(':'); colon != std::string_view::npos) {
        auto a = CellAddress::Parse(ref->substr(0, colon));
        auto b = CellAddress::Parse(ref->substr(colon + 1));
        if (a && b) {
          mr.start_row = a->row;
          mr.start_col = a->col;
          mr.end_row = b->row;
          mr.end_col = b->col;
        }
      }
      sheet.merged_ranges.push_back(std::move(mr));
    }
  }
  for (pugi::xml_node cf : root.children()) {
    if (cf.type() != pugi::node_element || NodeLocalName(cf) != "conditionalFormatting") continue;
    auto sqref = AttrLocal(cf, "sqref");
    if (!sqref || sqref->empty()) continue;
    std::string_view first_range = *sqref;
    if (const std::size_t sp = first_range.find(' '); sp != std::string_view::npos) {
      first_range = first_range.substr(0, sp);
    }
    std::uint32_t r0 = 1, c0 = 1, r1 = 1, c1 = 1;
    if (const std::size_t colon = first_range.find(':'); colon != std::string_view::npos) {
      auto a = CellAddress::Parse(first_range.substr(0, colon));
      auto b = CellAddress::Parse(first_range.substr(colon + 1));
      if (!a || !b) continue;
      r0 = a->row; c0 = a->col; r1 = b->row; c1 = b->col;
    } else if (auto a = CellAddress::Parse(first_range)) {
      r0 = r1 = a->row; c0 = c1 = a->col;
    } else {
      continue;
    }
    for (pugi::xml_node cfr : cf.children()) {
      if (cfr.type() != pugi::node_element || NodeLocalName(cfr) != "cfRule") continue;
      const std::string_view rtype = AttrLocal(cfr, "type").value_or("");
      if (rtype == "dataBar") {
        ConditionalRule rule;
        rule.kind = ConditionalRuleKind::DataBar;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        if (auto db = FindChildLocal(cfr, "dataBar")) {
          if (auto col = FindChildLocal(db, "color")) {
            rule.fill_rgb = ctx.palette.Resolve(col);
          }
        }
        sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "colorScale") {
        ConditionalRule rule;
        rule.kind = ConditionalRuleKind::ColorScale;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "duplicateValues") {
        ConditionalRule rule;
        rule.kind = ConditionalRuleKind::DuplicateValues;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        if (auto did_s = AttrLocal(cfr, "dxfId")) {
          if (auto did = ParseU32(*did_s); did && *did < ctx.styles.dxfs.size()) {
            rule.fill_rgb = ctx.styles.dxfs[*did].fill_rgb;
            rule.text_rgb = ctx.styles.dxfs[*did].text_rgb;
            rule.bold = ctx.styles.dxfs[*did].bold;
          }
        }
        sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "iconSet") {
        ConditionalRule rule;
        rule.kind = ConditionalRuleKind::IconSet;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "expression") {
        ConditionalRule rule;
        rule.kind = ConditionalRuleKind::Formula;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        if (auto fm = FindChildLocal(cfr, "formula")) rule.formula_expr = InnerText(fm);
        if (auto did_s = AttrLocal(cfr, "dxfId")) {
          if (auto did = ParseU32(*did_s); did && *did < ctx.styles.dxfs.size()) {
            rule.fill_rgb = ctx.styles.dxfs[*did].fill_rgb;
            rule.text_rgb = ctx.styles.dxfs[*did].text_rgb;
            rule.bold = ctx.styles.dxfs[*did].bold;
          }
        }
        if (!rule.formula_expr.empty()) sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "top10") {
        ConditionalRule rule;
        const bool is_bottom = (AttrLocal(cfr, "bottom").value_or("0") == "1");
        rule.kind = is_bottom ? ConditionalRuleKind::BottomN : ConditionalRuleKind::TopN;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        rule.threshold = static_cast<double>(std::max<unsigned>(1U, cfr.attribute("rank").as_uint(10U)));
        if (auto did_s = AttrLocal(cfr, "dxfId")) {
          if (auto did = ParseU32(*did_s); did && *did < ctx.styles.dxfs.size()) {
            rule.fill_rgb = ctx.styles.dxfs[*did].fill_rgb;
            rule.text_rgb = ctx.styles.dxfs[*did].text_rgb;
            rule.bold = ctx.styles.dxfs[*did].bold;
          }
        }
        sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "aboveAverage") {
        ConditionalRule rule;
        rule.kind = ConditionalRuleKind::AboveAverage;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        if (auto did_s = AttrLocal(cfr, "dxfId")) {
          if (auto did = ParseU32(*did_s); did && *did < ctx.styles.dxfs.size()) {
            rule.fill_rgb = ctx.styles.dxfs[*did].fill_rgb;
            rule.text_rgb = ctx.styles.dxfs[*did].text_rgb;
            rule.bold = ctx.styles.dxfs[*did].bold;
          }
        }
        sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "containsText") {
        ConditionalRule rule;
        rule.kind = ConditionalRuleKind::TextContains;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        if (auto tx = AttrLocal(cfr, "text")) rule.text_match = std::string(*tx);
        if (auto did_s = AttrLocal(cfr, "dxfId")) {
          if (auto did = ParseU32(*did_s); did && *did < ctx.styles.dxfs.size()) {
            rule.fill_rgb = ctx.styles.dxfs[*did].fill_rgb;
            rule.text_rgb = ctx.styles.dxfs[*did].text_rgb;
            rule.bold = ctx.styles.dxfs[*did].bold;
          }
        }
        if (!rule.text_match.empty()) sheet.conditional_rules.push_back(std::move(rule));
      } else if (rtype == "cellIs") {
        const std::string_view op = AttrLocal(cfr, "operator").value_or("");
        if (op != "greaterThan" && op != "lessThan") continue;
        ConditionalRule rule;
        rule.kind = (op == "greaterThan") ? ConditionalRuleKind::GreaterThan : ConditionalRuleKind::LessThan;
        rule.start_row = r0; rule.start_col = c0; rule.end_row = r1; rule.end_col = c1;
        if (auto fm = FindChildLocal(cfr, "formula")) {
          if (auto tv = ParseDouble(InnerText(fm))) rule.threshold = *tv;
        }
        if (auto did_s = AttrLocal(cfr, "dxfId")) {
          if (auto did = ParseU32(*did_s); did && *did < ctx.styles.dxfs.size()) {
            rule.fill_rgb = ctx.styles.dxfs[*did].fill_rgb;
            rule.text_rgb = ctx.styles.dxfs[*did].text_rgb;
            rule.bold = ctx.styles.dxfs[*did].bold;
          }
        }
        sheet.conditional_rules.push_back(std::move(rule));
      }
    }
  }

  if (auto data = FindChildLocal(root, "sheetData")) {
    std::uint32_t implicit_row = 0;
    SharedFormulas formulas;
    std::size_t cell_count = 0;
    for (pugi::xml_node rnode : data.children()) {
      if (rnode.type() != pugi::node_element || NodeLocalName(rnode) != "row") continue;
      SheetRow row = ParseRowNode(ctx, formulas, rnode, implicit_row, opts.evaluate_number_formats,
                                  &hyperlink_map, &comment_map, &column_styles);
      if (row.hidden && !opts.include_hidden_rows) continue;
      if (row.cells.empty() && !row.hidden && !row.height_pt) continue;
      for (const auto& c : row.cells) {
        if (!c.formula.empty()) ++sheet.formula_count;
        if (c.type == CellValueType::Error) ++sheet.formula_error_count;
        sheet.max_row = std::max(sheet.max_row, c.row);
        sheet.max_col = std::max(sheet.max_col, c.col);
        ++cell_count;
      }
      sheet.rows.push_back(std::move(row));
      if (cell_count >= max_cells) break;
    }
  }
  if (!std::is_sorted(sheet.rows.begin(), sheet.rows.end(),
                      [](const SheetRow& a, const SheetRow& b) { return a.row_index < b.row_index; })) {
    std::stable_sort(sheet.rows.begin(), sheet.rows.end(),
                     [](const SheetRow& a, const SheetRow& b) { return a.row_index < b.row_index; });
  }

  if (auto dvs = FindChildLocal(root, "dataValidations")) {
    auto parse_dv_op = [](std::string_view op_sv) -> ValidationOperator {
      if (op_sv == "notBetween") return ValidationOperator::NotBetween;
      if (op_sv == "equal") return ValidationOperator::Equal;
      if (op_sv == "notEqual") return ValidationOperator::NotEqual;
      if (op_sv == "greaterThan") return ValidationOperator::GreaterThan;
      if (op_sv == "lessThan") return ValidationOperator::LessThan;
      if (op_sv == "greaterThanOrEqual") return ValidationOperator::GreaterOrEqual;
      if (op_sv == "lessThanOrEqual") return ValidationOperator::LessOrEqual;
      return ValidationOperator::Between;
    };
    for (pugi::xml_node dv : dvs.children()) {
      if (dv.type() != pugi::node_element || NodeLocalName(dv) != "dataValidation") continue;
      const std::string_view dv_type = AttrLocal(dv, "type").value_or("list");
      ValidationKind vkind = ValidationKind::List;
      if (dv_type == "list") vkind = ValidationKind::List;
      else if (dv_type == "whole") vkind = ValidationKind::WholeNumber;
      else if (dv_type == "decimal") vkind = ValidationKind::Decimal;
      else if (dv_type == "date") vkind = ValidationKind::Date;
      else if (dv_type == "textLength") vkind = ValidationKind::TextLength;
      else if (dv_type == "custom") vkind = ValidationKind::CustomFormula;
      else continue;

      auto sqref_opt = AttrLocal(dv, "sqref");
      auto f1_node = FindChildLocal(dv, "formula1");
      if (!sqref_opt || !f1_node) continue;
      std::string f1 = InnerText(f1_node);
      while (!f1.empty() && (f1.front() == ' ' || f1.front() == '\t')) f1.erase(f1.begin());
      while (!f1.empty() && (f1.back() == ' ' || f1.back() == '\t')) f1.pop_back();
      std::string f2;
      if (auto f2_node = FindChildLocal(dv, "formula2")) f2 = InnerText(f2_node);

      std::vector<std::string> allowed;
      if (vkind == ValidationKind::List) {
        if (f1.size() >= 2 && f1.front() == '"' && f1.back() == '"') {
          const std::string inner = f1.substr(1, f1.size() - 2);
          std::size_t pos = 0;
          while (pos <= inner.size()) {
            const std::size_t comma = inner.find(',', pos);
            std::string item = (comma == std::string::npos) ? inner.substr(pos) : inner.substr(pos, comma - pos);
            while (!item.empty() && item.front() == ' ') item.erase(item.begin());
            while (!item.empty() && item.back() == ' ') item.pop_back();
            if (!item.empty()) allowed.push_back(std::move(item));
            if (comma == std::string::npos) break;
            pos = comma + 1;
          }
        } else if (auto rng = CellAddress::ParseRange(f1)) {
          const std::uint32_t r0 = std::min(rng->start.row, rng->end.row);
          const std::uint32_t r1 = std::max(rng->start.row, rng->end.row);
          const std::uint32_t c0 = std::min(rng->start.col, rng->end.col);
          const std::uint32_t c1 = std::max(rng->start.col, rng->end.col);
          std::size_t scanned = 0;
          for (std::uint32_t r = r0; r <= r1 && scanned < 10000; ++r) {
            for (std::uint32_t c = c0; c <= c1 && scanned < 10000; ++c, ++scanned) {
              if (const OfficeCell* cc = sheet.CellAt(r, c); cc && !cc->DisplayText().empty()) {
                allowed.emplace_back(cc->DisplayText());
              }
            }
          }
        }
        if (allowed.empty()) continue;
      }

      const ValidationOperator vop = parse_dv_op(AttrLocal(dv, "operator").value_or("between"));
      const std::string prompt_title(AttrLocal(dv, "promptTitle").value_or(""));
      const std::string prompt_msg(AttrLocal(dv, "prompt").value_or(""));
      const std::string err_title(AttrLocal(dv, "errorTitle").value_or(""));
      const std::string err_msg(AttrLocal(dv, "error").value_or(""));

      std::string_view sv = *sqref_opt;
      while (!sv.empty()) {
        while (!sv.empty() && sv.front() == ' ') sv.remove_prefix(1);
        if (sv.empty()) break;
        const std::size_t sp = sv.find(' ');
        const std::string_view token = (sp == std::string_view::npos) ? sv : sv.substr(0, sp);
        if (auto rr = CellAddress::ParseRange(token)) {
          DataValidationRule rule;
          rule.start_row = std::min(rr->start.row, rr->end.row);
          rule.start_col = std::min(rr->start.col, rr->end.col);
          rule.end_row = std::max(rr->start.row, rr->end.row);
          rule.end_col = std::max(rr->start.col, rr->end.col);
          rule.allowed_values = allowed;
          rule.kind = vkind;
          rule.op = vop;
          rule.formula1 = f1;
          rule.formula2 = f2;
          rule.input_title = prompt_title;
          rule.input_prompt = prompt_msg;
          rule.error_title = err_title;
          rule.error_message = err_msg;
          sheet.validations.push_back(std::move(rule));
        }
        if (sp == std::string_view::npos) break;
        sv.remove_prefix(sp + 1);
      }
    }
  }

  if (auto sp = FindChildLocal(root, "sheetProtection")) {
    sheet.protection.enabled = sp.attribute("sheet").as_bool(true);
    if (auto hv = AttrLocal(sp, "hashValue"); hv && !hv->empty()) {
      sheet.protection.password_hash = std::string(*hv);
    } else if (auto pw = AttrLocal(sp, "password"); pw && !pw->empty()) {
      sheet.protection.password_hash = std::string(*pw);
    }
    sheet.protection.allow_sort = !sp.attribute("sort").as_bool(true);
    sheet.protection.allow_filter = !sp.attribute("autoFilter").as_bool(true);
    sheet.protection.allow_select_locked = !sp.attribute("selectLockedCells").as_bool(false);
    sheet.protection.allow_select_unlocked = !sp.attribute("selectUnlockedCells").as_bool(false);
    sheet.protection.allow_format_cells = !sp.attribute("formatCells").as_bool(true);
  }
  if (auto ext_lst = FindChildLocal(root, "extLst")) {
    for (pugi::xml_node ext : ext_lst.children()) {
      if (ext.type() != pugi::node_element || NodeLocalName(ext) != "ext") continue;
      if (auto sgs = FindChildLocal(ext, "sparklineGroups")) {
        for (pugi::xml_node sg_node : sgs.children()) {
          if (sg_node.type() != pugi::node_element || NodeLocalName(sg_node) != "sparklineGroup") continue;
          SparklineKind sk = SparklineKind::Line;
          if (auto tp = AttrLocal(sg_node, "type")) {
            if (*tp == "column") sk = SparklineKind::Column;
            else if (*tp == "stacked") sk = SparklineKind::WinLoss;
          }
          std::string col_rgb = "2563EB";
          std::string neg_rgb = "DC2626";
          if (auto cs = FindChildLocal(sg_node, "colorSeries")) {
            if (const std::string c = ctx.palette.Resolve(cs); !c.empty()) col_rgb = c;
          }
          if (auto cn = FindChildLocal(sg_node, "colorNegative")) {
            if (const std::string c = ctx.palette.Resolve(cn); !c.empty()) neg_rgb = c;
          }
          const bool markers = sg_node.attribute("markers").as_bool(false);
          if (auto spks = FindChildLocal(sg_node, "sparklines")) {
            for (pugi::xml_node spk : spks.children()) {
              if (spk.type() != pugi::node_element || NodeLocalName(spk) != "sparkline") continue;
              std::string f = InnerText(FindChildLocal(spk, "f"));
              const std::string sq = InnerText(FindChildLocal(spk, "sqref"));
              if (const std::size_t bang = f.find('!'); bang != std::string::npos) f = f.substr(bang + 1);
              if (!f.empty() && !sq.empty()) {
                sheet.sparklines.push_back(SparklineGroup{sk, std::move(f), sq, col_rgb, neg_rgb, markers});
              }
            }
          }
        }
      }
      if (auto pts_node = FindChildLocal(ext, "pivotTables")) {
        for (pugi::xml_node ptn : pts_node.children()) {
          if (ptn.type() != pugi::node_element || NodeLocalName(ptn) != "pivotTable") continue;
          PivotTable pt;
          pt.name = std::string(AttrLocal(ptn, "name").value_or(""));
          pt.source_sheet_index = ptn.attribute("sourceSheet").as_uint(0);
          pt.source_range = std::string(AttrLocal(ptn, "sourceRange").value_or(""));
          pt.target_row = ptn.attribute("targetRow").as_uint(1);
          pt.target_col = ptn.attribute("targetCol").as_uint(1);
          pt.show_grand_totals = ptn.attribute("grandTotals").as_bool(true);
          pt.last_row_count = ptn.attribute("lastRows").as_uint(0);
          pt.last_col_count = ptn.attribute("lastCols").as_uint(0);
          for (pugi::xml_node ch : ptn.children()) {
            if (ch.type() != pugi::node_element) continue;
            const std::string_view cn = NodeLocalName(ch);
            if (cn == "rowField") {
              if (auto nm = AttrLocal(ch, "name")) pt.row_fields.emplace_back(*nm);
            } else if (cn == "colField") {
              if (auto nm = AttrLocal(ch, "name")) pt.col_fields.emplace_back(*nm);
            } else if (cn == "valueField") {
              PivotValueField vf;
              vf.field_name = std::string(AttrLocal(ch, "name").value_or(""));
              vf.display_name = std::string(AttrLocal(ch, "displayName").value_or(""));
              const std::string_view ag = AttrLocal(ch, "agg").value_or("sum");
              if (ag == "count") vf.aggregation = PivotAggregation::Count;
              else if (ag == "average") vf.aggregation = PivotAggregation::Average;
              else if (ag == "min") vf.aggregation = PivotAggregation::Min;
              else if (ag == "max") vf.aggregation = PivotAggregation::Max;
              else vf.aggregation = PivotAggregation::Sum;
              if (!vf.field_name.empty()) pt.value_fields.push_back(std::move(vf));
            } else if (cn == "slicerFilter") {
              const std::string fname(AttrLocal(ch, "field").value_or(""));
              if (!fname.empty()) {
                std::vector<std::string> vals;
                for (pugi::xml_node vn : ch.children()) {
                  if (vn.type() == pugi::node_element && NodeLocalName(vn) == "val") {
                    vals.push_back(InnerText(vn));
                  }
                }
                if (!vals.empty()) pt.filter_selections[fname] = std::move(vals);
              }
            }
          }
          if (!pt.source_range.empty() && !pt.value_fields.empty()) {
            sheet.pivot_tables.push_back(std::move(pt));
          }
        }
      }
    }
  }

  // Parse embedded charts linked via <drawing r:id="..."/> -> xl/drawings/drawing*.xml -> xl/charts/chart*.xml
  std::string drawing_path;
  if (auto draw_node = FindChildLocal(root, "drawing")) {
    if (auto rid = AttrRelId(draw_node)) {
      if (auto it = sheet_rels.find(std::string(*rid)); it != sheet_rels.end() && !it->second.is_external) {
        drawing_path = it->second.resolved_target;
      }
    }
  }
  if (drawing_path.empty()) {
    for (const auto& [rid, rel] : sheet_rels) {
      if (!rel.is_external && ToLowerAscii(rel.type).ends_with("/drawing")) {
        drawing_path = rel.resolved_target;
        break;
      }
    }
  }
  if (!drawing_path.empty()) {
    if (auto dxml = ctx.pkg->ReadXmlPart(drawing_path); dxml.Succeeded()) {
      const RelationshipMap drels = ctx.pkg->LoadRelationships(drawing_path);
      auto find_chart_rid = [](auto&& self, pugi::xml_node node) -> std::optional<std::string> {
        if (node.type() == pugi::node_element && NodeLocalName(node) == "chart") {
          if (auto rid = AttrRelId(node)) return std::string(*rid);
        }
        for (pugi::xml_node child : node.children()) {
          if (auto hit = self(self, child)) return hit;
        }
        return std::nullopt;
      };
      auto collect_text_local = [](auto&& self, pugi::xml_node node, std::string_view local, std::string& out) -> void {
        if (node.type() == pugi::node_element && NodeLocalName(node) == local) {
          out += node.text().as_string();
        }
        for (pugi::xml_node child : node.children()) self(self, child, local, out);
      };
      auto parse_u64 = [](std::string_view sv) -> double {
        auto dv = ParseDouble(sv);
        return dv.value_or(0.0);
      };

      for (pugi::xml_node anch : dxml.Value().document_element().children()) {
        if (anch.type() != pugi::node_element) continue;
        const std::string_view aname = NodeLocalName(anch);
        if (aname != "oneCellAnchor" && aname != "twoCellAnchor" && aname != "absoluteAnchor") continue;
        OfficeChart ch;
        if (auto pos = FindChildLocal(anch, "pos")) {
          ch.anchor_x_pt = pos.attribute("x").as_double() / 12700.0;
          ch.anchor_y_pt = pos.attribute("y").as_double() / 12700.0;
        } else if (auto from = FindChildLocal(anch, "from")) {
          const double fc = parse_u64(InnerText(FindChildLocal(from, "col")));
          const double fco = parse_u64(InnerText(FindChildLocal(from, "colOff")));
          const double fr = parse_u64(InnerText(FindChildLocal(from, "row")));
          const double fro = parse_u64(InnerText(FindChildLocal(from, "rowOff")));
          ch.anchor_x_pt = std::max(0.0, ColumnOffsetPx(sheet, fc, 64) * 0.75 + fco / 12700.0);
          ch.anchor_y_pt = std::max(0.0, RowOffsetPt(sheet, fr, 15) + fro / 12700.0);
        }
        if (auto ext = FindChildLocal(anch, "ext")) {
          if (auto cx = AttrLocal(ext, "cx")) {
            const double w = parse_u64(*cx) / 12700.0;
            if (w > 0) ch.width_pt = w;
          }
          if (auto cy = AttrLocal(ext, "cy")) {
            const double h = parse_u64(*cy) / 12700.0;
            if (h > 0) ch.height_pt = h;
          }
        } else if (auto to = FindChildLocal(anch, "to")) {
          const double tc = parse_u64(InnerText(FindChildLocal(to, "col")));
          const double tco = parse_u64(InnerText(FindChildLocal(to, "colOff")));
          const double tr = parse_u64(InnerText(FindChildLocal(to, "row")));
          const double tro = parse_u64(InnerText(FindChildLocal(to, "rowOff")));
          const double w = (ColumnOffsetPx(sheet, tc, 64) * 0.75 + tco / 12700.0) - ch.anchor_x_pt;
          const double h = (RowOffsetPt(sheet, tr, 15) + tro / 12700.0) - ch.anchor_y_pt;
          if (w > 0) ch.width_pt = w;
          if (h > 0) ch.height_pt = h;
        }

        const auto picture = FindChildLocal(anch, "pic");
        const auto shape = FindChildLocal(anch, "sp");
        if (picture || shape) {
          SheetDrawing drawing{.x_pt = ch.anchor_x_pt, .y_pt = ch.anchor_y_pt,
                               .width_pt = ch.width_pt, .height_pt = ch.height_pt};
          if (picture) {
            const auto blip = FindDescendantLocal(picture, "blip");
            auto id = AttrLocal(blip, "embed");
            if (!id) continue;
            const auto rel = drels.find(std::string(*id));
            if (rel == drels.end() || rel->second.is_external || !rel->second.type.ends_with("/image")) continue;
            drawing.text = AttrLocal(FindDescendantLocal(picture, "cNvPr"), "descr").value_or("");
            drawing.image_id = media ? ctx.pkg->FindOrRegisterMedia(*media, rel->second.resolved_target,
                extract_media, drawing.text, ch.width_pt, ch.height_pt) : rel->second.resolved_target;
          } else {
            collect_text_local(collect_text_local, shape, "t", drawing.text);
            auto fill = FindChildLocal(FindChildLocal(shape, "spPr"), "solidFill");
            drawing.fill_rgb = AttrLocal(FindChildLocal(fill, "srgbClr"), "val").value_or("");
          }
          sheet.drawings.push_back(std::move(drawing));
          continue;
        }
        auto crid = find_chart_rid(find_chart_rid, anch);
        if (!crid) continue;
        auto rel_it = drels.find(*crid);
        if (rel_it == drels.end() || rel_it->second.is_external) continue;
        auto cxml = ctx.pkg->ReadXmlPart(rel_it->second.resolved_target);
        if (!cxml.Succeeded()) continue;

        pugi::xml_node croot = FindChildLocal(cxml.Value().document_element(), "chart");
        if (!croot) continue;
        if (auto title_node = FindChildLocal(croot, "title")) {
          std::string t;
          collect_text_local(collect_text_local, title_node, "t", t);
          if (t.empty()) collect_text_local(collect_text_local, title_node, "v", t);
          ch.title = std::move(t);
        }
        ch.show_legend = static_cast<bool>(FindChildLocal(croot, "legend"));

        pugi::xml_node plot = FindChildLocal(croot, "plotArea");
        if (!plot) continue;

        std::unordered_set<std::string> secondary_val_ax_ids;
        std::size_t val_ax_seen = 0;
        for (pugi::xml_node child : plot.children()) {
          if (child.type() != pugi::node_element || NodeLocalName(child) != "valAx") continue;
          const std::string ax_id = std::string(AttrLocal(FindChildLocal(child, "axId"), "val").value_or(""));
          const std::string_view ax_pos = AttrLocal(FindChildLocal(child, "axPos"), "val").value_or("");
          const bool is_sec = (ax_pos == "r" || ax_pos == "t" || val_ax_seen > 0);
          std::string ax_title;
          if (auto tn = FindChildLocal(child, "title")) {
            collect_text_local(collect_text_local, tn, "t", ax_title);
            if (ax_title.empty()) collect_text_local(collect_text_local, tn, "v", ax_title);
          }
          if (is_sec) {
            if (!ax_id.empty()) secondary_val_ax_ids.insert(ax_id);
            if (!ax_title.empty() && ch.secondary_axis_title.empty()) ch.secondary_axis_title = std::move(ax_title);
          } else {
            if (!ax_title.empty() && ch.primary_axis_title.empty()) ch.primary_axis_title = std::move(ax_title);
          }
          ++val_ax_seen;
        }

        struct PlotChartNode {
          ChartKind kind = ChartKind::Bar;
          pugi::xml_node node;
          bool secondary = false;
        };
        std::vector<PlotChartNode> plot_nodes;
        for (pugi::xml_node child : plot.children()) {
          if (child.type() != pugi::node_element) continue;
          const std::string_view cn = NodeLocalName(child);
          std::optional<ChartKind> ck;
          if (cn == "doughnutChart") ck = ChartKind::Doughnut;
          else if (cn == "pieChart" || cn == "pie3DChart") ck = ChartKind::Pie;
          else if (cn == "radarChart") ck = ChartKind::Radar;
          else if (cn == "areaChart" || cn == "area3DChart") ck = ChartKind::Area;
          else if (cn == "scatterChart" || cn == "bubbleChart") ck = ChartKind::Scatter;
          else if (cn == "lineChart" || cn == "line3DChart") ck = ChartKind::Line;
          else if (cn == "barChart" || cn == "bar3DChart") ck = ChartKind::Bar;
          if (!ck) continue;
          bool is_sec = false;
          for (pugi::xml_node axref : child.children()) {
            if (axref.type() == pugi::node_element && NodeLocalName(axref) == "axId") {
              const auto aid = AttrLocal(axref, "val");
              if (aid && secondary_val_ax_ids.contains(std::string(*aid))) is_sec = true;
            }
          }
          plot_nodes.push_back(PlotChartNode{*ck, child, is_sec});
        }
        if (plot_nodes.empty()) continue;

        const ChartKind primary_kind = plot_nodes.front().kind;
        ch.kind = primary_kind;
        bool mixed_kinds = false;
        for (const auto& pn : plot_nodes) {
          if (pn.kind != primary_kind) mixed_kinds = true;
        }
        if (auto bd = FindChildLocal(plot_nodes.front().node, "barDir")) {
          ch.horizontal_bars = (AttrLocal(bd, "val").value_or("col") == "bar");
        }
        if (auto gr = FindChildLocal(plot_nodes.front().node, "grouping")) {
          const auto gv = AttrLocal(gr, "val").value_or("");
          ch.stacked = (gv == "stacked" || gv == "percentStacked");
          ch.percent_stacked = (gv == "percentStacked");
        }

        std::size_t ser_i = 0;
        for (const auto& pn : plot_nodes) {
          if (auto dlbls = FindChildLocal(pn.node, "dLbls")) {
            if (auto sv = FindChildLocal(dlbls, "showVal")) {
              auto val = AttrLocal(sv, "val").value_or("1");
              if (val != "0" && val != "false") ch.show_data_labels = true;
            }
          }
          for (pugi::xml_node ser : pn.node.children()) {
            if (ser.type() != pugi::node_element || NodeLocalName(ser) != "ser") continue;
            if (FindChildLocal(ser, "trendline")) ch.show_trendline = true;
            std::string sname;
            if (auto tx = FindChildLocal(ser, "tx")) {
              collect_text_local(collect_text_local, tx, "v", sname);
            }
            std::string srgb;
            if (auto sp = FindChildLocal(ser, "spPr")) {
              if (auto sf = FindChildLocal(sp, "solidFill")) {
                if (auto clr = FindChildLocal(sf, "srgbClr")) {
                  if (auto v = AttrLocal(clr, "val")) srgb = std::string(*v);
                }
              }
            }
            if (ser_i == 0) {
              pugi::xml_node cat = FindChildLocal(ser, "cat");
              if (!cat) cat = FindChildLocal(ser, "xVal");
              if (cat) {
                pugi::xml_node str_ref = FindChildLocal(cat, "strRef");
                if (str_ref) {
                  if (auto f = FindChildLocal(str_ref, "f")) ch.source_range = InnerText(f);
                }
                pugi::xml_node cache = str_ref ? FindChildLocal(str_ref, "strCache") : FindChildLocal(cat, "strLit");
                if (auto multi = FindChildLocal(cat, "multiLvlStrRef")) {
                  ch.source_range = InnerText(FindChildLocal(multi, "f"));
                  cache = FindDescendantLocal(multi, "lvl");
                }
                if (!cache) {
                  if (auto nr = FindChildLocal(cat, "numRef")) cache = FindChildLocal(nr, "numCache");
                  else cache = FindChildLocal(cat, "numLit");
                }
                if (cache) {
                  for (pugi::xml_node pt : cache.children()) {
                    if (pt.type() == pugi::node_element && NodeLocalName(pt) == "pt") {
                      if (auto v = FindChildLocal(pt, "v")) ch.categories.push_back(InnerText(v));
                    }
                  }
                }
              }
            }
            std::vector<double> vals;
            pugi::xml_node val = FindChildLocal(ser, "val");
            if (!val) val = FindChildLocal(ser, "yVal");
            if (val) {
              ch.series_ranges.push_back(InnerText(FindDescendantLocal(val, "f")));
              pugi::xml_node cache = FindChildLocal(val, "numLit");
              if (!cache) {
                if (auto nr = FindChildLocal(val, "numRef")) cache = FindChildLocal(nr, "numCache");
              }
              if (cache) {
                for (pugi::xml_node pt : cache.children()) {
                  if (pt.type() == pugi::node_element && NodeLocalName(pt) == "pt") {
                    if (auto v = FindChildLocal(pt, "v")) {
                      vals.push_back(ParseDouble(InnerText(v)).value_or(0.0));
                    }
                  }
                }
              }
            }
            if (ser_i == 0) {
              ch.series_name = std::move(sname);
              ch.accent_rgb = std::move(srgb);
              ch.values = std::move(vals);
            } else if (!vals.empty()) {
              std::optional<ChartKind> ov;
              if (mixed_kinds || pn.kind != primary_kind) ov = pn.kind;
              ch.extra_series.push_back(ChartSeries{
                  .name = std::move(sname),
                  .values = std::move(vals),
                  .color_rgb = std::move(srgb),
                  .kind_override = ov,
                  .secondary_axis = pn.secondary,
              });
            }
            ++ser_i;
          }
        }
        if (mixed_kinds) ch.kind = ChartKind::Combo;
        if (std::all_of(ch.series_ranges.begin(), ch.series_ranges.end(), [](const auto& ref) { return ref.empty(); })) {
          ch.series_ranges.clear();
        }
        if (!ch.values.empty() || !ch.series_ranges.empty()) sheet.charts.push_back(std::move(ch));
      }
    }
  }
  return OfficeResult<Worksheet>::Success(std::move(sheet));
}

} // namespace

OfficeResult<void> ParseXlsxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc) {
  // Borrow non-owning shared_ptr for synchronous parse
  auto shared_pkg = std::shared_ptr<PackageImpl>(const_cast<PackageImpl*>(&pkg), [](PackageImpl*) {});
  auto ctx_res = LoadXlsxContext(std::move(shared_pkg));
  if (!ctx_res.Succeeded()) return OfficeResult<void>::Failure(std::move(ctx_res.Error()));

  const auto& ctx = *ctx_res.Value();
  Workbook& wb = *doc.AsWorkbook();
  wb.date_system_1904 = ctx.date_system_1904;
  wb.shared_string_count = ctx.shared_strings.size();
  wb.fonts_used = ctx.styles.fonts_used;
  wb.defined_names = ctx.defined_names;

  SheetReadOptions sopt;
  sopt.evaluate_number_formats = options.evaluate_number_formats;
  sopt.include_hidden_rows = options.include_hidden_content;

  for (std::size_t i = 0; i < ctx.sheets.size(); ++i) {
    if (ctx.sheets[i].visibility != SheetVisibility::Visible && !options.include_hidden_content) {
      continue;
    }
    auto ws = ReadWorksheetSlice(ctx, i, sopt, options.max_cells, options.include_comments,
                                 &doc.Media(), options.extract_media_bytes);
    if (!ws.Succeeded()) return OfficeResult<void>::Failure(std::move(ws.Error()));
    wb.sheets.push_back(std::move(ws.Value()));
  }
  return OfficeResult<void>::Success();
}

} // namespace huxerui::office::internal

namespace huxerui::office {

struct WorkbookReader::Impl {
  std::shared_ptr<internal::XlsxSharedContext> ctx;
};

WorkbookReader::WorkbookReader(std::shared_ptr<Impl> impl) : impl_(std::move(impl)) {}
WorkbookReader::WorkbookReader(WorkbookReader&&) noexcept = default;
WorkbookReader& WorkbookReader::operator=(WorkbookReader&&) noexcept = default;
WorkbookReader::~WorkbookReader() = default;

std::vector<SheetSummary> WorkbookReader::Sheets() const {
  return impl_->ctx->sheets;
}

std::vector<OfficeComment> WorkbookReader::ReadComments(const SheetSummary& sheet) const {
  const auto& pkg = *impl_->ctx->pkg;
  return internal::OrderedComments(internal::SheetCommentMap(*impl_->ctx, pkg.LoadRelationships(sheet.part_path), sheet.name));
}

OfficeResult<Worksheet> WorkbookReader::ReadSheet(std::size_t sheet_index,
                                                  SheetReadOptions options) const {
  return internal::ReadWorksheetSlice(*impl_->ctx, sheet_index, options, 2'000'000, true);
}

OfficeResult<void> WorkbookReader::StreamRows(std::size_t sheet_index,
                                              std::function<bool(const SheetRow&)> on_row,
                                              bool evaluate_number_formats) const {
  return internal::StreamWorksheetRowsImpl(*impl_->ctx, sheet_index, evaluate_number_formats, on_row);
}

OfficeResult<WorkbookReader> OfficePackage::OpenWorkbookReader() const {
  if (impl_->Format() != DocumentFormat::Xlsx) {
    return OfficeResult<WorkbookReader>::Failure(
        {OfficeErrorCode::UnsupportedFormat, "Package is not an XLSX workbook", {}, std::nullopt});
  }
  auto ctx = internal::LoadXlsxContext(impl_);
  if (!ctx.Succeeded()) return OfficeResult<WorkbookReader>::Failure(std::move(ctx.Error()));
  auto impl = std::make_shared<WorkbookReader::Impl>();
  impl->ctx = std::move(ctx.Value());
  return OfficeResult<WorkbookReader>::Success(WorkbookReader(std::move(impl)));
}

} // namespace huxerui::office
