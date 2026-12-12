#include "internal/format_parsers.h"

#include "internal/number_format.h"

#include <algorithm>
#include <charconv>
#include <cstdlib>
#include <unordered_map>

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

std::string ExtractSharedString(pugi::xml_node si) {
  std::string out;
  for (pugi::xml_node c : si.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ln == "t") out.append(InnerText(c));
    else if (ln == "r") {
      if (auto t = FindChildLocal(c, "t")) out.append(InnerText(t));
    }
  }
  return out;
}

bool IsExcelErrorLiteral(std::string_view v) noexcept {
  return !v.empty() && v.front() == '#' &&
         (v == "#DIV/0!" || v == "#N/A" || v == "#NAME?" || v == "#NULL!" || v == "#NUM!" ||
          v == "#REF!" || v == "#VALUE!" || v == "#SPILL!" || v == "#CALC!");
}

struct XlsxStyleTable {
  std::unordered_map<std::uint32_t, std::string> custom_num_fmts;
  std::vector<std::uint32_t> xf_num_fmt_ids;
  std::vector<std::string> fonts_used;
};

struct XlsxSharedContext {
  std::shared_ptr<PackageState> pkg;
  bool date_system_1904 = false;
  std::vector<std::string> shared_strings;
  XlsxStyleTable styles;
  std::vector<SheetSummary> sheets;
  std::vector<DefinedName> defined_names;
};

OfficeResult<std::shared_ptr<XlsxSharedContext>> LoadXlsxContext(std::shared_ptr<PackageState> pkg) {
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
    const std::string lt = ZipStore::ToLowerAscii(rel.type);
    if (lt.ends_with("/sharedstrings")) sst_path = rel.resolved_target;
    else if (lt.ends_with("/styles")) styles_path = rel.resolved_target;
  }

  // Load sharedStrings.xml (streaming chunked if huge, or pugixml DOM)
  if (const ZipEntryMeta* sst_entry =
          ctx->pkg->Store().FindEntry(sst_path, ctx->pkg->Options().wps_compatibility_mode)) {
    if (auto xml = ctx->pkg->ReadXmlPart(sst_path); xml.Succeeded()) {
      for (pugi::xml_node si : xml.Value().document_element().children()) {
        if (si.type() == pugi::node_element && NodeLocalName(si) == "si") {
          ctx->shared_strings.push_back(ExtractSharedString(si));
        }
      }
    }
    (void)sst_entry;
  }

  // Load styles.xml
  if (ctx->pkg->Store().FindEntry(styles_path, ctx->pkg->Options().wps_compatibility_mode)) {
    if (auto xml = ctx->pkg->ReadXmlPart(styles_path); xml.Succeeded()) {
      pugi::xml_node sroot = xml.Value().document_element();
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
          if (auto nm = FindChildLocal(f, "name")) {
            if (auto v = AttrLocal(nm, "val")) AddUnique(ctx->styles.fonts_used, *v);
          }
        }
      }
      if (auto xfs = FindChildLocal(sroot, "cellXfs")) {
        for (pugi::xml_node xf : xfs.children()) {
          if (xf.type() != pugi::node_element || NodeLocalName(xf) != "xf") continue;
          std::uint32_t fmt_id = 0;
          if (auto id_s = AttrLocal(xf, "numFmtId")) {
            if (auto id = ParseU32(*id_s)) fmt_id = *id;
          }
          ctx->styles.xf_num_fmt_ids.push_back(fmt_id);
        }
      }
    }
  }

  if (auto names = FindChildLocal(root, "definedNames")) {
    for (pugi::xml_node dn : names.children()) {
      if (dn.type() != pugi::node_element || NodeLocalName(dn) != "definedName") continue;
      if (auto nm = AttrLocal(dn, "name")) {
        DefinedName item;
        item.name = std::string(*nm);
        item.formula = InnerText(dn);
        if (auto lid = AttrLocal(dn, "localSheetId")) item.local_sheet_id = ParseU32(*lid);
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

SheetRow ParseRowNode(const XlsxSharedContext& ctx,
                      pugi::xml_node rnode,
                      std::uint32_t& implicit_row,
                      bool evaluate_number_formats,
                      const std::unordered_map<std::string, std::string>* hyperlinks,
                      const std::unordered_map<std::string, OfficeComment>* comments) {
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

  std::uint32_t implicit_col = 0;
  for (pugi::xml_node cnode : rnode.children()) {
    if (cnode.type() != pugi::node_element || NodeLocalName(cnode) != "c") continue;

    OfficeCell cell;
    if (auto ref_attr = AttrLocal(cnode, "r")) {
      cell.ref = std::string(*ref_attr);
      if (auto rc = CellAddress::Parse(*ref_attr)) {
        cell.row = rc->first;
        cell.col = rc->second;
        implicit_col = cell.col;
      }
    }
    if (cell.row == 0 || cell.col == 0) {
      cell.row = row.row_index;
      cell.col = ++implicit_col;
      cell.ref = CellAddress::Format(cell.row, cell.col);
    }

    std::uint32_t num_fmt_id = 0;
    if (auto s_attr = AttrLocal(cnode, "s")) {
      if (auto s_idx = ParseU32(*s_attr)) {
        cell.style_index = *s_idx;
        if (*s_idx < ctx.styles.xf_num_fmt_ids.size()) {
          num_fmt_id = ctx.styles.xf_num_fmt_ids[*s_idx];
          if (auto it = ctx.styles.custom_num_fmts.find(num_fmt_id);
              it != ctx.styles.custom_num_fmts.end()) {
            cell.number_format = it->second;
          } else {
            cell.number_format = BuiltInNumberFormat(num_fmt_id);
          }
        }
      }
    }

    pugi::xml_node f_node = FindChildLocal(cnode, "f");
    pugi::xml_node v_node = FindChildLocal(cnode, "v");
    pugi::xml_node is_node = FindChildLocal(cnode, "is");
    const std::string_view t_attr = AttrLocal(cnode, "t").value_or("");

    if (f_node) {
      cell.formula = InnerText(f_node);
      cell.has_cached_value = static_cast<bool>(v_node) && !InnerText(v_node).empty();
    }

    if (t_attr == "s") {
      cell.type = CellValueType::String;
      if (v_node) {
        if (auto idx = ParseU32(InnerText(v_node)); idx && *idx < ctx.shared_strings.size()) {
          cell.raw_value = ctx.shared_strings[*idx];
          cell.formatted_value = cell.raw_value;
        }
      }
    } else if (t_attr == "inlineStr") {
      cell.type = CellValueType::String;
      if (is_node) {
        cell.raw_value = ExtractSharedString(is_node);
        cell.formatted_value = cell.raw_value;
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
  return row;
}

// Constant-memory streaming <row ...>...</row> XML scanner over chunked miniz inflate!
OfficeResult<void> StreamWorksheetRowsImpl(const XlsxSharedContext& ctx,
                                           std::size_t sheet_index,
                                           bool evaluate_number_formats,
                                           const std::function<bool(const SheetRow&)>& on_row) {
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
  bool keep_going = true;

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
    while (keep_going) {
      const std::size_t start = find_row_open(buf, cursor);
      if (start == std::string_view::npos) {
        // Retain only the last 32 bytes in case "<x:row" straddles chunk boundary
        if (buf.size() > 32) {
          buf.erase(0, buf.size() - 32);
        }
        return true;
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

      pugi::xml_document row_doc;
      if (row_doc.load_buffer(buf.data() + start, end_pos - start,
                              pugi::parse_default | pugi::parse_ws_pcdata_single)) {
        SheetRow row = ParseRowNode(ctx, row_doc.document_element(), implicit_row,
                                    evaluate_number_formats, nullptr, nullptr);
        if (!row.cells.empty()) {
          keep_going = on_row(row);
        }
      }
      cursor = end_pos;
    }
    return keep_going;
  });

  return stream_res;
}

std::unordered_map<std::string, OfficeComment> LoadSheetComments(const PackageState& pkg,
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
      if (auto txt = FindChildLocal(c, "text")) cm.text = ExtractSharedString(txt);
      map[std::string(*ref)] = std::move(cm);
    }
  }
  return map;
}

OfficeResult<Worksheet> ReadWorksheetSlice(const XlsxSharedContext& ctx,
                                           std::size_t sheet_index,
                                           const SheetReadOptions& opts,
                                           std::size_t max_cells,
                                           bool include_comments) {
  if (sheet_index >= ctx.sheets.size()) {
    return OfficeResult<Worksheet>::Failure(
        {OfficeErrorCode::InvalidArgument, "Sheet index out of range", {}, std::nullopt});
  }
  const auto& sum = ctx.sheets[sheet_index];
  Worksheet sheet;
  sheet.name = sum.name;
  sheet.sheet_id = sum.sheet_id;
  sheet.visibility = sum.visibility;

  const ZipEntryMeta* entry =
      ctx.pkg->Store().FindEntry(sum.part_path, ctx.pkg->Options().wps_compatibility_mode);
  if (!entry) {
    return OfficeResult<Worksheet>::Success(std::move(sheet));
  }

  // Huge-sheet fast path: if uncompressed sheet XML > 16 MiB or bounded slice requested, use streaming!
  if (entry->uncompressed_size > (16ull << 20) || opts.max_rows > 0 || opts.start_row > 1) {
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
      return true;
    });
    if (!sres.Succeeded()) return OfficeResult<Worksheet>::Failure(std::move(sres.Error()));
    return OfficeResult<Worksheet>::Success(std::move(sheet));
  }

  // Standard DOM path (also captures frozen panes, autoFilter, mergeCells, hyperlinks, comments)
  auto sheet_xml = ctx.pkg->ReadXmlPart(sum.part_path);
  if (!sheet_xml.Succeeded()) {
    return OfficeResult<Worksheet>::Failure(std::move(sheet_xml.Error()));
  }
  pugi::xml_node root = sheet_xml.Value().document_element();
  const RelationshipMap sheet_rels = ctx.pkg->LoadRelationships(sum.part_path);

  std::unordered_map<std::string, OfficeComment> comment_map;
  if (include_comments) {
    for (const auto& [rid, rel] : sheet_rels) {
      if (!rel.is_external && ZipStore::ToLowerAscii(rel.type).ends_with("/comments")) {
        comment_map = LoadSheetComments(*ctx.pkg, rel.resolved_target, sheet.name);
        for (const auto& [k, v] : comment_map) sheet.comments.push_back(v);
        break;
      }
    }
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

  if (auto views = FindChildLocal(root, "sheetViews")) {
    if (auto sv = FindChildLocal(views, "sheetView")) {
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
          mr.start_row = a->first;
          mr.start_col = a->second;
          mr.end_row = b->first;
          mr.end_col = b->second;
        }
      }
      sheet.merged_ranges.push_back(std::move(mr));
    }
  }

  if (auto data = FindChildLocal(root, "sheetData")) {
    std::uint32_t implicit_row = 0;
    std::size_t cell_count = 0;
    for (pugi::xml_node rnode : data.children()) {
      if (rnode.type() != pugi::node_element || NodeLocalName(rnode) != "row") continue;
      SheetRow row = ParseRowNode(ctx, rnode, implicit_row, opts.evaluate_number_formats,
                                  &hyperlink_map, &comment_map);
      if (row.hidden && !opts.include_hidden_rows) continue;
      if (row.cells.empty()) continue;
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
  return OfficeResult<Worksheet>::Success(std::move(sheet));
}

} // namespace

OfficeResult<void> ParseXlsxPackage(const PackageState& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc) {
  // Borrow non-owning shared_ptr for synchronous parse
  auto shared_pkg = std::shared_ptr<PackageState>(const_cast<PackageState*>(&pkg), [](PackageState*) {});
  auto ctx_res = LoadXlsxContext(std::move(shared_pkg));
  if (!ctx_res.Succeeded()) return OfficeResult<void>::Failure(std::move(ctx_res.Error()));

  const auto& ctx = *ctx_res.Value();
  Workbook& wb = doc.EnsureWorkbook();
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
    auto ws = ReadWorksheetSlice(ctx, i, sopt, options.max_cells, options.include_comments);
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
  if (state_->Format() != DocumentFormat::Xlsx) {
    return OfficeResult<WorkbookReader>::Failure(
        {OfficeErrorCode::UnsupportedFormat, "Package is not an XLSX workbook", {}, std::nullopt});
  }
  auto ctx = internal::LoadXlsxContext(state_);
  if (!ctx.Succeeded()) return OfficeResult<WorkbookReader>::Failure(std::move(ctx.Error()));
  auto impl = std::make_shared<WorkbookReader::Impl>();
  impl->ctx = std::move(ctx.Value());
  return OfficeResult<WorkbookReader>::Success(WorkbookReader(std::move(impl)));
}

} // namespace huxerui::office
