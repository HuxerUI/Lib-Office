#include "internal/format_parsers.h"
#include "internal/comment_threads.h"
#include "internal/text_util.h"
#include "internal/word_fields.h"

#include <algorithm>
#include <array>
#include <charconv>
#include <cmath>
#include <unordered_map>
#include <unordered_set>

namespace huxerui::office::internal {

namespace {

constexpr double kTwipsPerPoint = 20.0;
constexpr double kEmuPerPoint = 12700.0;

std::optional<int> ParseInt(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t')) s.remove_prefix(1);
  if (s.empty()) return std::nullopt;
  int v = 0;
  const auto res = std::from_chars(s.data(), s.data() + s.size(), v);
  if (res.ec == std::errc{}) return v;
  return std::nullopt;
}

std::optional<std::int64_t> ParseI64(std::string_view s) {
  while (!s.empty() && (s.front() == ' ' || s.front() == '\t')) s.remove_prefix(1);
  if (s.empty()) return std::nullopt;
  std::int64_t v = 0;
  const auto res = std::from_chars(s.data(), s.data() + s.size(), v);
  if (res.ec == std::errc{}) return v;
  return std::nullopt;
}

bool IsOnOffTrue(pugi::xml_node node) noexcept {
  if (!node) return false;
  auto val = AttrLocal(node, "val");
  if (!val) return true;
  return *val != "0" && *val != "false" && *val != "off" && *val != "none";
}

void AddUnique(std::vector<std::string>& vec, std::string_view val) {
  if (val.empty()) return;
  if (std::find(vec.begin(), vec.end(), val) == vec.end()) {
    vec.emplace_back(val);
  }
}

bool IsMonospaceFont(std::string_view font) {
  const std::string low = ToLowerAscii(font);
  return low.find("mono") != std::string::npos || low.find("consolas") != std::string::npos ||
         low.find("courier") != std::string::npos || low.find("menlo") != std::string::npos ||
         low.find("fira code") != std::string::npos || low.find("jetbrains") != std::string::npos;
}

struct StyleDef {
  std::string name;
  std::string based_on;
  pugi::xml_node node;
};

struct NumLevelDef {
  std::string fmt;
  std::string lvl_text;
  std::uint32_t start = 1;
  bool is_ordered = false;
};

struct DocxCtx {
  const PackageImpl& pkg;
  const ParseOptions& opts;
  WordDocument* word = nullptr;
  std::vector<MediaAsset>* media = nullptr;
  RelationshipMap rels;
  std::unordered_map<std::string, StyleDef> styles;
  std::unordered_map<std::string, std::unordered_map<std::uint32_t, NumLevelDef>> numbering;
  std::size_t cell_counter = 0;
  std::size_t block_counter = 0;
  std::vector<std::pair<std::string, std::pair<bool, std::string>>> hf_refs;
  std::unordered_map<std::string, std::size_t> comment_blocks;
  std::unordered_map<std::string, std::size_t> footnote_blocks;
  std::unordered_map<std::string, std::size_t> endnote_blocks;
  ListCounterTracker list_tracker;

  pugi::xml_document style_sheet;
  pugi::xml_node paragraph_defaults;
  pugi::xml_node run_defaults;
  std::string default_paragraph_style;
  std::string default_character_style;
  bool running_text = false;

  void RecordCommentAnchor(pugi::xml_node node) {
    if (!word || !opts.include_comments) return;
    if (auto id = AttrLocal(node, "id")) comment_blocks.try_emplace(std::string(*id), block_counter);
  }

  void RecordNoteAnchor(const std::string& id, bool is_endnote) {
    if (!word || !opts.include_footnotes || id.empty()) return;
    if (is_endnote) endnote_blocks.try_emplace(id, block_counter);
    else footnote_blocks.try_emplace(id, block_counter);
  }
};

std::uint32_t DetectHeadingLevel(std::string_view style_id, std::string_view style_name) {
  auto check = [](std::string_view s) -> std::uint32_t {
    const std::string low = ToLowerAscii(s);
    if (low.starts_with("heading")) {
      std::string_view rest = std::string_view(low).substr(7);
      while (!rest.empty() && (rest.front() == ' ' || rest.front() == '_' || rest.front() == '-')) {
        rest.remove_prefix(1);
      }
      if (!rest.empty() && rest.front() >= '1' && rest.front() <= '6') {
        return static_cast<std::uint32_t>(rest.front() - '0');
      }
    }
    if (s.starts_with("标题")) {
      std::string_view rest = s.substr(6);
      while (!rest.empty() && rest.front() == ' ') rest.remove_prefix(1);
      if (!rest.empty() && rest.front() >= '1' && rest.front() <= '6') {
        return static_cast<std::uint32_t>(rest.front() - '0');
      }
    }
    if (low == "title") return 1;
    return 0;
  };
  if (auto lv = check(style_name); lv > 0) return lv;
  return check(style_id);
}

void LoadStyles(DocxCtx& ctx, const std::string& path) {
  if (!ctx.pkg.Store().FindEntry(path, ctx.pkg.Options().wps_compatibility_mode)) return;
  auto xml = ctx.pkg.ReadXmlPart(path);
  if (!xml.Succeeded()) return;
  ctx.style_sheet = std::move(xml.Value());
  const auto root = ctx.style_sheet.document_element();
  const auto defaults = FindChildLocal(root, "docDefaults");
  ctx.paragraph_defaults = FindChildLocal(FindChildLocal(defaults, "pPrDefault"), "pPr");
  ctx.run_defaults = FindChildLocal(FindChildLocal(defaults, "rPrDefault"), "rPr");
  for (const auto child : root.children()) {
    if (NodeLocalName(child) != "style") continue;
    const auto id = AttrLocal(child, "styleId");
    if (!id || id->empty()) continue;
    StyleDef& def = ctx.styles[std::string(*id)];
    def.node = child;
    def.name = AttrLocal(FindChildLocal(child, "name"), "val").value_or("");
    def.based_on = AttrLocal(FindChildLocal(child, "basedOn"), "val").value_or("");
    const auto flag = AttrLocal(child, "default").value_or("0");
    if (flag == "1" || flag == "true" || flag == "on") {
      const auto type = AttrLocal(child, "type");
      if (type == "paragraph") ctx.default_paragraph_style = *id;
      if (type == "character") ctx.default_character_style = *id;
    }
    if (ctx.word && AttrLocal(child, "type").value_or("paragraph") == "paragraph") {
      WordStyleDef ws;
      ws.style_id = std::string(*id);
      ws.name = def.name.empty() ? ws.style_id : def.name;
      if (auto rpr = FindChildLocal(child, "rPr")) {
        if (auto rfonts = FindChildLocal(rpr, "rFonts")) {
          if (auto f = AttrLocal(rfonts, "ascii"); f && !f->empty()) ws.font_family = std::string(*f);
          else if (auto fe = AttrLocal(rfonts, "eastAsia"); fe && !fe->empty()) ws.font_family = std::string(*fe);
        }
        if (auto sz = FindChildLocal(rpr, "sz")) {
          if (auto n = ParseInt(AttrLocal(sz, "val").value_or("")); n && *n > 0) ws.font_size_pt = *n / 2.0;
        }
        if (auto b = FindChildLocal(rpr, "b")) ws.bold = IsOnOffTrue(b);
        if (auto it = FindChildLocal(rpr, "i")) ws.italic = IsOnOffTrue(it);
        if (auto col = FindChildLocal(rpr, "color")) {
          if (auto cv = AttrLocal(col, "val"); cv && *cv != "auto" && cv->size() == 6) ws.color_rgb = std::string(*cv);
        }
      }
      if (auto ppr = FindChildLocal(child, "pPr")) {
        if (auto jc = FindChildLocal(ppr, "jc")) {
          const std::string_view jv = AttrLocal(jc, "val").value_or("");
          if (jv == "center") ws.align = ParagraphAlign::Center;
          else if (jv == "right" || jv == "end") ws.align = ParagraphAlign::Right;
          else if (jv == "both" || jv == "distribute") ws.align = ParagraphAlign::Justify;
          else if (jv == "left" || jv == "start") ws.align = ParagraphAlign::Left;
        }
        if (auto sp = FindChildLocal(ppr, "spacing")) {
          if (auto sb = ParseInt(AttrLocal(sp, "before").value_or(""))) ws.space_before_pt = *sb / 20.0;
          if (auto sa = ParseInt(AttrLocal(sp, "after").value_or(""))) ws.space_after_pt = *sa / 20.0;
          if (auto ln = ParseInt(AttrLocal(sp, "line").value_or("")); ln && *ln > 0) ws.line_spacing = *ln / 240.0;
        }
      }
      ctx.word->styles.push_back(std::move(ws));
    }
  }
}

template <class Apply>
void ApplyStyleChain(const DocxCtx& ctx, const std::string& style, Apply apply) {
  // Bound malformed or cyclic basedOn chains without retaining copies of the XML.
  std::array<const StyleDef*, 64> chain;
  auto end = chain.begin();
  const auto* id = &style;
  while (!id->empty() && end != chain.end()) {
    const auto it = ctx.styles.find(*id);
    if (it == ctx.styles.end() || std::find(chain.begin(), end, &it->second) != end) break;
    *end++ = &it->second;
    id = &it->second.based_on;
  }
  while (end != chain.begin()) apply(**--end);
}

void LoadNumbering(DocxCtx& ctx, const std::string& path) {
  if (!ctx.pkg.Store().FindEntry(path, ctx.pkg.Options().wps_compatibility_mode)) return;
  auto xml = ctx.pkg.ReadXmlPart(path);
  if (!xml.Succeeded()) return;

  std::unordered_map<std::string, std::unordered_map<std::uint32_t, NumLevelDef>> abstracts;
  for (pugi::xml_node child : xml.Value().document_element().children()) {
    if (child.type() != pugi::node_element || NodeLocalName(child) != "abstractNum") continue;
    auto aid = AttrLocal(child, "abstractNumId");
    if (!aid) continue;
    auto& lvls = abstracts[std::string(*aid)];
    for (pugi::xml_node sub : child.children()) {
      if (sub.type() != pugi::node_element || NodeLocalName(sub) != "lvl") continue;
      std::uint32_t lv_idx = 0;
      if (auto ilvl = AttrLocal(sub, "ilvl")) {
        if (auto n = ParseInt(*ilvl); n && *n >= 0) lv_idx = static_cast<std::uint32_t>(*n);
      }
      NumLevelDef def;
      if (auto nf = FindChildLocal(sub, "numFmt")) {
        if (auto v = AttrLocal(nf, "val")) def.fmt = std::string(*v);
      }
      if (auto lt = FindChildLocal(sub, "lvlText")) {
        if (auto v = AttrLocal(lt, "val")) def.lvl_text = std::string(*v);
      }
      if (auto st = FindChildLocal(sub, "start")) {
        if (auto v = AttrLocal(st, "val")) {
          if (auto n = ParseInt(*v); n && *n >= 1) def.start = static_cast<std::uint32_t>(*n);
        }
      }
      def.is_ordered = (!def.fmt.empty() && def.fmt != "bullet" && def.fmt != "none");
      lvls[lv_idx] = std::move(def);
    }
  }
  for (pugi::xml_node child : xml.Value().document_element().children()) {
    if (child.type() != pugi::node_element || NodeLocalName(child) != "num") continue;
    auto nid = AttrLocal(child, "numId");
    if (!nid) continue;
    if (auto aref = FindChildLocal(child, "abstractNumId")) {
      if (auto aid = AttrLocal(aref, "val")) {
        if (auto it = abstracts.find(std::string(*aid)); it != abstracts.end()) {
          auto copy = it->second;
          for (pugi::xml_node ov : child.children()) {
            if (ov.type() != pugi::node_element || NodeLocalName(ov) != "lvlOverride") continue;
            if (auto il = AttrLocal(ov, "ilvl")) {
              if (auto lv = ParseInt(*il); lv && *lv >= 0) {
                if (auto so = FindChildLocal(ov, "startOverride")) {
                  if (auto sv = AttrLocal(so, "val")) {
                    if (auto n = ParseInt(*sv); n && *n >= 1) {
                      copy[static_cast<std::uint32_t>(*lv)].start = static_cast<std::uint32_t>(*n);
                    }
                  }
                }
              }
            }
          }
          ctx.numbering[std::string(*nid)] = std::move(copy);
        }
      }
    }
  }
}

std::string ExtractOmmlMath(pugi::xml_node node) {
  const std::string_view ln = NodeLocalName(node);
  if (ln == "t") return InnerText(node);
  if (ln == "f") {
    std::string num, den;
    if (auto n = FindChildLocal(node, "num")) num = ExtractOmmlMath(n);
    if (auto d = FindChildLocal(node, "den")) den = ExtractOmmlMath(d);
    return "(" + num + ")/(" + den + ")";
  }
  auto simple_script = [](const std::string& s) {
    return s.size() == 1 && ((s[0] >= '0' && s[0] <= '9') || (s[0] >= 'a' && s[0] <= 'z') || (s[0] >= 'A' && s[0] <= 'Z'));
  };
  if (ln == "sSup") {
    std::string b, s;
    if (auto e = FindChildLocal(node, "e")) b = ExtractOmmlMath(e);
    if (auto sp = FindChildLocal(node, "sup")) s = ExtractOmmlMath(sp);
    return b + (simple_script(s) ? ("^" + s) : ("^(" + s + ")"));
  }
  if (ln == "sSub") {
    std::string b, s;
    if (auto e = FindChildLocal(node, "e")) b = ExtractOmmlMath(e);
    if (auto sb = FindChildLocal(node, "sub")) s = ExtractOmmlMath(sb);
    return b + (simple_script(s) ? ("_" + s) : ("_(" + s + ")"));
  }
  if (ln == "sSubSup") {
    std::string b, sb_s, sp_s;
    if (auto e = FindChildLocal(node, "e")) b = ExtractOmmlMath(e);
    if (auto sb = FindChildLocal(node, "sub")) sb_s = ExtractOmmlMath(sb);
    if (auto sp = FindChildLocal(node, "sup")) sp_s = ExtractOmmlMath(sp);
    return b + (simple_script(sb_s) ? ("_" + sb_s) : ("_(" + sb_s + ")")) +
           (simple_script(sp_s) ? ("^" + sp_s) : ("^(" + sp_s + ")"));
  }
  if (ln == "rad") {
    std::string e;
    if (auto en = FindChildLocal(node, "e")) e = ExtractOmmlMath(en);
    return "sqrt(" + e + ")";
  }
  if (ln == "m") {
    // OMML matrix -> LaTeX \begin{pmatrix} ... \end{pmatrix}
    std::string out = "\\begin{pmatrix}";
    bool first_row = true;
    for (pugi::xml_node ch : node.children()) {
      if (ch.type() != pugi::node_element || NodeLocalName(ch) != "mr") continue;
      if (!first_row) out += " \\\\ ";
      first_row = false;
      bool first_col = true;
      for (pugi::xml_node cell : ch.children()) {
        if (cell.type() != pugi::node_element || NodeLocalName(cell) != "e") continue;
        if (!first_col) out += " & ";
        first_col = false;
        out += ExtractOmmlMath(cell);
      }
    }
    out += "\\end{pmatrix}";
    return out;
  }
  if (ln == "nary") {
    std::string sym = "\\sum";
    if (auto pr = FindChildLocal(node, "naryPr")) {
      if (auto chr = FindChildLocal(pr, "chr")) {
        if (auto v = AttrLocal(chr, "val")) {
          if (*v == "\xE2\x88\xAB") sym = "\\int";
          else if (*v == "\xE2\x88\x8F") sym = "\\prod";
        }
      }
    }
    std::string sub, sup, body;
    if (auto sb = FindChildLocal(node, "sub")) sub = ExtractOmmlMath(sb);
    if (auto sp = FindChildLocal(node, "sup")) sup = ExtractOmmlMath(sp);
    if (auto en = FindChildLocal(node, "e")) body = ExtractOmmlMath(en);
    std::string out = sym;
    if (!sub.empty()) out += "_{" + sub + "}";
    if (!sup.empty()) out += "^{" + sup + "}";
    if (!body.empty()) out += " " + body;
    return out;
  }
  if (ln == "d") {
    std::string beg = "(", end = ")";
    if (auto pr = FindChildLocal(node, "dPr")) {
      if (auto bc = FindChildLocal(pr, "begChr")) if (auto v = AttrLocal(bc, "val")) beg = std::string(*v);
      if (auto ec = FindChildLocal(pr, "endChr")) if (auto v = AttrLocal(ec, "val")) end = std::string(*v);
    }
    std::string inner;
    bool first = true;
    for (pugi::xml_node ch : node.children()) {
      if (ch.type() != pugi::node_element || NodeLocalName(ch) != "e") continue;
      if (!first) inner += ", ";
      first = false;
      inner += ExtractOmmlMath(ch);
    }
    if (inner.find("\\begin{pmatrix}") != std::string::npos) return inner;
    return beg + inner + end;
  }
  std::string out;
  for (pugi::xml_node c : node.children()) {
    if (c.type() == pugi::node_element) out.append(ExtractOmmlMath(c));
  }
  return out;
}

OfficeParagraph ParseParagraph(DocxCtx& ctx, pugi::xml_node p_node, std::vector<DocumentBlock>* extras);

OfficeTable ParseTable(DocxCtx& ctx, pugi::xml_node tbl_node);

void InspectDrawing(DocxCtx& ctx, pugi::xml_node node, OfficeParagraph& para,
                    std::vector<DocumentBlock>* extras, std::string& alt,
                    std::optional<double>& w_pt, std::optional<double>& h_pt) {
  if (node.type() != pugi::node_element) return;
  const std::string_view ln = NodeLocalName(node);
  if (ln == "AlternateContent") {
    if (auto ch = FindChildLocal(node, "Choice")) {
      InspectDrawing(ctx, ch, para, extras, alt, w_pt, h_pt);
      return;
    }
    if (auto fb = FindChildLocal(node, "Fallback")) {
      InspectDrawing(ctx, fb, para, extras, alt, w_pt, h_pt);
    }
    return;
  }
  if (ln == "extent") {
    if (auto cx = AttrLocal(node, "cx")) {
      if (auto v = ParseI64(*cx)) w_pt = static_cast<double>(*v) / kEmuPerPoint;
    }
    if (auto cy = AttrLocal(node, "cy")) {
      if (auto v = ParseI64(*cy)) h_pt = static_cast<double>(*v) / kEmuPerPoint;
    }
  } else if (ln == "docPr") {
    if (auto d = AttrLocal(node, "descr"); d && !d->empty()) alt = std::string(*d);
    else if (auto nm = AttrLocal(node, "name"); nm && alt.empty()) alt = std::string(*nm);
  } else if (ln == "blip" || ln == "imagedata") {
    auto rid = AttrLocal(node, "embed");
    if (!rid) rid = AttrLocal(node, "link");
    if (!rid) rid = AttrLocal(node, "id");
    if (rid && ctx.media) {
      if (auto it = ctx.rels.find(std::string(*rid)); it != ctx.rels.end() && !it->second.is_external) {
        const std::string id = ctx.pkg.FindOrRegisterMedia(
            *ctx.media, it->second.resolved_target, ctx.opts.extract_media_bytes, alt, w_pt, h_pt);
        para.image_ids.push_back(id);
        if (extras) {
          DocumentBlock image{.kind = BlockKind::Image, .image_id = id};
          for (auto parent = node.parent(); parent; parent = parent.parent()) {
            const auto name = NodeLocalName(parent);
            if (name == "p") break;
            if (name != "anchor" && name != "inline") continue;
            image.image_caption = AttrLocal(FindChildLocal(parent, "docPr"), "descr").value_or("");
            if (name == "anchor") {
              const auto behind = AttrLocal(parent, "behindDoc");
              if (behind == "1" || behind == "true") image.image_wrap = ImageWrapMode::BehindText;
              else if (FindChildLocal(parent, "wrapNone")) image.image_wrap = ImageWrapMode::InFrontOfText;
              else if (FindChildLocal(parent, "wrapTight")) image.image_wrap = ImageWrapMode::Tight;
              else if (FindChildLocal(parent, "wrapTopAndBottom")) image.image_wrap = ImageWrapMode::TopAndBottom;
              else if (FindChildLocal(parent, "wrapSquare")) {
                const auto pos = FindChildLocal(parent, "positionH");
                const auto align = InnerText(FindChildLocal(pos, "align"));
                image.image_wrap = align == "right" ? ImageWrapMode::SquareRight : ImageWrapMode::SquareLeft;
              }
            }
            break;
          }
          extras->push_back(std::move(image));
        }
      }
    }
  } else if (ln == "chart") {
    if (extras) {
      if (auto rid = AttrRelId(node)) {
        if (auto it = ctx.rels.find(std::string(*rid)); it != ctx.rels.end() && !it->second.is_external) {
          if (auto cxml = ctx.pkg.ReadXmlPart(it->second.resolved_target); cxml.Succeeded()) {
            const pugi::xml_node croot = cxml.Value().document_element();
            OfficeChart ch;
            if (h_pt && *h_pt > 20.0) ch.height_pt = *h_pt;
            if (w_pt && *w_pt > 20.0) ch.width_pt = *w_pt;
            if (auto st = FindDescendantLocal(croot, "style")) {
              if (auto sv = AttrLocal(st, "val")) {
                if (auto n = ParseInt(*sv); n && *n > 0) ch.style_index = static_cast<std::uint32_t>(*n);
              }
            }
            if (auto chart_node = FindChildLocal(croot, "chart")) {
              if (auto title_node = FindChildLocal(chart_node, "title")) {
                std::string t;
                auto collect = [](auto&& self, pugi::xml_node n, std::string& out) -> void {
                  if (n.type() == pugi::node_element && (NodeLocalName(n) == "t" || NodeLocalName(n) == "v")) {
                    out += n.text().as_string();
                  }
                  for (pugi::xml_node chn : n.children()) self(self, chn, out);
                };
                collect(collect, title_node, t);
                ch.title = std::move(t);
              }
              ch.show_legend = static_cast<bool>(FindChildLocal(chart_node, "legend"));
              if (auto plot = FindChildLocal(chart_node, "plotArea")) {
                std::unordered_set<std::string> sec_ax_ids;
                std::size_t val_ax_seen = 0;
                for (pugi::xml_node child : plot.children()) {
                  if (child.type() != pugi::node_element || NodeLocalName(child) != "valAx") continue;
                  const std::string ax_id = std::string(AttrLocal(FindChildLocal(child, "axId"), "val").value_or(""));
                  const std::string_view ax_pos = AttrLocal(FindChildLocal(child, "axPos"), "val").value_or("");
                  const bool is_sec = (ax_pos == "r" || ax_pos == "t" || val_ax_seen > 0);
                  std::string ax_title;
                  if (auto tn = FindChildLocal(child, "title")) {
                    auto collect = [](auto&& self, pugi::xml_node n, std::string& out) -> void {
                      if (n.type() == pugi::node_element && (NodeLocalName(n) == "t" || NodeLocalName(n) == "v")) {
                        out += n.text().as_string();
                      }
                      for (pugi::xml_node chn : n.children()) self(self, chn, out);
                    };
                    collect(collect, tn, ax_title);
                  }
                  if (is_sec) {
                    if (!ax_id.empty()) sec_ax_ids.insert(ax_id);
                    if (!ax_title.empty() && ch.secondary_axis_title.empty()) ch.secondary_axis_title = std::move(ax_title);
                  } else if (!ax_title.empty() && ch.primary_axis_title.empty()) {
                    ch.primary_axis_title = std::move(ax_title);
                  }
                  ++val_ax_seen;
                }
                struct DocxPlotNode {
                  ChartKind kind = ChartKind::Bar;
                  pugi::xml_node node;
                  bool secondary = false;
                };
                std::vector<DocxPlotNode> plot_nodes;
                for (pugi::xml_node child : plot.children()) {
                  if (child.type() != pugi::node_element) continue;
                  const auto cname = NodeLocalName(child);
                  std::optional<ChartKind> ck;
                  if (cname == "doughnutChart") ck = ChartKind::Doughnut;
                  else if (cname == "pieChart" || cname == "pie3DChart") ck = ChartKind::Pie;
                  else if (cname == "radarChart") ck = ChartKind::Radar;
                  else if (cname == "areaChart" || cname == "area3DChart") ck = ChartKind::Area;
                  else if (cname == "scatterChart" || cname == "bubbleChart") ck = ChartKind::Scatter;
                  else if (cname == "lineChart" || cname == "line3DChart") ck = ChartKind::Line;
                  else if (cname == "barChart" || cname == "bar3DChart") ck = ChartKind::Bar;
                  if (!ck) continue;
                  bool is_sec = false;
                  for (pugi::xml_node axref : child.children()) {
                    if (axref.type() == pugi::node_element && NodeLocalName(axref) == "axId") {
                      if (auto aid = AttrLocal(axref, "val"); aid && sec_ax_ids.contains(std::string(*aid))) {
                        is_sec = true;
                      }
                    }
                  }
                  plot_nodes.push_back(DocxPlotNode{*ck, child, is_sec});
                }
                if (!plot_nodes.empty()) {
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
                  std::size_t ser_idx = 0;
                  for (const auto& pn : plot_nodes) {
                    if (auto dl = FindChildLocal(pn.node, "dLbls")) {
                      if (auto sv = FindChildLocal(dl, "showVal")) {
                        if (IsOnOffTrue(sv)) ch.show_data_labels = true;
                      }
                    }
                    for (pugi::xml_node ser : pn.node.children()) {
                      if (ser.type() != pugi::node_element || NodeLocalName(ser) != "ser") continue;
                      if (FindChildLocal(ser, "trendline")) ch.show_trendline = true;
                      std::string sname;
                      if (auto tx = FindChildLocal(ser, "tx")) {
                        if (auto v = FindDescendantLocal(tx, "v")) sname = v.text().as_string();
                      }
                      std::string srgb;
                      if (auto sp = FindChildLocal(ser, "spPr")) {
                        if (auto srgb_n = FindDescendantLocal(sp, "srgbClr")) {
                          if (auto v = AttrLocal(srgb_n, "val")) srgb = std::string(*v);
                        }
                      }
                      if (ser_idx == 0) {
                        pugi::xml_node cat = FindChildLocal(ser, "cat");
                        if (!cat) cat = FindChildLocal(ser, "xVal");
                        if (cat) {
                          pugi::xml_node cache = FindDescendantLocal(cat, "strLit");
                          if (!cache) cache = FindDescendantLocal(cat, "strCache");
                          if (!cache) cache = FindDescendantLocal(cat, "numLit");
                          if (!cache) cache = FindDescendantLocal(cat, "numCache");
                          for (pugi::xml_node pt : cache.children()) {
                            if (NodeLocalName(pt) == "pt") {
                              ch.categories.push_back(InnerText(FindChildLocal(pt, "v")));
                            }
                          }
                        }
                      }
                      std::vector<double> vals;
                      pugi::xml_node val = FindChildLocal(ser, "val");
                      if (!val) val = FindChildLocal(ser, "yVal");
                      if (val) {
                        pugi::xml_node lit = FindDescendantLocal(val, "numLit");
                        if (!lit) lit = FindDescendantLocal(val, "numCache");
                        for (pugi::xml_node pt : lit.children()) {
                          if (NodeLocalName(pt) == "pt") {
                            const std::string vs = InnerText(FindChildLocal(pt, "v"));
                            char* endp = nullptr;
                            const double dv = std::strtod(vs.c_str(), &endp);
                            vals.push_back((endp != vs.c_str()) ? dv : 0.0);
                          }
                        }
                      }
                      if (ser_idx == 0) {
                        ch.series_name = std::move(sname);
                        ch.accent_rgb = std::move(srgb);
                        ch.values = std::move(vals);
                      } else {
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
                      ++ser_idx;
                    }
                  }
                  if (mixed_kinds) ch.kind = ChartKind::Combo;
                }
              }
            }
            if (!ch.values.empty() || !ch.categories.empty() || !ch.title.empty()) {
              DocumentBlock cb;
              cb.kind = BlockKind::Chart;
              cb.chart = std::move(ch);
              extras->push_back(std::move(cb));
            }
          }
        }
      }
    }
    return;
  } else if (ln == "txbxContent") {
    DocumentBlock tb;
    tb.kind = BlockKind::TextBox;
    for (pugi::xml_node sub : node.children()) {
      if (sub.type() == pugi::node_element && NodeLocalName(sub) == "p") {
        auto tp = ParseParagraph(ctx, sub, nullptr);
        if (!tp.IsEmpty()) tb.textbox_paragraphs.push_back(std::move(tp));
      }
    }
    if (!tb.textbox_paragraphs.empty() && extras) extras->push_back(std::move(tb));
    return;
  }
  for (pugi::xml_node c : node.children()) {
    InspectDrawing(ctx, c, para, extras, alt, w_pt, h_pt);
  }
}

void ApplyRunProperties(pugi::xml_node rpr, OfficeRun& tmpl) {
  if (!rpr) return;
  auto flag = [rpr](std::string_view name, bool& value, std::string_view fallback = {}) {
    auto node = FindChildLocal(rpr, name);
    if (!node && !fallback.empty()) node = FindChildLocal(rpr, fallback);
    if (node) value = IsOnOffTrue(node);
  };
  flag("b", tmpl.bold, "bCs");
  flag("i", tmpl.italic, "iCs");
  if (auto u = FindChildLocal(rpr, "u")) {
    auto v = AttrLocal(u, "val");
    tmpl.underline = (!v || *v != "none");
  }
  flag("strike", tmpl.strikethrough, "dstrike");
  if (auto va = FindChildLocal(rpr, "vertAlign")) {
    if (auto v = AttrLocal(va, "val")) {
      tmpl.superscript = (*v == "superscript");
      tmpl.subscript = (*v == "subscript");
    }
  }
  flag("vanish", tmpl.hidden);
  if (auto sp = FindChildLocal(rpr, "spacing")) {
    if (auto v = AttrLocal(sp, "val")) {
      if (auto n = ParseInt(*v)) tmpl.char_spacing_pt = static_cast<double>(*n) / kTwipsPerPoint;
    }
  }
  if (auto sc = FindChildLocal(rpr, "w")) {
    if (auto v = AttrLocal(sc, "val")) {
      if (auto n = ParseInt(*v); n && *n >= 10 && *n <= 600) tmpl.char_scale_percent = static_cast<int>(*n);
    }
  }
  if (auto sz = FindChildLocal(rpr, "sz")) {
    if (auto v = AttrLocal(sz, "val")) {
      if (auto hp = ParseInt(*v); hp && *hp > 0) tmpl.font_size_pt = static_cast<double>(*hp) / 2.0;
    }
  }
  if (auto col = FindChildLocal(rpr, "color")) {
    if (auto v = AttrLocal(col, "val")) tmpl.color_rgb = *v == "auto" ? "" : *v;
  }
  if (auto hl = FindChildLocal(rpr, "highlight")) {
    if (auto v = AttrLocal(hl, "val")) tmpl.highlight = *v == "none" ? "" : *v;
  }
  if (tmpl.highlight.empty()) {
    if (auto shd = FindChildLocal(rpr, "shd")) {
      if (auto fill = AttrLocal(shd, "fill"); fill && *fill != "auto" && *fill != "none") {
        tmpl.highlight = std::string(*fill);
      }
    }
  }
  if (auto fonts = FindChildLocal(rpr, "rFonts")) {
    if (auto ascii = AttrLocal(fonts, "ascii"); ascii && !ascii->empty()) {
      tmpl.font_family = std::string(*ascii);
    } else if (auto hansi = AttrLocal(fonts, "hAnsi"); hansi && !hansi->empty()) {
      tmpl.font_family = std::string(*hansi);
    }
    if (auto ea = AttrLocal(fonts, "eastAsia"); ea && !ea->empty()) {
      tmpl.east_asia_font = std::string(*ea);
    }
  }
}

void ApplyRunStyle(const DocxCtx& ctx, pugi::xml_node rpr, OfficeRun& tmpl) {
  const auto style = AttrLocal(FindChildLocal(rpr, "rStyle"), "val");
  ApplyStyleChain(ctx, style ? std::string(*style) : ctx.default_character_style, [&](const StyleDef& def) {
    ApplyRunProperties(FindChildLocal(def.node, "rPr"), tmpl);
  });
  ApplyRunProperties(rpr, tmpl);
  tmpl.monospace = IsMonospaceFont(tmpl.font_family);
}

struct ParaBreaks {
  bool page = false;
  bool column = false;
};

void ParseRun(DocxCtx& ctx, pugi::xml_node r_node, OfficeParagraph& para, const OfficeRun& base,
              std::vector<DocumentBlock>* extras, const std::string& hyperlink,
              bool is_ins, bool is_del, const std::string& author, const std::string& date,
              ParaBreaks& breaks) {
  OfficeRun tmpl = base;
  tmpl.hyperlink = hyperlink;
  tmpl.is_insertion = is_ins;
  tmpl.is_deletion = is_del;
  tmpl.revision_author = author;
  tmpl.revision_date = date;

  ApplyRunStyle(ctx, FindChildLocal(r_node, "rPr"), tmpl);
  if (ctx.word) {
    AddUnique(ctx.word->fonts_used, tmpl.font_family);
    AddUnique(ctx.word->fonts_used, tmpl.east_asia_font);
  }
  if (tmpl.hidden && !ctx.opts.include_hidden_content) return;

  std::string text;
  auto flush_text = [&]() {
    if (text.empty()) return;
    OfficeRun piece = tmpl;
    piece.text = std::move(text);
    text.clear();
    if (!para.runs.empty()) {
      auto& prev = para.runs.back();
      const bool same = !prev.page_field && prev.footnote_ref_id.empty() && prev.endnote_ref_id.empty() &&
                        piece.footnote_ref_id.empty() && piece.endnote_ref_id.empty() &&
                        prev.bold == piece.bold && prev.italic == piece.italic &&
                        prev.underline == piece.underline && prev.strikethrough == piece.strikethrough &&
                        prev.superscript == piece.superscript && prev.subscript == piece.subscript &&
                        std::fabs(prev.char_spacing_pt - piece.char_spacing_pt) < 0.01 &&
                        prev.char_scale_percent == piece.char_scale_percent &&
                        prev.monospace == piece.monospace && prev.hidden == piece.hidden &&
                        prev.font_family == piece.font_family &&
                        prev.east_asia_font == piece.east_asia_font &&
                        prev.font_size_pt == piece.font_size_pt && prev.color_rgb == piece.color_rgb &&
                        prev.highlight == piece.highlight && prev.hyperlink == piece.hyperlink &&
                        prev.is_insertion == piece.is_insertion && prev.is_deletion == piece.is_deletion &&
                        prev.revision_author == piece.revision_author;
      if (same) {
        prev.text.append(piece.text);
        return;
      }
    }
    para.runs.push_back(std::move(piece));
  };

  for (pugi::xml_node c : r_node.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ln == "t" || ln == "delText") {
      text.append(InnerText(c));
    } else if (ln == "tab") {
      text.push_back('\t');
    } else if (ln == "br" || ln == "cr") {
      auto t = AttrLocal(c, "type");
      if (t && *t == "page") breaks.page = true;
      else if (t && *t == "column") breaks.column = true;
      else text.push_back('\n');
    } else if (ln == "commentReference") {
      ctx.RecordCommentAnchor(c);
    } else if (ln == "footnoteReference" || ln == "endnoteReference") {
      const bool is_end = (ln == "endnoteReference");
      if (auto id_sv = AttrLocal(c, "id"); id_sv && !id_sv->empty()) {
        const auto id_num = ParseInt(*id_sv);
        if (!id_num || *id_num > 0) {
          flush_text();
          std::string nid(*id_sv);
          ctx.RecordNoteAnchor(nid, is_end);
          OfficeRun ref = tmpl;
          ref.text = "[" + nid + "]";
          ref.superscript = true;
          if (ref.color_rgb.empty()) ref.color_rgb = is_end ? "6D28D9" : "2B579A";
          if (is_end) ref.endnote_ref_id = std::move(nid);
          else ref.footnote_ref_id = std::move(nid);
          para.runs.push_back(std::move(ref));
        }
      }
    } else if (ln == "noBreakHyphen") {
      text.push_back('-');
    } else if (ln == "drawing" || ln == "pict" || ln == "AlternateContent") {
      std::string alt;
      std::optional<double> w_pt, h_pt;
      InspectDrawing(ctx, c, para, extras, alt, w_pt, h_pt);
    }
  }

  flush_text();
}

// Resolve a field as one styled run. The displayed value cached by Word can be stale.
bool ReadPageField(DocxCtx& ctx, pugi::xml_node& node, const OfficeRun& base, OfficeParagraph& paragraph) {
  pugi::xml_node end, result;
  std::string instruction;
  if (NodeLocalName(node) == "fldSimple") {
    instruction = AttrLocal(node, "instr").value_or("");
    result = FindChildLocal(node, "r");
  } else {
    const auto start = FindChildLocal(node, "fldChar");
    if (!start || AttrLocal(start, "fldCharType") != "begin") return false;
    bool separated = false;
    for (auto part = node.next_sibling(); part; part = part.next_sibling()) {
      const auto type = AttrLocal(FindChildLocal(part, "fldChar"), "fldCharType");
      if (type == "begin") return false;
      if (type == "end") {
        end = part;
        break;
      }
      if (type == "separate") separated = true;
      else if (!separated) instruction += InnerText(FindChildLocal(part, "instrText"));
      else if (!result && NodeLocalName(part) == "r") result = part;
    }
    if (!end) return false;
  }
  const auto first = instruction.find_first_not_of(" \t\r\n");
  if (first == std::string::npos) return false;
  const auto last = instruction.find_first_of(" \t\r\n\\", first);
  std::string name = instruction.substr(first, last - first);
  for (char& ch : name) if (ch >= 'a' && ch <= 'z') ch -= 'a' - 'A';
  if (name != "PAGE" && name != "NUMPAGES") return false;
  OfficeRun run = base;
  const auto props = FindChildLocal(result, "rPr");
  ApplyRunStyle(ctx, props, run);
  run.page_field = name == "PAGE" ? PageField::Current : PageField::Total;
  paragraph.runs.push_back(std::move(run));
  ctx.word->show_page_numbers = true;
  if (instruction.find("roman") != std::string::npos) ctx.word->page_number_format = PageNumberFormat::RomanLower;
  if (end) node = end;
  return true;
}

bool ReadMergeOrDynamicField(DocxCtx& ctx, pugi::xml_node& node, const OfficeRun& base, OfficeParagraph& paragraph) {
  pugi::xml_node end, result;
  std::string instruction;
  if (NodeLocalName(node) == "fldSimple") {
    instruction = AttrLocal(node, "instr").value_or("");
    result = FindChildLocal(node, "r");
  } else {
    const auto start = FindChildLocal(node, "fldChar");
    if (!start || AttrLocal(start, "fldCharType") != "begin") return false;
    bool separated = false;
    for (auto part = node.next_sibling(); part; part = part.next_sibling()) {
      const auto type = AttrLocal(FindChildLocal(part, "fldChar"), "fldCharType");
      if (type == "begin") return false;
      if (type == "end") {
        end = part;
        break;
      }
      if (type == "separate") separated = true;
      else if (!separated) instruction += InnerText(FindChildLocal(part, "instrText"));
      else if (!result && NodeLocalName(part) == "r") result = part;
    }
    if (!end) return false;
  }
  const auto first = instruction.find_first_not_of(" \t\r\n");
  if (first == std::string::npos) return false;
  const auto last = instruction.find_first_of(" \t\r\n\\", first);
  std::string code = instruction.substr(first, last - first);
  for (char& ch : code) if (ch >= 'a' && ch <= 'z') ch -= 'a' - 'A';
  if (code == "MERGEFIELD") {
    std::string field_name;
    if (last != std::string::npos) {
      const auto nstart = instruction.find_first_not_of(" \t\r\n\"", last);
      if (nstart != std::string::npos) {
        const auto nend = instruction.find_first_of(" \t\r\n\"\\", nstart);
        field_name = instruction.substr(nstart, nend - nstart);
      }
    }
    if (field_name.empty()) return false;
    OfficeRun run = base;
    if (result) {
      ApplyRunStyle(ctx, FindChildLocal(result, "rPr"), run);
      run.text = InnerText(result);
    }
    if (run.text.empty()) run.text = "\xC2\xAB" + field_name + "\xC2\xBB";
    run.merge_field = std::move(field_name);
    paragraph.runs.push_back(std::move(run));
    if (end) node = end;
    return true;
  }
  if (code == "DATE" || code == "TITLE" || code == "AUTHOR" || code == "NUMWORDS") {
    OfficeRun run = base;
    if (result) {
      ApplyRunStyle(ctx, FindChildLocal(result, "rPr"), run);
      run.text = InnerText(result);
    }
    if (run.text.empty()) run.text = "[" + code + "]";
    run.dynamic_field = std::move(code);
    paragraph.runs.push_back(std::move(run));
    if (end) node = end;
    return true;
  }
  return false;
}

void ParseParagraphChildren(DocxCtx& ctx, pugi::xml_node container, OfficeParagraph& para, const OfficeRun& base,
                            std::vector<DocumentBlock>* extras, const std::string& hyperlink,
                            bool is_ins, bool is_del, const std::string& author,
                            const std::string& date, ParaBreaks& breaks) {
  for (auto c = container.first_child(); c; c = c.next_sibling()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ctx.running_text && (ln == "r" || ln == "fldSimple") && ReadPageField(ctx, c, base, para)) continue;
    if ((ln == "r" || ln == "fldSimple") && ReadMergeOrDynamicField(ctx, c, base, para)) continue;
    if (ln == "fldSimple") {
      ParseParagraphChildren(ctx, c, para, base, extras, hyperlink, is_ins, is_del, author, date, breaks);
    } else if (ln == "r") {
      ParseRun(ctx, c, para, base, extras, hyperlink, is_ins, is_del, author, date, breaks);
    } else if (ln == "commentRangeStart") {
      ctx.RecordCommentAnchor(c);
    } else if (ln == "hyperlink") {
      std::string url = hyperlink;
      if (auto rid = AttrLocal(c, "id")) {
        if (auto it = ctx.rels.find(std::string(*rid)); it != ctx.rels.end()) {
          url = it->second.resolved_target;
        }
      } else if (auto anchor = AttrLocal(c, "anchor")) {
        url = "#" + std::string(*anchor);
      }
      ParseParagraphChildren(ctx, c, para, base, extras, url, is_ins, is_del, author, date, breaks);
    } else if (ln == "ins" || ln == "del") {
      if (!ctx.opts.include_tracked_changes) {
        if (ln == "ins") {
          ParseParagraphChildren(ctx, c, para, base, extras, hyperlink, false, false, {}, {}, breaks);
        }
        continue;
      }
      const bool ci = (ln == "ins");
      const bool cd = (ln == "del");
      const std::string au = AttrLocal(c, "author") ? std::string(*AttrLocal(c, "author")) : std::string{};
      const std::string dt = AttrLocal(c, "date") ? std::string(*AttrLocal(c, "date")) : std::string{};
      const std::string id = AttrLocal(c, "id") ? std::string(*AttrLocal(c, "id")) : std::string{};
      const std::size_t before = para.runs.size();
      ParseParagraphChildren(ctx, c, para, base, extras, hyperlink, ci, cd, au, dt, breaks);
      if (ctx.word) {
        std::string changed;
        for (std::size_t i = before; i < para.runs.size(); ++i) changed.append(para.runs[i].text);
        if (!changed.empty()) {
          ctx.word->tracked_changes.push_back(TrackedChange{
              ci ? TrackedChange::Kind::Insertion : TrackedChange::Kind::Deletion,
              id, au, dt, std::move(changed), "docx:block=" + std::to_string(ctx.block_counter + 1)});
        }
      }
    } else if (ln == "sdt") {
      if (auto content = FindChildLocal(c, "sdtContent")) {
        ParseParagraphChildren(ctx, content, para, base, extras, hyperlink, is_ins, is_del, author, date,
                               breaks);
      }
    } else if (ln == "smartTag") {
      ParseParagraphChildren(ctx, c, para, base, extras, hyperlink, is_ins, is_del, author, date, breaks);
    } else if (ln == "bookmarkStart") {
      if (auto nm = AttrLocal(c, "name"); nm && !nm->empty() && *nm != "_GoBack") {
        para.bookmarks.emplace_back(*nm);
      }
    } else if (ln == "oMath" || ln == "oMathPara") {
      const std::string expr = ExtractOmmlMath(c);
      if (!expr.empty()) para.math_expressions.push_back(expr);
    } else if (ln == "AlternateContent") {
      if (auto ch = FindChildLocal(c, "Choice")) {
        ParseParagraphChildren(ctx, ch, para, base, extras, hyperlink, is_ins, is_del, author, date, breaks);
      } else if (auto fb = FindChildLocal(c, "Fallback")) {
        ParseParagraphChildren(ctx, fb, para, base, extras, hyperlink, is_ins, is_del, author, date, breaks);
      }
    }
  }
}

void ParseSectPr(DocxCtx& ctx, pugi::xml_node sect) {
  if (!ctx.word) return;
  PageSetup ps;
  if (auto pg_sz = FindChildLocal(sect, "pgSz")) {
    if (auto w = AttrLocal(pg_sz, "w")) {
      if (auto v = ParseInt(*w); v && *v > 0) ps.width_pt = static_cast<double>(*v) / kTwipsPerPoint;
    }
    if (auto h = AttrLocal(pg_sz, "h")) {
      if (auto v = ParseInt(*h); v && *v > 0) ps.height_pt = static_cast<double>(*v) / kTwipsPerPoint;
    }
    if (auto o = AttrLocal(pg_sz, "orient"); o && *o == "landscape") ps.landscape = true;
  }
  if (auto pg_mar = FindChildLocal(sect, "pgMar")) {
    if (auto n = ParseInt(AttrLocal(pg_mar, "header").value_or("")); n && *n >= 0) ps.header_distance_pt = *n / kTwipsPerPoint;
    if (auto n = ParseInt(AttrLocal(pg_mar, "footer").value_or("")); n && *n >= 0) ps.footer_distance_pt = *n / kTwipsPerPoint;
    if (auto v = AttrLocal(pg_mar, "top")) if (auto n = ParseInt(*v)) ps.margin_top_pt = *n / kTwipsPerPoint;
    if (auto v = AttrLocal(pg_mar, "bottom")) if (auto n = ParseInt(*v)) ps.margin_bottom_pt = *n / kTwipsPerPoint;
    if (auto v = AttrLocal(pg_mar, "left")) if (auto n = ParseInt(*v)) ps.margin_left_pt = *n / kTwipsPerPoint;
    if (auto v = AttrLocal(pg_mar, "right")) if (auto n = ParseInt(*v)) ps.margin_right_pt = *n / kTwipsPerPoint;
  }
  if (auto cols = FindChildLocal(sect, "cols")) {
    if (auto num = AttrLocal(cols, "num")) {
      if (auto n = ParseInt(*num); n && *n >= 1 && *n <= 4) {
        ps.columns = static_cast<std::uint32_t>(*n);
      }
    }
    if (auto sp = AttrLocal(cols, "space")) {
      if (auto n = ParseInt(*sp); n && *n >= 0) {
        ps.column_spacing_pt = std::clamp(static_cast<double>(*n) / kTwipsPerPoint, 0.0, 144.0);
      }
    }
    if (auto sep = AttrLocal(cols, "sep")) {
      ps.column_separator = (*sep == "1" || *sep == "true" || *sep == "on");
    }
    const bool equal_w = AttrLocal(cols, "equalWidth").value_or("1") != "0" &&
                         AttrLocal(cols, "equalWidth").value_or("true") != "false";
    if (!equal_w) {
      std::vector<double> widths;
      double first_gap = -1.0;
      for (pugi::xml_node cc : cols.children()) {
        if (cc.type() != pugi::node_element || NodeLocalName(cc) != "col") continue;
        if (auto wv = AttrLocal(cc, "w")) {
          if (auto n = ParseInt(*wv); n && *n > 0) {
            widths.push_back(static_cast<double>(*n) / kTwipsPerPoint);
          }
        }
        if (first_gap < 0.0) {
          if (auto sp = AttrLocal(cc, "space")) {
            if (auto n = ParseInt(*sp); n && *n >= 0) {
              first_gap = std::clamp(static_cast<double>(*n) / kTwipsPerPoint, 0.0, 144.0);
            }
          }
        }
      }
      if (widths.size() >= 2 && widths.size() <= 4) {
        ps.columns = static_cast<std::uint32_t>(widths.size());
        ps.column_widths_pt = std::move(widths);
        if (first_gap >= 0.0) ps.column_spacing_pt = first_gap;
      }
    }
    if (ctx.word->sections.empty()) ctx.word->columns = ps.columns;
  }
  if (FindChildLocal(sect, "titlePg")) {
    ctx.word->different_first_page = true;
  }
  ctx.word->sections.push_back(ps);

  if (ctx.opts.include_headers_footers) {
    for (pugi::xml_node c : sect.children()) {
      if (c.type() != pugi::node_element) continue;
      const std::string_view ln = NodeLocalName(c);
      if (ln == "headerReference" || ln == "footerReference") {
        if (auto rid = AttrLocal(c, "id")) {
          const std::string kind = AttrLocal(c, "type") ? std::string(*AttrLocal(c, "type")) : "default";
          ctx.hf_refs.push_back({std::string(*rid), {ln == "footerReference", kind}});
        }
      }
    }
  }
}

void ApplyParagraphProperties(DocxCtx& ctx, pugi::xml_node ppr, OfficeParagraph& para) {
  if (!ppr) return;
  if (auto ol = FindChildLocal(ppr, "outlineLvl")) {
    if (auto val = AttrLocal(ol, "val")) {
      if (auto n = ParseInt(*val); n && *n >= 0) {
        para.heading_level = *n < 6 ? static_cast<std::uint32_t>(*n + 1) : 0;
      }
    }
  }
  if (auto shd = FindChildLocal(ppr, "shd")) {
    if (auto fill = AttrLocal(shd, "fill"); fill && *fill != "auto" && *fill != "none") {
      para.shading_rgb = std::string(*fill);
    }
  }
  if (auto sp = FindChildLocal(ppr, "spacing")) {
    if (auto b = AttrLocal(sp, "before")) if (auto n = ParseInt(*b); n && *n >= 0) para.space_before_pt = *n / kTwipsPerPoint;
    if (auto a = AttrLocal(sp, "after")) if (auto n = ParseInt(*a); n && *n >= 0) para.space_after_pt = *n / kTwipsPerPoint;
    if (auto l = AttrLocal(sp, "line")) {
      if (auto n = ParseInt(*l); n && *n > 0) {
        const auto rule = AttrLocal(sp, "lineRule").value_or("auto");
        if (rule == "exact" || rule == "atLeast") {
          para.line_height = {rule == "exact" ? LineHeightRule::Exact : LineHeightRule::AtLeast, *n / kTwipsPerPoint};
        } else {
          para.line_height = {};
          para.line_spacing = *n / 240.0;
        }
      }
    }
  }
  if (auto ind = FindChildLocal(ppr, "ind")) {
    if (auto l = AttrLocal(ind, "left")) if (auto n = ParseInt(*l); n && *n >= 0) para.indent_left_pt = *n / kTwipsPerPoint;
    if (auto r = AttrLocal(ind, "right")) if (auto n = ParseInt(*r); n && *n >= 0) para.indent_right_pt = *n / kTwipsPerPoint;
    if (auto fl = AttrLocal(ind, "firstLine")) if (auto n = ParseInt(*fl); n && *n >= 0) para.first_line_indent_pt = *n / kTwipsPerPoint;
    if (auto hg = AttrLocal(ind, "hanging")) if (auto n = ParseInt(*hg); n && *n > 0) para.first_line_indent_pt = -(*n / kTwipsPerPoint);
  }
  if (auto pbb = FindChildLocal(ppr, "pageBreakBefore")) {
    para.page_break_before = IsOnOffTrue(pbb);
  }
  if (auto kn = FindChildLocal(ppr, "keepNext")) {
    para.keep_with_next = IsOnOffTrue(kn);
  }
  if (auto kl = FindChildLocal(ppr, "keepLines")) {
    para.keep_lines_together = IsOnOffTrue(kl);
  }
  if (auto wc = FindChildLocal(ppr, "widowControl")) {
    para.widow_control = IsOnOffTrue(wc);
  }
  if (auto tabs = FindChildLocal(ppr, "tabs")) {
    for (auto t = tabs.first_child(); t; t = t.next_sibling()) {
      const std::string_view tn = t.name();
      if (tn.size() < 3 || tn.substr(tn.size() - 3) != "tab") continue;
      auto val = AttrLocal(t, "val");
      auto pos = AttrLocal(t, "pos");
      if (!pos) continue;
      const auto n = ParseInt(*pos);
      if (!n || *n < 0) continue;
      TabStop ts;
      ts.position_pt = *n / kTwipsPerPoint;
      std::erase_if(para.tab_stops, [&](const TabStop& stop) { return stop.position_pt == ts.position_pt; });
      if (val && *val == "clear") continue;
      if (val && *val == "center") ts.align = TabAlign::Center;
      else if (val && (*val == "right" || *val == "end")) ts.align = TabAlign::Right;
      else if (val && *val == "decimal") ts.align = TabAlign::Decimal;
      para.tab_stops.push_back(ts);
    }
    std::sort(para.tab_stops.begin(), para.tab_stops.end(),
              [](const TabStop& a, const TabStop& b) { return a.position_pt < b.position_pt; });
  }
  if (auto jc = FindChildLocal(ppr, "jc")) {
    if (auto val = AttrLocal(jc, "val")) {
      if (*val == "left" || *val == "start") para.align = ParagraphAlign::Left;
      else if (*val == "center") para.align = ParagraphAlign::Center;
      else if (*val == "right" || *val == "end") para.align = ParagraphAlign::Right;
      else if (*val == "both" || *val == "distribute") para.align = ParagraphAlign::Justify;
    }
  }
  if (auto np = FindChildLocal(ppr, "numPr")) {
    std::uint32_t ilvl = 0;
    std::string nid;
    if (auto lv = FindChildLocal(np, "ilvl")) {
      if (auto v = AttrLocal(lv, "val")) {
        if (auto n = ParseInt(*v); n && *n >= 0) ilvl = static_cast<std::uint32_t>(std::min<std::int64_t>(*n, 16));
      }
    }
    if (auto ni = FindChildLocal(np, "numId")) {
      if (auto v = AttrLocal(ni, "val")) nid = std::string(*v);
    }
    if (nid == "0") para.list.reset();
    if (!nid.empty() && nid != "0") {
      ListInfo info;
      info.level = ilvl;
      info.num_id = nid;
      if (auto it = ctx.numbering.find(nid); it != ctx.numbering.end()) {
        if (auto lit = it->second.find(ilvl); lit != it->second.end()) {
          info.is_ordered = lit->second.is_ordered;
          info.format = lit->second.fmt;
          info.level_text = lit->second.lvl_text;
          info.start = lit->second.start;
        }
      }
      info.marker = info.is_ordered ? "1." : "-";
      para.list = std::move(info);
    }
  }
}

OfficeParagraph ParseParagraph(DocxCtx& ctx, pugi::xml_node p_node, std::vector<DocumentBlock>* extras) {
  OfficeParagraph para;
  OfficeRun base;
  ApplyParagraphProperties(ctx, ctx.paragraph_defaults, para);
  ApplyRunProperties(ctx.run_defaults, base);
  const auto ppr = FindChildLocal(p_node, "pPr");
  if (const auto id = AttrLocal(FindChildLocal(ppr, "pStyle"), "val")) {
    para.style_id = *id;
    if (ctx.word) AddUnique(ctx.word->styles_used, *id);
  }
  const auto& style = para.style_id.empty() ? ctx.default_paragraph_style : para.style_id;
  ApplyStyleChain(ctx, style, [&](const StyleDef& def) {
    para.style_name = def.name;
    ApplyParagraphProperties(ctx, FindChildLocal(def.node, "pPr"), para);
    ApplyRunProperties(FindChildLocal(def.node, "rPr"), base);
  });
  if (!para.heading_level) para.heading_level = DetectHeadingLevel(style, para.style_name);
  ApplyParagraphProperties(ctx, ppr, para);
  ParaBreaks breaks;
  ParseParagraphChildren(ctx, p_node, para, base, extras, {}, false, false, {}, {}, breaks);
  if (breaks.page && extras) {
    extras->push_back(DocumentBlock{.kind = BlockKind::PageBreak});
  }
  if (breaks.column && extras) {
    extras->push_back(DocumentBlock{.kind = BlockKind::ColumnBreak});
  }
  if (para.list.has_value() && !ctx.running_text) {
    para.list->marker = ctx.list_tracker.NextMarker(*para.list);
  }
  return para;
}

TableCellMargins ReadCellMargins(pugi::xml_node node, TableCellMargins margins = {}) {
  for (auto side : node.children()) {
    const auto name = NodeLocalName(side);
    const auto value = ParseInt(AttrLocal(side, "w").value_or("0"));
    if (!value || *value < 0) continue;
    const double points = *value / kTwipsPerPoint;
    if (name == "top") margins.top = points;
    else if (name == "bottom") margins.bottom = points;
    else if (name == "left" || name == "start") margins.left = points;
    else if (name == "right" || name == "end") margins.right = points;
  }
  return margins;
}

OfficeTable ParseTable(DocxCtx& ctx, pugi::xml_node tbl_node) {
  OfficeTable table;
  if (auto pr = FindChildLocal(tbl_node, "tblPr")) {
    if (auto s = FindChildLocal(pr, "tblStyle")) if (auto v = AttrLocal(s, "val")) table.style_id = std::string(*v);
    if (auto c = FindChildLocal(pr, "tblCaption")) if (auto v = AttrLocal(c, "val")) table.caption = std::string(*v);
    if (auto tb = FindChildLocal(pr, "tblBorders")) {
      TableBorderSides sides{false, false, false, false, false, false};
      bool any_on = false;
      for (pugi::xml_node side : tb.children()) {
        if (side.type() != pugi::node_element) continue;
        const std::string_view sn = NodeLocalName(side);
        const std::string_view val = AttrLocal(side, "val").value_or("single");
        const bool on = (val != "none" && val != "nil");
        if (sn == "top") sides.top = on;
        else if (sn == "bottom") sides.bottom = on;
        else if (sn == "left" || sn == "start") sides.left = on;
        else if (sn == "right" || sn == "end") sides.right = on;
        else if (sn == "insideH") sides.inside_h = on;
        else if (sn == "insideV") sides.inside_v = on;
        if (on) {
          any_on = true;
          if (auto sz = AttrLocal(side, "sz")) {
            if (auto n = ParseInt(*sz); n && *n > 0) table.border_width_pt = *n / 8.0;
          }
          if (table.border_color_rgb.empty()) {
            if (auto col = AttrLocal(side, "color"); col && *col != "auto") {
              table.border_color_rgb = std::string(*col);
            }
          }
        }
      }
      table.show_borders = any_on;
      table.custom_borders = sides;
      const bool outer = sides.top && sides.bottom && sides.left && sides.right;
      if (!any_on) table.border_preset = TableBorderPreset::None;
      else if (outer && sides.inside_h && sides.inside_v) table.border_preset = TableBorderPreset::All;
      else if (outer && !sides.inside_h && !sides.inside_v) table.border_preset = TableBorderPreset::OuterBox;
      else if (sides.top && sides.bottom && sides.inside_h && !sides.left && !sides.right && !sides.inside_v) {
        table.border_preset = TableBorderPreset::ThreeLine;
      } else {
        table.border_preset = TableBorderPreset::Custom;
      }
    }
    if (auto tw = FindChildLocal(pr, "tblW")) {
      const auto type = AttrLocal(tw, "type");
      if (auto w = AttrLocal(tw, "w"); w && type && *type == "pct") {
        std::string ws(*w);
        double pct = 100.0;
        if (!ws.empty() && ws.back() == '%') {
          ws.pop_back();
          if (auto n = ParseInt(ws)) pct = static_cast<double>(*n);
        } else if (auto n = ParseInt(ws)) {
          pct = static_cast<double>(*n) / 50.0;
        }
        table.width_percent = std::clamp(pct, 10.0, 100.0);
      } else if (w && type == "dxa") {
        if (auto n = ParseInt(*w); n && *n > 0) table.width_pt = *n / kTwipsPerPoint;
      }
    }
    if (auto jc = FindChildLocal(pr, "jc")) {
      if (auto v = AttrLocal(jc, "val")) {
        if (*v == "center") table.table_align = ParagraphAlign::Center;
        else if (*v == "right" || *v == "end") table.table_align = ParagraphAlign::Right;
      }
    }
    if (auto mar = FindChildLocal(pr, "tblCellMar")) {
      table.cell_margins = ReadCellMargins(mar);
      table.cell_padding_pt = table.cell_margins->left;
    }
  }
  if (auto grid = FindChildLocal(tbl_node, "tblGrid")) {
    for (pugi::xml_node gc : grid.children()) {
      if (gc.type() == pugi::node_element && NodeLocalName(gc) == "gridCol") {
        if (auto w = AttrLocal(gc, "w")) {
          if (auto n = ParseInt(*w); n && *n > 0) table.col_widths_pt.push_back(*n / kTwipsPerPoint);
        }
      }
    }
  }

  std::unordered_map<std::uint32_t, std::pair<std::size_t, std::size_t>> active_vmerge;
  for (pugi::xml_node tr_node : tbl_node.children()) {
    if (tr_node.type() != pugi::node_element || NodeLocalName(tr_node) != "tr") continue;
    OfficeTableRow row;
    if (auto tr_pr = FindChildLocal(tr_node, "trPr")) {
      if (auto header = FindChildLocal(tr_pr, "tblHeader")) row.is_header_row = IsOnOffTrue(header);
      if (auto keep = FindChildLocal(tr_pr, "cantSplit")) row.cant_split = IsOnOffTrue(keep);
      if (auto th = FindChildLocal(tr_pr, "trHeight")) {
        row.exact_height = AttrLocal(th, "hRule") == "exact";
        if (auto v = AttrLocal(th, "val")) {
          if (auto n = ParseInt(*v); n && *n > 0) row.min_height_pt = *n / kTwipsPerPoint;
        }
      }
    }
    std::uint32_t logical_col = 0;
    const std::size_t row_idx = table.rows.size();

    for (pugi::xml_node tc_node : tr_node.children()) {
      if (tc_node.type() != pugi::node_element || NodeLocalName(tc_node) != "tc") continue;
      if (++ctx.cell_counter > ctx.opts.max_cells) break;

      OfficeTableCell cell;
      cell.is_header = row.is_header_row;
      bool vm_restart = false;
      bool vm_continue = false;
      if (auto tc_pr = FindChildLocal(tc_node, "tcPr")) {
        if (auto mar = FindChildLocal(tc_pr, "tcMar")) {
          cell.margins = ReadCellMargins(mar, table.cell_margins.value_or(TableCellMargins{}));
        }
        if (auto gs = FindChildLocal(tc_pr, "gridSpan")) {
          if (auto v = AttrLocal(gs, "val")) {
            if (auto n = ParseInt(*v); n && *n >= 1) cell.col_span = static_cast<std::uint32_t>(*n);
          }
        }
        if (auto vm = FindChildLocal(tc_pr, "vMerge")) {
          auto v = AttrLocal(vm, "val");
          if (v && *v == "restart") vm_restart = true;
          else vm_continue = true;
        }
        if (auto shd = FindChildLocal(tc_pr, "shd")) {
          if (auto fill = AttrLocal(shd, "fill"); fill && *fill != "auto") {
            cell.background_rgb = std::string(*fill);
          }
        }
        if (auto va = FindChildLocal(tc_pr, "vAlign")) {
          if (auto v = AttrLocal(va, "val")) {
            if (*v == "center") cell.vertical_align = TableVerticalAlign::Center;
            else if (*v == "bottom") cell.vertical_align = TableVerticalAlign::Bottom;
            else cell.vertical_align = TableVerticalAlign::Top;
          }
        }
        if (auto tcb = FindChildLocal(tc_pr, "tcBorders")) {
          auto parse_edge = [&](pugi::xml_node n) -> CellBorderStyle {
            if (!n) return CellBorderStyle::None;
            const std::string_view val = AttrLocal(n, "val").value_or("");
            if (val.empty() || val == "none" || val == "nil") return CellBorderStyle::None;
            if (cell.border_rgb.empty()) {
              if (auto col = AttrLocal(n, "color"); col && *col != "auto" && col->size() == 6) {
                cell.border_rgb = std::string(*col);
              }
            }
            if (val == "double") return CellBorderStyle::Double;
            if (val == "dashed" || val == "dotted" || val == "dashDot" || val == "dotDash" || val == "dashSmallGap") {
              return CellBorderStyle::Dashed;
            }
            if (val == "thick") return CellBorderStyle::Thick;
            if (auto sz = AttrLocal(n, "sz")) {
              if (auto nsz = ParseInt(*sz)) {
                if (*nsz >= 18) return CellBorderStyle::Thick;
                if (*nsz >= 12) return CellBorderStyle::Medium;
              }
            }
            return CellBorderStyle::Thin;
          };
          cell.border_top_style = parse_edge(FindChildLocal(tcb, "top"));
          cell.border_bottom_style = parse_edge(FindChildLocal(tcb, "bottom"));
          pugi::xml_node lnode = FindChildLocal(tcb, "left");
          if (!lnode) lnode = FindChildLocal(tcb, "start");
          cell.border_left_style = parse_edge(lnode);
          pugi::xml_node rnode = FindChildLocal(tcb, "right");
          if (!rnode) rnode = FindChildLocal(tcb, "end");
          cell.border_right_style = parse_edge(rnode);
          cell.border_diag_down_style = parse_edge(FindChildLocal(tcb, "tl2br"));
          cell.border_diag_up_style = parse_edge(FindChildLocal(tcb, "tr2bl"));
        }
      }

      for (pugi::xml_node sub : tc_node.children()) {
        if (sub.type() != pugi::node_element) continue;
        const std::string_view sln = NodeLocalName(sub);
        if (sln == "p") {
          auto p = ParseParagraph(ctx, sub, nullptr);
          if (cell.align == ParagraphAlign::Default && p.align != ParagraphAlign::Default) {
            cell.align = p.align;
          }
          cell.paragraphs.push_back(std::move(p));
        } else if (sln == "tbl") {
          cell.nested_tables.push_back(ParseTable(ctx, sub));
        }
      }

      if (vm_continue) {
        cell.is_merged_continuation = true;
        if (auto it = active_vmerge.find(logical_col); it != active_vmerge.end()) {
          const auto [ar, ac] = it->second;
          if (ar < table.rows.size() && ac < table.rows[ar].cells.size()) {
            table.rows[ar].cells[ac].row_span += 1;
          }
        }
      } else if (vm_restart) {
        active_vmerge[logical_col] = {row_idx, row.cells.size()};
      } else {
        active_vmerge.erase(logical_col);
      }
      // Store every covered grid position so editing and saving use the same column indices.
      const std::size_t remaining = (ctx.cell_counter < ctx.opts.max_cells)
                                        ? (ctx.opts.max_cells - ctx.cell_counter) : 0;
      const auto extra = std::min<std::size_t>({cell.col_span > 0 ? cell.col_span - 1 : 0, 16383, remaining});
      cell.col_span = static_cast<std::uint32_t>(extra + 1);
      logical_col += cell.col_span;
      row.cells.push_back(std::move(cell));
      ctx.cell_counter += extra;
      for (std::size_t k = 0; k < extra; ++k) {
        row.cells.emplace_back().is_merged_continuation = true;
      }
    }
    table.rows.push_back(std::move(row));
  }
  return table;
}

bool EmitBodyNodes(DocxCtx& ctx, pugi::xml_node container,
                   const std::function<bool(DocumentBlock&&)>& emit) {
  for (pugi::xml_node c : container.children()) {
    if (c.type() != pugi::node_element) continue;
    const std::string_view ln = NodeLocalName(c);
    if (ln == "p") {
      std::vector<DocumentBlock> extras;
      const auto anchors_before = ctx.comment_blocks.size();
      auto para = ParseParagraph(ctx, c, &extras);
      if (auto sp_preset = AttrLocal(c, "shapePreset")) {
        DocumentBlock block{.kind = BlockKind::Shape};
        block.shape.preset = std::string(*sp_preset);
        block.shape.width_pt = c.attribute("hvo:width").as_double(block.shape.width_pt);
        block.shape.height_pt = c.attribute("hvo:height").as_double(block.shape.height_pt);
        block.shape.fill_rgb = std::string(AttrLocal(c, "fill").value_or("DBEAFE"));
        block.shape.stroke_rgb = std::string(AttrLocal(c, "stroke").value_or("2563EB"));
        block.shape.text_rgb = std::string(AttrLocal(c, "textColor").value_or("1E3A8A"));
        block.shape.rotation_deg = c.attribute("hvo:rotation").as_double(0.0);
        block.shape.offset_x_pt = c.attribute("hvo:offsetX").as_double(0.0);
        block.shape.offset_y_pt = c.attribute("hvo:offsetY").as_double(0.0);
        if (auto wm = AttrLocal(c, "wrap")) {
          if (*wm == "squareLeft") block.shape.wrap = ImageWrapMode::SquareLeft;
          else if (*wm == "squareRight") block.shape.wrap = ImageWrapMode::SquareRight;
          else if (*wm == "behindText") block.shape.wrap = ImageWrapMode::BehindText;
          else if (*wm == "inFrontOfText") block.shape.wrap = ImageWrapMode::InFrontOfText;
          else if (*wm == "tight") block.shape.wrap = ImageWrapMode::Tight;
          else if (*wm == "topAndBottom") block.shape.wrap = ImageWrapMode::TopAndBottom;
        }
        block.shape.text = para.PlainText();
        ++ctx.block_counter;
        if (!emit(std::move(block))) return false;
        continue;
      }
      if (auto title = AttrLocal(c, "videoTitle")) {
        DocumentBlock block{.kind = BlockKind::Video};
        auto& video = block.video;
        video.title = *title;
        video.duration_text = AttrLocal(c, "duration").value_or("");
        video.mime_type = AttrLocal(c, "mime").value_or("video/mp4");
        video.width_pt = c.attribute("hvo:width").as_double(video.width_pt);
        video.height_pt = c.attribute("hvo:height").as_double(video.height_pt);
        if (auto id = AttrLocal(c, "videoRel")) {
          auto it = ctx.rels.find(std::string(*id));
          if (it != ctx.rels.end() && it->second.type.ends_with("/video")) {
            ctx.pkg.ResolveVideo(video, it->second, ctx.media, ctx.opts.extract_media_bytes);
          }
        }
        ++ctx.block_counter;
        if (!emit(std::move(block))) return false;
        continue;
      }
      pugi::xml_node inline_sect;
      if (auto ppr = FindChildLocal(c, "pPr")) {
        inline_sect = FindChildLocal(ppr, "sectPr");
      }
      const bool empty_line = para.IsEmpty() && extras.empty() && !inline_sect;
      if (empty_line || !para.runs.empty() || !para.math_expressions.empty() ||
          ctx.comment_blocks.size() != anchors_before) {
        ++ctx.block_counter;
        if (!emit(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(para)})) return false;
      } else if (extras.size() == 1 && extras.front().kind == BlockKind::Image) {
        para.image_ids.clear();
        extras.front().paragraph = std::move(para);
      }
      for (auto& ex : extras) {
        ++ctx.block_counter;
        if (!emit(std::move(ex))) return false;
      }
      if (inline_sect && ctx.word) {
        ParseSectPr(ctx, inline_sect);
        DocumentBlock sb;
        sb.kind = BlockKind::SectionBreak;
        sb.section_index = ctx.word->sections.size();
        if (auto st = FindChildLocal(inline_sect, "type")) {
          if (auto sv = AttrLocal(st, "val"); sv && *sv == "continuous") sb.section_continuous = true;
        }
        ++ctx.block_counter;
        if (!emit(std::move(sb))) return false;
      }
    } else if (ln == "commentRangeStart") {
      ctx.RecordCommentAnchor(c);
    } else if (ln == "tbl") {
      auto table = ParseTable(ctx, c);
      ++ctx.block_counter;
      if (!emit(DocumentBlock{.kind = BlockKind::Table, .table = std::move(table)})) {
        return false;
      }
    } else if (ln == "sdt") {
      bool is_toc = false;
      std::uint32_t toc_max_lvl = 3;
      bool toc_show_pn = true;
      std::optional<WordContentControl> form_cc;
      if (auto spr = FindChildLocal(c, "sdtPr")) {
        if (auto dpo = FindChildLocal(spr, "docPartObj")) {
          if (auto gal = FindChildLocal(dpo, "docPartGallery")) {
            if (auto v = AttrLocal(gal, "val"); v && *v == "Table of Contents") is_toc = true;
          }
        }
        if (!is_toc) {
          WordContentControl cc;
          bool recognized = false;
          if (auto al = FindChildLocal(spr, "alias")) {
            if (auto v = AttrLocal(al, "val")) cc.alias = std::string(*v);
          }
          if (auto tg = FindChildLocal(spr, "tag")) {
            if (auto v = AttrLocal(tg, "val")) cc.tag = std::string(*v);
          }
          if (auto cb = FindChildLocal(spr, "checkbox")) {
            recognized = true;
            cc.kind = ContentControlKind::CheckBox;
            if (auto ck = FindChildLocal(cb, "checked")) {
              const auto v = AttrLocal(ck, "val").value_or("0");
              cc.checked = (v == "1" || v == "true");
            }
          } else if (auto dd = FindChildLocal(spr, "dropDownList")) {
            recognized = true;
            cc.kind = ContentControlKind::DropDownList;
            for (pugi::xml_node li : dd.children()) {
              if (li.type() != pugi::node_element || NodeLocalName(li) != "listItem") continue;
              if (auto dt = AttrLocal(li, "displayText"); dt && !dt->empty()) cc.options.emplace_back(*dt);
              else if (auto vv = AttrLocal(li, "value"); vv && !vv->empty()) cc.options.emplace_back(*vv);
            }
          } else if (auto cb2 = FindChildLocal(spr, "comboBox")) {
            recognized = true;
            cc.kind = ContentControlKind::DropDownList;
            for (pugi::xml_node li : cb2.children()) {
              if (li.type() != pugi::node_element || NodeLocalName(li) != "listItem") continue;
              if (auto dt = AttrLocal(li, "displayText"); dt && !dt->empty()) cc.options.emplace_back(*dt);
              else if (auto vv = AttrLocal(li, "value"); vv && !vv->empty()) cc.options.emplace_back(*vv);
            }
          } else if (auto dt = FindChildLocal(spr, "date")) {
            recognized = true;
            cc.kind = ContentControlKind::DatePicker;
            if (auto fd = AttrLocal(dt, "fullDate"); fd && !fd->empty()) {
              cc.value = std::string(fd->substr(0, std::min<std::size_t>(10, fd->size())));
            }
            if (auto df = FindChildLocal(dt, "dateFormat")) {
              if (auto v = AttrLocal(df, "val"); v && !v->empty()) cc.date_format = std::string(*v);
            }
          } else if (FindChildLocal(spr, "text")) {
            recognized = true;
            cc.kind = ContentControlKind::PlainText;
          } else if (!cc.alias.empty() || !cc.tag.empty()) {
            // Only treat untyped alias/tag SDT as PlainText if its content has no rich tables/drawings/nested SDTs.
            bool has_rich_content = false;
            if (auto content_chk = FindChildLocal(c, "sdtContent")) {
              for (pugi::xml_node sub : content_chk.children()) {
                if (sub.type() != pugi::node_element) continue;
                const std::string_view sln = NodeLocalName(sub);
                if (sln == "tbl" || sln == "sdt" || FindDescendantLocal(sub, "drawing") || FindDescendantLocal(sub, "pict")) {
                  has_rich_content = true;
                  break;
                }
              }
            }
            if (!has_rich_content) {
              recognized = true;
              cc.kind = ContentControlKind::PlainText;
            }
          }
          if (recognized) form_cc = std::move(cc);
        }
      }
      if (auto content = FindChildLocal(c, "sdtContent")) {
        if (!is_toc && form_cc.has_value()) {
          std::string content_text;
          for (pugi::xml_node sub : content.children()) {
            if (sub.type() != pugi::node_element || NodeLocalName(sub) != "p") continue;
            const std::string t = ParseParagraph(ctx, sub, nullptr).PlainText();
            if (!t.empty()) {
              if (!content_text.empty()) content_text.push_back(' ');
              content_text += t;
            }
          }
          if (form_cc->kind == ContentControlKind::CheckBox) {
            if (content_text == "\xE2\x98\x92" || content_text == "\xE2\x98\x91") form_cc->checked = true;
            if (form_cc->value.empty() && content_text != "\xE2\x98\x90" && content_text != "\xE2\x98\x91" &&
                content_text != "\xE2\x98\x92") {
              form_cc->value = content_text;
            }
          } else if (form_cc->value.empty()) {
            form_cc->value = content_text;
          }
          DocumentBlock cc_blk;
          cc_blk.kind = BlockKind::ContentControl;
          cc_blk.content_control = std::move(*form_cc);
          ++ctx.block_counter;
          if (!emit(std::move(cc_blk))) return false;
          continue;
        }
        if (is_toc) {
          DocumentBlock toc_blk;
          toc_blk.kind = BlockKind::Toc;
          toc_blk.toc.title = "Table of Contents";
          for (pugi::xml_node sub : content.children()) {
            if (sub.type() != pugi::node_element || NodeLocalName(sub) != "p") continue;
            if (auto fld = FindChildLocal(sub, "fldSimple")) {
              if (auto instr = AttrLocal(fld, "instr"); instr && instr->find("TOC") != std::string_view::npos) {
                if (auto pos = instr->find("1-"); pos != std::string_view::npos && pos + 2 < instr->size()) {
                  const char d = (*instr)[pos + 2];
                  if (d >= '1' && d <= '6') toc_max_lvl = static_cast<std::uint32_t>(d - '0');
                }
                if (instr->find("\\n") != std::string_view::npos) toc_show_pn = false;
              }
              continue;
            }
            const auto p = ParseParagraph(ctx, sub, nullptr);
            const std::string plain = p.PlainText();
            if (plain.empty()) continue;
            if (p.style_id == "TOCHeading" || (toc_blk.toc.entries.empty() && p.style_id.rfind("TOC", 0) != 0)) {
              toc_blk.toc.title = plain;
              continue;
            }
            std::uint32_t lvl = 1;
            if (p.style_id.rfind("TOC", 0) == 0 && p.style_id.size() >= 4 &&
                p.style_id[3] >= '1' && p.style_id[3] <= '6') {
              lvl = static_cast<std::uint32_t>(p.style_id[3] - '0');
            }
            std::string etitle = plain;
            std::size_t pg = 1;
            if (auto tab_pos = etitle.rfind('\t'); tab_pos != std::string::npos) {
              if (auto n = ParseInt(std::string_view(etitle).substr(tab_pos + 1)); n && *n >= 1) {
                pg = static_cast<std::size_t>(*n);
              }
              etitle = etitle.substr(0, tab_pos);
            }
            toc_blk.toc.entries.push_back(OfficeTocEntry{.level = lvl, .title = std::move(etitle), .page_number = pg});
          }
          toc_blk.toc.max_level = toc_max_lvl;
          toc_blk.toc.show_page_numbers = toc_show_pn;
          ++ctx.block_counter;
          if (!emit(std::move(toc_blk))) return false;
        } else {
          if (!EmitBodyNodes(ctx, content, emit)) return false;
        }
      }
    } else if (ln == "sectPr") {
      ParseSectPr(ctx, c);
    }
  }
  return true;
}

void LoadComments(DocxCtx& ctx, const std::string& path) {
  if (!ctx.word || !ctx.opts.include_comments ||
      !ctx.pkg.Store().FindEntry(path, ctx.pkg.Options().wps_compatibility_mode)) {
    return;
  }
  auto xml = ctx.pkg.ReadXmlPart(path);
  if (!xml.Succeeded()) return;
  struct Extension {
    std::string parent;
    bool done;
  };
  std::unordered_map<std::string, Extension> extensions;
  for (const auto& [id, rel] : ctx.rels) {
    if (rel.is_external || !ToLowerAscii(rel.type).ends_with("/commentsextended")) continue;
    auto extended = ctx.pkg.ReadXmlPart(rel.resolved_target);
    if (!extended.Succeeded()) continue;
    for (auto node : extended.Value().document_element().children()) {
      const auto key = AttrLocal(node, "paraId");
      if (!key) continue;
      const auto done = AttrLocal(node, "done").value_or("0");
      extensions[std::string(*key)] = {std::string(AttrLocal(node, "paraIdParent").value_or("")),
                                      done == "1" || done == "true" || done == "on"};
    }
  }
  std::vector<CommentMessage> messages;
  for (pugi::xml_node c : xml.Value().document_element().children()) {
    if (c.type() != pugi::node_element || NodeLocalName(c) != "comment") continue;
    auto& message = messages.emplace_back();
    auto& cm = message.comment;
    if (auto v = AttrLocal(c, "id")) cm.id = std::string(*v);
    if (auto it = ctx.comment_blocks.find(cm.id); it != ctx.comment_blocks.end() && it->second < ctx.word->blocks.size()) {
      cm.anchor = "docx:block=" + std::to_string(it->second + 1);
    }
    if (auto v = AttrLocal(c, "author")) cm.author = std::string(*v);
    if (auto v = AttrLocal(c, "initials")) cm.initials = std::string(*v);
    if (auto v = AttrLocal(c, "date")) cm.date = std::string(*v);
    for (pugi::xml_node sub : c.children()) {
      if (sub.type() == pugi::node_element && NodeLocalName(sub) == "p") {
        message.key = AttrLocal(sub, "paraId").value_or("");
        const std::string t = ParseParagraph(ctx, sub, nullptr).PlainText();
        if (!t.empty()) {
          if (!cm.text.empty()) cm.text.push_back('\n');
          cm.text.append(t);
        }
      }
    }
    if (auto it = extensions.find(message.key); it != extensions.end()) {
      message.parent = it->second.parent;
      cm.resolved = it->second.done;
    }
  }
  ctx.word->comments = GroupCommentMessages(std::move(messages));
}

void LoadNotes(DocxCtx& ctx, const std::string& path, bool is_endnote) {
  if (!ctx.word || !ctx.opts.include_footnotes ||
      !ctx.pkg.Store().FindEntry(path, ctx.pkg.Options().wps_compatibility_mode)) {
    return;
  }
  auto xml = ctx.pkg.ReadXmlPart(path);
  if (!xml.Succeeded()) return;
  RelationshipMap saved_rels;
  const bool swapped_rels = [&]() {
    RelationshipMap part_rels = ctx.pkg.LoadRelationships(path);
    if (part_rels.empty()) return false;
    saved_rels = std::move(ctx.rels);
    ctx.rels = saved_rels;
    for (auto& [k, v] : part_rels) ctx.rels[k] = std::move(v);
    return true;
  }();
  const std::string_view tag = is_endnote ? "endnote" : "footnote";
  for (pugi::xml_node c : xml.Value().document_element().children()) {
    if (c.type() != pugi::node_element || NodeLocalName(c) != tag) continue;
    if (auto t = AttrLocal(c, "type"); t && (*t == "separator" || *t == "continuationSeparator" ||
                                             *t == "continuationNotice")) {
      continue;
    }
    Footnote fn;
    fn.is_endnote = is_endnote;
    if (auto id = AttrLocal(c, "id")) fn.id = std::string(*id);
    const auto& amap = is_endnote ? ctx.endnote_blocks : ctx.footnote_blocks;
    if (auto it = amap.find(fn.id); it != amap.end() && it->second < ctx.word->blocks.size()) {
      fn.anchor_block = it->second;
    }
    for (pugi::xml_node sub : c.children()) {
      if (sub.type() == pugi::node_element && NodeLocalName(sub) == "p") {
        auto p = ParseParagraph(ctx, sub, nullptr);
        if (!p.IsEmpty()) fn.paragraphs.push_back(std::move(p));
      }
    }
    if (!fn.paragraphs.empty()) {
      if (is_endnote) ctx.word->endnotes.push_back(std::move(fn));
      else ctx.word->footnotes.push_back(std::move(fn));
    }
  }
  if (swapped_rels) ctx.rels = std::move(saved_rels);
}

void PrepareAuxiliaryPaths(const RelationshipMap& rels, std::string& styles, std::string& numbering,
                           std::string& comments, std::string& footnotes, std::string& endnotes) {
  for (const auto& [rid, rel] : rels) {
    if (rel.is_external) continue;
    const std::string lt = ToLowerAscii(rel.type);
    if (lt.ends_with("/styles")) styles = rel.resolved_target;
    else if (lt.ends_with("/numbering")) numbering = rel.resolved_target;
    else if (lt.ends_with("/comments")) comments = rel.resolved_target;
    else if (lt.ends_with("/footnotes")) footnotes = rel.resolved_target;
    else if (lt.ends_with("/endnotes")) endnotes = rel.resolved_target;
  }
}

} // namespace

OfficeResult<void> ParseDocxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc) {
  const std::string main_path = pkg.MainPartPath();
  auto xml = pkg.ReadXmlPart(main_path);
  if (!xml.Succeeded()) return OfficeResult<void>::Failure(std::move(xml.Error()));

  WordDocument& word = *doc.AsWord();
  DocxCtx ctx{pkg, options, &word, &doc.Media(), pkg.LoadRelationships(main_path), {}, {}, 0, 0, {}};

  std::string styles = "word/styles.xml", numbering = "word/numbering.xml",
              comments = "word/comments.xml", footnotes = "word/footnotes.xml",
              endnotes = "word/endnotes.xml";
  PrepareAuxiliaryPaths(ctx.rels, styles, numbering, comments, footnotes, endnotes);
  LoadStyles(ctx, styles);
  LoadNumbering(ctx, numbering);

  pugi::xml_node doc_root = xml.Value().document_element();
  if (auto bg = FindChildLocal(doc_root, "background")) {
    if (auto col = AttrLocal(bg, "color"); col && *col != "auto") {
      word.page_color_rgb = std::string(*col);
    }
  }
  pugi::xml_node body = FindChildLocal(doc_root, "body");
  if (!body) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidXml, "DOCX document.xml missing <w:body>", main_path, std::nullopt});
  }

  EmitBodyNodes(ctx, body, [&](DocumentBlock&& blk) {
    word.blocks.push_back(std::move(blk));
    return true;
  });

  std::size_t section = 0;
  for (auto& block : word.blocks) {
    if (block.kind == BlockKind::SectionBreak) section = block.section_index;
    if (block.kind != BlockKind::Image) continue;
    const auto* asset = doc.FindMedia(block.image_id);
    if (!asset || asset->width_pt.value_or(0) <= 0) continue;
    const PageSetup setup = section < word.sections.size() ? word.sections[section] : PageSetup{};
    const double printable = std::max(1.0, setup.width_pt - setup.margin_left_pt - setup.margin_right_pt);
    block.image_width_percent = std::min(100.0, 100.0 * *asset->width_pt / printable);
  }

  word.show_page_numbers = false;
  word.page_number_format = PageNumberFormat::SimpleNumber;
  ctx.running_text = true;
  for (const auto& [rid, info] : ctx.hf_refs) {
    auto it = ctx.rels.find(rid);
    if (it == ctx.rels.end() || it->second.is_external) continue;
    auto hf_xml = pkg.ReadXmlPart(it->second.resolved_target);
    if (!hf_xml.Succeeded()) continue;
    RelationshipMap saved_hf_rels;
    bool swapped_hf_rels = false;
    if (RelationshipMap hf_rels = pkg.LoadRelationships(it->second.resolved_target); !hf_rels.empty()) {
      saved_hf_rels = std::move(ctx.rels);
      ctx.rels = saved_hf_rels;
      for (auto& [k, v] : hf_rels) ctx.rels[k] = std::move(v);
      swapped_hf_rels = true;
    }
    HeaderFooter hf;
    hf.is_footer = info.first;
    hf.kind = info.second == "first" ? HeaderFooterVariant::First
             : info.second == "even" ? HeaderFooterVariant::Even : HeaderFooterVariant::Default;
    for (pugi::xml_node c : hf_xml.Value().document_element().children()) {
      if (c.type() != pugi::node_element) continue;
      if (NodeLocalName(c) == "p") {
        auto p = ParseParagraph(ctx, c, nullptr);
        if (p.style_id == "PageNumber" && std::any_of(p.runs.begin(), p.runs.end(),
            [](const auto& r) { return r.page_field.has_value(); })) {
          const auto format = PageNumberPreset(p, word.page_number_format);
          if (!format) {
            hf.paragraphs.push_back(std::move(p));
            continue;
          }
          word.page_number_format = *format;
          if (p.align != ParagraphAlign::Default) word.page_number_align = p.align;
        } else if (!p.IsEmpty()) {
          hf.paragraphs.push_back(std::move(p));
        }
      } else if (NodeLocalName(c) == "tbl") {
        hf.tables.push_back(ParseTable(ctx, c));
      }
    }
    if (swapped_hf_rels) ctx.rels = std::move(saved_hf_rels);
    if (!hf.paragraphs.empty() || !hf.tables.empty()) {
      const std::string plain = hf.PlainText();
      if (hf.kind == HeaderFooterVariant::First) {
        if (!hf.is_footer && word.first_page_header_text.empty()) word.first_page_header_text = plain;
        if (hf.is_footer && word.first_page_footer_text.empty()) word.first_page_footer_text = plain;
      } else if (hf.kind == HeaderFooterVariant::Even) {
        word.different_odd_even = true;
        if (!hf.is_footer && word.even_page_header_text.empty()) word.even_page_header_text = plain;
        if (hf.is_footer && word.even_page_footer_text.empty()) word.even_page_footer_text = plain;
      } else {
        if (!hf.is_footer && word.header_text.empty()) word.header_text = plain;
        if (hf.is_footer && word.footer_text.empty()) word.footer_text = plain;
      }
      word.headers_footers.push_back(std::move(hf));
    }
  }

  ctx.running_text = false;
  LoadComments(ctx, comments);
  LoadNotes(ctx, footnotes, false);
  LoadNotes(ctx, endnotes, true);
  return OfficeResult<void>::Success();
}

OfficeResult<void> StreamDocxBlocks(const PackageImpl& pkg,
                                    std::function<bool(const DocumentBlock&)> on_block) {
  const std::string main_path = pkg.MainPartPath();
  auto xml = pkg.ReadXmlPart(main_path);
  if (!xml.Succeeded()) return OfficeResult<void>::Failure(std::move(xml.Error()));

  ParseOptions opts;
  DocxCtx ctx{pkg, opts, nullptr, nullptr, pkg.LoadRelationships(main_path), {}, {}, 0, 0, {}};
  std::string styles = "word/styles.xml", numbering = "word/numbering.xml",
              comments = "word/comments.xml", footnotes = "word/footnotes.xml",
              endnotes = "word/endnotes.xml";
  PrepareAuxiliaryPaths(ctx.rels, styles, numbering, comments, footnotes, endnotes);
  LoadStyles(ctx, styles);
  LoadNumbering(ctx, numbering);

  pugi::xml_node body = FindChildLocal(xml.Value().document_element(), "body");
  if (!body) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::InvalidXml, "DOCX document.xml missing <w:body>", main_path, std::nullopt});
  }
  EmitBodyNodes(ctx, body, [&](DocumentBlock&& blk) { return on_block(blk); });
  return OfficeResult<void>::Success();
}

} // namespace huxerui::office::internal

namespace huxerui::office {

std::vector<OfficeComment> WordReader::ReadComments() const {
  WordDocument word;
  ParseOptions options;
  internal::DocxCtx ctx{*impl_, options, &word, nullptr, impl_->LoadRelationships(impl_->MainPartPath()), {}, {}, 0, 0, {}};
  std::string styles, numbering, comments = "word/comments.xml", footnotes, endnotes;
  internal::PrepareAuxiliaryPaths(ctx.rels, styles, numbering, comments, footnotes, endnotes);
  internal::LoadComments(ctx, comments);
  return std::move(word.comments);
}

} // namespace huxerui::office
