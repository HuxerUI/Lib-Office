#include "internal/view_surfaces.h"
#include "internal/comments.h"
#include "internal/controller_access.h"
#include "internal/microtex_backend.h"
#include "internal/paint.h"
#include "internal/para_layout.h"
#include "internal/rich_text.h"
#include "internal/opc.h"
#include "internal/word_fields.h"
#include "internal/text_util.h"

#include <huxerui/file_drop.h>
#include <huxerui/huxerui.h>
#include <huxerui_office_resources.h>

#include <algorithm>
#include <array>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace huxerui::office::internal {
namespace {

namespace strings = huxerui_office::strings;

Font MakeRunFont(const std::string& family, float size, FontWeight weight, FontSlant slant) {
  Font f = (family.empty() || family == "System")
               ? Font::System(size)
               : ((family == "Monospace" || family == "Consolas" || family == "Courier New" ||
                   family == "Cascadia Mono")
                      ? Font::Monospace(size)
                      : Font::Named(family, size));
  return f.WithWeight(weight).WithSlant(slant);
}

Color ParseHighlightColor(const std::string& hl) {
  if (hl == "yellow") return Color::Rgb(255, 245, 157);
  if (hl == "green") return Color::Rgb(167, 243, 180);
  if (hl == "cyan") return Color::Rgb(165, 243, 252);
  if (hl == "magenta") return Color::Rgb(245, 186, 252);
  if (hl == "red") return Color::Rgb(254, 202, 202);
  if (hl == "blue") return Color::Rgb(191, 219, 254);
  if (hl == "darkBlue") return Color::Rgb(30, 64, 175);
  if (hl == "darkCyan") return Color::Rgb(14, 116, 144);
  if (hl == "darkGreen") return Color::Rgb(22, 101, 52);
  if (hl == "darkMagenta") return Color::Rgb(134, 25, 143);
  if (hl == "darkRed") return Color::Rgb(153, 27, 27);
  if (hl == "darkYellow") return Color::Rgb(161, 98, 7);
  if (hl == "darkGray") return Color::Rgb(156, 163, 175);
  if (hl == "lightGray") return Color::Rgb(229, 231, 235);
  if (hl == "black") return Color::Rgb(31, 35, 40);
  return ParseHexColor(hl, Color::Rgb(255, 245, 157));
}

float WordPointScale(const WordViewOptions& options) {
  return std::max(1.0F, options.page_width) / static_cast<float>(PageSetup{}.width_pt);
}

float ParagraphBaseFontSize(const OfficeParagraph& p) {
  for (const auto& r : p.runs) {
    if (!r.is_deletion && !r.hidden && r.font_size_pt.has_value()) {
      return std::clamp(static_cast<float>(*r.font_size_pt), 1.0F, 1638.0F);
    }
  }
  if (p.heading_level == 1) return 16.0F;
  if (p.heading_level == 2) return 13.5F;
  if (p.heading_level == 3) return 12.0F;
  if (p.heading_level == 4) return 11.0F;
  if (p.heading_level == 5 || p.heading_level == 6) return 10.5F;
  return 11.0F;
}

FontWeight ParagraphBaseWeight(const OfficeParagraph& p) {
  if (p.heading_level == 1) return FontWeight::Bold;
  if (p.heading_level >= 2 && p.heading_level <= 5) return FontWeight::SemiBold;
  return FontWeight::Regular;
}

AttributedText BuildEditableParagraphAttributedText(const OfficeParagraph& p, float scale, bool show_tracked,
                                                    Color default_ink = Color::Rgb(28, 33, 41)) {
  // Build AttributedText whose PlainText() matches p.PlainText() 1:1 in UTF-16 offsets!
  // List markers are painted separately in the left gutter so offsets never shift!
  std::vector<TextSpan> spans;
  const float base_sz = ParagraphBaseFontSize(p) * scale;
  const FontWeight base_w = ParagraphBaseWeight(p);
  const Color ink = default_ink;
  const Color heading_blue = (p.heading_level == 1 || p.heading_level == 2)
                                 ? Color::Rgb(47, 84, 150)
                                 : (p.heading_level == 3 ? Color::Rgb(31, 55, 99) : ink);
  const Color link_blue = Color::Rgb(5, 99, 193);
  const Color rev_crimson = Color::Rgb(181, 8, 46);

  for (const auto& r : p.runs) {
    if (r.is_deletion || r.hidden || r.text.empty()) continue;
    float sz = r.font_size_pt.has_value()
                   ? std::clamp(static_cast<float>(*r.font_size_pt), 1.0F, 1638.0F) * scale
                   : base_sz;
    if (r.superscript || r.subscript) sz = sz * 0.74F;

    const FontWeight w = r.bold ? FontWeight::Bold : r.font_size_pt ? FontWeight::Regular : base_w;
    const FontSlant sl = (r.italic || p.heading_level == 6) ? FontSlant::Italic : FontSlant::Normal;
    Color fg = (p.heading_level >= 1 && p.heading_level <= 3) ? heading_blue : ink;
    if (r.is_insertion && show_tracked) {
      fg = rev_crimson;
    } else if (!r.color_rgb.empty()) {
      fg = ParseHexColor(r.color_rgb, fg);
    } else if (!r.hyperlink.empty()) {
      fg = link_blue;
    }

    TextDecoration deco = TextDecoration::None;
    if (r.underline || (!r.hyperlink.empty() && r.color_rgb.empty()) || (r.is_insertion && show_tracked)) {
      deco = deco | TextDecoration::Underline;
    }
    if (r.strikethrough) {
      deco = deco | TextDecoration::StrikeThrough;
    }

    std::optional<Color> bg;
    if (!r.highlight.empty()) {
      bg = ParseHighlightColor(r.highlight);
    } else if (r.monospace && p.style_id != "Code") {
      bg = Color::Rgb(241, 244, 248);
    }

    TextSpanStyle st;
    st.foreground = fg;
    st.background = bg;
    if (deco != TextDecoration::None) st.decoration = deco;
    auto append = [&](std::string_view text, bool east_asian) {
      const auto& family = east_asian ? r.east_asia_font : r.font_family;
      st.font = MakeRunFont(r.monospace && family.empty() ? "Monospace" : family, sz, w, sl);
      spans.push_back(TextSpan(std::string(text)).Style(st));
    };
    if (r.east_asia_font.empty() || r.east_asia_font == r.font_family) {
      append(r.text, false);
      continue;
    }
    // Keep adjacent characters in the same script together for native shaping.
    std::size_t begin = 0;
    bool east_asian = false;
    for (std::size_t pos = 0; pos < r.text.size();) {
      const auto lead = static_cast<unsigned char>(r.text[pos]);
      const auto len = std::min(Utf8CharLen(lead), r.text.size() - pos);
      const auto unit = std::string_view(r.text).substr(pos, len);
      const bool ea = (unit >= "\u2e80" && unit <= "\u9fff") || (unit >= "\uac00" && unit <= "\ud7af") ||
                      (unit >= "\uf900" && unit <= "\ufaff") || (unit >= "\uff01" && unit <= "\uffef") ||
                      (unit >= "\U00020000" && unit <= "\U000323af");
      if (ea != east_asian) {
        if (pos > begin) append(std::string_view(r.text).substr(begin, pos - begin), east_asian);
        begin = pos;
        east_asian = ea;
      }
      pos += len;
    }
    append(std::string_view(r.text).substr(begin), east_asian);
  }

  if (spans.empty()) {
    return AttributedText("");
  }
  return AttributedText(std::move(spans));
}

struct WordFragment {
  std::size_t page_index = 0;
  Point text_origin{};
  Rect box_rect{};
};

// Each editable paragraph or cell retains one UTF-16 range even when displayed on several pages.
struct WordSlot : WordFragment {
  bool is_table_cell = false;
  bool is_textbox = false;
  std::size_t block_index = 0;
  std::size_t row = 0;
  std::size_t col = 0;

  TextOffset doc_start = 0;
  TextOffset doc_end = 0;
  std::string plain_text;

  std::vector<WordFragment> continuations;
  Rect marker_rect{};
  std::string marker_text;
  float marker_font_px = 14.0F;
  bool is_checklist = false;
  bool checklist_checked = false;
  bool is_quote = false;
  bool has_tracked_changes = false;
  bool is_hit = false;
  Color shading = Color::Transparent();
  Color cell_fill = Color::Transparent();
  bool cell_is_header = false;
  bool table_show_borders = true;
  TableBorderPreset table_border_preset = TableBorderPreset::All;
  Color table_border_color = Color::Rgb(208, 214, 224);
  float table_border_width = 0.75F;
  CellBorderStyle cell_border_top = CellBorderStyle::None;
  CellBorderStyle cell_border_bottom = CellBorderStyle::None;
  CellBorderStyle cell_border_left = CellBorderStyle::None;
  CellBorderStyle cell_border_right = CellBorderStyle::None;
  CellBorderStyle cell_border_diag_down = CellBorderStyle::None;
  CellBorderStyle cell_border_diag_up = CellBorderStyle::None;
  Color cell_border_color = Color::Rgb(208, 214, 224);
  std::vector<OfficeTable> cell_nested_tables;
  float cell_text_h = 0.0F;

  std::shared_ptr<const ParagraphLayout> layout;

  TextOffset Length() const noexcept { return doc_end - doc_start; }

  template <class Visit>
  void ForEachFragment(Visit visit) const {
    visit(static_cast<const WordFragment&>(*this));
    for (const auto& part : continuations) visit(part);
  }

  bool Intersects(Rect rect) const {
    return box_rect.Intersects(rect) || std::any_of(continuations.begin(), continuations.end(),
        [&](const auto& part) { return part.box_rect.Intersects(rect); });
  }

  const WordFragment& FragmentAt(float local_y) const {
    for (auto it = continuations.rbegin(); it != continuations.rend(); ++it) {
      if (local_y >= it->box_rect.y - it->text_origin.y - 0.01F) return *it;
    }
    return *this;
  }

  Rect ToCanvas(Rect local) const {
    const auto origin = FragmentAt(local.y + local.height * 0.5F).text_origin;
    local.x += origin.x;
    local.y += origin.y;
    return local;
  }
};

struct LaidOutTableMeta {
  std::size_t block_index = 0;
  std::size_t page_index = 0;
  Rect bounds{};
  Rect add_row_btn{};
  Rect add_col_btn{};
  std::size_t row_count = 0;
  std::size_t col_count = 0;
  bool show_borders = true;
  bool has_header_row = false;
  TableBorderPreset border_preset = TableBorderPreset::All;
  TableBorderSides border_sides;
  float border_width = 0.75F;
  Color border_color = Color::Rgb(208, 214, 224);
  std::vector<float> col_x;
  std::vector<float> col_widths;
  std::vector<float> row_y;
  std::vector<float> row_heights;
};

struct LaidOutBlockVisual {
  BlockKind kind = BlockKind::Paragraph;
  std::size_t block_index = 0;
  std::size_t page_index = 0;
  Rect bounds{};
  std::string caption;
  std::optional<ImageAsset> image;
  std::optional<OfficeChart> chart;
  std::optional<OfficeVideo> video;
  std::optional<OfficeToc> toc;
  std::vector<float> toc_entry_widths;
  std::optional<WordShape> shape;
  std::optional<WordContentControl> content_control;
  float cc_inline_width = 0.0F;
  std::string textbox_text;
  bool section_continuous = false;
  ImageWrapMode wrap = ImageWrapMode::Inline;
};

struct RunningText {
  float y = 0;
  std::shared_ptr<const ParagraphLayout> layout;
};

struct LaidOutColumnBand {
  float top_y = 0.0F;
  float bottom_y = 0.0F;
  std::vector<float> sep_xs;
};

struct LaidOutPageNote {
  std::size_t index = 0;
  bool is_endnote = false;
  std::string id;
  Rect bounds{};
  Point text_origin{};
  std::optional<ParagraphLayout> layout;
};

struct LaidOutPage {
  std::size_t page_number = 1;
  Rect paper_rect{};
  EdgeInsets margins{};
  std::size_t section = 0;
  Rect content_rect{};
  RunningText header;
  RunningText footer;
  std::vector<LaidOutColumnBand> column_bands;
  float footnote_rule_y = 0.0F;
  std::vector<LaidOutPageNote> footnotes;
  float endnote_rule_y = 0.0F;
  std::vector<LaidOutPageNote> endnotes;
};

struct LaidOutRepeatHeaderCell {
  std::size_t page_index = 0;
  Rect box_rect{};
  Point text_origin{};
  Color fill = Color::Rgb(241, 245, 251);
  Color border_color = Color::Rgb(208, 214, 224);
  float border_width = 0.75F;
  TableBorderPreset border_preset = TableBorderPreset::All;
  bool show_borders = true;
  std::shared_ptr<const ParagraphLayout> layout;
};

struct LaidOutEquation {
  std::size_t block_index = 0;
  std::size_t expr_index = 0;
  std::size_t page_index = 0;
  Rect bounds{};          // outer hit/selection frame
  Rect dropdown_rect{};   // right-side Word-style equation dropdown chevron button
  Point content_origin{}; // top-left origin for MicroTeXLayoutBatch::Paint
  std::string expression;
  std::shared_ptr<const MicroTeXLayoutBatch> batch;
};

inline std::uint64_t Fnv1aMix(std::uint64_t h, std::uint64_t v) noexcept {
  h ^= v;
  return h * 1099511628211ULL;
}

inline std::uint64_t Fnv1aBytes(std::uint64_t h, std::string_view sv) noexcept {
  for (unsigned char c : sv) {
    h ^= static_cast<std::uint64_t>(c);
    h *= 1099511628211ULL;
  }
  return Fnv1aMix(h, sv.size());
}

inline std::uint64_t QuantizeFloat(float v) noexcept {
  return static_cast<std::uint64_t>(static_cast<std::int64_t>(std::llround(v * 100.0F)));
}

inline std::uint64_t HashColor(Color c) noexcept {
  std::uint64_t h = 14695981039346656037ULL;
  h = Fnv1aMix(h, QuantizeFloat(c.red));
  h = Fnv1aMix(h, QuantizeFloat(c.green));
  h = Fnv1aMix(h, QuantizeFloat(c.blue));
  h = Fnv1aMix(h, QuantizeFloat(c.alpha));
  return h;
}

inline bool ParamsEqual(const ParagraphLayoutParams& a, const ParagraphLayoutParams& b) noexcept {
  return a.indent == b.indent &&
         std::fabs(a.line_spacing - b.line_spacing) <= 1e-6 &&
         a.height == b.height &&
         a.align == b.align &&
         a.tab_stops == b.tab_stops &&
         std::fabs(a.zoom - b.zoom) <= 1e-4F &&
         a.exclusion == b.exclusion &&
         a.split_lines == b.split_lines;
}

inline std::uint64_t HashParagraphKey(const OfficeParagraph& p, const ParagraphLayoutParams& params,
                                      float point_scale, bool show_tracked, Color ink) noexcept {
  std::uint64_t h = 14695981039346656037ULL;
  h = Fnv1aMix(h, static_cast<std::uint64_t>(p.heading_level));
  h = Fnv1aBytes(h, p.style_id);
  h = Fnv1aMix(h, static_cast<std::uint64_t>(p.align));
  h = Fnv1aMix(h, QuantizeFloat(static_cast<float>(p.line_spacing)));
  h = Fnv1aMix(h, static_cast<std::uint64_t>(p.line_height.rule));
  h = Fnv1aMix(h, QuantizeFloat(static_cast<float>(p.line_height.points)));
  h = Fnv1aMix(h, p.runs.size());
  for (const auto& r : p.runs) {
    h = Fnv1aBytes(h, r.text);
    h = Fnv1aBytes(h, r.font_family);
    h = Fnv1aBytes(h, r.east_asia_font);
    h = Fnv1aBytes(h, r.color_rgb);
    h = Fnv1aBytes(h, r.highlight);
    h = Fnv1aBytes(h, r.hyperlink);
    const std::uint64_t flags = (r.bold ? 1ULL : 0ULL) | (r.italic ? 2ULL : 0ULL) |
                                (r.underline ? 4ULL : 0ULL) | (r.strikethrough ? 8ULL : 0ULL) |
                                (r.superscript ? 16ULL : 0ULL) | (r.subscript ? 32ULL : 0ULL) |
                                (r.monospace ? 64ULL : 0ULL) | (r.is_insertion ? 128ULL : 0ULL) |
                                (r.is_deletion ? 256ULL : 0ULL) | (r.hidden ? 512ULL : 0ULL) |
                                (r.font_size_pt.has_value() ? 1024ULL : 0ULL);
    h = Fnv1aMix(h, flags);
    if (r.font_size_pt.has_value()) {
      h = Fnv1aMix(h, QuantizeFloat(static_cast<float>(*r.font_size_pt)));
    }
  }
  h = Fnv1aMix(h, QuantizeFloat(params.indent.first_offset));
  h = Fnv1aMix(h, QuantizeFloat(params.indent.rest_offset));
  h = Fnv1aMix(h, QuantizeFloat(params.indent.first_width));
  h = Fnv1aMix(h, QuantizeFloat(params.indent.rest_width));
  h = Fnv1aMix(h, QuantizeFloat(params.indent.origin_shift));
  h = Fnv1aMix(h, static_cast<std::uint64_t>(params.align));
  h = Fnv1aMix(h, QuantizeFloat(params.zoom));
  h = Fnv1aMix(h, QuantizeFloat(params.exclusion.until_y));
  h = Fnv1aMix(h, QuantizeFloat(params.exclusion.left_cut));
  h = Fnv1aMix(h, QuantizeFloat(params.exclusion.right_cut));
  h = Fnv1aMix(h, params.split_lines ? 1ULL : 0ULL);
  h = Fnv1aMix(h, params.tab_stops.size());
  h = Fnv1aMix(h, QuantizeFloat(point_scale));
  h = Fnv1aMix(h, show_tracked ? 1ULL : 0ULL);
  h = Fnv1aMix(h, HashColor(ink));
  return h;
}

struct WordEditTarget {
  WordPosition first;
  WordPosition last;
  std::size_t row = 0;
  std::size_t col = 0;

  bool Replace(const OfficeController& controller, std::string_view text) const {
    if (first.block == last.block && first.utf16 == last.utf16 && text.empty()) return true;
    const auto kind = controller.Document()->AsWord()->blocks[first.block].kind;
    if (kind == BlockKind::Table) {
      return controller.Word().ReplaceTableCellRange(first.block, row, col, first.utf16, last.utf16, text);
    }
    if (kind == BlockKind::TextBox) {
      return controller.Word().ReplaceTextBoxRange(first.block, first.utf16, last.utf16, text);
    }
    return ControllerAccess::ReplaceWordRange(controller, first, last, text);
  }
};

// The controller retains the confirmed selection and runs until the IME commits.
struct WordComposition {
  OfficeController owner;
  std::shared_ptr<const OfficeDocument> document;
  WordSelection confirmed_selection;
  WordEditTarget target;
  TextRange current;
  TextSelection selection;
  std::optional<OfficeRun> pending;
  std::string text;
  bool updated = false;

  bool IsCurrent() const {
    return owner.Document() == document.get() && owner.Word().Selection() == confirmed_selection;
  }

  void Replace(TextRange range, std::string_view inserted) {
    const auto start = Utf16OffsetToUtf8Byte(text, range.start - current.start);
    const auto end = Utf16OffsetToUtf8Byte(text, range.end - current.start);
    text.replace(start, end - start, inserted);
    current.end += static_cast<TextOffset>(Utf8ToUtf16Len(inserted)) - (range.end - range.start);
    updated = true;
  }

  OfficeParagraph PreviewParagraph(const WordDocument& word) const {
    const auto& first = target.first;
    const auto& last = target.last;
    auto paragraph = word.blocks[first.block].paragraph;
    auto style = ResolveRangeStyle(first.block, first.utf16, last.block, last.utf16, pending,
        [&](std::size_t i) -> const auto& { return word.blocks[i].paragraph; });
    const auto& tail = first.block == last.block ? paragraph : word.blocks[last.block].paragraph;
    const std::string_view line = text;
    ReplaceRunRange(paragraph, first.utf16, tail, last.utf16, std::move(style), std::span(&line, 1),
                    ParagraphBreakStyle::SoftBreak);
    return paragraph;
  }

  void PreviewNested(std::vector<OfficeParagraph>& paragraphs) const {
    ReplaceNestedRange(paragraphs, ParagraphBreakStyle::Word, target.first.utf16, target.last.utf16, text, pending);
  }
};

struct WordLayoutEngine {
  std::vector<LaidOutPage> pages;
  std::vector<WordSlot> slots;
  std::vector<LaidOutTableMeta> tables;
  std::vector<LaidOutRepeatHeaderCell> repeat_headers;
  std::vector<LaidOutBlockVisual> visuals;
  std::vector<LaidOutEquation> equations;
  TextOffset total_length = 0;
  float total_height = 600.0F;
  float total_width = 800.0F;
  float canvas_width = 800.0F;
  bool page_mode = true;
  float zoom = 1.0F;
  float point_scale = 1.0F;
  std::uint64_t doc_rev = 0;
  std::uint64_t ui_rev = 0;
  bool valid = false;

  struct CachedImage {
    std::size_t byte_size = 0;
    ImageAsset asset;
    std::uint64_t last_gen = 0;
  };
  struct CachedParagraph {
    OfficeParagraph para;
    ParagraphLayoutParams params;
    float point_scale = 1.0F;
    bool show_tracked = true;
    Color ink{};
    std::shared_ptr<const ParagraphLayout> layout;
    std::uint64_t last_gen = 0;
  };
  struct CachedEquation {
    std::string expr;
    int mfs_q = 0;
    int max_mw_q = 0;
    Color ink{};
    std::shared_ptr<const MicroTeXLayoutBatch> batch;
    std::uint64_t last_gen = 0;
  };
  std::uint64_t cache_gen_ = 0;
  std::unordered_map<std::string, CachedImage> image_cache;
  std::unordered_map<std::uint64_t, std::vector<CachedParagraph>> para_cache;
  std::unordered_map<std::uint64_t, std::vector<CachedEquation>> equation_cache;
  std::unordered_map<std::string, float> toc_width_cache;

  std::shared_ptr<const ParagraphLayout> GetOrBuildParagraphLayout(
      TextMeasurer& measurer, const OfficeParagraph& para, const TextStyle& base_style,
      const ParagraphLayoutParams& params, float scale, bool show_tracked, Color ink) {
    const std::uint64_t h = HashParagraphKey(para, params, scale, show_tracked, ink);
    auto& bucket = para_cache[h];
    for (auto& entry : bucket) {
      if (entry.show_tracked == show_tracked &&
          std::fabs(entry.point_scale - scale) <= 1e-4F &&
          entry.ink == ink &&
          ParamsEqual(entry.params, params) &&
          entry.para == para) {
        entry.last_gen = cache_gen_;
        return entry.layout;
      }
    }
    const AttributedText attr = BuildEditableParagraphAttributedText(para, scale, show_tracked, ink);
    auto built = std::make_shared<const ParagraphLayout>(ParagraphLayout::Build(measurer, attr, base_style, params));
    bucket.push_back(CachedParagraph{
        .para = para,
        .params = params,
        .point_scale = scale,
        .show_tracked = show_tracked,
        .ink = ink,
        .layout = built,
        .last_gen = cache_gen_,
    });
    return built;
  }

  std::shared_ptr<const ParagraphLayout> GetOrBuildInsetParagraphLayout(
      TextMeasurer& measurer, const OfficeParagraph& p, float width, float scale,
      Color ink, bool show_tracked, bool split, ParagraphAlign fallback) {
    ParagraphLayoutParams params;
    params.indent = ComputeParagraphIndentGeometry(width,
        static_cast<float>(p.indent_left_pt) * scale, static_cast<float>(p.indent_right_pt) * scale,
        static_cast<float>(p.first_line_indent_pt) * scale, 1.0F);
    params.indent.first_offset += params.indent.origin_shift;
    params.indent.rest_offset += params.indent.origin_shift;
    params.indent.origin_shift = 0;
    params.align = p.align == ParagraphAlign::Default ? fallback : p.align;
    params.line_spacing = p.line_spacing;
    params.height = p.line_height;
    params.tab_stops = p.tab_stops;
    params.zoom = scale;
    params.split_lines = split;
    const auto font = MakeRunFont(p.runs.empty() ? std::string{} : p.runs.front().font_family,
        ParagraphBaseFontSize(p) * scale, ParagraphBaseWeight(p), FontSlant::Normal);
    return GetOrBuildParagraphLayout(measurer, p, TextStyle{font, ink}, params, scale, show_tracked, ink);
  }

  std::shared_ptr<const MicroTeXLayoutBatch> GetOrBuildEquationBatch(
      TextMeasurer& measurer, const std::string& expr, float mfs, float max_mw, Color ink) {
    const int mfs_q = static_cast<int>(std::lround(mfs * 10.0F));
    const int max_mw_q = static_cast<int>(std::lround(max_mw * 10.0F));
    std::uint64_t h = Fnv1aBytes(14695981039346656037ULL, expr);
    h = Fnv1aMix(h, static_cast<std::uint64_t>(mfs_q));
    h = Fnv1aMix(h, static_cast<std::uint64_t>(max_mw_q));
    h = Fnv1aMix(h, HashColor(ink));
    auto& bucket = equation_cache[h];
    for (auto& entry : bucket) {
      if (entry.mfs_q == mfs_q && entry.max_mw_q == max_mw_q && entry.ink == ink && entry.expr == expr) {
        entry.last_gen = cache_gen_;
        return entry.batch;
      }
    }
    auto built = std::make_shared<const MicroTeXLayoutBatch>(BuildMicroTeXLayoutBatch(measurer, expr, mfs, max_mw, ink));
    bucket.push_back(CachedEquation{
        .expr = expr,
        .mfs_q = mfs_q,
        .max_mw_q = max_mw_q,
        .ink = ink,
        .batch = built,
        .last_gen = cache_gen_,
    });
    return built;
  }

  void PruneStaleCaches() {
    if (para_cache.size() > 512) {
      for (auto it = para_cache.begin(); it != para_cache.end();) {
        auto& vec = it->second;
        std::erase_if(vec, [&](const CachedParagraph& e) { return e.last_gen + 2 < cache_gen_; });
        it = vec.empty() ? para_cache.erase(it) : std::next(it);
      }
    }
    if (equation_cache.size() > 128) {
      for (auto it = equation_cache.begin(); it != equation_cache.end();) {
        auto& vec = it->second;
        std::erase_if(vec, [&](const CachedEquation& e) { return e.last_gen + 2 < cache_gen_; });
        it = vec.empty() ? equation_cache.erase(it) : std::next(it);
      }
    }
    if (image_cache.size() > 64) {
      for (auto it = image_cache.begin(); it != image_cache.end();) {
        it = (it->second.last_gen + 2 < cache_gen_) ? image_cache.erase(it) : std::next(it);
      }
    }
    if (toc_width_cache.size() > 256) {
      toc_width_cache.clear();
    }
  }

  void Rebuild(TextMeasurer& measurer, const OfficeDocument& doc, const WordDocument& word,
               float viewport_width, float z, bool is_page_mode, bool show_tracked,
               const WordViewOptions& opts, const std::unordered_set<std::size_t>& hit_set,
               std::uint64_t d_rev, std::uint64_t u_rev, const WordComposition* preview) {
    ++cache_gen_;
    pages.clear();
    slots.clear();
    tables.clear();
    repeat_headers.clear();
    visuals.clear();
    equations.clear();
    total_length = 0;
    zoom = z;
    point_scale = WordPointScale(opts) * z;
    page_mode = is_page_mode;
    canvas_width = std::max(360.0F, viewport_width);
    doc_rev = d_rev;
    ui_rev = u_rev;

    const float top_pad = page_mode ? 22.0F : 0.0F;
    const float page_gap = page_mode ? 22.0F * z : 0.0F;

    const bool narrow_web = (!page_mode && canvas_width < 600.0F);
    float cur_paper_w = narrow_web ? canvas_width : (std::max(420.0F, canvas_width / std::max(0.5F, z)) * z);
    float cur_paper_h = 1'000'000.0F * z;
    float cur_page_x = 0.0F;
    EdgeInsets margins = narrow_web ? EdgeInsets::Symmetric(16.0F, 18.0F) : EdgeInsets::Symmetric(36.0F, 28.0F);
    std::size_t section = 0;
    float full_content_w = std::max(240.0F, cur_paper_w - (margins.left + margins.right) * point_scale);
    std::uint32_t col_n = 1;
    float col_gutter = 0.0F;
    bool col_sep = false;
    std::vector<float> col_xs{0.0F};
    std::vector<float> col_ws{full_content_w};
    std::vector<float> col_sep_rel_xs;
    float band_top_y = 0.0F;
    float band_max_y = 0.0F;

    auto apply_section = [&](std::size_t sec_idx) {
      if (!page_mode) return;
      section = word.sections.empty() ? 0 : std::min(sec_idx, word.sections.size() - 1);
      const PageSetup& sec = word.sections.empty() ? PageSetup{} : word.sections[section];
      const float width_pt = static_cast<float>(std::clamp(sec.width_pt, 36.0, 3168.0));
      const float height_pt = static_cast<float>(std::clamp(sec.height_pt, 36.0, 3168.0));
      cur_paper_w = width_pt * point_scale;
      cur_paper_h = height_pt * point_scale;
      margins = {
          .top = std::clamp(static_cast<float>(sec.margin_top_pt), 0.0F, height_pt),
          .right = std::clamp(static_cast<float>(sec.margin_right_pt), 0.0F, width_pt),
          .bottom = std::clamp(static_cast<float>(sec.margin_bottom_pt), 0.0F, height_pt),
          .left = std::clamp(static_cast<float>(sec.margin_left_pt), 0.0F, width_pt),
      };
      cur_page_x = std::max(20.0F, (canvas_width - cur_paper_w) * 0.5F);
      full_content_w = std::max(80.0F, cur_paper_w - (margins.left + margins.right) * point_scale);
      const std::uint32_t sc = (sec_idx == 0 && word.sections.size() <= 1 && sec.columns <= 1)
                                   ? std::max(sec.columns, word.columns)
                                   : sec.columns;
      col_n = std::clamp<std::uint32_t>(sc, 1, 4);
      col_gutter = (col_n > 1)
                       ? std::clamp(static_cast<float>(sec.column_spacing_pt) * point_scale, 4.0F * z,
                                    full_content_w * 0.25F)
                       : 0.0F;
      col_sep = (col_n > 1) && sec.column_separator;
      col_xs.clear();
      col_ws.clear();
      col_sep_rel_xs.clear();
      const float avail_w = std::max(80.0F, full_content_w - col_gutter * static_cast<float>(col_n - 1));
      if (col_n > 1 && sec.column_widths_pt.size() == col_n) {
        double sum_w = 0.0;
        for (double wv : sec.column_widths_pt) sum_w += std::max(18.0, wv);
        float rx = 0.0F;
        for (std::uint32_t ci = 0; ci < col_n; ++ci) {
          const float cw = std::max(40.0F, avail_w * static_cast<float>(std::max(18.0, sec.column_widths_pt[ci]) / sum_w));
          col_xs.push_back(rx);
          col_ws.push_back(cw);
          if (ci + 1 < col_n) col_sep_rel_xs.push_back(rx + cw + col_gutter * 0.5F);
          rx += cw + col_gutter;
        }
      } else {
        const float each_w = std::max(40.0F, avail_w / static_cast<float>(col_n));
        float rx = 0.0F;
        for (std::uint32_t ci = 0; ci < col_n; ++ci) {
          col_xs.push_back(rx);
          col_ws.push_back(each_w);
          if (ci + 1 < col_n) col_sep_rel_xs.push_back(rx + each_w + col_gutter * 0.5F);
          rx += each_w + col_gutter;
        }
      }
    };

    auto flush_col_band = [&](float cur_y_val) {
      if (!page_mode || pages.empty() || !col_sep || col_sep_rel_xs.empty()) return;
      const float bot = std::min(std::max(band_max_y, cur_y_val),
                                 pages.back().content_rect.y + pages.back().content_rect.height);
      if (bot <= band_top_y + 4.0F) return;
      LaidOutColumnBand band;
      band.top_y = band_top_y;
      band.bottom_y = bot;
      const float ox = pages.back().content_rect.x;
      for (float rx : col_sep_rel_xs) band.sep_xs.push_back(ox + rx);
      pages.back().column_bands.push_back(std::move(band));
    };

    float next_page_y = top_pad;
    auto start_new_page = [&]() -> LaidOutPage& {
      const std::size_t idx = pages.size();
      const float py = next_page_y;
      LaidOutPage pg;
      pg.page_number = idx + 1;
      pg.paper_rect = {cur_page_x, py, cur_paper_w, cur_paper_h};
      pg.margins = margins;
      pg.section = section;
      const float body_h = cur_paper_h - (margins.top + margins.bottom) * point_scale;
      pg.content_rect = {cur_page_x + margins.left * point_scale, py + margins.top * point_scale,
                         full_content_w, std::max(120.0F, body_h)};
      next_page_y = py + cur_paper_h + page_gap;
      pages.push_back(std::move(pg));
      band_top_y = pages.back().content_rect.y;
      band_max_y = band_top_y;
      return pages.back();
    };

    apply_section(0);
    start_new_page();
    std::uint32_t cur_col = 0;
    float cursor_y = pages.back().content_rect.y;
    const Color ink = Color::Rgb(28, 33, 41);

    // Map each Word block index to footnotes anchored there (via anchor_block or inline footnote_ref_id)
    std::unordered_map<std::size_t, std::vector<std::size_t>> block_footnotes;
    std::unordered_map<std::string, std::size_t> fn_id_to_index;
    for (std::size_t fi = 0; fi < word.footnotes.size(); ++fi) {
      const std::string fid = word.footnotes[fi].id.empty() ? std::to_string(fi + 1) : word.footnotes[fi].id;
      fn_id_to_index.try_emplace(fid, fi);
    }
    std::vector<bool> fn_mapped(word.footnotes.size(), false);
    for (std::size_t bi = 0; bi < word.blocks.size(); ++bi) {
      if (word.blocks[bi].kind != BlockKind::Paragraph) continue;
      for (const auto& r : word.blocks[bi].paragraph.runs) {
        if (r.footnote_ref_id.empty()) continue;
        if (auto it = fn_id_to_index.find(r.footnote_ref_id); it != fn_id_to_index.end() && !fn_mapped[it->second]) {
          block_footnotes[bi].push_back(it->second);
          fn_mapped[it->second] = true;
        }
      }
    }
    for (std::size_t fi = 0; fi < word.footnotes.size(); ++fi) {
      if (fn_mapped[fi]) continue;
      const std::size_t ab = word.blocks.empty() ? 0 : std::min(word.footnotes[fi].anchor_block, word.blocks.size() - 1);
      block_footnotes[ab].push_back(fi);
      fn_mapped[fi] = true;
    }

    auto build_note_layout = [&](const Footnote& note, std::size_t idx, bool is_end, float max_w) -> LaidOutPageNote {
      const std::string nid = note.id.empty() ? std::to_string(idx + 1) : note.id;
      const Color body_col = Color::Rgb(54, 62, 74);
      const float fn_sz = 9.0F * point_scale;
      std::vector<TextSpan> spans;
      {
        TextSpanStyle st;
        st.font = Font::System(fn_sz * 0.80F).WithWeight(FontWeight::SemiBold);
        st.foreground = is_end ? Color::Rgb(47, 84, 150) : Color::Rgb(31, 35, 40);
        spans.push_back(TextSpan(nid + " ").Style(std::move(st)));
      }
      {
        TextSpanStyle st;
        st.font = Font::System(fn_sz);
        st.foreground = body_col;
        spans.push_back(TextSpan(note.PlainText()).Style(std::move(st)));
      }
      const TextStyle base_st{Font::System(fn_sz), body_col};
      TextLayout tl = measurer.CreateTextLayout(
          AttributedText(std::move(spans)), base_st, std::max(80.0F, max_w),
          TextLayoutOptions{.align = TextAlign::Leading, .wrap = TextWrap::Word});
      const float nh = std::max(13.0F * z, tl.Metrics().size.height);
      LaidOutPageNote ln;
      ln.index = idx;
      ln.is_endnote = is_end;
      ln.id = nid;
      ln.bounds = {0.0F, 0.0F, max_w, nh};
      ln.layout = ParagraphLayout(std::move(tl));
      return ln;
    };

    std::vector<bool> fn_placed(word.footnotes.size(), false);
    auto attach_block_footnotes = [&](std::size_t bi) {
      if (!page_mode || word.footnotes.empty()) return;
      auto it = block_footnotes.find(bi);
      if (it == block_footnotes.end()) return;
      std::vector<LaidOutPageNote> pending;
      float extra_h = 0.0F;
      for (std::size_t fi : it->second) {
        if (fi >= word.footnotes.size() || fn_placed[fi]) continue;
        auto ln = build_note_layout(word.footnotes[fi], fi, false, full_content_w);
        extra_h += ln.bounds.height + 3.0F * z;
        pending.push_back(std::move(ln));
        fn_placed[fi] = true;
      }
      if (pending.empty()) return;
      auto& pg = pages.back();
      const float rule_gap = pg.footnotes.empty() ? (14.0F * z) : 0.0F;
      const float reserve = rule_gap + extra_h;
      if (cursor_y > band_top_y + 4.0F && cursor_y + reserve > pg.content_rect.y + pg.content_rect.height) {
        flush_col_band(cursor_y);
        start_new_page();
        cur_col = 0;
        cursor_y = pages.back().content_rect.y;
      }
      auto& target_pg = pages.back();
      const float t_rule = target_pg.footnotes.empty() ? (14.0F * z) : 0.0F;
      const float max_shrink = std::max(0.0F, target_pg.content_rect.height - 90.0F * z);
      target_pg.content_rect.height -= std::min(t_rule + extra_h, max_shrink);
      for (auto& ln : pending) target_pg.footnotes.push_back(std::move(ln));
    };

    auto active_col_x = [&]() -> float {
      const std::size_t ci = std::min<std::size_t>(cur_col, col_xs.size() - 1);
      return pages.back().content_rect.x + col_xs[ci];
    };

    auto active_col_w = [&]() -> float {
      const std::size_t ci = std::min<std::size_t>(cur_col, col_ws.size() - 1);
      return col_ws[ci];
    };

    auto advance_column = [&]() {
      band_max_y = std::max(band_max_y, cursor_y);
      if (cur_col + 1 < col_n) {
        ++cur_col;
        cursor_y = band_top_y;
      } else {
        flush_col_band(cursor_y);
        start_new_page();
        cur_col = 0;
        cursor_y = pages.back().content_rect.y;
      }
    };

    auto ensure_fits = [&](float needed_h) {
      if (!page_mode) return;
      const Rect& cr = pages.back().content_rect;
      if (cursor_y > band_top_y + 4.0F && cursor_y + needed_h > cr.y + cr.height) advance_column();
    };

    ListCounterTracker list_tracker;

    struct FloatWrap {
      bool active = false;
      bool on_left = true;
      std::size_t page = 0;
      float bottom = 0.0F;
      float left_edge = 0.0F;
      float right_edge = 0.0F;
    } float_wrap;
    auto clear_float = [&]() {
      if (!float_wrap.active) return;
      if (float_wrap.page + 1 == pages.size()) cursor_y = std::max(cursor_y, float_wrap.bottom);
      float_wrap.active = false;
    };

    for (std::size_t bi = 0; bi < word.blocks.size(); ++bi) {
      if (preview && bi > preview->target.first.block && bi <= preview->target.last.block) continue;
      const bool composing = preview && bi == preview->target.first.block;
      const auto& blk = word.blocks[bi];
      if (blk.kind != BlockKind::Paragraph) clear_float();
      attach_block_footnotes(bi);

      if (blk.kind == BlockKind::PageBreak) {
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::PageBreak;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.bounds = {pages.back().content_rect.x, cursor_y, full_content_w, 20.0F * z};
        visuals.push_back(std::move(vis));
        if (page_mode) {
          flush_col_band(cursor_y);
          start_new_page();
          cur_col = 0;
          cursor_y = pages.back().content_rect.y;
        } else {
          cursor_y += 26.0F * z;
        }
        list_tracker.ResetAnonymous();
        continue;
      }

      if (blk.kind == BlockKind::ColumnBreak) {
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::ColumnBreak;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.bounds = {active_col_x(), cursor_y, active_col_w(), 18.0F * z};
        visuals.push_back(std::move(vis));
        if (page_mode) {
          advance_column();
        } else {
          cursor_y += 22.0F * z;
        }
        list_tracker.ResetAnonymous();
        continue;
      }

      if (blk.kind == BlockKind::SectionBreak) {
        const float break_y = std::max(cursor_y, band_max_y);
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::SectionBreak;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.section_continuous = blk.section_continuous;
        vis.bounds = {pages.back().content_rect.x, break_y, full_content_w, 20.0F * z};
        visuals.push_back(std::move(vis));
        flush_col_band(break_y);
        apply_section(blk.section_index);
        if (page_mode && !blk.section_continuous) {
          start_new_page();
          cur_col = 0;
          cursor_y = pages.back().content_rect.y;
        } else {
          cur_col = 0;
          cursor_y = break_y + 22.0F * z;
          band_top_y = cursor_y;
          band_max_y = cursor_y;
        }
        list_tracker.ResetAnonymous();
        continue;
      }

      if (blk.kind == BlockKind::Paragraph) {
        std::optional<OfficeParagraph> provisional;
        if (composing) provisional = preview->PreviewParagraph(word);
        const auto& para = provisional ? *provisional : blk.paragraph;
        if (page_mode && para.page_break_before && cursor_y > pages.back().content_rect.y + 4.0F) {
          start_new_page();
          cur_col = 0;
          cursor_y = pages.back().content_rect.y;
        }
        const float base_sz = ParagraphBaseFontSize(para) * point_scale;
        const FontWeight base_w = ParagraphBaseWeight(para);
        const double previous_after = bi ? word.blocks[bi - 1].paragraph.space_after_pt : 0.0;
        const float top_gap = static_cast<float>(std::max(0.0, para.space_before_pt - previous_after)) * point_scale;
        const float bot_gap = static_cast<float>(std::max(0.0, para.space_after_pt)) * point_scale;
        const float base_left = static_cast<float>(std::max(0.0, para.indent_left_pt)) * point_scale;
        const float first_delta = static_cast<float>(para.first_line_indent_pt) * point_scale;
        const float right_indent = static_cast<float>(std::max(0.0, para.indent_right_pt)) * point_scale;

        std::string marker;
        bool is_checklist = false;
        bool checklist_checked = false;
        float marker_w = 0.0F;
        if (para.list.has_value()) {
          const std::string& lm = para.list->marker;
          is_checklist = (lm == "[ ]" || lm == "[x]" || lm == "\xE2\x98\x90" || lm == "\xE2\x98\x91");
          checklist_checked = (lm == "[x]" || lm == "\xE2\x98\x91");
          marker = list_tracker.NextMarker(*para.list);
          const float glyph_w = static_cast<float>(Utf8ToUtf16Len(marker)) * base_sz * 0.62F + 10.0F * z;
          marker_w = std::max((22.0F + static_cast<float>(std::min<std::uint32_t>(para.list->level, 6)) * 18.0F) * z,
                              glyph_w + static_cast<float>(std::min<std::uint32_t>(para.list->level, 6)) * 14.0F * z);
        } else {
          list_tracker.ResetAnonymous();
        }

        const bool is_quote = (para.style_id == "Quote");
        const bool is_code_blk = (para.style_id == "Code");
        const float quote_pad = is_quote ? (12.0F * z) : (is_code_blk ? (8.0F * z) : 0.0F);
        const float lead_w = marker_w + quote_pad;
        const ParagraphIndentGeometry ig = ComputeParagraphIndentGeometry(
            std::max(80.0F, active_col_w() - lead_w - (is_code_blk ? 8.0F * z : 0.0F)),
            base_left, right_indent, first_delta, 80.0F);
        const float left_indent = ig.origin_shift;
        const float text_x_rel = left_indent + lead_w;

        const std::string font_family =
            para.runs.empty() ? std::string{} : para.runs.front().font_family;
        const TextStyle base_style{MakeRunFont(font_family, base_sz, base_w, FontSlant::Normal), ink};
        ParagraphLayoutParams plp;
        plp.indent = ig;
        plp.line_spacing = para.line_spacing;
        plp.height = para.line_height;
        plp.align = para.align;
        plp.tab_stops = para.tab_stops;
        plp.zoom = point_scale;
        if (float_wrap.active && (float_wrap.page + 1 != pages.size() || cursor_y >= float_wrap.bottom)) {
          float_wrap.active = false;
        }
        if (float_wrap.active) {
          const float x0 = active_col_x() + text_x_rel;
          const float gap = 10.0F * z;
          plp.exclusion.until_y = float_wrap.bottom - (cursor_y + top_gap);
          if (float_wrap.on_left) {
            plp.exclusion.left_cut = std::max(0.0F, float_wrap.right_edge + gap - x0);
          } else {
            plp.exclusion.right_cut = std::max(0.0F, (active_col_x() + active_col_w()) - (float_wrap.left_edge - gap));
          }
        }
        std::shared_ptr<const ParagraphLayout> tl =
            GetOrBuildParagraphLayout(measurer, para, base_style, plp, point_scale, show_tracked, ink);
        const float text_h = tl->Metrics().size.height > 0 ? tl->Metrics().size.height : base_sz;
        const auto lines = tl->Lines();
        const auto count = std::max<std::size_t>(1, lines.size());
        auto line_y = [&](std::size_t index) {
          if (index == 0) return 0.0F;
          return index < lines.size() ? lines[index].bounds.y : text_h;
        };
        WordSlot slot;
        slot.block_index = bi;
        if (!slots.empty()) total_length += 1;
        slot.doc_start = total_length;
        slot.plain_text = para.PlainText();
        total_length += static_cast<TextOffset>(Utf8ToUtf16Len(slot.plain_text));
        slot.doc_end = total_length;
        slot.marker_text = std::move(marker);

        float keep_extra = 0;
        if (para.keep_with_next && bi + 1 < word.blocks.size()) {
          const auto& next = word.blocks[bi + 1];
          if (next.kind == BlockKind::Paragraph && !next.paragraph.page_break_before) {
            const auto& p = next.paragraph;
            keep_extra = std::max(bot_gap, static_cast<float>(p.space_before_pt) * point_scale) +
                ResolveLineAdvance(ParagraphBaseFontSize(p) * point_scale * 1.25F, p.line_spacing,
                                   p.line_height, point_scale);
          } else if (next.kind == BlockKind::Table && !next.table.rows.empty()) {
            keep_extra = bot_gap + std::max(base_sz, static_cast<float>(next.table.rows.front().min_height_pt) * point_scale);
          }
        }
        // Pre-build cached MicroTeX TextLayout batches once during layout (ZERO MicroTeX / CoreText work during Paint or unrelated edits!)
        struct BuiltEquation {
          std::size_t expr_index = 0;
          std::string expression;
          std::shared_ptr<const MicroTeXLayoutBatch> batch;
          float box_h = 0.0F;
        };
        std::vector<BuiltEquation> built_eqs;
        float math_extra_h = 0.0F;
        const float eq_avail_w = std::max(80.0F, active_col_w() - left_indent - right_indent);
        const float eq_pad_v = 10.0F * z;
        const float eq_gap = 8.0F * z;
        if (!para.math_expressions.empty()) {
          const float mfs = std::max(12.0F, 15.5F * z);
          const float max_mw = std::max(80.0F, eq_avail_w - 44.0F * z);
          const Color math_ink = Color::Rgb(28, 33, 41);
          built_eqs.reserve(para.math_expressions.size());
          for (std::size_t mi = 0; mi < para.math_expressions.size(); ++mi) {
            const auto& me = para.math_expressions[mi];
            auto batch = GetOrBuildEquationBatch(measurer, me, mfs, max_mw, math_ink);
            const float bh = (batch && batch->ok) ? std::max(30.0F * z, batch->height + eq_pad_v * 2.0F) : (30.0F * z);
            math_extra_h += bh + eq_gap;
            built_eqs.push_back(BuiltEquation{
                .expr_index = mi,
                .expression = me,
                .batch = std::move(batch),
                .box_h = bh,
            });
          }
        }
        const bool eq_only_para = !built_eqs.empty() && slot.plain_text.empty();

        std::size_t first = 0;
        while (first < count) {
          const auto cr = pages.back().content_rect;
          const bool automatic_break = page_mode && !para.page_break_before && cursor_y <= cr.y + 0.01F;
          const float before = first || automatic_break ? 0.0F : top_gap;
          auto height = [&](std::size_t n) {
            const float text_span = eq_only_para ? 0.0F : (line_y(first + n) - line_y(first));
            return before + text_span + (first + n == count ? (math_extra_h + keep_extra) : 0.0F);
          };
          const auto n = page_mode ? FitWordLines(count - first, cr.y + cr.height - cursor_y, cr.height,
              cursor_y <= cr.y + 0.01F, para.keep_lines_together || para.keep_with_next || eq_only_para,
              para.widow_control, height)
              : count;
          if (!n) {
            advance_column();
            continue;
          }
          const float cx = active_col_x();
          const float y = cursor_y + before;
          const float h = eq_only_para ? 0.0F : (line_y(first + n) - line_y(first));
          WordFragment& part = first ? slot.continuations.emplace_back() : static_cast<WordFragment&>(slot);
          part.page_index = pages.size() - 1;
          part.text_origin = {cx + text_x_rel, y - line_y(first)};
          const float pad_top = first ? 0.0F : 2.0F;
          const float pad_bottom = first + n == count ? 2.0F : 0.0F;
          const float tail_math_h = (first + n == count) ? math_extra_h : 0.0F;
          part.box_rect = {cx + left_indent, y - pad_top, eq_avail_w,
                           h + pad_top + pad_bottom + tail_math_h};
          if (first + n == count && !built_eqs.empty()) {
            const float handle_l = 13.0F * z;
            const float handle_r = 18.0F * z;
            const float inner_pad_x = 12.0F * z;
            float my = y + (eq_only_para ? 0.0F : (h + 4.0F * z));
            for (auto& beq : built_eqs) {
              const bool eq_ok = (beq.batch && beq.batch->ok);
              const float content_w_eq = eq_ok ? beq.batch->width : (120.0F * z);
              const float bw = std::min(eq_avail_w,
                                        std::max(108.0F * z, content_w_eq + handle_l + handle_r + inner_pad_x * 2.0F));
              float bx = cx + left_indent;
              if (para.align == ParagraphAlign::Right) {
                bx = cx + left_indent + std::max(0.0F, eq_avail_w - bw);
              } else if (para.align == ParagraphAlign::Center || eq_only_para) {
                bx = cx + left_indent + std::max(0.0F, (eq_avail_w - bw) * 0.5F);
              }
              const Rect mb{bx, my, bw, beq.box_h};
              const float inner_w = std::max(0.0F, bw - handle_l - handle_r);
              const float rx = mb.x + handle_l + std::max(0.0F, (inner_w - content_w_eq) * 0.5F);
              const float ry = mb.y + std::max(2.0F * z, (mb.height - (eq_ok ? beq.batch->height : 16.0F * z)) * 0.5F);
              equations.push_back(LaidOutEquation{
                  .block_index = bi,
                  .expr_index = beq.expr_index,
                  .page_index = part.page_index,
                  .bounds = mb,
                  .dropdown_rect = Rect{mb.x + mb.width - handle_r, mb.y, handle_r, mb.height},
                  .content_origin = Point{rx, ry},
                  .expression = std::move(beq.expression),
                  .batch = std::move(beq.batch),
              });
              my += beq.box_h + eq_gap;
            }
          }
          if (!first) {
            slot.marker_rect = {cx + left_indent + ig.first_offset, y, std::max(0.0F, marker_w - 4.0F * z), base_sz * 1.4F};
          }
          cursor_y = y + h + tail_math_h + bot_gap;
          band_max_y = std::max(band_max_y, cursor_y);
          first += n;
          if (first < count) advance_column();
        }
        slot.marker_font_px = base_sz;
        slot.is_checklist = is_checklist;
        slot.checklist_checked = checklist_checked;
        slot.is_quote = is_quote;
        slot.has_tracked_changes = std::any_of(para.runs.begin(), para.runs.end(),
                                               [](const OfficeRun& r) { return r.is_insertion || r.is_deletion; });
        slot.is_hit = hit_set.contains(bi);
        if (!para.shading_rgb.empty()) {
          slot.shading = ParseHexColor(para.shading_rgb, Color::Transparent());
        }
        slot.layout = std::move(tl);
        slots.push_back(std::move(slot));

        continue;
      }

      list_tracker.ResetAnonymous();

      if (blk.kind == BlockKind::Table) {
        const auto& tbl = blk.table;
        const std::size_t col_count = std::max<std::size_t>(1, tbl.ColCount());
        const double pad = std::clamp(tbl.cell_padding_pt, 0.0, 36.0);
        const auto defaults = tbl.cell_margins.value_or(TableCellMargins{.left = pad, .right = pad, .top = 3.5, .bottom = 3.5});
        const auto sides = tbl.EffectiveBorders();
        const float border = static_cast<float>(std::clamp(tbl.border_width_pt, 0.0, 12.0)) * point_scale;
        const float target_tbl_w = tbl.width_pt ? std::max(1.0F, static_cast<float>(*tbl.width_pt) * point_scale)
            : active_col_w() * static_cast<float>(std::clamp(tbl.width_percent, 10.0, 100.0) / 100.0);
        std::vector<float> col_widths(col_count, target_tbl_w / static_cast<float>(col_count));
        if (tbl.col_widths_pt.size() == col_count) {
          double sum_pt = 0.0;
          for (double w_pt : tbl.col_widths_pt) sum_pt += std::max(0.1, w_pt);
          for (std::size_t c = 0; c < col_count; ++c) {
            col_widths[c] = target_tbl_w * static_cast<float>(std::max(0.1, tbl.col_widths_pt[c]) / sum_pt);
          }
        }
        std::vector<float> col_offsets(col_count + 1, 0.0F);
        for (std::size_t c = 0; c < col_count; ++c) {
          col_offsets[c + 1] = col_offsets[c] + col_widths[c];
        }
        const float total_tbl_w = col_offsets.back();
        const Color border_col = tbl.border_color_rgb.empty()
                                     ? Color::Rgb(208, 214, 224)
                                     : ParseHexColor(tbl.border_color_rgb, Color::Rgb(208, 214, 224));

        struct CellPrep {
          std::uint32_t row_span = 1;
          std::uint32_t col_span = 1;
          bool skip = false;
          std::string plain;
          std::shared_ptr<const ParagraphLayout> layout;
          bool is_hdr = false;
          Color fill = Color::White();
          TableVerticalAlign valign = TableVerticalAlign::Top;
          float left = 0.0F;
          float top = 0.0F;
          float needed_h = 0.0F;

          float Inset(float height) const {
            const float extra = std::max(0.0F, height - needed_h);
            if (valign == TableVerticalAlign::Center) return top + extra * 0.5F;
            if (valign == TableVerticalAlign::Bottom) return top + extra;
            return top;
          }
        };
        std::vector<std::vector<CellPrep>> grid;
        std::vector<float> row_heights(tbl.rows.size());

        for (std::size_t r = 0; r < tbl.rows.size(); ++r) {
          const auto& row = tbl.rows[r];
          std::vector<CellPrep> row_prep;
          float rh = std::max(1.0F, static_cast<float>(std::min(row.min_height_pt, 1584.0)) * point_scale);
          for (std::size_t c = 0; c < col_count; ++c) {
            CellPrep cp;
            const bool has_cell = c < row.cells.size();
            if (has_cell && row.cells[c].is_merged_continuation) {
              cp.skip = true;
              row_prep.push_back(std::move(cp));
              continue;
            }
            const std::uint32_t cs = has_cell ? std::max<std::uint32_t>(1, row.cells[c].col_span) : 1;
            const std::uint32_t rs = has_cell ? std::max<std::uint32_t>(1, row.cells[c].row_span) : 1;
            const std::size_t c_end = std::min(col_count, c + static_cast<std::size_t>(cs));
            cp.col_span = static_cast<std::uint32_t>(std::max<std::size_t>(1, c_end - c));
            cp.row_span = static_cast<std::uint32_t>(std::min<std::size_t>(tbl.rows.size() - r, rs));
            const float span_w = std::max(1.0F, col_offsets[c_end] - col_offsets[c]);

            const bool hdr = row.is_header_row || (has_cell && row.cells[c].is_header);
            cp.is_hdr = hdr;
            std::optional<OfficeTableCell> provisional;
            if (composing && has_cell && r == preview->target.row && c == preview->target.col) {
              provisional = row.cells[c];
              preview->PreviewNested(provisional->paragraphs);
            }
            const auto* cell = provisional ? &*provisional : (has_cell ? &row.cells[c] : nullptr);
            cp.plain = cell ? cell->PlainText() : std::string{};
            cp.valign = has_cell ? row.cells[c].vertical_align : TableVerticalAlign::Top;
            const Color def_bg = hdr ? Color::Rgb(241, 245, 251)
                                     : ((tbl.banded_rows && (r % 2 == 0)) ? Color::Rgb(250, 251, 253) : Color::White());
            cp.fill = (has_cell && !row.cells[c].background_rgb.empty())
                          ? ParseHexColor(row.cells[c].background_rgb, def_bg) : def_bg;
            const auto padding = has_cell ? row.cells[c].margins.value_or(defaults) : defaults;
            cp.left = static_cast<float>(padding.left) * point_scale;
            cp.top = static_cast<float>(padding.top) * point_scale;
            const float width = std::max(1.0F, span_w - cp.left - static_cast<float>(padding.right) * point_scale);
            const auto count = cell ? cell->paragraphs.size() : 0;
            const OfficeParagraph empty;
            float after = 0;
            if (count <= 1) {
              const auto& p = count ? cell->paragraphs[0] : empty;
              const auto fallback = has_cell ? row.cells[c].align : ParagraphAlign::Left;
              cp.top += static_cast<float>(p.space_before_pt) * point_scale;
              cp.layout = GetOrBuildInsetParagraphLayout(measurer, p, width, point_scale, ink, show_tracked, false, fallback);
              after = static_cast<float>(p.space_after_pt) * point_scale;
            } else {
              std::optional<ParagraphLayout> combined;
              for (std::size_t pi = 0; pi < count; ++pi) {
                const auto& p = cell->paragraphs[pi];
                const auto fallback = has_cell ? row.cells[c].align : ParagraphAlign::Left;
                auto sub = GetOrBuildInsetParagraphLayout(measurer, p, width, point_scale, ink, show_tracked, true, fallback);
                const float before = static_cast<float>(p.space_before_pt) * point_scale;
                if (combined) {
                  combined->Append(*sub, std::max(before, after));
                } else {
                  cp.top += before;
                  combined = *sub;
                }
                after = static_cast<float>(p.space_after_pt) * point_scale;
              }
              cp.layout = std::make_shared<const ParagraphLayout>(std::move(*combined));
            }
            cp.needed_h = cp.top + cp.layout->Metrics().size.height + after + static_cast<float>(padding.bottom) * point_scale;
            if (has_cell && !row.cells[c].nested_tables.empty()) {
              for (const auto& nt : row.cells[c].nested_tables) {
                cp.needed_h += static_cast<float>(std::max<std::size_t>(1, nt.rows.size())) * (18.0F * point_scale) + 8.0F * point_scale;
              }
            }
            if (cp.row_span == 1 && !(row.exact_height && row.min_height_pt > 0)) rh = std::max(rh, cp.needed_h);
            row_prep.push_back(std::move(cp));
          }
          // Adjacent rows share one horizontal border. A fixed height already includes it.
          if (!(row.exact_height && row.min_height_pt > 0)) {
            if (r == 0 ? sides.top : sides.inside_h) rh += border;
            if (r + 1 == tbl.rows.size() && sides.bottom) rh += border;
          }
          row_heights[r] = rh;
          grid.push_back(std::move(row_prep));
        }

        // Ensure multi-row merged cells fit vertically across their spanned rows
        for (std::size_t r = 0; r < grid.size(); ++r) {
          for (const auto& cp : grid[r]) {
            if (cp.skip || cp.row_span <= 1) continue;
            float sum_h = 0.0F;
            for (std::size_t k = 0; k < cp.row_span && r + k < row_heights.size(); ++k) {
              sum_h += row_heights[r + k];
            }
            if (cp.needed_h > sum_h && r + cp.row_span - 1 < row_heights.size()) {
              for (auto k = r + cp.row_span; k > r; --k) {
                if (tbl.rows[k - 1].exact_height && tbl.rows[k - 1].min_height_pt > 0) continue;
                row_heights[k - 1] += cp.needed_h - sum_h;
                break;
              }
            }
          }
        }

        std::size_t hdr_row_count = 0;
        float hdr_total_h = 0.0F;
        while (hdr_row_count < tbl.rows.size() && tbl.rows[hdr_row_count].is_header_row) {
          hdr_total_h += row_heights[hdr_row_count];
          ++hdr_row_count;
        }
        const bool has_hdr_row = (hdr_row_count > 0);
        auto calc_tx = [&]() -> float {
          float x = active_col_x();
          if (tbl.table_align == ParagraphAlign::Center) x += std::max(0.0F, (active_col_w() - total_tbl_w) * 0.5F);
          else if (tbl.table_align == ParagraphAlign::Right) x += std::max(0.0F, active_col_w() - total_tbl_w);
          return x;
        };

        if (page_mode && !row_heights.empty() && (has_hdr_row || tbl.rows.front().cant_split)) {
          ensure_fits(std::min(row_heights.front(), pages.back().content_rect.height));
        }

        std::size_t seg_page_idx = pages.size() - 1;
        float seg_tx = calc_tx();
        float seg_top_y = cursor_y;
        float cur_row_y = seg_top_y;
        std::vector<float> seg_row_y{seg_top_y};
        std::vector<float> seg_row_heights;
        struct RowPart {
          std::size_t page;
          float x;
          float y;
          float height;
        };
        std::vector<std::vector<RowPart>> row_parts(grid.size());

        auto flush_table_segment = [&](bool is_last_seg) {
          if (seg_row_heights.empty()) return;
          const float seg_h = cur_row_y - seg_top_y;
          LaidOutTableMeta meta;
          meta.block_index = bi;
          meta.page_index = seg_page_idx;
          meta.bounds = {seg_tx, seg_top_y, total_tbl_w, seg_h};
          meta.add_col_btn = {meta.bounds.x + meta.bounds.width + 6.0F,
                              meta.bounds.y + meta.bounds.height * 0.5F - 9.0F, 18.0F, 18.0F};
          meta.add_row_btn = {meta.bounds.x + meta.bounds.width * 0.5F - 9.0F,
                              meta.bounds.y + meta.bounds.height + 5.0F, 18.0F, 18.0F};
          meta.row_count = tbl.rows.size();
          meta.col_count = col_count;
          meta.show_borders = tbl.show_borders;
          meta.has_header_row = has_hdr_row;
          meta.border_preset = tbl.border_preset;
          meta.border_sides = sides;
          meta.border_width = border;
          meta.border_color = border_col;
          meta.col_widths = col_widths;
          meta.row_heights = seg_row_heights;
          meta.row_y = seg_row_y;
          meta.col_x.resize(col_offsets.size());
          for (std::size_t c = 0; c < col_offsets.size(); ++c) meta.col_x[c] = seg_tx + col_offsets[c];
          if (!is_last_seg) {
            meta.add_row_btn = {};
          }
          tables.push_back(std::move(meta));
        };

        auto continue_table = [&](std::size_t row, float minimum) {
          flush_table_segment(false);
          advance_column();
          seg_page_idx = pages.size() - 1;
          seg_tx = calc_tx();
          seg_top_y = cur_row_y = cursor_y;
          seg_row_y = {seg_top_y};
          seg_row_heights.clear();
          if (row < hdr_row_count || !has_hdr_row || hdr_total_h + minimum > pages.back().content_rect.height) return;
          for (std::size_t hr = 0; hr < hdr_row_count; ++hr) {
            const float hrh = row_heights[hr];
            for (std::size_t c = 0; c < grid[hr].size(); ++c) {
              const auto& hcp = grid[hr][c];
              if (hcp.skip) continue;
              const std::size_t c_end = std::min(col_count, c + static_cast<std::size_t>(hcp.col_span));
              const float cx0 = seg_tx + col_offsets[c];
              const float cw0 = col_offsets[c_end] - col_offsets[c];
              repeat_headers.push_back(LaidOutRepeatHeaderCell{
                  .page_index = seg_page_idx,
                  .box_rect = {cx0, cur_row_y, cw0, hrh},
                  .text_origin = {cx0 + hcp.left, cur_row_y + hcp.Inset(hrh)},
                  .fill = hcp.fill,
                  .border_color = border_col,
                  .border_width = border,
                  .border_preset = tbl.border_preset,
                  .show_borders = tbl.show_borders,
                  .layout = hcp.layout,
              });
            }
            cur_row_y += hrh;
            seg_row_y.push_back(cur_row_y);
            seg_row_heights.push_back(hrh);
          }
        };

        for (std::size_t r = 0; r < grid.size(); ++r) {
          const float rh = row_heights[r];
          const bool keep = tbl.rows[r].cant_split || (r == 0 && has_hdr_row);
          const auto capacity = pages.back().content_rect.height;
          float first_line = 1.0F;
          for (const auto& cell : grid[r]) {
            if (!cell.layout || cell.layout->Lines().empty() || cell.row_span > 1) continue;
            first_line = std::max(first_line, cell.top + cell.layout->Lines().front().bounds.height);
          }
          const float minimum = std::min(capacity, keep ? rh : std::min(rh, first_line));
          float used = 0.0F;
          bool fresh = false;
          while (used < rh) {
            const auto cr = pages.back().content_rect;
            const float room = cr.y + cr.height - cur_row_y;
            float part_h = rh - used;
            if (page_mode && part_h > room + 0.01F) {
              if (!fresh && ((used == 0.0F && keep && rh <= capacity) || room < minimum)) {
                fresh = true;
                continue_table(r, minimum);
                continue;
              }
              if (room <= 0.05F) {
                part_h = rh - used;
              } else {
                // Break at a line boundary shared by the cells whenever the row can be split.
                float cut = used + room;
                float last_cut;
                do {
                  last_cut = cut;
                  for (const auto& cell : grid[r]) {
                    if (!cell.layout || cell.skip || cell.row_span > 1) continue;
                    const float inset = cell.Inset(rh);
                    const auto lines = cell.layout->Lines();
                    const auto next = std::lower_bound(lines.begin(), lines.end(), cut - inset - 0.01F,
                        [](const auto& line, float y) { return line.bounds.y < y; });
                    if (next == lines.begin()) continue;
                    const auto& line = (next - 1)->bounds;
                    if (inset + line.y + line.height > cut + 0.01F) cut = inset + line.y;
                  }
                } while (cut < last_cut && cut > used + 0.01F);
                if (cut <= used + 0.01F && !fresh) {
                  fresh = true;
                  continue_table(r, std::min(capacity, rh));
                  continue;
                }
                part_h = cut > used + 0.01F ? cut - used : std::max(0.5F, room);
              }
            }
            row_parts[r].push_back({seg_page_idx, seg_tx, cur_row_y, part_h});
            cur_row_y += part_h;
            seg_row_y.push_back(cur_row_y);
            seg_row_heights.push_back(part_h);
            used += part_h;
            fresh = true;
            if (used + 0.01F < rh) continue_table(r, minimum);
            else break;
          }
        }
        flush_table_segment(true);

        for (std::size_t r = 0; r < grid.size(); ++r) {
          for (std::size_t c = 0; c < grid[r].size(); ++c) {
            auto& cp = grid[r][c];
            if (cp.skip) continue;
            WordSlot slot;
            slot.is_table_cell = true;
            slot.block_index = bi;
            slot.row = r;
            slot.col = c;
            slot.page_index = row_parts[r].front().page;
            if (!slots.empty()) total_length += 1;
            slot.doc_start = total_length;
            slot.plain_text = std::move(cp.plain);
            slot.doc_end = slot.doc_start + static_cast<TextOffset>(Utf8ToUtf16Len(slot.plain_text));
            total_length = slot.doc_end;

            const std::size_t c_end = std::min(col_count, c + static_cast<std::size_t>(cp.col_span));
            const float cell_w = col_offsets[c_end] - col_offsets[c];
            float cell_h = 0.0F;
            const auto end_row = std::min(grid.size(), r + cp.row_span);
            for (auto i = r; i < end_row; ++i) cell_h += row_heights[i];
            const float inset = cp.Inset(cell_h);
            float offset = 0.0F;
            WordFragment* last = nullptr;
            for (auto i = r; i < end_row; ++i) {
              for (const auto& part : row_parts[i]) {
                const float x = part.x + col_offsets[c];
                if (last && last->page_index == part.page && last->box_rect.x == x) {
                  last->box_rect.height += part.height;
                } else {
                  last = last ? &slot.continuations.emplace_back() : static_cast<WordFragment*>(&slot);
                  last->page_index = part.page;
                  last->box_rect = {x, part.y, cell_w, part.height};
                  last->text_origin = {x + cp.left, part.y + inset - offset};
                }
                offset += part.height;
              }
            }
            slot.cell_fill = cp.fill;
            slot.cell_is_header = cp.is_hdr;
            slot.table_show_borders = tbl.show_borders;
            slot.table_border_preset = tbl.border_preset;
            slot.table_border_color = border_col;
            slot.table_border_width = border;
            if (c < tbl.rows[r].cells.size()) {
              const auto& src_c = tbl.rows[r].cells[c];
              slot.cell_border_top = src_c.border_top_style;
              slot.cell_border_bottom = src_c.border_bottom_style;
              slot.cell_border_left = src_c.border_left_style;
              slot.cell_border_right = src_c.border_right_style;
              slot.cell_border_diag_down = src_c.border_diag_down_style;
              slot.cell_border_diag_up = src_c.border_diag_up_style;
              slot.cell_border_color = src_c.border_rgb.empty()
                                           ? border_col
                                           : ParseHexColor(src_c.border_rgb, border_col);
              slot.cell_nested_tables = src_c.nested_tables;
            }
            slot.cell_text_h = cp.layout ? (cp.top + cp.layout->Metrics().size.height + 4.0F * point_scale) : 0.0F;
            slot.layout = std::move(cp.layout);
            slots.push_back(std::move(slot));
          }
        }

        cursor_y = cur_row_y + 8.0F * z;
        continue;
      }

      if (blk.kind == BlockKind::Image) {
        std::optional<ImageAsset> decoded;
        const auto* asset = doc.FindMedia(blk.image_id);
        const std::size_t expected_sz = asset ? asset->bytes.size() : 0;
        if (const auto it = image_cache.find(blk.image_id);
            it != image_cache.end() && it->second.byte_size == expected_sz) {
          it->second.last_gen = cache_gen_;
          decoded = it->second.asset;
        } else if (asset) {
          auto bytes = PackageImpl::ReadMedia(doc, blk.image_id);
          if (bytes.Succeeded() && !bytes->empty()) {
            try {
              decoded = ImageAsset::CopyEncoded(bytes.Value());
              image_cache.insert_or_assign(blk.image_id, CachedImage{
                  .byte_size = expected_sz,
                  .asset = *decoded,
                  .last_gen = cache_gen_,
              });
            } catch (const std::exception&) {
              // Leave a placeholder for unsupported or corrupt image formats.
            }
          }
        }
        float img_w = active_col_w() * static_cast<float>(std::clamp(blk.image_width_percent, 0.01, 100.0) / 100.0);
        float aspect = 0.5625F;
        if (asset && asset->width_pt.value_or(0) > 0 && asset->height_pt.value_or(0) > 0) {
          aspect = static_cast<float>(*asset->height_pt / *asset->width_pt);
        } else if (decoded) {
          const Size size = decoded->IntrinsicSize();
          if (size.width > 0 && size.height > 0) aspect = size.height / size.width;
        }
        const float caption_h = blk.image_caption.empty() ? 0.0F : 19.0F * z;
        if (page_mode) img_w = std::min(img_w, std::max(1.0F, pages.back().content_rect.height - caption_h) / aspect);
        const float card_h = img_w * aspect + caption_h;
        const bool overlay = blk.image_wrap == ImageWrapMode::BehindText || blk.image_wrap == ImageWrapMode::InFrontOfText;
        const auto& p = blk.paragraph;
        const bool inline_image = blk.image_wrap == ImageWrapMode::Inline;
        const double previous_after = bi ? word.blocks[bi - 1].paragraph.space_after_pt : 0.0;
        const float before = inline_image ? static_cast<float>(std::max(0.0, p.space_before_pt - previous_after)) * point_scale : 0.0F;
        if (inline_image && page_mode && p.page_break_before && cursor_y > pages.back().content_rect.y + 0.01F) {
          start_new_page();
          cur_col = 0;
          cursor_y = pages.back().content_rect.y;
        }
        if (!overlay) ensure_fits(card_h + before);
        if (!page_mode || p.page_break_before || cursor_y > pages.back().content_rect.y + 0.01F) cursor_y += before;
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::Image;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        float img_x = active_col_x() + (active_col_w() - img_w) * 0.5F;
        if (blk.image_wrap == ImageWrapMode::SquareLeft) {
          img_x = active_col_x();
        } else if (blk.image_wrap == ImageWrapMode::SquareRight) {
          img_x = active_col_x() + std::max(0.0F, active_col_w() - img_w);
        }
        vis.bounds = {img_x, cursor_y, img_w, card_h};
        vis.caption = blk.image_caption;
        vis.image = std::move(decoded);
        vis.wrap = blk.image_wrap;
        const bool square = (blk.image_wrap == ImageWrapMode::SquareLeft || blk.image_wrap == ImageWrapMode::SquareRight);
        const Rect placed = vis.bounds;
        visuals.push_back(std::move(vis));
        if (square && img_w < active_col_w() - 120.0F * z) {
          float_wrap.active = true;
          float_wrap.on_left = (blk.image_wrap == ImageWrapMode::SquareLeft);
          float_wrap.page = pages.size() - 1;
          float_wrap.bottom = placed.y + placed.height + 8.0F * z;
          float_wrap.left_edge = placed.x;
          float_wrap.right_edge = placed.x + placed.width;
          continue;
        }
        if (overlay) {
          continue;
        }
        cursor_y += card_h;
        if (inline_image) cursor_y += static_cast<float>(std::max(0.0, p.space_after_pt)) * point_scale;
        continue;
      }

      if (blk.kind == BlockKind::Shape) {
        const float cw = active_col_w();
        const float sw = std::min(cw, std::max(28.0F, static_cast<float>(blk.shape.width_pt) * point_scale));
        const float sh_h = std::max(20.0F, static_cast<float>(blk.shape.height_pt) * point_scale);
        const bool overlay = (blk.shape.wrap == ImageWrapMode::BehindText ||
                              blk.shape.wrap == ImageWrapMode::InFrontOfText);
        if (!overlay) ensure_fits(sh_h + 14.0F * z);
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::Shape;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        float sx = active_col_x() + (active_col_w() - sw) * 0.5F;
        if (blk.shape.wrap == ImageWrapMode::SquareLeft) sx = active_col_x();
        else if (blk.shape.wrap == ImageWrapMode::SquareRight) sx = active_col_x() + std::max(0.0F, active_col_w() - sw);
        else if (overlay) sx = active_col_x() + static_cast<float>(blk.shape.offset_x_pt) * point_scale;
        const float sy = overlay ? (cursor_y + static_cast<float>(blk.shape.offset_y_pt) * point_scale) : (cursor_y + 4.0F * z);
        vis.bounds = {sx, sy, sw, sh_h};
        vis.shape = blk.shape;
        vis.wrap = blk.shape.wrap;
        const bool square = (blk.shape.wrap == ImageWrapMode::SquareLeft || blk.shape.wrap == ImageWrapMode::SquareRight);
        const Rect placed = vis.bounds;
        visuals.push_back(std::move(vis));
        if (square && sw < active_col_w() - 90.0F * z) {
          float_wrap.active = true;
          float_wrap.on_left = (blk.shape.wrap == ImageWrapMode::SquareLeft);
          float_wrap.page = pages.size() - 1;
          float_wrap.bottom = placed.y + placed.height + 8.0F * z;
          float_wrap.left_edge = placed.x;
          float_wrap.right_edge = placed.x + placed.width;
          continue;
        }
        if (overlay) continue;
        cursor_y += sh_h + 14.0F * z;
        band_max_y = std::max(band_max_y, cursor_y);
        continue;
      }

      if (blk.kind == BlockKind::ContentControl) {
        const float cc_h = 24.0F * z;
        ensure_fits(cc_h + 6.0F * z);
        const auto& cc = blk.content_control;
        std::string measure_txt;
        if (cc.kind == ContentControlKind::CheckBox) {
          measure_txt = cc.value.empty() ? cc.alias : cc.value;
        } else {
          if (!cc.alias.empty()) measure_txt = cc.alias + ": ";
          if (cc.kind == ContentControlKind::DropDownList) {
            measure_txt += (cc.value.empty() ? (cc.options.empty() ? "Select..." : cc.options.front()) : cc.value) + "  ";
          } else if (cc.kind == ContentControlKind::DatePicker) {
            measure_txt += cc.value.empty() ? cc.date_format : cc.value;
          } else {
            measure_txt += cc.value.empty() ? "[Click to enter text]" : cc.value;
          }
        }
        const float tw = measurer.CreateTextLayout(
            AttributedText(measure_txt), TextStyle{Font::System(11.0F * z), ink},
            std::max(40.0F, active_col_w() - 32.0F * z), TextLayoutOptions{.wrap = TextWrap::NoWrap}).Metrics().size.width;
        const float box_w = std::min(active_col_w(), std::max(96.0F * z, tw + (cc.kind == ContentControlKind::CheckBox ? 30.0F : 36.0F) * z));
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::ContentControl;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.bounds = {active_col_x(), cursor_y + 2.0F * z, box_w, cc_h};
        vis.content_control = cc;
        vis.cc_inline_width = box_w;
        visuals.push_back(std::move(vis));
        cursor_y += cc_h + 6.0F * z;
        band_max_y = std::max(band_max_y, cursor_y);
        continue;
      }

      if (blk.kind == BlockKind::Chart) {
        const float ch_h = std::max(165.0F * z, static_cast<float>(blk.chart.height_pt) * point_scale);
        ensure_fits(ch_h + 16.0F * z);
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::Chart;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.bounds = {active_col_x(), cursor_y + 6.0F * z, active_col_w(), ch_h};
        vis.chart = blk.chart;
        visuals.push_back(std::move(vis));
        cursor_y += ch_h + 16.0F * z;
        band_max_y = std::max(band_max_y, cursor_y);
        continue;
      }

      if (blk.kind == BlockKind::Video) {
        const float cw = active_col_w();
        const float width = std::max(1.0F, static_cast<float>(blk.video.width_pt));
        const float height = std::max(1.0F, static_cast<float>(blk.video.height_pt));
        const float scale = std::min(point_scale, cw / width);
        const float vw = width * scale;
        const float vh = height * scale + 28.0F * z;
        ensure_fits(vh + 16.0F * z);
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::Video;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.bounds = {active_col_x() + (active_col_w() - vw) * 0.5F, cursor_y + 6.0F * z, vw, vh};
        vis.video = blk.video;
        visuals.push_back(std::move(vis));
        cursor_y += vh + 16.0F * z;
        band_max_y = std::max(band_max_y, cursor_y);
        continue;
      }

      if (blk.kind == BlockKind::TextBox) {
        std::vector<OfficeParagraph> provisional;
        if (composing) {
          provisional = blk.textbox_paragraphs;
          preview->PreviewNested(provisional);
        }
        const auto& paragraphs = composing ? provisional : blk.textbox_paragraphs;
        std::string txt;
        std::vector<TextSpan> tb_spans;
        const TextStyle tb_base{Font::System(12.0F * z), ink};
        for (std::size_t pi = 0; pi < paragraphs.size(); ++pi) {
          if (pi > 0) {
            txt += '\n';
            TextSpanStyle sep;
            sep.font = tb_base.font;
            sep.foreground = ink;
            tb_spans.push_back(TextSpan("\n").Style(std::move(sep)));
          }
          txt += paragraphs[pi].PlainText();
          for (const auto& run : paragraphs[pi].runs) {
            if (run.text.empty() || run.is_deletion || run.hidden) continue;
            const float rsz = run.font_size_pt.has_value()
                                  ? std::clamp(static_cast<float>(*run.font_size_pt), 1.0F, 1638.0F) * point_scale
                                  : 12.0F * z;
            TextSpanStyle sst;
            sst.font = MakeRunFont(run.font_family, rsz, run.bold ? FontWeight::Bold : FontWeight::Regular,
                                   run.italic ? FontSlant::Italic : FontSlant::Normal);
            sst.foreground = !run.color_rgb.empty() ? ParseHexColor(run.color_rgb, ink) : ink;
            if (!run.highlight.empty()) sst.background = ParseHexColor(run.highlight, Color::Rgb(255, 245, 157));
            TextDecoration deco = TextDecoration::None;
            if (run.underline) deco = deco | TextDecoration::Underline;
            if (run.strikethrough) deco = deco | TextDecoration::StrikeThrough;
            if (deco != TextDecoration::None) sst.decoration = deco;
            tb_spans.push_back(TextSpan(run.text).Style(std::move(sst)));
          }
        }
        const float tb_px = 12.0F * z;
        const float tb_py = 10.0F * z;
        AttributedText tb_at = tb_spans.empty() ? AttributedText(txt) : AttributedText(std::move(tb_spans));
        TextLayout tbl_tl = measurer.CreateTextLayout(
            tb_at, tb_base, std::max(80.0F, active_col_w() - 2.0F * tb_px),
            TextLayoutOptions{.align = TextAlign::Leading, .wrap = TextWrap::Word});
        const float tbh = std::max(46.0F * z, tbl_tl.Metrics().size.height + 2.0F * tb_py);
        ensure_fits(tbh + 12.0F * z);
        const std::size_t p_idx = pages.size() - 1;
        const float bx = active_col_x();
        const float by = cursor_y + 6.0F * z;

        WordSlot slot;
        slot.is_table_cell = false;
        slot.is_textbox = true;
        slot.block_index = bi;
        slot.page_index = p_idx;
        if (!slots.empty()) total_length += 1;
        slot.doc_start = total_length;
        slot.plain_text = std::move(txt);
        slot.doc_end = slot.doc_start + static_cast<TextOffset>(Utf8ToUtf16Len(slot.plain_text));
        total_length = slot.doc_end;
        slot.box_rect = {bx, by, active_col_w(), tbh};
        slot.text_origin = {bx + tb_px, by + tb_py};
        slot.layout = std::make_shared<const ParagraphLayout>(std::move(tbl_tl));
        slots.push_back(std::move(slot));
        cursor_y += tbh + 12.0F * z;
        band_max_y = std::max(band_max_y, cursor_y);
        continue;
      }

      if (blk.kind == BlockKind::HorizontalRule) {
        ensure_fits(16.0F * z);
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::HorizontalRule;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.bounds = {active_col_x(), cursor_y + 8.0F * z, active_col_w(), 1.0F};
        visuals.push_back(std::move(vis));
        cursor_y += 17.0F * z;
        band_max_y = std::max(band_max_y, cursor_y);
        continue;
      }

      if (blk.kind == BlockKind::Toc) {
        const std::size_t rows_n = std::max<std::size_t>(1, blk.toc.entries.size());
        const float toc_h = (32.0F + static_cast<float>(rows_n) * 20.0F + 6.0F) * z;
        ensure_fits(toc_h + 12.0F * z);
        LaidOutBlockVisual vis;
        vis.kind = BlockKind::Toc;
        vis.block_index = bi;
        vis.page_index = pages.size() - 1;
        vis.bounds = {active_col_x(), cursor_y + 2.0F * z, active_col_w(), toc_h};
        vis.toc = blk.toc;
        vis.toc_entry_widths.reserve(blk.toc.entries.size());
        const int z_q = static_cast<int>(std::lround(z * 100.0F));
        for (const auto& entry : blk.toc.entries) {
          const std::string tkey = entry.title + "|" + std::to_string(entry.level) + "|" + std::to_string(z_q);
          if (const auto it = toc_width_cache.find(tkey); it != toc_width_cache.end()) {
            vis.toc_entry_widths.push_back(it->second);
            continue;
          }
          const float fsz = (entry.level <= 1 ? 11.0F : 10.5F) * z;
          const FontWeight fw = (entry.level <= 1) ? FontWeight::Medium : FontWeight::Regular;
          const float measured_w = measurer.CreateTextLayout(
              AttributedText(entry.title), TextStyle{Font::System(fsz).WithWeight(fw), ink},
              10000.0F, TextLayoutOptions{.wrap = TextWrap::NoWrap}).Metrics().size.width;
          toc_width_cache.emplace(tkey, measured_w);
          vis.toc_entry_widths.push_back(measured_w);
        }
        visuals.push_back(std::move(vis));
        cursor_y += toc_h + 12.0F * z;
        band_max_y = std::max(band_max_y, cursor_y);
        continue;
      }
    }
    clear_float();
    flush_col_band(cursor_y);

    // Finalize page-bottom footnote coordinates cleanly above each page's bottom margin
    if (page_mode) {
      for (auto& pg : pages) {
        if (pg.footnotes.empty()) continue;
        float total_fn_h = 10.0F * z;
        for (const auto& fn : pg.footnotes) total_fn_h += fn.bounds.height + 3.0F * z;
        const float bottom_edge = pg.paper_rect.y + pg.paper_rect.height - pg.margins.bottom * point_scale;
        pg.footnote_rule_y = std::max(pg.content_rect.y + pg.content_rect.height + 4.0F * z,
                                      bottom_edge - total_fn_h);
        float ny = pg.footnote_rule_y + 6.0F * z;
        for (auto& fn : pg.footnotes) {
          fn.bounds.x = pg.content_rect.x;
          fn.bounds.y = ny;
          fn.text_origin = {pg.content_rect.x, ny};
          ny += fn.bounds.height + 3.0F * z;
        }
      }

      // Flow endnotes cleanly after the final body block (spilling onto new pages if needed; zero body overlap)
      if (!word.endnotes.empty()) {
        float en_y = std::max(cursor_y, band_max_y) + 14.0F * z;
        const float min_rule_room = 24.0F * z;
        if (en_y + min_rule_room > pages.back().content_rect.y + pages.back().content_rect.height) {
          start_new_page();
          en_y = pages.back().content_rect.y;
        }
        pages.back().endnote_rule_y = en_y;
        en_y += 8.0F * z;
        for (std::size_t ei = 0; ei < word.endnotes.size(); ++ei) {
          auto ln = build_note_layout(word.endnotes[ei], ei, true, full_content_w);
          const Rect& cr = pages.back().content_rect;
          if (en_y + ln.bounds.height > cr.y + cr.height && en_y > cr.y + 4.0F) {
            start_new_page();
            en_y = pages.back().content_rect.y;
          }
          ln.bounds.x = pages.back().content_rect.x;
          ln.bounds.y = en_y;
          ln.text_origin = {pages.back().content_rect.x, en_y};
          en_y += ln.bounds.height + 3.5F * z;
          pages.back().endnotes.push_back(std::move(ln));
        }
        cursor_y = en_y;
      }
    }

    // Resolve exact live physical page numbers on all laid-out TOC blocks
    for (auto& vis : visuals) {
      if (vis.kind == BlockKind::Toc && vis.toc) {
        for (auto& entry : vis.toc->entries) {
          if (auto ps = FindParagraphSlot(entry.target_block_index)) {
            entry.page_number = slots[*ps].page_index + 1;
          }
        }
      }
    }

    if (page_mode && dual_page_ && pages.size() >= 2 && canvas_width >= 680.0F) {
      const float col_gap = 22.0F * z;
      float row_y = top_pad;
      std::vector<Point> page_deltas(pages.size(), Point{0.0F, 0.0F});
      for (std::size_t pi = 0; pi < pages.size(); pi += 2) {
        const float w0 = pages[pi].paper_rect.width;
        const float h0 = pages[pi].paper_rect.height;
        if (pi + 1 < pages.size()) {
          const float w1 = pages[pi + 1].paper_rect.width;
          const float h1 = pages[pi + 1].paper_rect.height;
          const float pair_w = w0 + col_gap + w1;
          const float left_x = std::max(16.0F, (canvas_width - pair_w) * 0.5F);
          page_deltas[pi] = {left_x - pages[pi].paper_rect.x, row_y - pages[pi].paper_rect.y};
          page_deltas[pi + 1] = {left_x + w0 + col_gap - pages[pi + 1].paper_rect.x, row_y - pages[pi + 1].paper_rect.y};
          row_y += std::max(h0, h1) + page_gap;
        } else {
          const float left_x = std::max(16.0F, (canvas_width - w0) * 0.5F);
          page_deltas[pi] = {left_x - pages[pi].paper_rect.x, row_y - pages[pi].paper_rect.y};
          row_y += h0 + page_gap;
        }
      }
      for (std::size_t pi = 0; pi < pages.size(); ++pi) {
        const Point d = page_deltas[pi];
        pages[pi].paper_rect.x += d.x; pages[pi].paper_rect.y += d.y;
        pages[pi].content_rect.x += d.x; pages[pi].content_rect.y += d.y;
        for (auto& band : pages[pi].column_bands) {
          band.top_y += d.y;
          band.bottom_y += d.y;
          for (float& sx : band.sep_xs) sx += d.x;
        }
        if (!pages[pi].footnotes.empty()) {
          pages[pi].footnote_rule_y += d.y;
          for (auto& fn : pages[pi].footnotes) {
            fn.bounds.x += d.x; fn.bounds.y += d.y;
            fn.text_origin.x += d.x; fn.text_origin.y += d.y;
          }
        }
        if (!pages[pi].endnotes.empty()) {
          pages[pi].endnote_rule_y += d.y;
          for (auto& en : pages[pi].endnotes) {
            en.bounds.x += d.x; en.bounds.y += d.y;
            en.text_origin.x += d.x; en.text_origin.y += d.y;
          }
        }
      }
      for (auto& sl : slots) {
        if (sl.page_index < page_deltas.size()) {
          const Point d = page_deltas[sl.page_index];
          sl.box_rect.x += d.x; sl.box_rect.y += d.y;
          sl.text_origin.x += d.x; sl.text_origin.y += d.y;
          sl.marker_rect.x += d.x; sl.marker_rect.y += d.y;
          for (auto& part : sl.continuations) {
            const auto shift = page_deltas[part.page_index];
            part.text_origin.x += shift.x;
            part.text_origin.y += shift.y;
            part.box_rect.x += shift.x;
            part.box_rect.y += shift.y;
          }
        }
      }
      for (auto& header : repeat_headers) {
        const auto d = page_deltas[header.page_index];
        header.box_rect.x += d.x;
        header.box_rect.y += d.y;
        header.text_origin.x += d.x;
        header.text_origin.y += d.y;
      }
      for (auto& tbl : tables) {
        if (tbl.page_index < page_deltas.size()) {
          const Point d = page_deltas[tbl.page_index];
          tbl.bounds.x += d.x; tbl.bounds.y += d.y;
          tbl.add_row_btn.x += d.x; tbl.add_row_btn.y += d.y;
          tbl.add_col_btn.x += d.x; tbl.add_col_btn.y += d.y;
          for (auto& cx : tbl.col_x) cx += d.x;
          for (auto& ry : tbl.row_y) ry += d.y;
        }
      }
      for (auto& vis : visuals) {
        if (vis.page_index < page_deltas.size()) {
          const Point d = page_deltas[vis.page_index];
          vis.bounds.x += d.x; vis.bounds.y += d.y;
        }
      }
      for (auto& eq : equations) {
        if (eq.page_index < page_deltas.size()) {
          const Point d = page_deltas[eq.page_index];
          eq.bounds.x += d.x; eq.bounds.y += d.y;
          eq.dropdown_rect.x += d.x; eq.dropdown_rect.y += d.y;
          eq.content_origin.x += d.x; eq.content_origin.y += d.y;
        }
      }
      next_page_y = row_y;
    }

    if (page_mode) {
      total_height = next_page_y + 32.0F;
      for (auto& page : pages) {
        const auto& setup = page.section < word.sections.size() ? word.sections[page.section] : PageSetup{};
        const auto kind = page.page_number == 1 && word.different_first_page ? HeaderFooterVariant::First :
            page.page_number % 2 == 0 && word.different_odd_even ? HeaderFooterVariant::Even : HeaderFooterVariant::Default;
        for (bool footer : {false, true}) {
          auto& part = footer ? page.footer : page.header;
          auto paragraphs = RunningParagraphs(word, footer, kind);
          float after = 0;
          const Color hf_ink = Color::Rgb(118, 126, 138);
          if (paragraphs.size() == 1) {
            auto& p = paragraphs[0];
            for (auto& run : p.runs) {
              if (run.page_field) {
                run.text = PageFieldText(*run.page_field, page.page_number, pages.size(), word.page_number_format);
              }
            }
            part.layout = GetOrBuildInsetParagraphLayout(measurer, p, page.content_rect.width, point_scale,
                                                         hf_ink, show_tracked, false, ParagraphAlign::Left);
          } else if (paragraphs.size() > 1) {
            std::optional<ParagraphLayout> combined;
            for (auto& p : paragraphs) {
              for (auto& run : p.runs) {
                if (run.page_field) {
                  run.text = PageFieldText(*run.page_field, page.page_number, pages.size(), word.page_number_format);
                }
              }
              auto sub = GetOrBuildInsetParagraphLayout(measurer, p, page.content_rect.width, point_scale,
                                                        hf_ink, show_tracked, true, ParagraphAlign::Left);
              if (combined) {
                combined->Append(*sub, std::max(after, static_cast<float>(p.space_before_pt) * point_scale));
              } else {
                combined = *sub;
              }
              after = static_cast<float>(p.space_after_pt) * point_scale;
            }
            if (combined) {
              part.layout = std::make_shared<const ParagraphLayout>(std::move(*combined));
            }
          }
          const float height = part.layout ? part.layout->Metrics().size.height : 14.0F * point_scale;
          part.y = page.paper_rect.y + (footer
              ? page.paper_rect.height - static_cast<float>(setup.footer_distance_pt) * point_scale - height
              : static_cast<float>(setup.header_distance_pt) * point_scale);
        }
      }
    } else {
      pages.back().paper_rect.height = std::max(600.0F, cursor_y + 80.0F);
      total_height = pages.back().paper_rect.height;
    }
    total_width = canvas_width;
    for (const auto& pg : pages) {
      total_width = std::max(total_width, pg.paper_rect.x + pg.paper_rect.width + (page_mode ? 20.0F : 0.0F));
    }
    PruneStaleCaches();
    valid = true;
  }

  bool dual_page_ = false;

  bool IsBoundary(TextOffset offset) const {
    if (slots.empty() || offset < 0 || offset > total_length) return false;
    const auto& slot = slots[SlotIndexForDocOffset(offset)];
    const auto local = static_cast<std::size_t>(offset - slot.doc_start);
    const auto bytes = Utf16OffsetToUtf8Byte(slot.plain_text, local);
    return Utf8ToUtf16Len(std::string_view(slot.plain_text).substr(0, bytes)) == local;
  }

  bool ValidRange(TextRange range) const {
    return range.start <= range.end && IsBoundary(range.start) && IsBoundary(range.end);
  }

  TextOffset MoveCodePoints(TextOffset offset, TextOffset count, bool forward) const {
    auto i = SlotIndexForDocOffset(offset);
    while (count > 0) {
      const auto& slot = slots[i];
      const auto& text = slot.plain_text;
      auto byte = Utf16OffsetToUtf8Byte(text, offset - slot.doc_start);
      while (count && (forward ? byte < text.size() : byte > 0)) {
        if (forward) {
          byte += Utf8CharLen(static_cast<unsigned char>(text[byte]));
        } else {
          do { --byte; } while (byte && (text[byte] & 0xC0) == 0x80);
        }
        --count;
      }
      if (!count) return slot.doc_start + static_cast<TextOffset>(Utf8ToUtf16Len(std::string_view(text).substr(0, byte)));
      if (forward) {
        if (++i == slots.size()) return total_length;
        offset = slots[i].doc_start;
      } else {
        if (i == 0) return 0;
        offset = slots[--i].doc_end;
      }
      --count;
    }
    return offset;
  }

  std::size_t SlotIndexForDocOffset(TextOffset offset) const {
    if (slots.empty()) return 0;
    const TextOffset clamped = std::clamp<TextOffset>(offset, 0, total_length);
    for (std::size_t i = 0; i < slots.size(); ++i) {
      if (clamped <= slots[i].doc_end) return i;
    }
    return slots.size() - 1;
  }

  std::optional<std::size_t> FindParagraphSlot(std::size_t block_idx) const {
    for (std::size_t i = 0; i < slots.size(); ++i) {
      if (!slots[i].is_table_cell && slots[i].block_index == block_idx) return i;
    }
    return std::nullopt;
  }

  std::optional<std::size_t> FindTableCellSlot(std::size_t block_idx, std::size_t row, std::size_t col) const {
    for (std::size_t i = 0; i < slots.size(); ++i) {
      if (slots[i].is_table_cell && slots[i].block_index == block_idx &&
          slots[i].row == row && slots[i].col == col) {
        return i;
      }
    }
    return std::nullopt;
  }

  TextPosition HitTest(Point doc_point, std::size_t* out_slot_index = nullptr) const {
    if (slots.empty()) return TextPosition{0, TextAffinity::Downstream};
    std::size_t best = 0;
    const WordFragment* nearest = &slots.front();
    float best_dist = 1e30F;
    for (std::size_t i = 0; i < slots.size() && best_dist > 0; ++i) {
      slots[i].ForEachFragment([&](const WordFragment& part) {
        const auto& b = part.box_rect;
        const float dy = std::max({b.y - doc_point.y, doc_point.y - (b.y + b.height), 0.0F});
        const float dx = std::max({b.x - doc_point.x, doc_point.x - (b.x + b.width), 0.0F});
        const float score = dy * 4.0F + dx;
        if (score < best_dist) {
          best_dist = score;
          best = i;
          nearest = &part;
        }
      });
    }
    if (out_slot_index) *out_slot_index = best;
    const auto& sl = slots[best];
    if (!sl.layout) return TextPosition{sl.doc_start, TextAffinity::Downstream};
    const auto origin = nearest->text_origin;
    const float max_y = std::max(nearest->box_rect.y, nearest->box_rect.y + nearest->box_rect.height - 0.01F);
    const auto y = std::clamp(doc_point.y, nearest->box_rect.y, max_y);
    const TextPosition local = sl.layout->HitTest({doc_point.x - origin.x, y - origin.y});
    return TextPosition{sl.doc_start + std::clamp<TextOffset>(local.offset, 0, sl.Length()), local.affinity};
  }

  Rect CaretRect(TextPosition pos) const {
    if (slots.empty()) return {0.0F, 0.0F, 1.5F, 16.0F};
    const std::size_t si = SlotIndexForDocOffset(pos.offset);
    const auto& sl = slots[si];
    if (!sl.layout) return {sl.text_origin.x, sl.text_origin.y, 1.5F, 16.0F};
    const TextOffset local = std::clamp<TextOffset>(pos.offset - sl.doc_start, 0, sl.Length());
    Rect r = sl.layout->CaretRect(TextPosition{local, pos.affinity});
    r = sl.ToCanvas(r);
    r.width = std::max(1.6F, r.width);
    r.height = std::max(14.0F, r.height);
    return r;
  }

  std::vector<Rect> RangeRects(TextRange range) const {
    std::vector<Rect> out;
    if (slots.empty() || range.start >= range.end) return out;
    for (const auto& sl : slots) {
      if (!sl.layout) continue;
      if (range.end <= sl.doc_start || range.start >= sl.doc_end) continue;
      const TextOffset ls = std::max<TextOffset>(0, range.start - sl.doc_start);
      const TextOffset le = std::min<TextOffset>(sl.Length(), range.end - sl.doc_start);
      if (ls >= le) continue;
      for (Rect r : sl.layout->RangeRects(TextRange{ls, le})) {
        r = sl.ToCanvas(r);
        out.push_back(r);
      }
    }
    return out;
  }
};

struct WordEditorState {
  OfficeController controller;
  WordViewOptions options;
  WordEditorCallbacks callbacks;
  ScrollController scroll;
  ScrollController scroll_x;
  State<float> content_height;
  State<float> content_width;
  State<PointerCursorKind> cursor_kind;
  std::shared_ptr<Clipboard> clipboard;
  ViewHandle editor_handle;
  WindowHandle window;
  bool last_ctx_is_table = false;
  std::size_t last_ctx_block = 0;
  std::size_t last_ctx_row = 0;
  std::size_t last_ctx_col = 0;
  std::optional<std::pair<std::size_t, std::size_t>> selected_equation;
};

class WordRichClient final : public TextInputClient, public TextSelectionClient {
public:
  explicit WordRichClient(std::shared_ptr<WordEditorState> shared) : shared_(std::move(shared)) {}

  void UpdateShared(std::shared_ptr<WordEditorState> shared) { shared_ = std::move(shared); }

  void Detach() { node_ = nullptr; }

  void AttachNode(ViewNode& node) { node_ = &node; }

  bool IsAttached() const noexcept { return node_ != nullptr && shared_ != nullptr; }

  WordLayoutEngine& Layout() { return layout_; }

  const WordLayoutEngine& Layout() const { return layout_; }

  void SetViewportOrigin(Point origin) {
    if (viewport_origin_ != origin) {
      viewport_origin_ = origin;
      ++geometry_rev_;
    }
  }

  void BumpGeometry() { ++geometry_rev_; }

  Point DocToNode(Point p) const {
    return {p.x + viewport_origin_.x - shared_->scroll_x.Metrics().offset,
            p.y + viewport_origin_.y - shared_->scroll.Metrics().offset};
  }

  Point NodeToDoc(Point p) const {
    return {p.x - viewport_origin_.x + shared_->scroll_x.Metrics().offset,
            p.y - viewport_origin_.y + shared_->scroll.Metrics().offset};
  }

  Rect DocToNode(Rect r) const {
    const Point o = DocToNode(Point{r.x, r.y});
    return {o.x, o.y, r.width, r.height};
  }

  void RebuildLayout(TextMeasurer& measurer, const OfficeDocument& doc, float width, float zoom, bool page_mode) {
    const auto& ctrl = shared_->controller;
    std::unordered_set<std::size_t> hit_set;
    for (const auto& m : ctrl.SearchMatches()) {
      if (m.kind == SearchMatchKind::Content && m.block_index) hit_set.insert(*m.block_index);
    }
    layout_.Rebuild(measurer, doc, *doc.AsWord(), width, zoom, page_mode, ctrl.Word().ShowTrackedChanges(),
                    shared_->options, hit_set, ControllerAccess::DocRevision(ctrl), ControllerAccess::UiRevision(ctrl),
                    composition_ && composition_->updated ? &*composition_ : nullptr);
  }

  void SyncFromControllerIfExternal(std::uint64_t d_rev, std::uint64_t u_rev) {
    // A save can advance the document revision during preedit. Its shorter layout must not clip the saved selection.
    if (composition_ || !layout_.valid || layout_.slots.empty()) return;
    const WordSelection ws = shared_->controller.Word().Selection();
    const std::size_t sb = shared_->controller.Word().SelectedBlockIndex();
    const auto tc = shared_->controller.Word().SelectedTableCell();

    const bool need_init = !has_doc_selection_;
    const bool ext_sel_changed = (ws != synced_ctrl_word_sel_ || sb != synced_sel_block_ || tc != synced_table_cell_);

    const TextSelection prev_sel = doc_selection_;
    const bool had_sel = has_doc_selection_;
    if (need_init || ((u_rev != synced_ui_rev_ || d_rev != synced_doc_rev_) && ext_sel_changed)) {
      doc_selection_ = ComputeSelectionFromController(ws, sb, tc);
      has_doc_selection_ = true;
      affinity_ = doc_selection_.affinity;
      if (had_sel && doc_selection_ != prev_sel) {
        ++local_rev_;
      }
    } else if (d_rev != synced_doc_rev_) {
      doc_selection_.anchor = std::clamp<TextOffset>(doc_selection_.anchor, 0, layout_.total_length);
      doc_selection_.active = std::clamp<TextOffset>(doc_selection_.active, 0, layout_.total_length);
      if (had_sel && doc_selection_ != prev_sel) {
        ++local_rev_;
      }
    }

    synced_doc_rev_ = d_rev;
    synced_ui_rev_ = u_rev;
    synced_ctrl_word_sel_ = ws;
    synced_sel_block_ = sb;
    synced_table_cell_ = tc;
  }

  TextSelection CurrentDocSelection() const {
    if (composition_) return composition_->selection;
    if (!layout_.valid || layout_.slots.empty()) return TextSelection{0, 0};
    if (has_doc_selection_) {
      return TextSelection{
          std::clamp<TextOffset>(doc_selection_.anchor, 0, layout_.total_length),
          std::clamp<TextOffset>(doc_selection_.active, 0, layout_.total_length),
          doc_selection_.affinity,
      };
    }
    return ComputeSelectionFromController(shared_->controller.Word().Selection(),
                                          shared_->controller.Word().SelectedBlockIndex(),
                                          shared_->controller.Word().SelectedTableCell());
  }

  void SetDocSelection(TextSelection sel, bool notify = true) {
    if (!layout_.valid || layout_.slots.empty()) return;
    sel.anchor = std::clamp<TextOffset>(sel.anchor, 0, layout_.total_length);
    sel.active = std::clamp<TextOffset>(sel.active, 0, layout_.total_length);
    doc_selection_ = sel;
    has_doc_selection_ = true;
    affinity_ = sel.affinity;

    const std::size_t f_idx = layout_.SlotIndexForDocOffset(sel.active);
    const std::size_t a_idx = layout_.SlotIndexForDocOffset(sel.anchor);
    const auto& fs = layout_.slots[f_idx];
    const auto& as = layout_.slots[a_idx];

    if (as.is_table_cell && fs.is_table_cell && as.block_index == fs.block_index) {
      const std::size_t la = static_cast<std::size_t>(std::clamp<TextOffset>(sel.anchor - as.doc_start, 0, as.Length()));
      const std::size_t lf = static_cast<std::size_t>(std::clamp<TextOffset>(sel.active - fs.doc_start, 0, fs.Length()));
      shared_->controller.Word().SetTableCellSelection(fs.block_index, {as.row, as.col, la}, {fs.row, fs.col, lf});
    } else {
      const std::size_t ab = as.block_index;
      const std::size_t fb = fs.block_index;
      const std::size_t ao = as.is_table_cell
                                 ? 0
                                 : static_cast<std::size_t>(std::clamp<TextOffset>(sel.anchor - as.doc_start, 0, as.Length()));
      const std::size_t fo = fs.is_table_cell
                                 ? (sel.active >= sel.anchor ? 1 : 0)
                                 : static_cast<std::size_t>(std::clamp<TextOffset>(sel.active - fs.doc_start, 0, fs.Length()));
      shared_->controller.Word().SetRangeSelection({ab, ao}, {fb, fo});
    }

    RecordControllerSelection();
    ++local_rev_;
    if (notify) {
      RevealCaretInViewport();
    }
  }

  bool HitTestEditableText(Point node_pt) const {
    if (!layout_.valid || layout_.slots.empty()) return false;
    const Point doc_pt = NodeToDoc(node_pt);
    for (const auto& sl : layout_.slots) {
      const Rect r{sl.box_rect.x - 10.0F, sl.box_rect.y - 10.0F,
                   sl.box_rect.width + 20.0F, sl.box_rect.height + 20.0F};
      if (r.Contains(doc_pt)) return true;
    }
    for (const auto& pg : layout_.pages) {
      if (pg.content_rect.Contains(doc_pt)) return true;
    }
    return false;
  }

  void SelectAtPoint(Point node_pt, bool extend, int click_count) {
    FinishPendingInput();
    if (!layout_.valid || layout_.slots.empty()) return;
    preferred_x_.reset();
    const Point doc_pt = NodeToDoc(node_pt);
    std::size_t hit_slot = 0;
    const TextPosition hit = layout_.HitTest(doc_pt, &hit_slot);
    const auto& sl = layout_.slots[hit_slot];

    if (!extend && click_count >= 3) {
      SetDocSelection(TextSelection{sl.doc_start, sl.doc_end, TextAffinity::Downstream}, false);
      return;
    }
    if (!extend && click_count == 2) {
      const TextRange wr = WordRangeAt(hit.offset);
      SetDocSelection(TextSelection{wr.start, wr.end, TextAffinity::Downstream}, false);
      return;
    }

    if (extend) {
      const TextSelection cur = CurrentDocSelection();
      SetDocSelection(TextSelection{cur.anchor, hit.offset, hit.affinity}, false);
    } else {
      SetDocSelection(TextSelection{hit.offset, hit.offset, hit.affinity}, false);
    }
  }

  bool HandleChecklistOrLinkClick(Point node_pt, bool ctrl_pressed, bool execute = true) {
    if (!layout_.valid) return false;
    const Point doc_pt = NodeToDoc(node_pt);
    // Clickable task list checkbox toggle
    if (shared_->options.editable) {
      for (const auto& sl : layout_.slots) {
        if (!sl.is_table_cell && sl.is_checklist && sl.marker_rect.Contains(doc_pt)) {
          return execute ? shared_->controller.Word().ToggleParagraphChecklistChecked(sl.block_index) : true;
        }
      }
    }
    // Ctrl+Click hyperlink activation
    if (ctrl_pressed && shared_->callbacks.on_link_activated && !layout_.slots.empty()) {
      std::size_t hit_slot = 0;
      const TextPosition hit = layout_.HitTest(doc_pt, &hit_slot);
      const auto& sl = layout_.slots[hit_slot];
      if (!sl.Intersects({doc_pt.x, doc_pt.y, 0.1F, 0.1F})) return false;
      auto doc = ControllerAccess::SharedDoc(shared_->controller);
      if (doc && doc->AsWord() && sl.block_index < doc->AsWord()->blocks.size()) {
        const auto& blk = doc->AsWord()->blocks[sl.block_index];
        auto find_link_in_para = [&](const OfficeParagraph& p, TextOffset u16_off) -> std::string {
          const std::string plain = p.PlainText();
          const std::size_t byte_off = Utf16OffsetToUtf8Byte(plain, static_cast<std::size_t>(std::max<TextOffset>(0, u16_off)));
          std::size_t pos = 0;
          for (const auto& r : p.runs) {
            if (r.is_deletion || r.hidden) continue;
            const std::size_t r_end = pos + r.text.size();
            if (byte_off >= pos && byte_off < r_end && !r.hyperlink.empty()) return r.hyperlink;
            pos = r_end;
          }
          return {};
        };
        std::string url;
        if (blk.kind == BlockKind::Paragraph) {
          url = find_link_in_para(blk.paragraph, hit.offset - sl.doc_start);
        } else if (blk.kind == BlockKind::Table && sl.row < blk.table.rows.size() &&
                   sl.col < blk.table.rows[sl.row].cells.size()) {
          const auto& cell = blk.table.rows[sl.row].cells[sl.col];
          TextOffset rem = hit.offset - sl.doc_start;
          for (const auto& cp : cell.paragraphs) {
            const TextOffset plen = static_cast<TextOffset>(Utf8ToUtf16Len(cp.PlainText()));
            if (rem <= plen) {
              url = find_link_in_para(cp, rem);
              break;
            }
            rem -= (plen + 1);
          }
        }
        if (!url.empty()) {
          if (execute) shared_->callbacks.on_link_activated(url);
          return true;
        }
      }
    }
    return false;
  }

  bool HandleTableEdgeButtonClick(Point node_pt, bool execute = true) {
    if (!shared_->options.editable || !layout_.valid) return false;
    const Point doc_pt = NodeToDoc(node_pt);
    const std::size_t sel_blk = shared_->controller.Word().SelectedBlockIndex();
    for (const auto& t : layout_.tables) {
      if (t.block_index != sel_blk) continue;
      if (t.add_row_btn.Contains(doc_pt)) {
        if (execute) {
          shared_->controller.Word().InsertTableRow(t.block_index, t.row_count > 0 ? t.row_count - 1 : 0, true);
        }
        return true;
      }
      if (t.add_col_btn.Contains(doc_pt)) {
        if (execute) {
          shared_->controller.Word().InsertTableColumn(t.block_index, t.col_count > 0 ? t.col_count - 1 : 0, true);
        }
        return true;
      }
    }
    return false;
  }

  void PrepareRightClickTarget(Point node_pt) {
    if (!layout_.valid || layout_.slots.empty()) return;
    const Point doc_pt = NodeToDoc(node_pt);
    std::size_t hit_slot = 0;
    const TextPosition hit = layout_.HitTest(doc_pt, &hit_slot);
    const auto& sl = layout_.slots[hit_slot];

    // Preserve active range selection if user right-clicked inside it!
    const TextSelection cur = CurrentDocSelection();
    const TextRange cr = cur.Range();
    const bool inside_existing = (!cur.IsCollapsed() && hit.offset >= cr.start && hit.offset <= cr.end);
    if (!inside_existing) {
      SetDocSelection(TextSelection{hit.offset, hit.offset, hit.affinity}, false);
    }

    const bool multi_block = (!cur.IsCollapsed() &&
                              layout_.slots[layout_.SlotIndexForDocOffset(cr.start)].block_index !=
                                  layout_.slots[layout_.SlotIndexForDocOffset(cr.end)].block_index);
    shared_->last_ctx_is_table = sl.is_table_cell && !multi_block;
    shared_->last_ctx_block = sl.block_index;
    shared_->last_ctx_row = sl.row;
    shared_->last_ctx_col = sl.col;
  }

  void RevealCaretInViewport() {
    if (!layout_.valid || layout_.slots.empty()) return;
    const TextSelection sel = CurrentDocSelection();
    const Rect caret = layout_.CaretRect({sel.active, sel.affinity});
    const ScrollMetrics sm = shared_->scroll.Metrics();
    if (sm.viewport_extent <= 0.0F) return;
    const float pad = 44.0F;
    if (caret.y < sm.offset + pad) {
      (void)shared_->scroll.ScrollTo(std::max(0.0F, caret.y - pad));
    } else if (caret.y + caret.height > sm.offset + sm.viewport_extent - pad) {
      (void)shared_->scroll.ScrollTo(caret.y + caret.height - sm.viewport_extent + pad);
    }
  }

  std::optional<TextRange> CompositionRange() const noexcept {
    return composition_ ? std::optional{composition_->current} : std::nullopt;
  }

  std::uint64_t LocalRevision() const noexcept { return local_rev_ + content_bump_; }

  // TextInputClient overrides
  TextInputConfiguration Configuration() const override {
    return TextInputConfiguration{
        .multiline = true,
        .read_only = !shared_->options.editable,
        .keyboard_policy = SoftwareKeyboardPolicy::Manual,
    };
  }

  TextInputState State() const override {
    // One host input session can outlive a tab switch. Document revisions are local to each controller.
    const auto document = ControllerAccess::SharedDoc(shared_->controller);
    const auto content = ControllerAccess::DocRevision(shared_->controller) + content_bump_;
    const auto ui = ControllerAccess::UiRevision(shared_->controller) + local_rev_ + geometry_rev_;
    const auto selection = CurrentDocSelection();
    const auto composition = CompositionRange();
    const bool changed = published_document_.lock() != document || published_content_ != content;
    if (changed) ++published_.content_revision;
    if (changed || published_ui_ != ui || selection != published_.selection || composition != published_.composition) {
      ++published_.revision;
    }
    published_document_ = document;
    published_content_ = content;
    published_ui_ = ui;
    published_.session_id = session_id_;
    published_.selection = selection;
    published_.composition = composition;
    return published_;
  }

  TextInputState BeginTextInput(TextInputSessionId id) override {
    session_id_ = id;
    return State();
  }

  void EndTextInput(TextInputSessionId id, TextInputEndReason) override {
    if (id && id == session_id_) {
      FinishPendingInput();
      session_id_ = 0;
    }
  }

  TextInputApplyResult ApplyTextInput(const TextInputCommandBatch& batch) override {
    if (!IsAttached()) {
      return {TextInputResultCode::Rejected};
    }
    if (batch.session_id == 0 || batch.session_id != session_id_) {
      return {TextInputResultCode::SessionMismatch};
    }
    if (!shared_->options.editable) {
      return {TextInputResultCode::ReadOnly};
    }
    CheckCompositionOwner();
    if (batch.commands.empty() || !layout_.valid || layout_.slots.empty()) return {TextInputResultCode::Rejected};
    if (!input_measurer_) input_measurer_ = TextMeasurer::Create();
    if (!input_measurer_) return {TextInputResultCode::Rejected};
    using Kind = TextInputCommandKind;
    const auto& first = batch.commands.front();
    const bool commit = composition_ && (first.kind == Kind::CommitText || first.kind == Kind::FinishComposition);
    // Keep ordinary typing eligible for coalescing. Commands that can fail after a write share one undo entry.
    const bool atomic = batch.commands.size() > 1 || commit || first.kind == Kind::DeleteSurrounding ||
                        (first.selection_after && first.kind != Kind::SetSelection);
    if (atomic) {
      const auto selection = doc_selection_;
      const auto had_selection = has_doc_selection_;
      const auto affinity = affinity_;
      const auto local = local_rev_;
      const auto content = content_bump_;
      const auto original = composition_;
      if (!shared_->controller.RunTransaction([&] {
            for (const auto& cmd : batch.commands) {
              if (!ApplyOneCommand(cmd)) return false;
            }
            return true;
          })) {
        composition_ = original;
        doc_selection_ = selection;
        has_doc_selection_ = had_selection;
        affinity_ = affinity;
        local_rev_ = local;
        content_bump_ = content;
        ReflowInput();
        RecordControllerSelection();
        return {TextInputResultCode::Rejected};
      }
      layout_.doc_rev = ControllerAccess::DocRevision(shared_->controller);
    } else if (!ApplyOneCommand(first)) {
      return {TextInputResultCode::Rejected};
    }
    shared_->selected_equation.reset();
    preferred_x_.reset();
    RevealCaretInViewport();
    return {TextInputResultCode::Ok};
  }

  TextInputContext QueryTextInputContext(TextInputSessionId id, TextOffset start, TextOffset length) const override {
    if (!IsAttached()) {
      return {TextInputResultCode::Rejected, id};
    }
    if (id == 0 || id != session_id_) {
      return {TextInputResultCode::SessionMismatch, id};
    }
    if (!layout_.valid || start < 0 || length < 0) {
      return {TextInputResultCode::Rejected, id};
    }
    const TextOffset total = layout_.total_length;
    auto s = std::min(start, total);
    auto e = s + std::min(length, total - s);
    // Context reads may expand at either edge to return complete Unicode scalars.
    if (s < e) {
      if (!layout_.IsBoundary(s)) --s;
      if (!layout_.IsBoundary(e)) ++e;
    }
    return TextInputContext{
        .result_code = TextInputResultCode::Ok,
        .session_id = id,
        .slice_start = s,
        .total_length = total,
        .text = ExtractDocSlice(TextRange{s, e}),
        .selection = CurrentDocSelection(),
        .composition = CompositionRange(),
    };
  }

  TextInputGeometry QueryTextInputGeometry(TextInputSessionId id, TextRange range) const override {
    if (!IsAttached()) {
      return {TextInputResultCode::Rejected, id, {}, {}};
    }
    if (id == 0 || id != session_id_) {
      return {TextInputResultCode::SessionMismatch, id, {}, {}};
    }
    if (!layout_.valid || !layout_.ValidRange(range)) {
      return {TextInputResultCode::Rejected, id, {}, {}};
    }
    const TextSelection sel = CurrentDocSelection();
    const TextAffinity aff = (sel.active == range.end) ? sel.affinity : TextAffinity::Downstream;
    Rect caret = DocToNode(layout_.CaretRect({range.end, aff}));
    auto rects = layout_.RangeRects(range);
    for (auto& r : rects) r = DocToNode(r);
    return {TextInputResultCode::Ok, id, caret, std::move(rects)};
  }

  TextInputPositionResult QueryTextInputPosition(TextInputSessionId id, Point point) const override {
    if (!IsAttached()) {
      return {TextInputResultCode::Rejected, id};
    }
    if (id == 0 || id != session_id_) {
      return {TextInputResultCode::SessionMismatch, id};
    }
    if (!layout_.valid || !std::isfinite(point.x) || !std::isfinite(point.y)) {
      return {TextInputResultCode::Rejected, id};
    }
    return {TextInputResultCode::Ok, id, layout_.HitTest(NodeToDoc(point))};
  }

  enum class HeaderFooterEditMode : std::uint8_t { None = 0, Header, Footer };
  HeaderFooterEditMode HeaderFooterMode() const noexcept { return hf_mode_; }

  void FinishPendingInput() {
    if (!composition_) return;
    if (composition_->owner != shared_->controller || !IsAttached() || !composition_->IsCurrent()) {
      auto previous = std::move(*composition_);
      composition_.reset();
      if (previous.updated && previous.IsCurrent()) {
        previous.owner.RunTransaction([&] { return previous.target.Replace(previous.owner, previous.text); });
      }
      has_doc_selection_ = false;
      layout_.valid = false;
      ++content_bump_;
      return;
    }
    if (!shared_->controller.RunTransaction([&] { return CommitComposition({}, true); })) {
      CancelComposition();
    }
    layout_.doc_rev = ControllerAccess::DocRevision(shared_->controller);
  }

  void CheckCompositionOwner() {
    if (composition_ && (composition_->owner != shared_->controller || !composition_->IsCurrent())) {
      FinishPendingInput();
    }
  }

  void CancelComposition() {
    if (!composition_) return;
    const bool updated = composition_->updated;
    composition_.reset();
    ++local_rev_;
    if (updated) {
      ++content_bump_;
      if (IsAttached()) ReflowInput();
    }
  }

  void SetHeaderFooterMode(HeaderFooterEditMode mode) {
    if (hf_mode_ != mode) {
      FinishPendingInput();
      hf_mode_ = mode;
      ++local_rev_;
    }
  }

  bool EditHeaderFooterText(std::string_view insert, bool backspace) {
    if (hf_mode_ == HeaderFooterEditMode::None || !shared_->options.editable) return false;
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsWord()) return false;
    std::string h = doc->AsWord()->header_text;
    std::string f = doc->AsWord()->footer_text;
    const bool show_pn = doc->AsWord()->show_page_numbers;
    std::string& target = (hf_mode_ == HeaderFooterEditMode::Header) ? h : f;
    if (backspace) {
      if (!target.empty()) {
        std::size_t i = target.size() - 1;
        while (i > 0 && (static_cast<unsigned char>(target[i]) & 0xC0U) == 0x80U) --i;
        target.erase(i);
      }
    } else if (!insert.empty()) {
      target.append(insert);
    }
    shared_->controller.Word().SetHeaderFooter(std::move(h), std::move(f), show_pn);
    ++local_rev_;
    return true;
  }

  TextInputKeyResult HandleTextKey(const KeyEvent& event) override {
    if (!IsAttached() || event.type != KeyEventType::Down || !layout_.valid || layout_.slots.empty()) {
      return TextInputKeyResult::Unhandled;
    }
    if (shared_->callbacks.on_dismiss_selection_toolbar) {
      shared_->callbacks.on_dismiss_selection_toolbar();
    }
    if (hf_mode_ != HeaderFooterEditMode::None) {
      if (event.key == Key::Escape || event.key == Key::Enter) {
        SetHeaderFooterMode(HeaderFooterEditMode::None);
        return TextInputKeyResult::Handled;
      }
      if (event.key == Key::Backspace || event.key == Key::Delete) {
        EditHeaderFooterText({}, true);
        return TextInputKeyResult::Handled;
      }
      return TextInputKeyResult::Handled;
    }
    if (composition_) {
      const bool shortcut = (event.modifiers.control || event.modifiers.meta) && !event.modifiers.alt;
      if (event.key == Key::Escape || (shortcut && (event.key == Key::Z || event.key == Key::Y))) {
        CancelComposition();
        return TextInputKeyResult::Handled;
      }
      if (event.key == Key::Enter) {
        FinishPendingInput();
        return TextInputKeyResult::Handled;
      }
      if (!shortcut) return TextInputKeyResult::Unhandled;
      FinishPendingInput();
    }
    // Delete/Backspace removes a selected equation or visual object (Image / Chart / Video)
    if ((event.key == Key::Delete || event.key == Key::Backspace) && shared_->options.editable) {
      if (shared_->selected_equation.has_value()) {
        const auto [eq_blk, eq_idx] = *shared_->selected_equation;
        shared_->selected_equation.reset();
        if (shared_->controller.Word().DeleteEquation(eq_blk, eq_idx)) {
          has_doc_selection_ = false;
          ++content_bump_;
          return TextInputKeyResult::Handled;
        }
      }
      auto doc = ControllerAccess::SharedDoc(shared_->controller);
      const std::size_t sb = shared_->controller.Word().SelectedBlockIndex();
      if (doc && doc->AsWord() && sb < doc->AsWord()->blocks.size()) {
        const BlockKind bk = doc->AsWord()->blocks[sb].kind;
        if (bk == BlockKind::Image || bk == BlockKind::Chart || bk == BlockKind::Video ||
            bk == BlockKind::Toc || bk == BlockKind::PageBreak || bk == BlockKind::ColumnBreak ||
            bk == BlockKind::SectionBreak || bk == BlockKind::Shape || bk == BlockKind::ContentControl ||
            bk == BlockKind::HorizontalRule) {
          shared_->controller.Word().DeleteSelectedBlock();
          has_doc_selection_ = false;
          ++content_bump_;
          return TextInputKeyResult::Handled;
        }
      }
    }
    const KeyModifiers mods = event.modifiers;
    const bool ctrl = (mods.control || mods.meta) && !mods.alt;

    if (ctrl) {
      if (event.key == Key::A) {
        SelectAllDocument();
        return TextInputKeyResult::Handled;
      }
      if (event.key == Key::B && shared_->options.editable) {
        shared_->controller.Word().ToggleBold();
        return TextInputKeyResult::Handled;
      }
      if (event.key == Key::I && shared_->options.editable) {
        shared_->controller.Word().ToggleItalic();
        return TextInputKeyResult::Handled;
      }
      if (event.key == Key::U && shared_->options.editable) {
        shared_->controller.Word().ToggleUnderline();
        return TextInputKeyResult::Handled;
      }
      if (event.key == Key::Z && shared_->options.editable) {
        if (mods.shift) shared_->controller.Redo();
        else shared_->controller.Undo();
        return TextInputKeyResult::Handled;
      }
      if (event.key == Key::Y && shared_->options.editable) {
        shared_->controller.Redo();
        return TextInputKeyResult::Handled;
      }
    }

    const TextSelection sel = CurrentDocSelection();
    switch (event.key) {
      case Key::ArrowLeft: {
        shared_->selected_equation.reset();
        preferred_x_.reset();
        TextOffset next = sel.active;
        if (!mods.shift && !sel.IsCollapsed()) {
          next = sel.Range().start;
        } else {
          next = ctrl ? PrevWordOffset(sel.active) : PrevCaretOffset(sel.active);
        }
        SetDocSelection(TextSelection{mods.shift ? sel.anchor : next, next, TextAffinity::Downstream});
        return TextInputKeyResult::Handled;
      }
      case Key::ArrowRight: {
        shared_->selected_equation.reset();
        preferred_x_.reset();
        TextOffset next = sel.active;
        if (!mods.shift && !sel.IsCollapsed()) {
          next = sel.Range().end;
        } else {
          next = ctrl ? NextWordOffset(sel.active) : NextCaretOffset(sel.active);
        }
        SetDocSelection(TextSelection{mods.shift ? sel.anchor : next, next, TextAffinity::Upstream});
        return TextInputKeyResult::Handled;
      }
      case Key::ArrowUp:
      case Key::ArrowDown: {
        shared_->selected_equation.reset();
        const bool down = (event.key == Key::ArrowDown);
        const TextPosition next = MoveVertical({sel.active, sel.affinity}, down);
        SetDocSelection(TextSelection{mods.shift ? sel.anchor : next.offset, next.offset, next.affinity});
        return TextInputKeyResult::Handled;
      }
      case Key::Home:
      case Key::End: {
        shared_->selected_equation.reset();
        preferred_x_.reset();
        const bool is_end = (event.key == Key::End);
        TextPosition next{};
        if (ctrl) {
          next = {is_end ? layout_.total_length : 0, is_end ? TextAffinity::Upstream : TextAffinity::Downstream};
        } else {
          const std::size_t si = layout_.SlotIndexForDocOffset(sel.active);
          const auto& sl = layout_.slots[si];
          if (sl.layout && !sl.layout->Lines().empty()) {
            const auto lines = sl.layout->Lines();
            const TextOffset local = std::clamp<TextOffset>(sel.active - sl.doc_start, 0, sl.Length());
            const std::size_t li = std::min(sl.layout->LineIndex({local, sel.affinity}), lines.size() - 1);
            const TextRange lr = lines[li].range;
            next = {sl.doc_start + (is_end ? lr.end : lr.start),
                    is_end ? TextAffinity::Upstream : TextAffinity::Downstream};
          } else {
            next = {is_end ? sl.doc_end : sl.doc_start, TextAffinity::Downstream};
          }
        }
        SetDocSelection(TextSelection{mods.shift ? sel.anchor : next.offset, next.offset, next.affinity});
        return TextInputKeyResult::Handled;
      }
      case Key::Tab: {
        if (!shared_->options.editable) return TextInputKeyResult::Unhandled;
        shared_->selected_equation.reset();
        const std::size_t si = layout_.SlotIndexForDocOffset(sel.active);
        if (si < layout_.slots.size() && layout_.slots[si].is_table_cell) {
          const auto& cur_sl = layout_.slots[si];
          if (mods.shift) {
            if (si > 0 && layout_.slots[si - 1].is_table_cell &&
                layout_.slots[si - 1].block_index == cur_sl.block_index) {
              const auto& psl = layout_.slots[si - 1];
              SetDocSelection(TextSelection{psl.doc_start, psl.doc_end, TextAffinity::Downstream});
            }
          } else {
            if (si + 1 < layout_.slots.size() && layout_.slots[si + 1].is_table_cell &&
                layout_.slots[si + 1].block_index == cur_sl.block_index) {
              const auto& nsl = layout_.slots[si + 1];
              SetDocSelection(TextSelection{nsl.doc_start, nsl.doc_end, TextAffinity::Downstream});
            } else {
              shared_->controller.Word().InsertTableRow(cur_sl.block_index, cur_sl.row, true);
              shared_->controller.Word().SelectTableCell(cur_sl.block_index, cur_sl.row + 1, 0);
              has_doc_selection_ = false;
              ++content_bump_;
            }
          }
          return TextInputKeyResult::Handled;
        }
        const bool at_para_start = (si < layout_.slots.size() && sel.IsCollapsed() &&
                                    sel.active == layout_.slots[si].doc_start);
        if (at_para_start && shared_->controller.Word().AdjustListLevel(mods.shift ? -1 : 1)) {
          return TextInputKeyResult::Handled;
        }
        if (mods.shift) {
          shared_->controller.Word().AdjustIndent(-24.0);
          return TextInputKeyResult::Handled;
        }
        ReplaceDocRange(sel.Range(), "\t");
        return TextInputKeyResult::Handled;
      }
      case Key::Enter: {
        if (!shared_->options.editable) return TextInputKeyResult::Unhandled;
        shared_->selected_equation.reset();
        preferred_x_.reset();
        const std::size_t si = layout_.SlotIndexForDocOffset(sel.active);
        if (si < layout_.slots.size() && (layout_.slots[si].is_table_cell || layout_.slots[si].is_textbox)) {
          ReplaceDocRange(sel.Range(), "\n");
          return TextInputKeyResult::Handled;
        }
        if (!sel.IsCollapsed()) {
          ReplaceDocRange(sel.Range(), "");
        }
        const WordSelection ws = shared_->controller.Word().Selection();
        shared_->controller.Word().SplitParagraphAt(ws.focus_block, ws.focus_utf16);
        has_doc_selection_ = false;
        ++content_bump_;
        return TextInputKeyResult::Handled;
      }
      case Key::Backspace: {
        if (!shared_->options.editable) return TextInputKeyResult::Unhandled;
        preferred_x_.reset();
        if (!sel.IsCollapsed()) {
          ReplaceDocRange(sel.Range(), "");
          return TextInputKeyResult::Handled;
        }
        const std::size_t si = layout_.SlotIndexForDocOffset(sel.active);
        const auto& sl = layout_.slots[si];
        if (!sl.is_table_cell && !sl.is_textbox && sel.active == sl.doc_start) {
          if (sl.block_index > 0) {
            if (shared_->controller.Word().MergeParagraphWithPrevious(sl.block_index).has_value()) {
              has_doc_selection_ = false;
              ++content_bump_;
            }
          }
          return TextInputKeyResult::Handled;
        }
        if (sel.active > sl.doc_start) {
          const TextOffset prev = PrevCaretOffset(sel.active);
          ReplaceDocRange(TextRange{prev, sel.active}, "");
        }
        return TextInputKeyResult::Handled;
      }
      case Key::Delete: {
        if (!shared_->options.editable) return TextInputKeyResult::Unhandled;
        preferred_x_.reset();
        if (!sel.IsCollapsed()) {
          ReplaceDocRange(sel.Range(), "");
          return TextInputKeyResult::Handled;
        }
        const std::size_t si = layout_.SlotIndexForDocOffset(sel.active);
        const auto& sl = layout_.slots[si];
        if (!sl.is_table_cell && !sl.is_textbox && sel.active == sl.doc_end) {
          if (si + 1 < layout_.slots.size() && !layout_.slots[si + 1].is_table_cell &&
              !layout_.slots[si + 1].is_textbox &&
              layout_.slots[si + 1].block_index == sl.block_index + 1) {
            if (shared_->controller.Word().MergeParagraphWithPrevious(sl.block_index + 1).has_value()) {
              has_doc_selection_ = false;
              ++content_bump_;
            }
          }
          return TextInputKeyResult::Handled;
        }
        if (sel.active < sl.doc_end) {
          const TextOffset next = NextCaretOffset(sel.active);
          ReplaceDocRange(TextRange{sel.active, next}, "");
        }
        return TextInputKeyResult::Handled;
      }
      default:
        break;
    }
    return TextInputKeyResult::Unhandled;
  }

  // TextSelectionClient overrides
  TextEditingActionStatus GetTextEditingActionStatus(TextEditingAction action, const Clipboard& cb) const override {
    const TextSelection sel = CurrentDocSelection();
    switch (action) {
      case TextEditingAction::SelectAll:
        return layout_.total_length > 0 ? TextEditingActionStatus::Handle : TextEditingActionStatus::Disabled;
      case TextEditingAction::Copy:
        return !sel.IsCollapsed() ? TextEditingActionStatus::Handle : TextEditingActionStatus::Disabled;
      case TextEditingAction::Cut:
        return (shared_->options.editable && !sel.IsCollapsed()) ? TextEditingActionStatus::Handle
                                                                 : TextEditingActionStatus::Disabled;
      case TextEditingAction::Paste:
        return (shared_->options.editable && cb.SupportsSynchronousText()) ? TextEditingActionStatus::Handle
                                                                           : TextEditingActionStatus::Disabled;
    }
    return TextEditingActionStatus::UseDefault;
  }

  void PerformTextEditingAction(TextEditingAction action, const Clipboard& cb) override {
    FinishPendingInput();
    if (!IsAttached()) return;
    const TextSelection sel = CurrentDocSelection();
    switch (action) {
      case TextEditingAction::SelectAll:
        SelectAllDocument();
        break;
      case TextEditingAction::Copy:
        if (!sel.IsCollapsed()) {
          WriteSelectionToClipboard(cb, false);
        }
        break;
      case TextEditingAction::Cut:
        if (shared_->options.editable && !sel.IsCollapsed()) {
          WriteSelectionToClipboard(cb, true);
        }
        break;
      case TextEditingAction::Paste:
        if (shared_->options.editable && cb.SupportsSynchronousText()) {
          if (auto txt = cb.ReadText(); txt && !txt->empty()) {
            if (shared_->controller.PasteRichAtSelection(*txt, false)) {
              has_doc_selection_ = false;
              ++content_bump_;
            } else {
              ReplaceDocRange(sel.Range(), *txt);
            }
          }
        }
        break;
    }
  }

  bool ClearSelection() override {
    FinishPendingInput();
    if (!IsAttached()) return false;
    const TextSelection sel = CurrentDocSelection();
    if (sel.IsCollapsed()) return false;
    SetDocSelection(TextSelection{sel.active, sel.active, sel.affinity}, false);
    return true;
  }

  bool SelectWord(Point position) override {
    FinishPendingInput();
    if (!IsAttached() || !layout_.valid || layout_.slots.empty()) return false;
    const TextPosition hit = layout_.HitTest(NodeToDoc(position));
    const TextRange wr = WordRangeAt(hit.offset);
    SetDocSelection(TextSelection{wr.start, wr.end, TextAffinity::Downstream});
    return true;
  }

  bool ExtendSelection(Point position, bool start_handle) override {
    FinishPendingInput();
    if (!IsAttached() || !layout_.valid || layout_.slots.empty()) return false;
    const TextSelection cur = CurrentDocSelection();
    const TextRange ordered = cur.Range();
    const TextPosition hit = layout_.HitTest(NodeToDoc(position));
    if (start_handle) {
      const TextOffset ns = std::min(hit.offset, ordered.end);
      SetDocSelection(TextSelection{ordered.end, ns, hit.affinity});
    } else {
      const TextOffset ne = std::max(hit.offset, ordered.start);
      SetDocSelection(TextSelection{ordered.start, ne, hit.affinity});
    }
    return true;
  }

  std::optional<TextSelectionGeometry> QuerySelectionGeometry() const override {
    if (!IsAttached() || !layout_.valid || layout_.slots.empty()) return std::nullopt;
    const TextSelection sel = CurrentDocSelection();
    if (sel.IsCollapsed()) return std::nullopt;
    const TextRange r = sel.Range();
    TextSelectionGeometry geom;
    geom.start = DocToNode(layout_.CaretRect({r.start, TextAffinity::Downstream}));
    geom.end = DocToNode(layout_.CaretRect({r.end, TextAffinity::Upstream}));
    const auto rects = layout_.RangeRects(r);
    if (!rects.empty()) geom.toolbar_anchor = DocToNode(rects.front());
    return geom;
  }

  Color SelectionHandleColor() const noexcept override { return Color::Rgb(43, 87, 154); }

private:
  TextSelection ComputeSelectionFromController(const WordSelection& ws, std::size_t sb,
                                               std::pair<std::size_t, std::size_t> tc) const {
    if (!layout_.valid || layout_.slots.empty()) return TextSelection{0, 0};
    auto resolve_block_offset = [&](std::size_t blk, std::size_t u16, bool prefer_end) -> std::optional<TextOffset> {
      if (auto ps = layout_.FindParagraphSlot(blk)) {
        const auto& sl = layout_.slots[*ps];
        return sl.doc_start + std::clamp<TextOffset>(static_cast<TextOffset>(u16), 0, sl.Length());
      }
      if (!prefer_end) {
        if (auto cs = layout_.FindTableCellSlot(blk, tc.first, tc.second)) {
          const auto& sl = layout_.slots[*cs];
          return sl.doc_start + std::clamp<TextOffset>(static_cast<TextOffset>(u16), 0, sl.Length());
        }
      }
      std::optional<std::size_t> first_cell, last_cell;
      for (std::size_t i = 0; i < layout_.slots.size(); ++i) {
        if (layout_.slots[i].is_table_cell && layout_.slots[i].block_index == blk) {
          if (!first_cell) first_cell = i;
          last_cell = i;
        }
      }
      if (first_cell && last_cell) {
        return prefer_end ? layout_.slots[*last_cell].doc_end : layout_.slots[*first_cell].doc_start;
      }
      return std::nullopt;
    };

    if (ws.in_table_cell) {
      const auto a_slot = layout_.FindTableCellSlot(ws.anchor_block, ws.anchor_row, ws.anchor_col);
      const auto f_slot = layout_.FindTableCellSlot(ws.focus_block, ws.focus_row, ws.focus_col);
      if (a_slot && f_slot) {
        const auto& as = layout_.slots[*a_slot];
        const auto& fs = layout_.slots[*f_slot];
        const TextOffset a_off = as.doc_start +
                                 std::clamp<TextOffset>(static_cast<TextOffset>(ws.anchor_utf16), 0, as.Length());
        const TextOffset f_off = fs.doc_start +
                                 std::clamp<TextOffset>(static_cast<TextOffset>(ws.focus_utf16), 0, fs.Length());
        return TextSelection{a_off, f_off, affinity_};
      }
    }

    if (!ws.HasRange()) {
      if (auto cs = layout_.FindTableCellSlot(sb, tc.first, tc.second)) {
        const auto& sl = layout_.slots[*cs];
        const TextOffset off = sl.doc_start +
                               std::clamp<TextOffset>(static_cast<TextOffset>(ws.focus_utf16), 0, sl.Length());
        return TextSelection{off, off, affinity_};
      }
    }

    const bool forward = (ws.anchor_block < ws.focus_block) ||
                         (ws.anchor_block == ws.focus_block && ws.anchor_utf16 <= ws.focus_utf16);
    const auto a_off = resolve_block_offset(ws.anchor_block, ws.anchor_utf16, !forward);
    const auto f_off = resolve_block_offset(ws.focus_block, ws.focus_utf16, forward);
    if (a_off && f_off) {
      return TextSelection{*a_off, *f_off, affinity_};
    }
    if (auto fallback = layout_.FindParagraphSlot(sb)) {
      const auto& sl = layout_.slots[*fallback];
      return TextSelection{sl.doc_start, sl.doc_start, affinity_};
    }
    return TextSelection{0, 0, affinity_};
  }

  void SelectAllDocument() {
    if (!layout_.valid || layout_.slots.empty()) return;
    SetDocSelection(TextSelection{0, layout_.total_length, TextAffinity::Upstream}, false);
  }

  void WriteSelectionToClipboard(const Clipboard& cb, bool cut) {
    const TextSelection sel = CurrentDocSelection();
    if (sel.IsCollapsed()) return;
    // Populate internal rich-text clipboard via controller while syncing full slice to system clipboard
    (void)shared_->controller.CopySelectionText();
    const std::string text = ExtractDocSlice(sel.Range());
    if (!text.empty() && cb.SupportsSynchronousText()) {
      (void)cb.WriteText(text);
    }
    if (cut) {
      ReplaceDocRange(sel.Range(), "");
    }
  }

  std::string ExtractDocSlice(TextRange range) const {
    if (!layout_.valid || range.start >= range.end) return {};
    std::string out;
    for (std::size_t i = 0; i < layout_.slots.size(); ++i) {
      const auto& sl = layout_.slots[i];
      if (range.end <= sl.doc_start) break;
      if (range.start > sl.doc_end) continue;
      const TextOffset ls = std::max<TextOffset>(0, range.start - sl.doc_start);
      const TextOffset le = std::min<TextOffset>(sl.Length(), range.end - sl.doc_start);
      if (le > ls) {
        const std::size_t b0 = Utf16OffsetToUtf8Byte(sl.plain_text, static_cast<std::size_t>(ls));
        const std::size_t b1 = Utf16OffsetToUtf8Byte(sl.plain_text, static_cast<std::size_t>(le));
        out.append(sl.plain_text, b0, b1 - b0);
      }
      if (i + 1 < layout_.slots.size() && range.end > sl.doc_end) {
        const auto& nxt = layout_.slots[i + 1];
        const bool same_row = sl.is_table_cell && nxt.is_table_cell &&
                              sl.block_index == nxt.block_index && sl.row == nxt.row;
        out.push_back(same_row ? '\t' : '\n');
      }
    }
    return out;
  }

  std::optional<WordEditTarget> ResolveTarget(TextRange range) const {
    const auto& first = layout_.slots[layout_.SlotIndexForDocOffset(range.start)];
    const auto& last = layout_.slots[layout_.SlotIndexForDocOffset(range.end)];
    const auto* doc = shared_->controller.Document();
    if (!doc || !doc->AsWord()) return std::nullopt;
    const auto& blocks = doc->AsWord()->blocks;
    if (last.block_index >= blocks.size()) return std::nullopt;
    if (first.is_table_cell || first.is_textbox) {
      if (&first != &last) return std::nullopt;
      if (first.is_table_cell) {
        const auto& rows = blocks[first.block_index].table.rows;
        if (first.row >= rows.size() || first.col >= rows[first.row].cells.size()) return std::nullopt;
      }
    } else {
      for (auto i = first.block_index; i <= last.block_index; ++i) {
        if (blocks[i].kind != BlockKind::Paragraph) return std::nullopt;
      }
    }
    return WordEditTarget{
        {first.block_index, static_cast<std::size_t>(range.start - first.doc_start)},
        {last.block_index, static_cast<std::size_t>(range.end - last.doc_start)}, first.row, first.col};
  }

  bool ReplaceDocRange(TextRange range, std::string_view text) {
    if (!layout_.valid || !layout_.ValidRange(range)) return false;
    if (const auto target = ResolveTarget(range)) {
      if (!target->Replace(shared_->controller, text)) return false;
    } else {
      // Structural separators are not editable characters. Process each affected slot from the end so
      // inserting paragraph breaks in the first slot cannot invalidate addresses in the remaining slots.
      const auto first = layout_.SlotIndexForDocOffset(range.start);
      const auto last = layout_.SlotIndexForDocOffset(range.end);
      if (first == last || !shared_->controller.RunTransaction([&] {
            for (auto i = last + 1; i > first;) {
              const auto& slot = layout_.slots[--i];
              const auto part = ResolveTarget({std::max(range.start, slot.doc_start), std::min(range.end, slot.doc_end)});
              if (!part || !part->Replace(shared_->controller, i == first ? text : std::string_view{})) return false;
            }
            return true;
          })) return false;
    }
    const auto end = range.start + static_cast<TextOffset>(WordReplacementUtf16Length(text));
    doc_selection_ = {end, end};
    has_doc_selection_ = true;
    affinity_ = doc_selection_.affinity;
    RecordControllerSelection();
    ++content_bump_;
    return true;
  }

  void RecordControllerSelection() {
    synced_doc_rev_ = ControllerAccess::DocRevision(shared_->controller);
    synced_ui_rev_ = ControllerAccess::UiRevision(shared_->controller);
    synced_ctrl_word_sel_ = shared_->controller.Word().Selection();
    synced_sel_block_ = shared_->controller.Word().SelectedBlockIndex();
    synced_table_cell_ = shared_->controller.Word().SelectedTableCell();
  }

  void ReflowInput() {
    const auto* doc = shared_->controller.Document();
    if (!doc || !doc->AsWord()) return;
    RebuildLayout(*input_measurer_, *doc, layout_.canvas_width, layout_.zoom, layout_.page_mode);
  }

  bool DeleteSurrounding(const TextInputCommand& cmd) {
    if (cmd.delete_before < 0 || cmd.delete_after < 0) return false;
    if (cmd.delete_unit != TextInputUnit::Utf16CodeUnit && cmd.delete_unit != TextInputUnit::UnicodeCodePoint) return false;
    auto sel = CurrentDocSelection();
    const auto range = sel.Range();
    auto first = range.start;
    auto last = range.end;
    if (cmd.delete_unit == TextInputUnit::Utf16CodeUnit) {
      first -= std::min(first, cmd.delete_before);
      last += std::min(layout_.total_length - last, cmd.delete_after);
      if (!layout_.ValidRange({first, last})) return false;
    } else {
      first = layout_.MoveCodePoints(first, cmd.delete_before, false);
      last = layout_.MoveCodePoints(last, cmd.delete_after, true);
    }
    if (first == range.start && last == range.end) return true;
    if (composition_) {
      if (first < composition_->current.start || last > composition_->current.end) return false;
      composition_->Replace({range.end, last}, {});
      composition_->Replace({first, range.start}, {});
      sel.anchor -= range.start - first;
      sel.active -= range.start - first;
      composition_->selection = sel;
      ++content_bump_;
      ReflowInput();
      return true;
    }
    if (!ResolveTarget({first, range.start}) || !ResolveTarget({range.end, last})) return false;
    // Delete from the right so the left endpoint and selected runs stay intact.
    if (last > range.end && !ReplaceDocRange({range.end, last}, {})) return false;
    if (first < range.start && !ReplaceDocRange({first, range.start}, {})) return false;
    sel.anchor -= range.start - first;
    sel.active -= range.start - first;
    ReflowInput();
    SetDocSelection(sel, false);
    return true;
  }

  bool StartComposition(TextRange target) {
    const auto address = ResolveTarget(target);
    if (!address) return false;
    const auto selection = CurrentDocSelection();
    composition_ = WordComposition{
        .owner = shared_->controller,
        .document = ControllerAccess::SharedDoc(shared_->controller),
        .confirmed_selection = shared_->controller.Word().Selection(),
        .target = *address,
        .current = target,
        .selection = selection,
        .pending = selection.IsCollapsed() && selection.active == target.start
                       ? shared_->controller.Word().PendingTypingStyle() : std::nullopt,
        .text = ExtractDocSlice(target),
    };
    ++local_rev_;
    return true;
  }

  bool CommitComposition(std::string_view text, bool finish) {
    const auto& preview = *composition_;
    if (finish) text = preview.text;
    if (!preview.IsCurrent()) return false;
    if ((!finish || preview.updated) && !preview.target.Replace(preview.owner, text)) return false;
    const auto selection = preview.selection;
    const auto end = preview.current.start + static_cast<TextOffset>(WordReplacementUtf16Length(text));
    composition_.reset();
    ++content_bump_;
    ReflowInput();
    SetDocSelection(finish ? selection : TextSelection{end, end}, false);
    return true;
  }

  static bool ValidInputText(std::string_view text) {
    for (std::size_t i = 0; i < text.size();) {
      const auto lead = static_cast<unsigned char>(text[i]);
      if (lead < 0x80) {
        ++i;
        continue;
      }
      if (lead < 0xC2 || lead > 0xF4) return false;
      const auto width = Utf8CharLen(lead);
      if (text.size() - i < width) return false;
      const auto second = static_cast<unsigned char>(text[i + 1]);
      // Reject overlong encodings, UTF-16 surrogates and values past U+10FFFF.
      if ((lead == 0xE0 && second < 0xA0) || (lead == 0xED && second >= 0xA0) ||
          (lead == 0xF0 && second < 0x90) || (lead == 0xF4 && second >= 0x90)) return false;
      for (std::size_t j = 1; j < width; ++j) {
        if ((text[i + j] & 0xC0) != 0x80) return false;
      }
      i += width;
    }
    return true;
  }

  bool ApplyOneCommand(const TextInputCommand& cmd) {
    using Kind = TextInputCommandKind;
    if (!layout_.valid || layout_.slots.empty()) return false;
    const bool update = cmd.kind == Kind::UpdateComposition;
    const bool commit = cmd.kind == Kind::CommitText;
    if (!cmd.text.empty() && ((!update && !commit) || !ValidInputText(cmd.text))) return false;
    if (cmd.coordinate_space != TextInputCoordinateSpace::Text &&
        cmd.coordinate_space != TextInputCoordinateSpace::Composition) return false;
    if (cmd.selection_after && cmd.selection_after->affinity != TextAffinity::Upstream &&
        cmd.selection_after->affinity != TextAffinity::Downstream) return false;
    if (cmd.kind != Kind::DeleteSurrounding && (cmd.delete_before || cmd.delete_after ||
                                               cmd.delete_unit != TextInputUnit::Utf16CodeUnit)) return false;
    if (cmd.target && !update && !commit && cmd.kind != Kind::BeginComposition) return false;
    if (cmd.selection_after && !update && !commit && cmd.kind != Kind::SetSelection) return false;
    if (hf_mode_ != HeaderFooterEditMode::None) {
      if (commit) return EditHeaderFooterText(cmd.text, false);
      return cmd.kind == Kind::CancelComposition || cmd.kind == Kind::FinishComposition;
    }

    auto target = cmd.target.value_or(composition_ ? composition_->current : CurrentDocSelection().Range());
    if (cmd.coordinate_space == TextInputCoordinateSpace::Composition) {
      if (!update || !composition_ || !cmd.target || target.start < 0 || target.start > target.end ||
          target.end > composition_->current.end - composition_->current.start) return false;
      target.start += composition_->current.start;
      target.end += composition_->current.start;
    } else if (composition_ && cmd.target) {
      return false;
    }
    if (!layout_.ValidRange(target)) return false;
    switch (cmd.kind) {
      case Kind::SetSelection:
        if (!cmd.selection_after) return false;
        break;
      case Kind::BeginComposition:
        return cmd.target && !composition_ && StartComposition(target);
      case Kind::UpdateComposition: {
        if (!composition_ && !StartComposition(target)) return false;
        std::string normalized;
        std::string_view text = cmd.text;
        if (text.find('\r') != std::string_view::npos) {
          const auto lines = SplitWordLines(text);
          for (std::size_t i = 0; i < lines.size(); ++i) {
            if (i) normalized += '\n';
            normalized += lines[i];
          }
          text = normalized;
        }
        composition_->Replace(target, text);
        const auto end = composition_->current.end;
        composition_->selection = {end, end};
        ++content_bump_;
        ReflowInput();
        break;
      }
      case Kind::FinishComposition:
        return !composition_ || CommitComposition({}, true);
      case Kind::CommitText:
        if (composition_) {
          if (!CommitComposition(cmd.text, false)) return false;
        } else if (target.start != target.end || !cmd.text.empty()) {
          if (!ReplaceDocRange(target, cmd.text)) return false;
          ReflowInput();
        }
        break;
      case Kind::CancelComposition:
        CancelComposition();
        return true;
      case Kind::DeleteSurrounding:
        return DeleteSurrounding(cmd);
      default:
        return false;
    }
    if (cmd.selection_after) {
      if (!layout_.ValidRange(cmd.selection_after->Range())) return false;
      if (composition_) {
        composition_->selection = *cmd.selection_after;
        ++local_rev_;
      } else {
        SetDocSelection(*cmd.selection_after, false);
      }
    }
    return true;
  }

  TextOffset PrevCaretOffset(TextOffset offset) const {
    if (offset <= 0 || layout_.slots.empty()) return 0;
    const std::size_t si = layout_.SlotIndexForDocOffset(offset);
    const auto& sl = layout_.slots[si];
    if (offset == sl.doc_start) {
      return (si > 0) ? layout_.slots[si - 1].doc_end : 0;
    }
    if (!sl.layout) return offset - 1;
    return sl.doc_start + sl.layout->PreviousCaretOffset(offset - sl.doc_start);
  }

  TextOffset NextCaretOffset(TextOffset offset) const {
    if (offset >= layout_.total_length || layout_.slots.empty()) return layout_.total_length;
    const std::size_t si = layout_.SlotIndexForDocOffset(offset);
    const auto& sl = layout_.slots[si];
    if (offset == sl.doc_end) {
      return (si + 1 < layout_.slots.size()) ? layout_.slots[si + 1].doc_start : layout_.total_length;
    }
    if (!sl.layout) return offset + 1;
    return sl.doc_start + sl.layout->NextCaretOffset(offset - sl.doc_start);
  }

  static bool IsWordChar(unsigned char c) noexcept {
    return (c >= '0' && c <= '9') || (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || c == '_';
  }

  TextRange WordRangeAt(TextOffset offset) const {
    if (layout_.slots.empty()) return {0, 0};
    const std::size_t si = layout_.SlotIndexForDocOffset(offset);
    const auto& sl = layout_.slots[si];
    if (sl.Length() == 0 || !sl.layout) return {sl.doc_start, sl.doc_start};
    const TextOffset local = std::clamp<TextOffset>(offset - sl.doc_start, 0, sl.Length());
    TextOffset s = (local == sl.Length()) ? sl.layout->PreviousCaretOffset(local) : local;
    TextOffset e = sl.layout->NextCaretOffset(s);
    const std::size_t b0 = Utf16OffsetToUtf8Byte(sl.plain_text, static_cast<std::size_t>(s));
    if (b0 < sl.plain_text.size() && IsWordChar(static_cast<unsigned char>(sl.plain_text[b0]))) {
      while (s > 0) {
        const TextOffset p = sl.layout->PreviousCaretOffset(s);
        if (p >= s) break;
        const std::size_t bp = Utf16OffsetToUtf8Byte(sl.plain_text, static_cast<std::size_t>(p));
        if (bp >= sl.plain_text.size() || !IsWordChar(static_cast<unsigned char>(sl.plain_text[bp]))) break;
        s = p;
      }
      while (e < sl.Length()) {
        const std::size_t be = Utf16OffsetToUtf8Byte(sl.plain_text, static_cast<std::size_t>(e));
        if (be >= sl.plain_text.size() || !IsWordChar(static_cast<unsigned char>(sl.plain_text[be]))) break;
        const TextOffset nxt = sl.layout->NextCaretOffset(e);
        if (nxt <= e) break;
        e = nxt;
      }
    }
    return {sl.doc_start + s, sl.doc_start + e};
  }

  TextOffset PrevWordOffset(TextOffset offset) const {
    TextOffset p = PrevCaretOffset(offset);
    const TextRange wr = WordRangeAt(p);
    return wr.start;
  }

  TextOffset NextWordOffset(TextOffset offset) const {
    TextOffset n = NextCaretOffset(offset);
    const TextRange wr = WordRangeAt(n);
    return wr.end;
  }

  TextPosition MoveVertical(TextPosition pos, bool down) {
    if (layout_.slots.empty()) return pos;
    const Rect cur_caret = layout_.CaretRect(pos);
    preferred_x_ = preferred_x_.value_or(cur_caret.x);
    const std::size_t si = layout_.SlotIndexForDocOffset(pos.offset);
    const auto& sl = layout_.slots[si];
    if (sl.layout && !sl.layout->Lines().empty()) {
      const auto lines = sl.layout->Lines();
      const TextOffset local = std::clamp<TextOffset>(pos.offset - sl.doc_start, 0, sl.Length());
      const std::size_t li = std::min(sl.layout->LineIndex({local, pos.affinity}), lines.size() - 1);
      if (down && li + 1 < lines.size()) {
        const Rect& nb = lines[li + 1].bounds;
        const TextPosition hit = sl.layout->HitTest({*preferred_x_ - sl.FragmentAt(nb.y).text_origin.x, nb.y + nb.height * 0.5F});
        return {sl.doc_start + hit.offset, hit.affinity};
      }
      if (!down && li > 0) {
        const Rect& pb = lines[li - 1].bounds;
        const TextPosition hit = sl.layout->HitTest({*preferred_x_ - sl.FragmentAt(pb.y).text_origin.x, pb.y + pb.height * 0.5F});
        return {sl.doc_start + hit.offset, hit.affinity};
      }
    }
    // Cross to previous/next slot
    if (down && si + 1 < layout_.slots.size()) {
      const auto& nsl = layout_.slots[si + 1];
      if (nsl.layout && !nsl.layout->Lines().empty()) {
        const Rect& nb = nsl.layout->Lines().front().bounds;
        const TextPosition hit = nsl.layout->HitTest({*preferred_x_ - nsl.FragmentAt(nb.y).text_origin.x, nb.y + nb.height * 0.5F});
        return {nsl.doc_start + hit.offset, hit.affinity};
      }
      return {nsl.doc_start, TextAffinity::Downstream};
    }
    if (!down && si > 0) {
      const auto& psl = layout_.slots[si - 1];
      if (psl.layout && !psl.layout->Lines().empty()) {
        const Rect& pb = psl.layout->Lines().back().bounds;
        const TextPosition hit = psl.layout->HitTest({*preferred_x_ - psl.FragmentAt(pb.y).text_origin.x, pb.y + pb.height * 0.5F});
        return {psl.doc_start + hit.offset, hit.affinity};
      }
      return {psl.doc_end, TextAffinity::Upstream};
    }
    return pos;
  }

  std::shared_ptr<WordEditorState> shared_;
  ViewNode* node_ = nullptr;
  std::unique_ptr<TextMeasurer> input_measurer_;
  WordLayoutEngine layout_;
  Point viewport_origin_{};
  TextInputSessionId session_id_ = 0;
  mutable std::weak_ptr<const OfficeDocument> published_document_;
  mutable TextInputState published_;
  mutable std::uint64_t published_content_ = 0;
  mutable std::uint64_t published_ui_ = 0;
  std::uint64_t local_rev_ = 0;
  std::uint64_t geometry_rev_ = 0;
  std::uint64_t content_bump_ = 0;
  TextAffinity affinity_ = TextAffinity::Downstream;
  TextSelection doc_selection_{0, 0};
  bool has_doc_selection_ = false;
  std::uint64_t synced_doc_rev_ = 0;
  std::uint64_t synced_ui_rev_ = 0;
  WordSelection synced_ctrl_word_sel_{};
  std::size_t synced_sel_block_ = 0;
  std::pair<std::size_t, std::size_t> synced_table_cell_{0, 0};
  std::optional<WordComposition> composition_;
  std::optional<float> preferred_x_;
  HeaderFooterEditMode hf_mode_ = HeaderFooterEditMode::None;
};

void PaintChartInCanvas(PaintContext& p, const std::string& series_label, const OfficeChart& ch, Rect bounds, float zoom) {
  // Word / WPS native embedded chart: crisp square border, clean white plot canvas, centered neutral title
  p.DrawRect(bounds, Color::White());
  p.DrawBorder(bounds, Color::Rgb(217, 217, 217), StrokeStyle{.width = 0.85F});
  const float top_pad = ch.title.empty() ? (8.0F * zoom) : (30.0F * zoom);
  if (!ch.title.empty()) {
    p.DrawText({bounds.x + 12.0F, bounds.y + 8.0F, std::max(0.0F, bounds.width - 24.0F), 20.0F * zoom}, ch.title,
               TextStyle{Font::System(12.0F * zoom).WithWeight(FontWeight::SemiBold), Color::Rgb(89, 89, 89)},
               TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
  }
  const Rect plot{bounds.x + 10.0F, bounds.y + top_pad, std::max(20.0F, bounds.width - 20.0F),
                  std::max(20.0F, bounds.height - top_pad - 8.0F * zoom)};
  PaintOfficeChartPlot(p, series_label, ch, plot, zoom, Color::Rgb(43, 87, 154), Color::Rgb(38, 43, 52), Color::Rgb(89, 89, 89),
                       Color::Rgb(217, 217, 217));
}

struct WordPaintLabels {
  std::string header, header_first, header_even;
  std::string footer, footer_first, footer_even;
  std::string page_break, column_break, continuous, next_page;
  std::string toc, update, reviewer, resolved, series;
  bool operator==(const WordPaintLabels&) const = default;
};

struct WordRichSurfaceModifier;

class WordRichExtension final : public NodeExtension {
public:
  WordRichExtension(ViewNode& node, const WordRichSurfaceModifier& mod);
  ~WordRichExtension() override {
    if (client_) client_->Detach();
  }

  void Update(ViewNode& node, const WordRichSurfaceModifier& mod);

  std::shared_ptr<TextInputClient> GetTextInputClient() noexcept override { return client_; }

  TextSelectionClient* GetTextSelectionClient() noexcept override { return client_.get(); }

  PaintInvalidation PrepareGeometry(ViewNode& node, TextMeasurer& measurer) override {
    const Rect bounds = node.ContentBounds();
    if (bounds.width <= 0.0F) return PaintInvalidation::None;
    client_->AttachNode(node);
    client_->CheckCompositionOwner();
    client_->SetViewportOrigin({bounds.x, bounds.y});

    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsWord()) return PaintInvalidation::None;

    const std::uint64_t d_rev = ControllerAccess::DocRevision(shared_->controller);
    const std::uint64_t u_rev = ControllerAccess::UiRevision(shared_->controller);
    const std::uint64_t l_rev = client_->LocalRevision();
    const float raw_zoom = shared_->controller.Zoom();
    const bool page_mode = (shared_->controller.Word().LayoutMode() == WordLayoutMode::PageLayout);
    const WordPageViewMode pvm = shared_->controller.Word().PageView();
    const bool dual_page = page_mode && (pvm == WordPageViewMode::DualPage);
    float zoom = raw_zoom;
    const auto& sections = doc->AsWord()->sections;
    float paper_width = shared_->options.page_width;
    if (page_mode && pvm != WordPageViewMode::SinglePage && !sections.empty()) {
      const auto widest = std::ranges::max_element(sections, {}, &PageSetup::width_pt);
      paper_width = static_cast<float>(widest->width_pt) * WordPointScale(shared_->options);
    }
    if (page_mode && pvm == WordPageViewMode::FitWidth) {
      zoom = std::clamp((bounds.width - 52.0F) / std::max(300.0F, paper_width), 0.5F, 2.5F);
    } else if (dual_page) {
      zoom = std::min(raw_zoom, std::clamp((bounds.width - 68.0F) / std::max(600.0F, paper_width * 2.0F), 0.45F, 1.5F));
    }
    const bool show_tracked = shared_->controller.Word().ShowTrackedChanges();

    auto& layout = client_->Layout();
    const bool same_session = (observed_controller_.has_value() && *observed_controller_ == shared_->controller &&
                               observed_meta_rev_ == ControllerAccess::MetaRevision(shared_->controller));
    const bool view_relayout = layout.valid && same_session && layout.doc_rev == d_rev &&
                               (std::fabs(layout.zoom - zoom) > 0.001F ||
                                std::fabs(layout.point_scale - WordPointScale(shared_->options) * zoom) > 0.001F ||
                                layout.page_mode != page_mode ||
                                layout.dual_page_ != dual_page ||
                                std::fabs(layout.canvas_width - bounds.width) > 0.5F);
    const bool needs_layout = !layout.valid ||
                              !same_session ||
                              layout.doc_rev != d_rev ||
                              std::fabs(layout.canvas_width - bounds.width) > 0.5F ||
                              std::fabs(layout.zoom - zoom) > 0.001F ||
                              std::fabs(layout.point_scale - WordPointScale(shared_->options) * zoom) > 0.001F ||
                              layout.page_mode != page_mode ||
                              layout.dual_page_ != dual_page ||
                              observed_tracked_ != show_tracked;

    if (!same_session || (layout.valid && layout.doc_rev != d_rev)) {
      pending_zoom_scroll_.reset();
    }
    observed_controller_ = shared_->controller;
    observed_meta_rev_ = ControllerAccess::MetaRevision(shared_->controller);

    if (needs_layout) {
      enum class AnchorKind { None, SlotOffset, Visual, Equation, Table, Fraction };
      struct ViewportAnchor {
        AnchorKind kind = AnchorKind::None;
        TextOffset doc_offset = 0;
        std::size_t block_index = 0;
        std::size_t expr_index = 0;
        float frac_y = 0.0F;
        float old_zoom = 1.0F;
        float old_anchor_x = 0.0F;
        float old_paper_x = 0.0F;
        bool old_page_mode = false;
      };
      ViewportAnchor anchor;
      if (view_relayout && bounds.height > 1.0F && layout.total_height > 1.0F) {
        const float pre_sy = pending_zoom_scroll_ ? pending_zoom_scroll_->target_y : shared_->scroll.Metrics().offset;
        const float pre_sx = pending_zoom_scroll_ ? pending_zoom_scroll_->target_x : shared_->scroll_x.Metrics().offset;
        const float anchor_y = pre_sy + bounds.height * 0.5F;
        const float anchor_x = pre_sx + bounds.width * 0.5F;
        anchor.kind = AnchorKind::Fraction;
        anchor.frac_y = std::clamp(anchor_y / std::max(1.0F, layout.total_height), 0.0F, 1.0F);
        anchor.old_zoom = layout.zoom;
        anchor.old_anchor_x = anchor_x;
        anchor.old_page_mode = layout.page_mode;

        float best_page_dist = std::numeric_limits<float>::max();
        for (const auto& pg : layout.pages) {
          const float top = pg.paper_rect.y;
          const float bot = pg.paper_rect.y + pg.paper_rect.height;
          const float dist = (anchor_y < top) ? (top - anchor_y) : ((anchor_y > bot) ? (anchor_y - bot) : 0.0F);
          if (dist < best_page_dist) {
            best_page_dist = dist;
            anchor.old_paper_x = pg.paper_rect.x;
          }
        }

        float best_dist = std::numeric_limits<float>::max();
        auto dist_y = [anchor_y](const Rect& r) {
          const float top = r.y;
          const float bot = r.y + r.height;
          return (anchor_y < top) ? (top - anchor_y) : ((anchor_y > bot) ? (anchor_y - bot) : 0.0F);
        };
        for (const auto& sl : layout.slots) {
          sl.ForEachFragment([&](const WordFragment& frag) {
            const float d = dist_y(frag.box_rect);
            if (d < best_dist) {
              best_dist = d;
              anchor.kind = AnchorKind::SlotOffset;
              anchor.block_index = sl.block_index;
              if (sl.layout) {
                const float lx = std::max(0.0F, anchor_x - frag.text_origin.x);
                const float ly = std::clamp(anchor_y - frag.text_origin.y, 0.0F,
                                            std::max(0.0F, frag.box_rect.height));
                const TextPosition hit = sl.layout->HitTest({lx, ly});
                anchor.doc_offset = sl.doc_start + std::clamp(hit.offset, TextOffset{0}, sl.Length());
              } else {
                anchor.doc_offset = sl.doc_start;
              }
            }
          });
        }
        for (const auto& vis : layout.visuals) {
          const float d = dist_y(vis.bounds);
          if (d < best_dist) {
            best_dist = d;
            anchor.kind = AnchorKind::Visual;
            anchor.block_index = vis.block_index;
            anchor.frac_y = std::clamp((anchor_y - vis.bounds.y) / std::max(1.0F, vis.bounds.height), 0.0F, 1.0F);
          }
        }
        for (const auto& eq : layout.equations) {
          const float d = dist_y(eq.bounds);
          if (d < best_dist) {
            best_dist = d;
            anchor.kind = AnchorKind::Equation;
            anchor.block_index = eq.block_index;
            anchor.expr_index = eq.expr_index;
            anchor.frac_y = std::clamp((anchor_y - eq.bounds.y) / std::max(1.0F, eq.bounds.height), 0.0F, 1.0F);
          }
        }
        for (const auto& tbl : layout.tables) {
          const float d = dist_y(tbl.bounds);
          if (d < best_dist) {
            best_dist = d;
            anchor.kind = AnchorKind::Table;
            anchor.block_index = tbl.block_index;
            anchor.frac_y = std::clamp((anchor_y - tbl.bounds.y) / std::max(1.0F, tbl.bounds.height), 0.0F, 1.0F);
          }
        }
      }

      observed_tracked_ = show_tracked;
      layout.dual_page_ = dual_page;
      client_->RebuildLayout(measurer, *doc, bounds.width, zoom, page_mode);
      if (shared_->selected_equation.has_value()) {
        const bool still_exists = std::any_of(layout.equations.begin(), layout.equations.end(), [&](const LaidOutEquation& eq) {
          return eq.block_index == shared_->selected_equation->first &&
                 eq.expr_index == shared_->selected_equation->second;
        });
        if (!still_exists) shared_->selected_equation.reset();
      }
      if (hovered_equation_.has_value()) {
        const bool still_exists = std::any_of(layout.equations.begin(), layout.equations.end(), [&](const LaidOutEquation& eq) {
          return eq.block_index == hovered_equation_->first &&
                 eq.expr_index == hovered_equation_->second;
        });
        if (!still_exists) hovered_equation_.reset();
      }
      if (anchor.kind != AnchorKind::None && bounds.height > 1.0F) {
        std::optional<float> resolved_y;
        if (anchor.kind == AnchorKind::SlotOffset && !layout.slots.empty()) {
          const std::size_t si = layout.SlotIndexForDocOffset(anchor.doc_offset);
          if (si < layout.slots.size()) {
            const auto& sl = layout.slots[si];
            if (sl.layout) {
              const TextOffset local = std::clamp(anchor.doc_offset - sl.doc_start, TextOffset{0}, sl.Length());
              const Rect caret = sl.ToCanvas(sl.layout->CaretRect({local, TextAffinity::Downstream}));
              resolved_y = caret.y + caret.height * 0.5F;
            } else {
              resolved_y = sl.box_rect.y + sl.box_rect.height * 0.5F;
            }
          }
        } else if (anchor.kind == AnchorKind::Visual) {
          for (const auto& vis : layout.visuals) {
            if (vis.block_index == anchor.block_index) {
              resolved_y = vis.bounds.y + anchor.frac_y * vis.bounds.height;
              break;
            }
          }
        } else if (anchor.kind == AnchorKind::Equation) {
          for (const auto& eq : layout.equations) {
            if (eq.block_index == anchor.block_index && eq.expr_index == anchor.expr_index) {
              resolved_y = eq.bounds.y + anchor.frac_y * eq.bounds.height;
              break;
            }
          }
        } else if (anchor.kind == AnchorKind::Table) {
          for (const auto& tbl : layout.tables) {
            if (tbl.block_index == anchor.block_index) {
              resolved_y = tbl.bounds.y + anchor.frac_y * tbl.bounds.height;
              break;
            }
          }
        }
        const float new_anchor_y = resolved_y.value_or(anchor.frac_y * layout.total_height);
        const float max_y = std::max(0.0F, layout.total_height - bounds.height);
        const float target_y = std::clamp(new_anchor_y - bounds.height * 0.5F, 0.0F, max_y);
        const float max_x = std::max(0.0F, layout.total_width - bounds.width);
        float target_x = 0.0F;
        if (page_mode && max_x > 0.5F && !layout.pages.empty()) {
          float new_paper_x = layout.pages.front().paper_rect.x;
          float new_paper_w = layout.pages.front().paper_rect.width;
          float best_pd = std::numeric_limits<float>::max();
          for (const auto& pg : layout.pages) {
            const float top = pg.paper_rect.y;
            const float bot = pg.paper_rect.y + pg.paper_rect.height;
            const float d = (new_anchor_y < top) ? (top - new_anchor_y)
                                                 : ((new_anchor_y > bot) ? (new_anchor_y - bot) : 0.0F);
            if (d < best_pd) {
              best_pd = d;
              new_paper_x = pg.paper_rect.x;
              new_paper_w = pg.paper_rect.width;
            }
          }
          if (anchor.old_page_mode) {
            const float ratio = zoom / std::max(0.1F, anchor.old_zoom);
            const float new_anchor_x = new_paper_x + (anchor.old_anchor_x - anchor.old_paper_x) * ratio;
            target_x = std::clamp(new_anchor_x - bounds.width * 0.5F, 0.0F, max_x);
          } else {
            target_x = std::clamp(new_paper_x + new_paper_w * 0.5F - bounds.width * 0.5F, 0.0F, max_x);
          }
        }
        pending_zoom_scroll_ = PendingZoomScroll{
            .target_x = target_x,
            .target_y = target_y,
            .expected_max_x = std::max(0.0F, std::max(1.0F, layout.total_width) - bounds.width),
            .expected_max_y = std::max(0.0F, std::max(600.0F, layout.total_height) - bounds.height),
            .frames_left = 4,
        };
      }
      client_->BumpGeometry();
    }

    if (pending_zoom_scroll_.has_value()) {
      auto& pz = *pending_zoom_scroll_;
      (void)shared_->scroll.ScrollTo(pz.target_y);
      (void)shared_->scroll_x.ScrollTo(pz.target_x);
      const auto sm_y = shared_->scroll.Metrics();
      const auto sm_x = shared_->scroll_x.Metrics();
      const bool y_ready = (sm_y.maximum_offset + 2.0F >= pz.target_y) &&
                           (std::fabs(sm_y.maximum_offset - pz.expected_max_y) <= 2.0F || pz.expected_max_y <= 1.0F);
      const bool x_ready = (sm_x.maximum_offset + 2.0F >= pz.target_x) &&
                           (std::fabs(sm_x.maximum_offset - pz.expected_max_x) <= 2.0F || pz.expected_max_x <= 1.0F);
      --pz.frames_left;
      if ((y_ready && x_ready) || pz.frames_left <= 0) {
        pending_zoom_scroll_.reset();
      }
    }

    if (std::fabs(static_cast<float>(shared_->content_height) - layout.total_height) > 1.0F) {
      shared_->content_height = layout.total_height;
    }
    if (std::fabs(static_cast<float>(shared_->content_width) - layout.total_width) > 1.0F) {
      shared_->content_width = layout.total_width;
    }

    // Synchronize external controller navigation/edits into linear selection without losing active drag ranges
    client_->SyncFromControllerIfExternal(d_rev, u_rev);

    const float cur_scroll = shared_->scroll.Metrics().offset;
    const float cur_scroll_x = shared_->scroll_x.Metrics().offset;
    if (layout.valid && !layout.pages.empty()) {
      const TextSelection sel = client_->CurrentDocSelection();
      const std::size_t si = layout.SlotIndexForDocOffset(sel.active);
      std::size_t active_pg = 1;
      if (si < layout.slots.size()) {
        const auto& slot = layout.slots[si];
        active_pg = slot.page_index + 1;
        if (slot.layout && !slot.continuations.empty()) {
          auto caret = slot.layout->CaretRect({std::clamp(sel.active - slot.doc_start, TextOffset{0}, slot.Length()), sel.affinity});
          active_pg = slot.FragmentAt(caret.y + caret.height * 0.5F).page_index + 1;
        }
      }
      std::size_t page_idx = std::min(active_pg, layout.pages.size()) - 1;
      if (page_mode && bounds.height > 0.0F) {
        const auto& paper = layout.pages[page_idx].paper_rect;
        if (paper.y + paper.height <= cur_scroll || paper.y >= cur_scroll + bounds.height) {
          const float center = cur_scroll + bounds.height * 0.5F;
          const auto visible = std::find_if(layout.pages.begin(), layout.pages.end(), [center](const LaidOutPage& pg) {
            return pg.paper_rect.y + pg.paper_rect.height >= center;
          });
          page_idx = std::min<std::size_t>(visible - layout.pages.begin(), layout.pages.size() - 1);
        }
      }
      ControllerAccess::SetWordPageMetrics(shared_->controller, page_idx + 1, layout.pages.size());
      if (page_mode && shared_->callbacks.on_ruler_page) {
        const auto& pg = layout.pages[page_idx];
        WordRulerPage ruler{pg.paper_rect, pg.margins, layout.point_scale, pg.section};
        ruler.paper.x -= cur_scroll_x;
        ruler.paper.y -= cur_scroll;
        ruler.window_x = node.LocalToWindow({pg.paper_rect.x - cur_scroll_x, 0.0F}).x;
        shared_->callbacks.on_ruler_page(ruler);
      }
    }

    const bool scroll_changed = (std::fabs(observed_scroll_ - cur_scroll) > 0.25F) ||
                                (std::fabs(observed_scroll_x_ - cur_scroll_x) > 0.25F);
    if ((scroll_changed || view_relayout) && shared_->callbacks.on_dismiss_selection_toolbar) {
      shared_->callbacks.on_dismiss_selection_toolbar();
    }
    const bool changed = needs_layout || observed_doc_rev_ != d_rev || observed_ui_rev_ != u_rev ||
                         observed_local_rev_ != l_rev || scroll_changed;
    if (observed_doc_rev_ != d_rev || observed_ui_rev_ != u_rev || observed_local_rev_ != l_rev) {
      blink_start_.reset();
      caret_visible_ = true;
    }
    observed_doc_rev_ = d_rev;
    observed_ui_rev_ = u_rev;
    observed_local_rev_ = l_rev;
    observed_scroll_ = cur_scroll;
    observed_scroll_x_ = cur_scroll_x;
    // Re-resolve cursor when layout or scroll offset moves content under a stationary pointer
    if ((needs_layout || scroll_changed) && last_hover_pos_.has_value() &&
        !resize_drag_ && !visual_resize_drag_ && !drag_pointer_id_) {
      SetCursor(ResolveHoverCursor(*last_hover_pos_));
    }
    return changed ? PaintInvalidation::Foreground : PaintInvalidation::None;
  }

  bool HitTest(ViewNode& node, Point point) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(point);
  }

  bool HoverHitTest(ViewNode& node, Point point) const override {
    return HitTest(node, point);
  }

  void OnHover(ViewNode&, const HoverEvent& event) override {
    if (event.type == HoverEventType::Leave) {
      last_hover_pos_.reset();
      bool need_repaint = false;
      if (hovered_equation_.has_value()) {
        hovered_equation_.reset();
        need_repaint = true;
      }
      if (hovered_visual_block_.has_value()) {
        hovered_visual_block_.reset();
        need_repaint = true;
      }
      if (need_repaint) InvalidatePaint();
      if (!resize_drag_ && !visual_resize_drag_ && !drag_pointer_id_) {
        SetCursor(PointerCursorKind::Default);
      }
      return;
    }
    last_hover_pos_ = event.position;
    if (client_ && client_->Layout().valid) {
      const Point doc_pt = client_->NodeToDoc(event.position);
      std::optional<std::pair<std::size_t, std::size_t>> hit_eq;
      for (const auto& eq : client_->Layout().equations) {
        if (eq.bounds.Contains(doc_pt)) {
          hit_eq = {eq.block_index, eq.expr_index};
          break;
        }
      }
      std::optional<std::size_t> hit_vis;
      if (!hit_eq) {
        for (const auto& vis : client_->Layout().visuals) {
          if ((vis.kind == BlockKind::Toc || vis.kind == BlockKind::ContentControl) && vis.bounds.Contains(doc_pt)) {
            hit_vis = vis.block_index;
            break;
          }
        }
      }
      if (hit_eq != hovered_equation_ || hit_vis != hovered_visual_block_) {
        hovered_equation_ = hit_eq;
        hovered_visual_block_ = hit_vis;
        InvalidatePaint();
      }
    }
    if (resize_drag_) {
      SetCursor(resize_drag_->is_col ? PointerCursorKind::ResizeHorizontal : PointerCursorKind::ResizeVertical);
      return;
    }
    if (visual_resize_drag_) {
      SetCursor(CursorForVisualHandle(visual_resize_drag_->handle_idx));
      return;
    }
    if (drag_pointer_id_) {
      SetCursor(shared_->options.editable ? PointerCursorKind::Text : PointerCursorKind::Default);
      return;
    }
    SetCursor(ResolveHoverCursor(event.position));
  }

  PointerResult OnPointer(ViewNode& node, const PointerEvent& event) override {
    if (!client_->Layout().valid) return PointerResult::Ignored;
    if (event.type == PointerEventType::Down) {
      if (event.device_kind != PointerDeviceKind::Touch) client_->FinishPendingInput();
      pending_zoom_scroll_.reset();
    }
    const bool is_touch = (event.device_kind == PointerDeviceKind::Touch);
    if (is_touch && event.type == PointerEventType::Down) {
      const bool second_finger =
          (pending_tap_.has_value() && pending_tap_->pointer_id != event.pointer_id) ||
          (drag_pointer_id_.has_value() && *drag_pointer_id_ != event.pointer_id) ||
          (resize_drag_.has_value() && resize_drag_->pointer_id != event.pointer_id) ||
          (visual_resize_drag_.has_value() && visual_resize_drag_->pointer_id != event.pointer_id);
      if (second_finger) {
        pending_tap_.reset();
        resize_drag_.reset();
        visual_resize_drag_.reset();
        drag_pointer_id_.reset();
        return PointerResult::Ignored;
      }
    }

    auto record_click_count = [&](Point pos, bool touch) {
      const auto now = std::chrono::steady_clock::now();
      const double ms = std::chrono::duration<double, std::milli>(now - last_click_time_).count();
      const float cdx = pos.x - last_click_pos_.x;
      const float cdy = pos.y - last_click_pos_.y;
      click_count_ = (ms < 420.0 && (cdx * cdx + cdy * cdy) < (touch ? 400.0F : 36.0F))
                         ? ((click_count_ % 3) + 1)
                         : 1;
      last_click_time_ = now;
      last_click_pos_ = pos;
    };

    auto dispatch_tap = [&](Point pos, bool shift, bool ctrl_or_meta, bool touch) -> PointerResult {
      if (shared_->callbacks.on_dismiss_selection_toolbar) {
        shared_->callbacks.on_dismiss_selection_toolbar();
      }
      if (client_->HandleChecklistOrLinkClick(pos, ctrl_or_meta)) {
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (client_->HandleTableEdgeButtonClick(pos)) {
        InvalidatePaint();
        return PointerResult::Handled;
      }
      record_click_count(pos, touch);

      const Point doc_pt = client_->NodeToDoc(pos);

      // Double-click in page Header or Footer zone toggles Header/Footer edit mode on controller
      if (shared_->options.editable && client_->Layout().page_mode && click_count_ == 2) {
        for (const auto& pg : client_->Layout().pages) {
          if (!pg.paper_rect.Contains(doc_pt)) continue;
          if (doc_pt.y < pg.content_rect.y) {
            client_->SetHeaderFooterMode(WordRichClient::HeaderFooterEditMode::Header);
            shared_->controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Header);
            InvalidatePaint();
            return PointerResult::Handled;
          }
          if (doc_pt.y > pg.content_rect.y + pg.content_rect.height) {
            client_->SetHeaderFooterMode(WordRichClient::HeaderFooterEditMode::Footer);
            shared_->controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Footer);
            InvalidatePaint();
            return PointerResult::Handled;
          }
          if (shared_->controller.Word().HeaderFooterEditMode() != HeaderFooterEditTarget::None ||
              client_->HeaderFooterMode() != WordRichClient::HeaderFooterEditMode::None) {
            client_->SetHeaderFooterMode(WordRichClient::HeaderFooterEditMode::None);
            shared_->controller.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::None);
            InvalidatePaint();
            return PointerResult::Handled;
          }
        }
      }
      if (client_->HeaderFooterMode() != WordRichClient::HeaderFooterEditMode::None) {
        return PointerResult::Handled;
      }

      // Hit-test Word Equations (single-click selects Word Content Control frame; double-click or chevron opens editor)
      for (const auto& eq : client_->Layout().equations) {
        if (!eq.bounds.Contains(doc_pt)) continue;
        const std::size_t eq_blk = eq.block_index;
        const std::size_t eq_idx = eq.expr_index;
        const Rect eq_bounds = eq.bounds;
        const bool hit_dropdown = eq.dropdown_rect.Contains(doc_pt);
        const std::string eq_expr = eq.expression;
        shared_->selected_equation = {eq_blk, eq_idx};
        shared_->controller.Word().SelectBlock(eq_blk);
        if (shared_->options.editable && shared_->callbacks.on_edit_equation &&
            (click_count_ >= 2 || hit_dropdown)) {
          const Point anchor_local = client_->DocToNode(Point{eq_bounds.x, eq_bounds.y + eq_bounds.height + 4.0F});
          shared_->callbacks.on_edit_equation(eq_blk, eq_idx, eq_expr, node.LocalToWindow(anchor_local));
        }
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (shared_->selected_equation.has_value()) {
        shared_->selected_equation.reset();
      }

      // Hit-test visual blocks (Images / Charts / Videos / TOC / Shapes / ContentControls)
      if (shared_->options.editable) {
        for (const auto& vis : client_->Layout().visuals) {
          if (vis.kind != BlockKind::Image && vis.kind != BlockKind::Chart &&
              vis.kind != BlockKind::Video && vis.kind != BlockKind::Toc &&
              vis.kind != BlockKind::Shape && vis.kind != BlockKind::ContentControl) continue;
          if (!vis.bounds.Contains(doc_pt)) continue;
          if (vis.kind == BlockKind::Toc && vis.toc) {
            const auto& cur_lay = client_->Layout();
            const float z = std::max(0.25F, cur_lay.zoom);
            const Rect upd_btn{vis.bounds.x + vis.bounds.width - 66.0F * z, vis.bounds.y + 3.0F * z,
                               62.0F * z, 19.0F * z};
            if (shared_->options.editable && upd_btn.Contains(doc_pt)) {
              shared_->controller.Word().UpdateTableOfContents();
              InvalidatePaint();
              return PointerResult::Handled;
            }
            const float entries_top = vis.bounds.y + 30.0F * z;
            if (doc_pt.y >= entries_top && !vis.toc->entries.empty()) {
              const std::size_t row_i = static_cast<std::size_t>((doc_pt.y - entries_top) / (20.0F * z));
              if (row_i < vis.toc->entries.size()) {
                const std::size_t target_blk = vis.toc->entries[row_i].target_block_index;
                shared_->controller.Word().SelectBlock(target_blk);
                if (auto ps = cur_lay.FindParagraphSlot(target_blk)) {
                  (void)shared_->scroll.ScrollTo(std::max(0.0F, cur_lay.slots[*ps].box_rect.y - 40.0F));
                }
                InvalidatePaint();
                return PointerResult::Handled;
              }
            }
          }
          shared_->controller.Word().SelectBlock(vis.block_index);
          if (vis.kind == BlockKind::ContentControl && vis.content_control &&
              vis.content_control->kind == ContentControlKind::CheckBox) {
            shared_->controller.Word().ToggleContentControlCheck(vis.block_index);
          }
          if (vis.kind == BlockKind::Video && vis.video && shared_->callbacks.on_play_video) {
            const float z = std::max(0.25F, client_->Layout().zoom);
            const Point ctr{vis.bounds.x + vis.bounds.width * 0.5F,
                            vis.bounds.y + (vis.bounds.height - 28.0F * z) * 0.5F};
            const float vdx = doc_pt.x - ctr.x;
            const float vdy = doc_pt.y - ctr.y;
            if (click_count_ >= 2 || (vdx * vdx + vdy * vdy <= (26.0F * z) * (26.0F * z))) {
              shared_->callbacks.on_play_video(*vis.video, node.LocalToWindow(pos));
            }
          }
          InvalidatePaint();
          return PointerResult::Handled;
        }
      }

      if (touch) {
        if (client_->HitTestEditableText(pos)) {
          (void)shared_->editor_handle.RequestFocus(false);
          client_->SelectAtPoint(pos, shift, click_count_);
          if (shared_->options.editable) {
            shared_->window.ShowKeyboard();
          }
          blink_start_.reset();
          caret_visible_ = true;
          InvalidatePaint();
          return PointerResult::Handled;
        }
        shared_->window.HideKeyboard();
        InvalidatePaint();
        return PointerResult::Handled;
      }
      return PointerResult::Handled;
    };

    if (pending_tap_ &&
        (pending_tap_->pointer_id == event.pointer_id || event.type == PointerEventType::Cancel)) {
      if (event.type == PointerEventType::Cancel) {
        pending_tap_.reset();
        return PointerResult::Ignored;
      }
      const float cur_sx = shared_->scroll_x.Metrics().offset;
      const float cur_sy = shared_->scroll.Metrics().offset;
      const float sdx = std::fabs(cur_sx - pending_tap_->down_scroll_x);
      const float sdy = std::fabs(cur_sy - pending_tap_->down_scroll_y);
      const float slop_sq = pending_tap_->is_touch ? 64.0F : 36.0F;
      if (event.type == PointerEventType::Move) {
        const float dx = event.position.x - pending_tap_->down_pos.x;
        const float dy = event.position.y - pending_tap_->down_pos.y;
        if (dx * dx + dy * dy >= slop_sq || sdx > 1.0F || sdy > 1.0F) {
          pending_tap_.reset();
          return PointerResult::Ignored;
        }
        return PointerResult::Observe;
      }
      if (event.type == PointerEventType::Up) {
        const PendingTap tap = *pending_tap_;
        pending_tap_.reset();
        const float dx = event.position.x - tap.down_pos.x;
        const float dy = event.position.y - tap.down_pos.y;
        const double held_ms = std::chrono::duration<double, std::milli>(
            std::chrono::steady_clock::now() - tap.down_time).count();
        const bool clean_tap = (dx * dx + dy * dy < slop_sq) &&
                               (sdx < 1.0F && sdy < 1.0F) &&
                               (!tap.is_touch || held_ms < 360.0);
        if (!clean_tap) {
          return PointerResult::Ignored;
        }
        return dispatch_tap(tap.down_pos, tap.shift, tap.ctrl_or_meta, tap.is_touch);
      }
    }

    if (event.type == PointerEventType::Down) {
      resize_drag_.reset();
      visual_resize_drag_.reset();
      drag_pointer_id_.reset();
      pending_tap_.reset();
      if (event.changed_button == PointerButton::Secondary) {
        client_->PrepareRightClickTarget(event.position);
        InvalidatePaint();
        return PointerResult::Ignored;
      }
      if (event.changed_button == PointerButton::Primary || event.changed_button == PointerButton::None) {
        const Point doc_pt = client_->NodeToDoc(event.position);
        // Active resize handles on an already-selected visual block may begin drag-resize immediately
        // (committed only on Up; Cancel discards with zero document mutation).
        if (shared_->options.editable) {
          const std::size_t sel_blk = shared_->controller.Word().SelectedBlockIndex();
          for (const auto& vis : client_->Layout().visuals) {
            if (vis.block_index != sel_blk ||
                (vis.kind != BlockKind::Image && vis.kind != BlockKind::Chart && vis.kind != BlockKind::Video)) {
              continue;
            }
            const Rect& b = vis.bounds;
            const std::array<Point, 8> handles = {{
                {b.x, b.y}, {b.x + b.width * 0.5F, b.y}, {b.x + b.width, b.y},
                {b.x + b.width, b.y + b.height * 0.5F}, {b.x + b.width, b.y + b.height},
                {b.x + b.width * 0.5F, b.y + b.height}, {b.x, b.y + b.height}, {b.x, b.y + b.height * 0.5F},
            }};
            const float vhandle_slop = is_touch ? 14.0F : 7.0F;
            for (std::size_t hi = 0; hi < handles.size(); ++hi) {
              if (std::fabs(doc_pt.x - handles[hi].x) <= vhandle_slop &&
                  std::fabs(doc_pt.y - handles[hi].y) <= vhandle_slop) {
                visual_resize_drag_ = VisualResizeDrag{
                    .pointer_id = event.pointer_id,
                    .block_index = vis.block_index,
                    .kind = vis.kind,
                    .handle_idx = hi,
                    .start_doc_pt = doc_pt,
                    .orig_bounds = b,
                    .cur_bounds = b,
                };
                SetCursor(CursorForVisualHandle(hi));
                InvalidatePaint();
                return PointerResult::Capture;
              }
            }
          }
        }

        auto defer_tap = [&](bool touch) -> PointerResult {
          pending_tap_ = PendingTap{
              .pointer_id = event.pointer_id,
              .down_pos = event.position,
              .down_scroll_x = shared_->scroll_x.Metrics().offset,
              .down_scroll_y = shared_->scroll.Metrics().offset,
              .down_time = std::chrono::steady_clock::now(),
              .shift = event.modifiers.shift,
              .ctrl_or_meta = event.modifiers.control || event.modifiers.meta,
              .is_touch = touch,
          };
          return PointerResult::Observe;
        };

        // Touch: never run click actions, focus requests, or selection changes on Down so SDK momentum
        // interruption (Down -> Cancel), scroll takeover, and pinch zoom remain completely side-effect-free.
        if (is_touch) return defer_tap(true);

        // Mouse: table column/row divider drag-resize (commits only on Up; Cancel discards)
        if (shared_->options.editable) {
          constexpr float hit_slop = 4.5F;
          for (const auto& tm : client_->Layout().tables) {
            if (doc_pt.y >= tm.bounds.y && doc_pt.y <= tm.bounds.y + tm.bounds.height) {
              for (std::size_t c = 0; c < tm.col_widths.size() && c + 1 < tm.col_x.size(); ++c) {
                if (std::fabs(doc_pt.x - tm.col_x[c + 1]) <= hit_slop) {
                  resize_drag_ = TableResizeDrag{
                      .pointer_id = event.pointer_id,
                      .block_index = tm.block_index,
                      .is_col = true,
                      .index = c,
                      .start_doc_pos = doc_pt.x,
                      .cur_doc_pos = doc_pt.x,
                      .initial_size_px = tm.col_widths[c],
                      .table_bounds = tm.bounds,
                  };
                  SetCursor(PointerCursorKind::ResizeHorizontal);
                  InvalidatePaint();
                  return PointerResult::Capture;
                }
              }
            }
            if (doc_pt.x >= tm.bounds.x && doc_pt.x <= tm.bounds.x + tm.bounds.width) {
              for (std::size_t r = 0; r < tm.row_heights.size() && r + 1 < tm.row_y.size(); ++r) {
                if (std::fabs(doc_pt.y - tm.row_y[r + 1]) <= hit_slop) {
                  resize_drag_ = TableResizeDrag{
                      .pointer_id = event.pointer_id,
                      .block_index = tm.block_index,
                      .is_col = false,
                      .index = r,
                      .start_doc_pos = doc_pt.y,
                      .cur_doc_pos = doc_pt.y,
                      .initial_size_px = tm.row_heights[r],
                      .table_bounds = tm.bounds,
                  };
                  SetCursor(PointerCursorKind::ResizeVertical);
                  InvalidatePaint();
                  return PointerResult::Capture;
                }
              }
            }
          }
        }

        // Mouse: check if pressing a non-text-drag target (checklist/link, table edge button, header/footer,
        // equation, or visual block); defer click activation to Up so Down -> Cancel never fires clicks.
        const bool is_click_target = [&]() -> bool {
          if (client_->HandleChecklistOrLinkClick(event.position, event.modifiers.control || event.modifiers.meta, false) ||
              client_->HandleTableEdgeButtonClick(event.position, false) ||
              client_->HeaderFooterMode() != WordRichClient::HeaderFooterEditMode::None) {
            return true;
          }
          if (shared_->options.editable && client_->Layout().page_mode) {
            for (const auto& pg : client_->Layout().pages) {
              if (pg.paper_rect.Contains(doc_pt) &&
                  (doc_pt.y < pg.content_rect.y || doc_pt.y > pg.content_rect.y + pg.content_rect.height)) {
                return true;
              }
            }
          }
          for (const auto& eq : client_->Layout().equations) {
            if (eq.bounds.Contains(doc_pt)) return true;
          }
          if (shared_->options.editable) {
            for (const auto& vis : client_->Layout().visuals) {
              if ((vis.kind == BlockKind::Image || vis.kind == BlockKind::Chart ||
                   vis.kind == BlockKind::Video || vis.kind == BlockKind::Toc ||
                   vis.kind == BlockKind::Shape || vis.kind == BlockKind::ContentControl) &&
                  vis.bounds.Contains(doc_pt)) {
                return true;
              }
            }
          }
          return false;
        }();
        if (is_click_target) return defer_tap(false);

        if (shared_->callbacks.on_dismiss_selection_toolbar) {
          shared_->callbacks.on_dismiss_selection_toolbar();
        }
        shared_->selected_equation.reset();
        record_click_count(event.position, false);

        drag_pointer_id_ = event.pointer_id;
        drag_pos_ = event.position;
        client_->SelectAtPoint(event.position, event.modifiers.shift, click_count_);
        blink_start_.reset();
        caret_visible_ = true;
        InvalidatePaint();
        return PointerResult::Capture;
      }
    }
    if (visual_resize_drag_ &&
        (visual_resize_drag_->pointer_id == event.pointer_id || event.type == PointerEventType::Cancel)) {
      const Point doc_pt = client_->NodeToDoc(event.position);
      const float dx = doc_pt.x - visual_resize_drag_->start_doc_pt.x;
      const float dy = doc_pt.y - visual_resize_drag_->start_doc_pt.y;
      Rect nb = visual_resize_drag_->orig_bounds;
      const std::size_t hi = visual_resize_drag_->handle_idx;
      if (hi == 2 || hi == 3 || hi == 4) nb.width = std::max(100.0F, nb.width + dx);
      if (hi == 0 || hi == 6 || hi == 7) {
        const float nw = std::max(100.0F, nb.width - dx);
        nb.x += (nb.width - nw);
        nb.width = nw;
      }
      if (hi == 4 || hi == 5 || hi == 6) nb.height = std::max(80.0F, nb.height + dy);
      if (hi == 0 || hi == 1 || hi == 2) {
        const float nh = std::max(80.0F, nb.height - dy);
        nb.y += (nb.height - nh);
        nb.height = nh;
      }
      if (event.type == PointerEventType::Move) {
        visual_resize_drag_->cur_bounds = nb;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) {
        if (event.type == PointerEventType::Up) {
          const float content_w = !client_->Layout().pages.empty()
                                      ? std::max(240.0F, client_->Layout().pages.front().content_rect.width)
                                      : 600.0F;
          if (visual_resize_drag_->kind == BlockKind::Image) {
            const double pct = std::clamp(static_cast<double>(nb.width / content_w) * 100.0, 25.0, 100.0);
            shared_->controller.Word().ResizeImageBlock(visual_resize_drag_->block_index, pct);
          } else if (visual_resize_drag_->kind == BlockKind::Chart) {
            const double h_pt = std::clamp(static_cast<double>(nb.height) / client_->Layout().point_scale, 100.0, 480.0);
            shared_->controller.Word().ResizeChartBlock(visual_resize_drag_->block_index, h_pt);
          }
        }
        visual_resize_drag_.reset();
        if (event.type == PointerEventType::Cancel) {
          SetCursor(PointerCursorKind::Default);
        } else {
          last_hover_pos_ = event.position;
          SetCursor(ResolveHoverCursor(event.position));
        }
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }
    if (resize_drag_ &&
        (resize_drag_->pointer_id == event.pointer_id || event.type == PointerEventType::Cancel)) {
      const Point doc_pt = client_->NodeToDoc(event.position);
      if (event.type == PointerEventType::Move) {
        resize_drag_->cur_doc_pos = resize_drag_->is_col ? doc_pt.x : doc_pt.y;
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) {
        if (event.type == PointerEventType::Up) {
          const float delta = (resize_drag_->is_col ? doc_pt.x : doc_pt.y) - resize_drag_->start_doc_pos;
          const double next_pt = static_cast<double>(resize_drag_->initial_size_px + delta) / client_->Layout().point_scale;
          if (resize_drag_->is_col) {
            shared_->controller.Word().ResizeTableColumn(resize_drag_->block_index, resize_drag_->index, next_pt);
          } else {
            shared_->controller.Word().ResizeTableRow(resize_drag_->block_index, resize_drag_->index, next_pt);
          }
        }
        resize_drag_.reset();
        if (event.type == PointerEventType::Cancel) {
          SetCursor(PointerCursorKind::Default);
        } else {
          last_hover_pos_ = event.position;
          SetCursor(ResolveHoverCursor(event.position));
        }
        InvalidatePaint();
        return PointerResult::Handled;
      }
    }
    if (drag_pointer_id_ &&
        (*drag_pointer_id_ == event.pointer_id || event.type == PointerEventType::Cancel)) {
      if (event.type == PointerEventType::Move) {
        drag_pos_ = event.position;
        client_->SelectAtPoint(event.position, true, 1);
        InvalidatePaint();
        return PointerResult::Handled;
      }
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) {
        drag_pointer_id_.reset();
        if (event.type == PointerEventType::Up && shared_->options.editable &&
            shared_->callbacks.on_selection_toolbar) {
          const TextSelection sel = client_->CurrentDocSelection();
          if (!sel.IsCollapsed()) {
            const auto rects = client_->Layout().RangeRects(sel.Range());
            Point local_pt = event.position;
            if (!rects.empty()) {
              const Rect nr = client_->DocToNode(rects.front());
              local_pt = {nr.x + std::min(nr.width * 0.5F, 120.0F), nr.y};
            }
            const Point win_pt = node.LocalToWindow(local_pt);
            shared_->callbacks.on_selection_toolbar(
                Point{std::max(16.0F, win_pt.x - 110.0F), std::max(80.0F, win_pt.y - 44.0F)});
          }
        }
        if (event.type == PointerEventType::Cancel) {
          SetCursor(PointerCursorKind::Default);
        } else {
          last_hover_pos_ = event.position;
          SetCursor(ResolveHoverCursor(event.position));
        }
        return PointerResult::Handled;
      }
    }
    return PointerResult::Ignored;
  }

  FrameResult OnFrame(ViewNode& node, const FrameInfo& frame) override {
    bool scrolling = false;
    if (drag_pointer_id_ && client_->Layout().valid) {
      const ScrollMetrics sm = shared_->scroll.Metrics();
      const float y = drag_pos_.y - node.ContentBounds().y;
      const float over = (y < 0.0F) ? y : ((y > sm.viewport_extent) ? (y - sm.viewport_extent) : 0.0F);
      if ((over < 0.0F && sm.offset > 0.0F) || (over > 0.0F && sm.offset < sm.maximum_offset)) {
        const float delta = std::clamp(over * 7.0F, -560.0F, 560.0F) * static_cast<float>(frame.delta_time);
        scrolling = shared_->scroll.ScrollBy(delta);
        client_->SelectAtPoint(drag_pos_, true, 1);
        InvalidatePaint();
      }
    }
    const TextSelection sel = client_->CurrentDocSelection();
    if (!shared_->options.editable || !node.IsFocused() || frame.reduced_motion ||
        client_->CompositionRange().has_value() || !sel.IsCollapsed()) {
      return {.needs_frame = scrolling};
    }
    blink_start_ = blink_start_.value_or(frame.timestamp);
    constexpr double kInterval = 0.52;
    const double elapsed = frame.timestamp - *blink_start_;
    const bool next = std::fmod(elapsed, kInterval * 2.0) < kInterval;
    if (caret_visible_ != next) {
      caret_visible_ = next;
      InvalidatePaint();
    }
    return {.needs_frame = scrolling, .wake_after = kInterval - std::fmod(elapsed, kInterval)};
  }

  void OnFocusChanged(ViewNode&, bool focused, bool) override {
    blink_start_.reset();
    caret_visible_ = focused;
    if (!focused) client_->FinishPendingInput();
    shared_->controller.Word().SetTypingCaretMode(focused && shared_->options.editable);
    if (!focused) {
      if (shared_->callbacks.on_dismiss_selection_toolbar) shared_->callbacks.on_dismiss_selection_toolbar();
      pending_tap_.reset();
      resize_drag_.reset();
      visual_resize_drag_.reset();
      drag_pointer_id_.reset();
      if (!last_hover_pos_.has_value()) {
        SetCursor(PointerCursorKind::Default);
      } else {
        SetCursor(ResolveHoverCursor(*last_hover_pos_));
      }
    }
    InvalidatePaint();
  }

  void PaintBehindContent(const ViewNode& node, PaintContext& paint) const override {
    const Rect b = node.ContentBounds();
    const bool page_mode = client_->Layout().page_mode;
    const OfficeThemeMode tm = shared_->controller.ThemeMode();
    Color desk = Color::Rgb(234, 237, 242);
    Color web_bg = Color::White();
    if (tm == OfficeThemeMode::Dark) {
      desk = Color::Rgb(18, 22, 30);
      web_bg = Color::Rgb(242, 244, 248);
    } else if (tm == OfficeThemeMode::EyeCare) {
      desk = Color::Rgb(204, 224, 200);
      web_bg = Color::Rgb(236, 246, 233);
    }
    paint.DrawRect(b, page_mode ? desk : web_bg);
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& paint) const override {
    const auto& layout = client_->Layout();
    if (!layout.valid) return;
    auto doc = ControllerAccess::SharedDoc(shared_->controller);
    if (!doc || !doc->AsWord()) return;
    const WordDocument& word = *doc->AsWord();

    const Rect bounds = node.ContentBounds();
    const float scroll_x = shared_->scroll_x.Metrics().offset;
    const float scroll_y = shared_->scroll.Metrics().offset;
    const Rect visible{scroll_x, scroll_y, bounds.width, bounds.height};
    const Color accent = Color::Rgb(43, 87, 154);
    const Color default_paper = (shared_->controller.ThemeMode() == OfficeThemeMode::EyeCare)
                                    ? Color::Rgb(237, 246, 234)
                                    : Color::White();
    const Color paper_bg = word.page_color_rgb.empty() ? default_paper : ParseHexColor(word.page_color_rgb, default_paper);
    const float z = layout.zoom;

    paint.PushClip(bounds);
    paint.PushTransform({.translate_x = bounds.x - scroll_x, .translate_y = bounds.y - scroll_y});

    // 1. Paint physical A4 / Letter pages (shadow + crisp paper + watermark + header + footer + dynamic page num)
    const bool is_dark_desk = (shared_->controller.ThemeMode() == OfficeThemeMode::Dark);
    for (const auto& pg : layout.pages) {
      if (!pg.paper_rect.Intersects(visible)) continue;
      if (layout.page_mode) {
        paint.DrawShadow(pg.paper_rect, Color::Rgb(15, 23, 42, is_dark_desk ? 0.45F : 0.12F),
                         {}, is_dark_desk ? 18.0F : 12.0F, 0.0F);
      }
      paint.DrawRect(pg.paper_rect, paper_bg);
      if (layout.page_mode) {
        paint.DrawBorder(pg.paper_rect, is_dark_desk ? Color::Rgb(64, 74, 92) : Color::Rgb(203, 210, 222),
                         StrokeStyle{.width = 1.0F});
      }

      if (layout.page_mode) {
        for (const auto& band : pg.column_bands) {
          for (float sx : band.sep_xs) {
            paint.DrawLine({sx, band.top_y}, {sx, band.bottom_y}, Color::Rgb(196, 204, 216),
                           StrokeStyle{.width = 0.85F});
          }
        }
      }

      if (layout.page_mode && !word.watermark_text.empty()) {
        const float cx = pg.paper_rect.x + pg.paper_rect.width * 0.5F;
        const float cy = pg.paper_rect.y + pg.paper_rect.height * 0.5F;
        constexpr float kCos = 0.70710678F;
        constexpr float kSin = -0.70710678F;
        paint.PushClip(pg.paper_rect);
        paint.PushTransform({.m11 = kCos, .m12 = kSin, .m21 = -kSin, .m22 = kCos,
                             .translate_x = cx - cx * kCos + cy * kSin,
                             .translate_y = cy - cx * kSin - cy * kCos});
        paint.DrawText({cx - pg.paper_rect.width * 0.55F, cy - 44.0F * z, pg.paper_rect.width * 1.1F, 88.0F * z},
                       word.watermark_text,
                       TextStyle{Font::System(54.0F * z).WithWeight(FontWeight::SemiBold), Color::Rgb(120, 128, 140, 0.16F)},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        paint.PopTransform();
        paint.PopClip();
      }

      const HeaderFooterEditTarget hf_target = shared_->controller.Word().HeaderFooterEditMode();
      const bool editing_hdr = (hf_target == HeaderFooterEditTarget::Header);
      const bool editing_ftr = (hf_target == HeaderFooterEditTarget::Footer);
      const bool is_first_pg = (pg.page_number == 1 && word.different_first_page);
      const bool is_even_pg = (!is_first_pg && (pg.page_number % 2 == 0) && word.different_odd_even);
      if (layout.page_mode && (pg.header.layout || editing_hdr)) {
        const float hy = pg.header.y;
        if (editing_hdr) {
          const float line_y = pg.content_rect.y - 4.0F * z;
          for (float dx = pg.paper_rect.x; dx < pg.paper_rect.x + pg.paper_rect.width; dx += 8.0F * z) {
            paint.DrawLine({dx, line_y}, {std::min(dx + 4.5F * z, pg.paper_rect.x + pg.paper_rect.width), line_y},
                           accent, StrokeStyle{.width = 1.0F});
          }
          const auto& badge = is_first_pg ? labels_.header_first : (is_even_pg ? labels_.header_even : labels_.header);
          const Rect tab{pg.content_rect.x, line_y, 92.0F * z, 16.0F * z};
          paint.DrawRect(tab, accent);
          paint.DrawText(tab, badge, TextStyle{Font::System(8.5F * z).WithWeight(FontWeight::SemiBold), Color::White()},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        }
        if (pg.header.layout) pg.header.layout->Paint(paint, {pg.content_rect.x, hy});
      }

      if (layout.page_mode && !pg.footnotes.empty()) {
        paint.DrawLine({pg.content_rect.x, pg.footnote_rule_y},
                       {pg.content_rect.x + pg.content_rect.width * 0.35F, pg.footnote_rule_y},
                       Color::Rgb(64, 70, 78), StrokeStyle{.width = 0.85F});
        for (const auto& fn : pg.footnotes) {
          if (fn.layout) fn.layout->Paint(paint, fn.text_origin);
        }
      }

      if (layout.page_mode && !pg.endnotes.empty()) {
        if (pg.endnote_rule_y > 0.0F) {
          paint.DrawLine({pg.content_rect.x, pg.endnote_rule_y},
                         {pg.content_rect.x + pg.content_rect.width * 0.42F, pg.endnote_rule_y},
                         Color::Rgb(64, 70, 78), StrokeStyle{.width = 0.85F});
        }
        for (const auto& en : pg.endnotes) {
          if (en.layout) en.layout->Paint(paint, en.text_origin);
        }
      }

      if (layout.page_mode && (pg.footer.layout || editing_ftr)) {
        const float fy = pg.footer.y;
        if (editing_ftr) {
          const float line_y = pg.content_rect.y + pg.content_rect.height + 4.0F * z;
          for (float dx = pg.paper_rect.x; dx < pg.paper_rect.x + pg.paper_rect.width; dx += 8.0F * z) {
            paint.DrawLine({dx, line_y}, {std::min(dx + 4.5F * z, pg.paper_rect.x + pg.paper_rect.width), line_y},
                           accent, StrokeStyle{.width = 1.0F});
          }
          const auto& badge = is_first_pg ? labels_.footer_first : (is_even_pg ? labels_.footer_even : labels_.footer);
          const Rect tab{pg.content_rect.x, line_y - 16.0F * z, 92.0F * z, 16.0F * z};
          paint.DrawRect(tab, accent);
          paint.DrawText(tab, badge, TextStyle{Font::System(8.5F * z).WithWeight(FontWeight::SemiBold), Color::White()},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        }
        if (pg.footer.layout) pg.footer.layout->Paint(paint, {pg.content_rect.x, fy});
      }
    }

    // 2. Paint non-text blocks (Images, Charts, Videos, HorizontalRules, Web PageBreaks) + 8-handle selection
    const std::size_t cur_sel_blk = shared_->controller.Word().SelectedBlockIndex();
    auto paint_image = [&](const LaidOutBlockVisual& vis) {
      Rect img_r = vis.bounds;
      if (!vis.caption.empty()) img_r.height -= 19.0F * z;
      if (vis.image && vis.image->HasValue()) {
        paint.DrawImage(*vis.image, img_r);
      } else {
        paint.DrawRect(img_r, Color::Rgb(242, 245, 250), CornerRadii{3.0F});
      }
      if (!vis.caption.empty()) {
        paint.DrawText({vis.bounds.x + 8.0F, vis.bounds.y + vis.bounds.height - 19.0F * z, vis.bounds.width - 16.0F, 16.0F * z},
                       vis.caption, TextStyle{Font::System(10.5F * z).WithSlant(FontSlant::Italic), Color::Rgb(96, 106, 120)},
                       TextLayoutOptions{.align = TextAlign::Center});
      }
      if (vis.wrap == ImageWrapMode::BehindText) {
        paint.DrawRect(vis.bounds, Color::Rgb(255, 255, 255, 0.38F), CornerRadii{4.0F});
      }
    };
    for (const auto& vis : layout.visuals) {
      if (!vis.bounds.Intersects(visible)) continue;
      if (vis.kind == BlockKind::Image) {
        if (vis.wrap != ImageWrapMode::InFrontOfText) paint_image(vis);
      } else if (vis.kind == BlockKind::Chart && vis.chart) {
        PaintChartInCanvas(paint, labels_.series, *vis.chart, vis.bounds, z);
      } else if (vis.kind == BlockKind::Video && vis.video) {
        paint.DrawRect(vis.bounds, Color::Rgb(22, 28, 38), CornerRadii{6.0F});
        const Point center{vis.bounds.x + vis.bounds.width * 0.5F, vis.bounds.y + (vis.bounds.height - 28.0F * z) * 0.5F};
        paint.DrawCircle(center, 22.0F * z, Color::Rgb(43, 87, 154, 0.88F));
        paint.DrawText({center.x - 10.0F * z, center.y - 10.0F * z, 22.0F * z, 20.0F * z}, "\xE2\x96\xB6",
                       TextStyle{Font::System(13.0F * z), Color::White()},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        paint.DrawText({vis.bounds.x + 12.0F, vis.bounds.y + vis.bounds.height - 24.0F * z, vis.bounds.width - 24.0F, 18.0F * z},
                       vis.video->title + "  (" + vis.video->duration_text + ")",
                       TextStyle{Font::System(11.0F * z), Color::Rgb(226, 232, 242)});
      } else if (vis.kind == BlockKind::HorizontalRule) {
        paint.DrawRect(vis.bounds, Color::Rgb(191, 191, 191));
      } else if (vis.kind == BlockKind::PageBreak || vis.kind == BlockKind::ColumnBreak ||
                 vis.kind == BlockKind::SectionBreak) {
        const bool show_marks = shared_->controller.Word().ShowFormattingMarks();
        const bool is_sel = (vis.block_index == cur_sel_blk);
        if (!layout.page_mode || show_marks || is_sel) {
          const float cy = vis.bounds.y + vis.bounds.height * 0.5F;
          const Color line_c = is_sel ? accent : Color::Rgb(152, 162, 178);
          const bool is_sec = (vis.kind == BlockKind::SectionBreak);
          for (float dx = vis.bounds.x; dx < vis.bounds.x + vis.bounds.width; dx += 6.0F * z) {
            const float x2 = std::min(dx + 2.5F * z, vis.bounds.x + vis.bounds.width);
            if (is_sec) {
              paint.DrawLine({dx, cy - 1.5F * z}, {x2, cy - 1.5F * z}, line_c, StrokeStyle{.width = 0.85F});
              paint.DrawLine({dx, cy + 1.5F * z}, {x2, cy + 1.5F * z}, line_c, StrokeStyle{.width = 0.85F});
            } else {
              paint.DrawLine({dx, cy}, {x2, cy}, line_c, StrokeStyle{.width = 0.9F});
            }
          }
          const auto& tag = (vis.kind == BlockKind::PageBreak)
                                ? labels_.page_break
                                : (vis.kind == BlockKind::ColumnBreak
                                       ? labels_.column_break
                                       : (vis.section_continuous ? labels_.continuous : labels_.next_page));
          const float tw = is_sec ? 156.0F * z : 88.0F * z;
          const Rect lbl_r{vis.bounds.x + (vis.bounds.width - tw) * 0.5F, cy - 7.5F * z, tw, 15.0F * z};
          paint.DrawRect(lbl_r, paper_bg);
          paint.DrawText(lbl_r, tag, TextStyle{Font::System(8.5F * z), line_c},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        }
      } else if (vis.kind == BlockKind::ContentControl && vis.content_control) {
        // Word / WPS native inline SDT Content Control: clean paper flow at rest, subtle sharp frame on hover/select
        const auto& cc = *vis.content_control;
        const Rect& r = vis.bounds;
        const bool is_sel = (vis.block_index == cur_sel_blk);
        const bool is_hov = hovered_visual_block_.has_value() && *hovered_visual_block_ == vis.block_index;
        if (is_sel || is_hov) {
          paint.DrawRect(r, is_sel ? Color::Rgb(43, 87, 154, 0.055F) : Color::Rgb(15, 23, 42, 0.032F));
          paint.DrawBorder(r, is_sel ? Color::Rgb(43, 87, 154, 0.78F) : Color::Rgb(178, 190, 206),
                           StrokeStyle{.width = is_sel ? 1.0F : 0.85F});
        }
        if (cc.kind == ContentControlKind::CheckBox) {
          const float box_s = 12.0F * z;
          const Rect cb{r.x + 4.0F * z, r.y + (r.height - box_s) * 0.5F, box_s, box_s};
          paint.DrawRect(cb, Color::White());
          paint.DrawBorder(cb, cc.checked ? accent : Color::Rgb(78, 86, 98), StrokeStyle{.width = 1.15F});
          if (cc.checked) {
            Path chk;
            chk.MoveTo({cb.x + box_s * 0.20F, cb.y + box_s * 0.52F});
            chk.LineTo({cb.x + box_s * 0.42F, cb.y + box_s * 0.76F});
            chk.LineTo({cb.x + box_s * 0.82F, cb.y + box_s * 0.24F});
            paint.StrokePath(chk, accent, StrokeStyle{.width = 1.6F * z});
          }
          const std::string& lbl = !cc.value.empty() ? cc.value : cc.alias;
          paint.DrawText({cb.x + box_s + 7.0F * z, r.y, std::max(20.0F, r.width - (box_s + 14.0F * z)), r.height}, lbl,
                         TextStyle{Font::System(11.0F * z), Color::Rgb(31, 35, 40)},
                         TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
        } else {
          std::string label_prefix = cc.alias.empty() ? std::string{} : (cc.alias + ": ");
          std::string val_text;
          if (cc.kind == ContentControlKind::DropDownList) {
            val_text = cc.value.empty() ? (cc.options.empty() ? "Select..." : cc.options.front()) : cc.value;
          } else if (cc.kind == ContentControlKind::DatePicker) {
            val_text = cc.value.empty() ? cc.date_format : cc.value;
          } else {
            val_text = cc.value.empty() ? "[Click to enter text]" : cc.value;
          }
          const std::string suffix = (cc.kind == ContentControlKind::DropDownList) ? "  \xE2\x96\xBE" : "";
          const std::string full = label_prefix + val_text + suffix;
          if (!is_sel && !is_hov) {
            // Subtle bottom underline under field like Word form fill-in without heavy card chrome
            paint.DrawLine({r.x + 2.0F * z, r.y + r.height - 2.0F * z},
                           {r.x + r.width - 4.0F * z, r.y + r.height - 2.0F * z},
                           Color::Rgb(209, 215, 224), StrokeStyle{.width = 0.85F});
          }
          paint.DrawText({r.x + 4.0F * z, r.y, std::max(20.0F, r.width - 8.0F * z), r.height}, full,
                         TextStyle{Font::System(11.0F * z), Color::Rgb(31, 35, 40)},
                         TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
        }
      } else if (vis.kind == BlockKind::Shape && vis.shape) {
        const auto& sh = *vis.shape;
        const Color fill_c = ParseHexColor(sh.fill_rgb, Color::Rgb(219, 234, 254));
        const Color stroke_c = ParseHexColor(sh.stroke_rgb, Color::Rgb(37, 99, 235));
        const Color text_c = ParseHexColor(sh.text_rgb, Color::Rgb(30, 58, 138));
        const Rect& r = vis.bounds;
        if (sh.preset == "line") {
          paint.DrawLine({r.x, r.y + r.height * 0.5F}, {r.x + r.width, r.y + r.height * 0.5F},
                         stroke_c, StrokeStyle{.width = 2.0F * z});
        } else if (sh.preset == "ellipse") {
          const float rad = std::min(r.width, r.height) * 0.5F;
          paint.DrawRect(r, fill_c, CornerRadii{rad});
          paint.DrawBorder(r, stroke_c, StrokeStyle{.width = 1.4F * z}, CornerRadii{rad});
        } else {
          const float rad = (sh.preset == "rect") ? 0.0F : 6.0F * z;
          paint.DrawRect(r, fill_c, CornerRadii{rad});
          paint.DrawBorder(r, stroke_c, StrokeStyle{.width = 1.25F * z}, CornerRadii{rad});
        }
        if (!sh.text.empty()) {
          paint.DrawText(r, sh.text, TextStyle{Font::System(11.0F * z).WithWeight(FontWeight::SemiBold), text_c},
                         TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
        }
      } else if (vis.kind == BlockKind::Toc && vis.toc) {
        // Word / WPS native Table of Contents: clean borderless paper typography at rest;
        // crisp Word SDT bounding box + compact Update Table tab only when selected or hovered.
        const bool sel_toc = (vis.block_index == cur_sel_blk);
        const bool hov_toc = hovered_visual_block_.has_value() && *hovered_visual_block_ == vis.block_index;
        if (sel_toc || hov_toc) {
          paint.DrawRect(vis.bounds, sel_toc ? Color::Rgb(230, 236, 245, 0.48F) : Color::Rgb(240, 243, 248, 0.36F));
          paint.DrawBorder(vis.bounds, sel_toc ? Color::Rgb(43, 87, 154, 0.72F) : Color::Rgb(186, 196, 210),
                           StrokeStyle{.width = sel_toc ? 1.0F : 0.85F});
          if (shared_->options.editable) {
            const Rect upd_btn{vis.bounds.x + vis.bounds.width - 66.0F * z, vis.bounds.y + 3.0F * z,
                               62.0F * z, 19.0F * z};
            paint.DrawRect(upd_btn, Color::Rgb(243, 246, 250), CornerRadii{2.0F});
            paint.DrawBorder(upd_btn, Color::Rgb(182, 194, 210), StrokeStyle{.width = 0.8F}, CornerRadii{2.0F});
            paint.DrawText(upd_btn, labels_.update,
                           TextStyle{Font::System(9.5F * z).WithWeight(FontWeight::Medium), Color::Rgb(43, 87, 154)},
                           TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
          }
        }
        const float pad_x = (sel_toc || hov_toc) ? (4.0F * z) : 0.0F;
        paint.DrawText({vis.bounds.x + pad_x, vis.bounds.y + 3.0F * z, vis.bounds.width - 74.0F * z, 22.0F * z},
                       vis.toc->title.empty() ? labels_.toc : vis.toc->title,
                       TextStyle{Font::System(13.5F * z).WithWeight(FontWeight::SemiBold), Color::Rgb(47, 84, 150)},
                       TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
        float ey = vis.bounds.y + 30.0F * z;
        for (std::size_t ei = 0; ei < vis.toc->entries.size(); ++ei) {
          const auto& entry = vis.toc->entries[ei];
          const float ind = static_cast<float>(entry.level > 1 ? (entry.level - 1) * 14 : 0) * z;
          const float lx = vis.bounds.x + pad_x + ind;
          const float rx = vis.bounds.x + vis.bounds.width - pad_x;
          const float pn_w = vis.toc->show_page_numbers ? (26.0F * z) : 0.0F;
          const float max_title_w = std::max(40.0F, (rx - pn_w - 6.0F * z) - lx);
          const float measured_w = (ei < vis.toc_entry_widths.size())
                                       ? std::min(max_title_w, vis.toc_entry_widths[ei])
                                       : std::min(max_title_w, static_cast<float>(entry.title.size()) * 5.2F * z);
          const float fsz = (entry.level <= 1 ? 11.0F : 10.5F) * z;
          const FontWeight fw = (entry.level <= 1) ? FontWeight::Medium : FontWeight::Regular;
          paint.DrawText({lx, ey, max_title_w, 19.0F * z}, entry.title,
                         TextStyle{Font::System(fsz).WithWeight(fw), Color::Rgb(31, 35, 40)},
                         TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
          if (vis.toc->show_page_numbers) {
            const float dot_start = lx + measured_w + 5.0F * z;
            const float dot_end = rx - pn_w - 4.0F * z;
            const float dot_y = ey + 13.0F * z;
            for (float dx = dot_start; dx < dot_end; dx += 4.5F * z) {
              paint.DrawRect({dx, dot_y, 1.15F * z, 1.15F * z}, Color::Rgb(148, 156, 168));
            }
            paint.DrawText({rx - pn_w, ey, pn_w, 19.0F * z}, std::to_string(entry.page_number),
                           TextStyle{Font::System(10.5F * z), Color::Rgb(31, 35, 40)},
                           TextLayoutOptions{.align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center});
          }
          ey += 20.0F * z;
        }
      }
      if (shared_->options.editable && vis.block_index == cur_sel_blk &&
          (vis.kind == BlockKind::Image || vis.kind == BlockKind::Chart ||
           vis.kind == BlockKind::Video || vis.kind == BlockKind::Shape)) {
        const Rect& b = vis.bounds;
        paint.DrawBorder(b, accent, StrokeStyle{.width = 1.6F});
        const std::array<Point, 8> handles = {{
            {b.x, b.y}, {b.x + b.width * 0.5F, b.y}, {b.x + b.width, b.y},
            {b.x + b.width, b.y + b.height * 0.5F}, {b.x + b.width, b.y + b.height},
            {b.x + b.width * 0.5F, b.y + b.height}, {b.x, b.y + b.height}, {b.x, b.y + b.height * 0.5F},
        }};
        for (Point hp : handles) {
          const Rect hr{hp.x - 4.0F, hp.y - 4.0F, 8.0F, 8.0F};
          paint.DrawRect(hr, Color::White(), CornerRadii{1.5F});
          paint.DrawBorder(hr, accent, StrokeStyle{.width = 1.3F}, CornerRadii{1.5F});
        }
      }
    }
    if (visual_resize_drag_) {
      paint.DrawRect(visual_resize_drag_->cur_bounds, Color::Rgb(43, 87, 154, 0.08F));
      paint.DrawBorder(visual_resize_drag_->cur_bounds, accent, StrokeStyle{.width = 1.6F});
    }

    // 3. Paint Table Cell backgrounds + borders + active-table '+' edge buttons
    const TextSelection sel = client_->CurrentDocSelection();
    const TextRange sel_range = sel.Range();
    const bool has_range_sel = !sel.IsCollapsed();
    const std::size_t sel_start_slot = has_range_sel ? layout.SlotIndexForDocOffset(sel_range.start) : 0;
    const std::size_t sel_end_slot = has_range_sel ? layout.SlotIndexForDocOffset(sel_range.end) : 0;
    const bool multi_slot_sel = has_range_sel && (sel_start_slot != sel_end_slot);
    const Color sel_fill = node.IsFocused() ? Color::Rgb(43, 87, 154, 0.22F) : Color::Rgb(43, 87, 154, 0.12F);

    auto is_full_cell_highlighted = [&](std::size_t si, const WordSlot& sl) -> bool {
      if (!multi_slot_sel || !sl.is_table_cell) return false;
      if (si > sel_start_slot && si < sel_end_slot) return true;
      if (si == sel_start_slot && sel_range.start <= sl.doc_start) return true;
      if (si == sel_end_slot && sel_range.end >= sl.doc_end) return true;
      return false;
    };

    const std::size_t sel_blk = shared_->controller.Word().SelectedBlockIndex();
    const auto [sel_tr, sel_tc] = shared_->controller.Word().SelectedTableCell();
    for (std::size_t si = 0; si < layout.slots.size(); ++si) {
      const auto& sl = layout.slots[si];
      if (!sl.is_table_cell || !sl.Intersects(visible)) continue;
      const bool active_cell = !multi_slot_sel && (sl.block_index == sel_blk && sl.row == sel_tr && sl.col == sel_tc);
      sl.ForEachFragment([&](const WordFragment& part) {
        if (!part.box_rect.Intersects(visible)) return;
        paint.DrawRect(part.box_rect, sl.cell_fill);
        if (is_full_cell_highlighted(si, sl)) {
          paint.DrawRect(part.box_rect, sel_fill);
        }
        if (sl.table_show_borders && sl.table_border_preset == TableBorderPreset::All) {
          paint.DrawBorder(part.box_rect, sl.table_border_color, StrokeStyle{.width = sl.table_border_width});
        } else if (sl.table_border_preset == TableBorderPreset::None && shared_->options.editable &&
                   sl.block_index == sel_blk) {
          paint.DrawBorder(part.box_rect, Color::Rgb(220, 226, 236), StrokeStyle{.width = 0.5F});
        }
        auto draw_cell_edge = [&](Point p0, Point p1, CellBorderStyle st) {
          if (st == CellBorderStyle::None) return;
          const float lw = (st == CellBorderStyle::Thick) ? 2.4F : (st == CellBorderStyle::Medium ? 1.5F : 0.9F);
          if (st == CellBorderStyle::Double) {
            const bool horiz = std::fabs(p1.y - p0.y) < 0.5F;
            const float dx = horiz ? 0.0F : 1.3F;
            const float dy = horiz ? 1.3F : 0.0F;
            paint.DrawLine({p0.x - dx, p0.y - dy}, {p1.x - dx, p1.y - dy}, sl.cell_border_color, StrokeStyle{.width = 0.7F});
            paint.DrawLine({p0.x + dx, p0.y + dy}, {p1.x + dx, p1.y + dy}, sl.cell_border_color, StrokeStyle{.width = 0.7F});
          } else if (st == CellBorderStyle::Dashed) {
            const float total = std::hypot(p1.x - p0.x, p1.y - p0.y);
            const float step = 6.0F;
            for (float d = 0.0F; d < total; d += step) {
              const float t0 = d / std::max(1.0F, total);
              const float t1 = std::min(1.0F, (d + 3.5F) / std::max(1.0F, total));
              paint.DrawLine({p0.x + (p1.x - p0.x) * t0, p0.y + (p1.y - p0.y) * t0},
                             {p0.x + (p1.x - p0.x) * t1, p0.y + (p1.y - p0.y) * t1},
                             sl.cell_border_color, StrokeStyle{.width = lw});
            }
          } else {
            paint.DrawLine(p0, p1, sl.cell_border_color, StrokeStyle{.width = lw});
          }
        };
        const Rect& br = part.box_rect;
        draw_cell_edge({br.x, br.y}, {br.x + br.width, br.y}, sl.cell_border_top);
        draw_cell_edge({br.x, br.y + br.height}, {br.x + br.width, br.y + br.height}, sl.cell_border_bottom);
        draw_cell_edge({br.x, br.y}, {br.x, br.y + br.height}, sl.cell_border_left);
        draw_cell_edge({br.x + br.width, br.y}, {br.x + br.width, br.y + br.height}, sl.cell_border_right);
        draw_cell_edge({br.x, br.y}, {br.x + br.width, br.y + br.height}, sl.cell_border_diag_down);
        draw_cell_edge({br.x, br.y + br.height}, {br.x + br.width, br.y}, sl.cell_border_diag_up);
        if (!sl.cell_nested_tables.empty()) {
          float ny = br.y + sl.cell_text_h + 2.0F * z;
          const float nx = br.x + 5.0F * z;
          const float nw = std::max(24.0F, br.width - 10.0F * z);
          for (const auto& nt : sl.cell_nested_tables) {
            const std::size_t nc = std::max<std::size_t>(1, nt.ColCount());
            const float ncw = nw / static_cast<float>(nc);
            const float nrh = 16.0F * z;
            for (std::size_t nr = 0; nr < nt.rows.size(); ++nr) {
              if (ny + nrh > br.y + br.height - 2.0F) break;
              for (std::size_t c = 0; c < nc; ++c) {
                const Rect cr{nx + static_cast<float>(c) * ncw, ny, ncw, nrh};
                paint.DrawRect(cr, nt.rows[nr].is_header_row ? Color::Rgb(241, 245, 251) : Color::White());
                paint.DrawBorder(cr, Color::Rgb(186, 196, 210), StrokeStyle{.width = 0.65F});
                if (c < nt.rows[nr].cells.size()) {
                  paint.DrawText({cr.x + 3.0F, cr.y + 1.0F, std::max(4.0F, cr.width - 6.0F), cr.height - 2.0F},
                                 nt.rows[nr].cells[c].PlainText(),
                                 TextStyle{Font::System(8.5F * z).WithWeight(nt.rows[nr].is_header_row ? FontWeight::SemiBold : FontWeight::Regular),
                                           Color::Rgb(34, 42, 54)},
                                 TextLayoutOptions{.align = TextAlign::Leading, .vertical_align = TextVerticalAlign::Center});
                }
              }
              ny += nrh;
            }
            ny += 4.0F * z;
          }
        }
        if (active_cell && sl.cell_fill.alpha < 0.01F) {
          paint.DrawRect(part.box_rect, Color::Rgb(43, 87, 154, 0.035F));
        }
      });
    }
    // Paint repeating table header rows on continuation pages
    for (const auto& rh : layout.repeat_headers) {
      if (!rh.box_rect.Intersects(visible)) continue;
      paint.DrawRect(rh.box_rect, rh.fill);
      if (rh.show_borders && rh.border_preset == TableBorderPreset::All) {
        paint.DrawBorder(rh.box_rect, rh.border_color, StrokeStyle{.width = rh.border_width});
      }
      if (rh.layout) {
        paint.PushClip(rh.box_rect);
        rh.layout->Paint(paint, rh.text_origin);
        paint.PopClip();
      }
    }

    // Paint OuterBox and ThreeLine (academic three-line table) borders at the table level
    for (const auto& tm : layout.tables) {
      if (!tm.bounds.Intersects(visible)) continue;
      if (tm.border_preset == TableBorderPreset::OuterBox) {
        paint.DrawBorder(tm.bounds, tm.border_color, StrokeStyle{.width = 1.1F});
        if (tm.has_header_row && tm.row_y.size() >= 2) {
          paint.DrawLine({tm.bounds.x, tm.row_y[1]}, {tm.bounds.x + tm.bounds.width, tm.row_y[1]},
                         tm.border_color, StrokeStyle{.width = 0.9F});
        }
      } else if (tm.border_preset == TableBorderPreset::ThreeLine) {
        const Color line_c = Color::Rgb(34, 42, 54);
        paint.DrawLine({tm.bounds.x, tm.bounds.y}, {tm.bounds.x + tm.bounds.width, tm.bounds.y},
                       line_c, StrokeStyle{.width = 1.7F});
        if (tm.row_y.size() >= 2) {
          paint.DrawLine({tm.bounds.x, tm.row_y[1]}, {tm.bounds.x + tm.bounds.width, tm.row_y[1]},
                         line_c, StrokeStyle{.width = 0.9F});
        }
        paint.DrawLine({tm.bounds.x, tm.bounds.y + tm.bounds.height},
                       {tm.bounds.x + tm.bounds.width, tm.bounds.y + tm.bounds.height},
                       line_c, StrokeStyle{.width = 1.7F});
      } else if (tm.border_preset == TableBorderPreset::Custom) {
        const StrokeStyle st{.width = tm.border_width};
        const auto& s = tm.border_sides;
        const float x0 = tm.bounds.x;
        const float x1 = tm.bounds.x + tm.bounds.width;
        const float y0 = tm.bounds.y;
        const float y1 = tm.bounds.y + tm.bounds.height;
        if (s.top) paint.DrawLine({x0, y0}, {x1, y0}, tm.border_color, st);
        if (s.bottom) paint.DrawLine({x0, y1}, {x1, y1}, tm.border_color, st);
        if (s.left) paint.DrawLine({x0, y0}, {x0, y1}, tm.border_color, st);
        if (s.right) paint.DrawLine({x1, y0}, {x1, y1}, tm.border_color, st);
        if (s.inside_h) {
          for (std::size_t ri = 1; ri + 1 < tm.row_y.size(); ++ri) {
            paint.DrawLine({x0, tm.row_y[ri]}, {x1, tm.row_y[ri]}, tm.border_color, st);
          }
        }
        if (s.inside_v) {
          for (std::size_t ci = 1; ci + 1 < tm.col_x.size(); ++ci) {
            paint.DrawLine({tm.col_x[ci], y0}, {tm.col_x[ci], y1}, tm.border_color, st);
          }
        }
      }
    }
    // Live accent guide line while dragging a table column/row divider
    if (resize_drag_) {
      if (resize_drag_->is_col) {
        paint.DrawLine({resize_drag_->cur_doc_pos, resize_drag_->table_bounds.y - 4.0F},
                       {resize_drag_->cur_doc_pos, resize_drag_->table_bounds.y + resize_drag_->table_bounds.height + 4.0F},
                       accent, StrokeStyle{.width = 1.8F});
      } else {
        paint.DrawLine({resize_drag_->table_bounds.x - 4.0F, resize_drag_->cur_doc_pos},
                       {resize_drag_->table_bounds.x + resize_drag_->table_bounds.width + 4.0F, resize_drag_->cur_doc_pos},
                       accent, StrokeStyle{.width = 1.8F});
      }
    }
    if (shared_->options.editable && !multi_slot_sel) {
      for (const auto& tm : layout.tables) {
        if (tm.block_index != sel_blk || !tm.bounds.Intersects(visible)) continue;
        auto draw_plus = [&](Rect r) {
          paint.DrawRect(r, Color::Rgb(232, 240, 254), CornerRadii{9.0F});
          paint.DrawBorder(r, Color::Rgb(166, 195, 236), StrokeStyle{.width = 1.0F}, CornerRadii{9.0F});
          const float cx = r.x + r.width * 0.5F;
          const float cy = r.y + r.height * 0.5F;
          paint.DrawLine({cx - 4.0F, cy}, {cx + 4.0F, cy}, accent, StrokeStyle{.width = 1.4F});
          paint.DrawLine({cx, cy - 4.0F}, {cx, cy + 4.0F}, accent, StrokeStyle{.width = 1.4F});
        };
        draw_plus(tm.add_col_btn);
        draw_plus(tm.add_row_btn);
      }
    }

    // 4. Paint Paragraph backgrounds, Quote accent bars, list markers, exact word-level search hits, and selection
    const std::string search_q = shared_->controller.SearchQuery();
    const auto search_matches = shared_->controller.SearchMatches();
    const std::size_t active_match_idx = shared_->controller.ActiveSearchMatchIndex();
    const auto* active = active_match_idx < search_matches.size() ? &search_matches[active_match_idx] : nullptr;
    const auto active_match_blk = active && active->kind == SearchMatchKind::Content ? active->block_index : std::nullopt;

    // Collect unresolved comment anchor block indices for in-body comment highlighting
    std::unordered_set<std::size_t> commented_blocks;
    if (shared_->controller.Word().ShowComments() && doc && doc->AsWord()) {
      for (const auto& cm : doc->AsWord()->comments) {
        if (cm.resolved) continue;
        if (auto block = internal::WordCommentBlock(cm.anchor)) {
          commented_blocks.insert(*block);
        }
      }
    }

    for (const auto& sl : layout.slots) {
      if (sl.is_table_cell || !sl.Intersects(visible)) continue;
      const bool has_comment = commented_blocks.contains(sl.block_index);
      sl.ForEachFragment([&](const WordFragment& part) {
        if (!part.box_rect.Intersects(visible)) return;
        if (sl.is_textbox) {
          // Word / WPS native TextBox: pure white fill + crisp sharp 1px neutral border (accent when selected)
          const bool active_tb = (sl.block_index == sel_blk);
          paint.DrawRect(part.box_rect, Color::White());
          paint.DrawBorder(part.box_rect, active_tb ? accent : Color::Rgb(140, 148, 160),
                           StrokeStyle{.width = active_tb ? 1.4F : 0.9F});
        } else if (sl.shading.alpha > 0.01F) {
          paint.DrawRect(part.box_rect, sl.shading);
        }
        if (has_comment) {
          paint.DrawRect(part.box_rect, Color::Rgb(254, 243, 199, 0.52F));
          paint.DrawRect({part.box_rect.x + part.box_rect.width - 3.0F * z, part.box_rect.y + 1.0F,
                          3.0F * z, std::max(10.0F, part.box_rect.height - 2.0F)},
                         Color::Rgb(217, 119, 6));
        }
        if (sl.has_tracked_changes && shared_->controller.Word().ShowTrackedChanges() &&
            part.page_index < layout.pages.size()) {
          // Word / WPS left-margin revision change bar
          const float bar_x = layout.pages[part.page_index].content_rect.x - 14.0F * z;
          paint.DrawRect({bar_x, part.box_rect.y + 1.0F, 2.0F * z, std::max(10.0F, part.box_rect.height - 2.0F)},
                         Color::Rgb(181, 8, 46));
        }
        if (sl.is_quote) {
          paint.DrawRect({part.box_rect.x, part.box_rect.y, 3.0F * z, std::max(12.0F, part.box_rect.height)},
                         accent);
        }
      });
      if (!sl.marker_text.empty()) {
        if (sl.is_checklist) {
          const float bs = std::clamp(11.5F * z, 9.0F, 16.0F);
          const Rect cb{sl.marker_rect.x + sl.marker_rect.width - bs - 2.0F * z,
                        sl.marker_rect.y + (sl.marker_rect.height - bs) * 0.5F, bs, bs};
          paint.DrawRect(cb, paper_bg);
          paint.DrawBorder(cb, sl.checklist_checked ? accent : Color::Rgb(86, 94, 106), StrokeStyle{.width = 1.1F});
          if (sl.checklist_checked) {
            Path chk;
            chk.MoveTo({cb.x + bs * 0.20F, cb.y + bs * 0.52F});
            chk.LineTo({cb.x + bs * 0.42F, cb.y + bs * 0.76F});
            chk.LineTo({cb.x + bs * 0.82F, cb.y + bs * 0.24F});
            paint.StrokePath(chk, accent, StrokeStyle{.width = 1.5F * z});
          }
        } else {
          paint.DrawText(sl.marker_rect, sl.marker_text,
                         TextStyle{Font::System(sl.marker_font_px), Color::Rgb(56, 64, 76)},
                         TextLayoutOptions{.align = TextAlign::Trailing, .vertical_align = TextVerticalAlign::Center});
        }
      }
      if (shared_->controller.Word().ShowFormattingMarks() && sl.layout) {
        const Rect cr = sl.ToCanvas(sl.layout->CaretRect(TextPosition{sl.Length(), TextAffinity::Downstream}));
        paint.DrawText({cr.x + 2.0F, cr.y, 14.0F * z, std::max(14.0F * z, cr.height)},
                       "\xC2\xB6", TextStyle{Font::System(10.5F * z), Color::Rgb(118, 152, 206)});
      }
    }

    // Exact word-level search match highlight (amber-orange for focused match, yellow for others)
    if (!search_q.empty()) {
      const SearchOptions sopts = shared_->controller.ActiveSearchOptions();
      for (const auto& sl : layout.slots) {
        if (!sl.layout || !sl.Intersects(visible) || sl.plain_text.empty()) continue;
        const auto spans = FindQuerySpans(sl.plain_text, search_q, sopts);
        bool first_in_active = (active_match_blk && *active_match_blk == sl.block_index);
        for (const auto& [b0, b1] : spans) {
          const TextOffset u0 = static_cast<TextOffset>(Utf8ToUtf16Len(std::string_view(sl.plain_text).substr(0, b0)));
          const TextOffset u1 = static_cast<TextOffset>(Utf8ToUtf16Len(std::string_view(sl.plain_text).substr(0, b1)));
          const Color hit_col = first_in_active ? Color::Rgb(255, 168, 38, 0.72F) : Color::Rgb(255, 240, 128, 0.75F);
          first_in_active = false;
          for (Rect hr : sl.layout->RangeRects(TextRange{u0, u1})) {
            hr = sl.ToCanvas(hr);
            if (hr.Intersects(visible)) {
              paint.DrawRect(hr, hit_col, CornerRadii{2.0F});
            }
          }
        }
      }
    }

    if (has_range_sel) {
      for (std::size_t si = 0; si < layout.slots.size(); ++si) {
        const auto& sl = layout.slots[si];
        if (!sl.layout || !sl.Intersects(visible)) continue;
        if (sel_range.end <= sl.doc_start || sel_range.start >= sl.doc_end) continue;
        if (is_full_cell_highlighted(si, sl)) continue;
        const TextOffset ls = std::max<TextOffset>(0, sel_range.start - sl.doc_start);
        const TextOffset le = std::min<TextOffset>(sl.Length(), sel_range.end - sl.doc_start);
        if (ls >= le) continue;
        for (Rect sr : sl.layout->RangeRects(TextRange{ls, le})) {
          sr = sl.ToCanvas(sr);
          if (sr.Intersects(visible)) {
            paint.DrawRect(sr, sel_fill);
          }
        }
      }
    }

    for (const auto& sl : layout.slots) {
      if (!sl.layout) continue;
      sl.ForEachFragment([&](const WordFragment& part) {
        if (!part.box_rect.Intersects(visible)) return;
        const bool clip = sl.is_table_cell || !sl.continuations.empty();
        if (clip) paint.PushClip(part.box_rect);
        sl.layout->Paint(paint, part.text_origin);
        if (clip) paint.PopClip();
      });
    }

    for (const auto& vis : layout.visuals) {
      if (vis.kind == BlockKind::Image && vis.wrap == ImageWrapMode::InFrontOfText && vis.bounds.Intersects(visible)) {
        paint.DrawRect({vis.bounds.x + 2.0F, vis.bounds.y + 4.0F, vis.bounds.width, vis.bounds.height},
                       Color::Rgb(15, 23, 42, 0.16F), CornerRadii{5.0F});
        paint_image(vis);
      }
    }

    // 5b. Paint pre-shaped MicroTeX Equations (O(1) cached TextLayout replay; mainstream Word visual states)
    for (const auto& eq : layout.equations) {
      if (!eq.bounds.Intersects(visible)) continue;
      const auto key = std::make_pair(eq.block_index, eq.expr_index);
      const bool is_selected = shared_->selected_equation.has_value() && *shared_->selected_equation == key;
      const bool is_hovered = !is_selected && hovered_equation_.has_value() && *hovered_equation_ == key;
      const Rect& mb = eq.bounds;
      if (is_selected) {
        // Mainstream Word Equation Content Control Frame: subtle accent wash + crisp thin border + left grip + right chevron
        paint.DrawRect(mb, Color::Rgb(43, 87, 154, 0.045F), CornerRadii{3.0F});
        paint.DrawBorder(mb, Color::Rgb(43, 87, 154, 0.72F), StrokeStyle{.width = 1.0F}, CornerRadii{3.0F});
        const float lw = 13.0F * z;
        const Rect grip{mb.x + 0.5F, mb.y + 0.5F, lw, std::max(0.0F, mb.height - 1.0F)};
        paint.DrawRect(grip, Color::Rgb(219, 231, 248, 0.92F), CornerRadii{2.5F, 0.0F, 0.0F, 2.5F});
        const float gx = grip.x + grip.width * 0.5F;
        const float gy_mid = grip.y + grip.height * 0.5F;
        for (int di = -1; di <= 1; ++di) {
          paint.DrawRect({gx - 1.1F, gy_mid + static_cast<float>(di) * 3.6F * z - 1.1F, 2.2F, 2.2F},
                         Color::Rgb(86, 118, 168), CornerRadii{1.1F});
        }
        const Rect dd{eq.dropdown_rect.x, mb.y + 0.5F, std::max(0.0F, eq.dropdown_rect.width - 0.5F),
                      std::max(0.0F, mb.height - 1.0F)};
        paint.DrawRect(dd, Color::Rgb(233, 241, 252, 0.92F), CornerRadii{0.0F, 2.5F, 2.5F, 0.0F});
        paint.DrawLine({dd.x, mb.y}, {dd.x, mb.y + mb.height}, Color::Rgb(168, 196, 236), StrokeStyle{.width = 0.85F});
        paint.DrawText(dd, "\xE2\x96\xBE",
                       TextStyle{Font::System(9.5F * z), Color::Rgb(43, 87, 154)},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      } else if (is_hovered) {
        paint.DrawRect(mb, Color::Rgb(15, 23, 42, 0.038F), CornerRadii{3.0F});
        paint.DrawBorder(mb, Color::Rgb(203, 213, 225, 0.9F), StrokeStyle{.width = 0.85F}, CornerRadii{3.0F});
      }
      if (eq.batch && eq.batch->ok) {
        eq.batch->Paint(paint, eq.content_origin.x, eq.content_origin.y);
      } else {
        paint.DrawText({mb.x + 16.0F * z, mb.y, std::max(20.0F, mb.width - 36.0F * z), mb.height}, eq.expression,
                       TextStyle{Font::System(11.5F * z).WithSlant(FontSlant::Italic), Color::Rgb(28, 33, 41)},
                       TextLayoutOptions{.align = TextAlign::Center, .vertical_align = TextVerticalAlign::Center});
      }
    }

    // 6. Paint IME composition underline
    if (const auto comp = client_->CompositionRange()) {
      for (const Rect& cr : layout.RangeRects(*comp)) {
        paint.DrawRect({cr.x, cr.y + cr.height - 1.5F, cr.width, 1.5F}, accent);
      }
    }

    // 7. Paint live blinking rich-text caret! (Suppressed while a Word Equation Content Control is selected)
    if (shared_->options.editable && node.IsFocused() && sel.IsCollapsed() &&
        !shared_->selected_equation.has_value() &&
        client_->HeaderFooterMode() == WordRichClient::HeaderFooterEditMode::None &&
        (caret_visible_ || client_->CompositionRange().has_value())) {
      Rect caret = layout.CaretRect({sel.active, sel.affinity});
      caret.width = 1.8F;
      paint.DrawRect(caret, accent);
    }

    // Dim document body subtly when editing Header or Footer in-place
    if (layout.page_mode &&
        (shared_->controller.Word().HeaderFooterEditMode() != HeaderFooterEditTarget::None ||
         client_->HeaderFooterMode() != WordRichClient::HeaderFooterEditMode::None)) {
      for (const auto& pg : layout.pages) {
        if (pg.content_rect.Intersects(visible)) {
          paint.DrawRect(pg.content_rect, Color{paper_bg.red, paper_bg.green, paper_bg.blue, 0.48F});
        }
      }
    }

    // 8. Paint anchored modern Word / WPS Margin Comment Cards beside A4 pages when Comments view is enabled
    if (layout.page_mode && shared_->controller.Word().ShowComments() && !word.comments.empty() && !layout.pages.empty()) {
      auto estimate_wrapped_h = [](std::string_view text, float max_w, float font_px) -> float {
        if (text.empty()) return 0.0F;
        float visual_w = 0.0F;
        int lines = 1;
        for (std::size_t i = 0; i < text.size();) {
          const unsigned char ch = static_cast<unsigned char>(text[i]);
          if (ch == '\n') {
            ++lines;
            visual_w = 0.0F;
            ++i;
            continue;
          }
          const float cw = (ch < 0x80U) ? (0.58F * font_px) : (1.02F * font_px);
          const std::size_t clen = (ch < 0x80U) ? 1 : (((ch & 0xE0U) == 0xC0U) ? 2 : (((ch & 0xF0U) == 0xE0U) ? 3 : 4));
          if (visual_w + cw > max_w && visual_w > 0.0F) {
            ++lines;
            visual_w = cw;
          } else {
            visual_w += cw;
          }
          i += std::min(clen, text.size() - i);
        }
        return static_cast<float>(lines) * (font_px * 1.42F) + 4.0F;
      };
      float last_bottom = 0.0F;
      for (std::size_t i = 0; i < word.comments.size(); ++i) {
        const auto& c = word.comments[i];
        const bool selected = active && active->comment_index == i;
        std::size_t target_page = 0;
        float anchor_y = layout.pages.front().content_rect.y;
        if (auto block = internal::WordCommentBlock(c.anchor)) {
          if (auto ps = layout.FindParagraphSlot(*block)) {
            anchor_y = layout.slots[*ps].box_rect.y;
            target_page = std::min(layout.slots[*ps].page_index, layout.pages.size() - 1);
          }
        }
        const float right_edge = layout.pages[target_page].paper_rect.x + layout.pages[target_page].paper_rect.width;
        const float avail_w = bounds.width - right_edge - 18.0F;
        if (avail_w < 130.0F) continue;
        const float card_w = std::min(204.0F, avail_w);
        const float card_x = right_edge + 12.0F;
        const float inner_w = std::max(40.0F, card_w - 20.0F);
        const float body_h = std::max(18.0F, estimate_wrapped_h(c.text, inner_w, 10.5F));
        const std::string reply_txt = c.replies.empty()
                                          ? std::string{}
                                          : (selected && active->kind == SearchMatchKind::CommentReply &&
                                                     active->reply_index < c.replies.size()
                                                 ? c.replies[active->reply_index]
                                                 : c.replies.back());
        const float reply_h = reply_txt.empty() ? 0.0F : (8.0F + estimate_wrapped_h(reply_txt, inner_w, 9.5F));
        const float ch = 26.0F + body_h + reply_h + 8.0F;
        const float cy = std::max(anchor_y, last_bottom + 8.0F);
        const Rect card{card_x, cy, card_w, ch};
        last_bottom = cy + ch;
        if (!card.Intersects(visible)) continue;
        const Color bar_col = c.resolved ? Color::Rgb(164, 174, 188) : Color::Rgb(217, 119, 6);
        const Color br = selected ? accent : Color::Rgb(218, 224, 234);
        paint.DrawLine({right_edge - 4.0F, anchor_y + 10.0F}, {card_x, cy + 12.0F},
                       Color{bar_col.red, bar_col.green, bar_col.blue, 0.55F}, StrokeStyle{.width = 0.9F});
        paint.DrawShadow(card, Color::Rgb(15, 23, 42, 0.08F), {}, 6.0F, 4.0F);
        paint.DrawRect(card, Color::White(), CornerRadii{4.0F});
        paint.DrawRect({card.x, card.y, 3.0F, card.height}, bar_col, CornerRadii{4.0F, 0.0F, 0.0F, 4.0F});
        paint.DrawBorder(card, br, StrokeStyle{.width = selected ? 1.5F : 0.85F}, CornerRadii{4.0F});
        const auto& author = c.author.empty() ? labels_.reviewer : c.author;
        const auto hdr = c.resolved ? FormatPaintLabel(labels_.resolved, author) : author;
        paint.DrawText({card.x + 11.0F, card.y + 7.0F, inner_w, 15.0F}, hdr,
                       TextStyle{Font::System(10.5F).WithWeight(FontWeight::SemiBold),
                                 c.resolved ? Color::Rgb(110, 120, 132) : Color::Rgb(31, 35, 40)});
        paint.DrawText({card.x + 11.0F, card.y + 25.0F, inner_w, body_h + 4.0F}, c.text,
                       TextStyle{Font::System(10.5F), Color::Rgb(60, 68, 80)},
                       TextLayoutOptions{.wrap = TextWrap::Word});
        if (!reply_txt.empty()) {
          const float ry = card.y + 25.0F + body_h + 4.0F;
          paint.DrawLine({card.x + 11.0F, ry - 3.0F}, {card.x + card.width - 9.0F, ry - 3.0F},
                         Color::Rgb(234, 238, 244), StrokeStyle{.width = 0.8F});
          paint.DrawText({card.x + 11.0F, ry + 1.0F, inner_w, reply_h}, reply_txt,
                         TextStyle{Font::System(9.5F), Color::Rgb(92, 102, 116)},
                         TextLayoutOptions{.wrap = TextWrap::Word});
        }
      }
    }

    paint.PopTransform();
    paint.PopClip();
  }

private:
  void SetCursor(PointerCursorKind next) {
    const PointerCursorKind cur = shared_->cursor_kind;
    if (cur != next) {
      shared_->cursor_kind = next;
    }
  }

  static PointerCursorKind CursorForVisualHandle(std::size_t handle_idx) {
    switch (handle_idx) {
      case 0:
      case 4: return PointerCursorKind::ResizeNorthWestSouthEast;
      case 2:
      case 6: return PointerCursorKind::ResizeNorthEastSouthWest;
      case 1:
      case 5: return PointerCursorKind::ResizeVertical;
      case 3:
      case 7: return PointerCursorKind::ResizeHorizontal;
      default: return PointerCursorKind::Default;
    }
  }

  PointerCursorKind ResolveHoverCursor(Point node_pt) const {
    if (!client_ || !client_->Layout().valid) {
      return shared_->options.editable ? PointerCursorKind::Text : PointerCursorKind::Default;
    }
    const auto& layout = client_->Layout();
    const Point doc_pt = client_->NodeToDoc(node_pt);

    if (shared_->options.editable) {
      const std::size_t sel_blk = shared_->controller.Word().SelectedBlockIndex();

      // 1. Table edge "+" add-row / add-col buttons
      for (const auto& tm : layout.tables) {
        if (tm.block_index == sel_blk &&
            (tm.add_row_btn.Contains(doc_pt) || tm.add_col_btn.Contains(doc_pt))) {
          return PointerCursorKind::Hand;
        }
      }

      // 2. Table column dividers (ResizeHorizontal) and row bottom edges (ResizeVertical)
      constexpr float kHitSlop = 4.5F;
      for (const auto& tm : layout.tables) {
        if (doc_pt.y >= tm.bounds.y && doc_pt.y <= tm.bounds.y + tm.bounds.height) {
          for (std::size_t c = 0; c < tm.col_widths.size() && c + 1 < tm.col_x.size(); ++c) {
            if (std::fabs(doc_pt.x - tm.col_x[c + 1]) <= kHitSlop) {
              return PointerCursorKind::ResizeHorizontal;
            }
          }
        }
        if (doc_pt.x >= tm.bounds.x && doc_pt.x <= tm.bounds.x + tm.bounds.width) {
          for (std::size_t r = 0; r < tm.row_heights.size() && r + 1 < tm.row_y.size(); ++r) {
            if (std::fabs(doc_pt.y - tm.row_y[r + 1]) <= kHitSlop) {
              return PointerCursorKind::ResizeVertical;
            }
          }
        }
      }

      // 2b. Word Equation frames
      for (const auto& eq : layout.equations) {
        if (eq.bounds.Contains(doc_pt)) {
          return PointerCursorKind::Hand;
        }
      }

      // 3. Visual object (Image / Chart / Video / TOC / Break markers) 8 resize handles & body
      for (const auto& vis : layout.visuals) {
        if (vis.kind == BlockKind::Toc || vis.kind == BlockKind::Shape || vis.kind == BlockKind::ContentControl) {
          if (vis.bounds.Contains(doc_pt)) return PointerCursorKind::Hand;
          continue;
        }
        if (vis.kind == BlockKind::PageBreak || vis.kind == BlockKind::ColumnBreak ||
            vis.kind == BlockKind::SectionBreak) {
          if ((!layout.page_mode || shared_->controller.Word().ShowFormattingMarks() || vis.block_index == sel_blk) &&
              vis.bounds.Contains(doc_pt)) {
            return PointerCursorKind::Hand;
          }
          continue;
        }
        if (vis.kind != BlockKind::Image && vis.kind != BlockKind::Chart && vis.kind != BlockKind::Video) continue;
        if (vis.block_index == sel_blk) {
          const Rect& b = vis.bounds;
          const std::array<Point, 8> handles = {{
              {b.x, b.y}, {b.x + b.width * 0.5F, b.y}, {b.x + b.width, b.y},
              {b.x + b.width, b.y + b.height * 0.5F}, {b.x + b.width, b.y + b.height},
              {b.x + b.width * 0.5F, b.y + b.height}, {b.x, b.y + b.height}, {b.x, b.y + b.height * 0.5F},
          }};
          for (std::size_t hi = 0; hi < handles.size(); ++hi) {
            if (std::fabs(doc_pt.x - handles[hi].x) <= 7.0F && std::fabs(doc_pt.y - handles[hi].y) <= 7.0F) {
              return CursorForVisualHandle(hi);
            }
          }
        }
        if (vis.bounds.Contains(doc_pt)) {
          return PointerCursorKind::Hand;
        }
      }

      // 4. Checklist checkboxes
      for (const auto& sl : layout.slots) {
        if (!sl.is_table_cell && sl.is_checklist && sl.marker_rect.Contains(doc_pt)) {
          return PointerCursorKind::Hand;
        }
      }
    }

    // 5. Paper content area vs outer grey background
    if (!shared_->options.editable) {
      return PointerCursorKind::Default;
    }
    if (layout.page_mode) {
      for (const auto& pg : layout.pages) {
        if (pg.paper_rect.Contains(doc_pt)) {
          return PointerCursorKind::Text;
        }
      }
      return PointerCursorKind::Default;
    }
    return PointerCursorKind::Text;
  }

  std::shared_ptr<WordEditorState> shared_;
  WordPaintLabels labels_;
  std::shared_ptr<WordRichClient> client_;
  std::uint64_t observed_doc_rev_ = 0;
  std::uint64_t observed_ui_rev_ = 0;
  std::uint64_t observed_meta_rev_ = 0;
  std::optional<OfficeController> observed_controller_;
  std::uint64_t observed_local_rev_ = 0;
  bool observed_tracked_ = true;
  float observed_scroll_ = 0.0F;
  float observed_scroll_x_ = 0.0F;
  struct TableResizeDrag {
    std::int64_t pointer_id = 0;
    std::size_t block_index = 0;
    bool is_col = true;
    std::size_t index = 0;
    float start_doc_pos = 0.0F;
    float cur_doc_pos = 0.0F;
    float initial_size_px = 80.0F;
    Rect table_bounds{};
  };
  struct VisualResizeDrag {
    std::int64_t pointer_id = 0;
    std::size_t block_index = 0;
    BlockKind kind = BlockKind::Image;
    std::size_t handle_idx = 0;
    Point start_doc_pt{};
    Rect orig_bounds{};
    Rect cur_bounds{};
  };
  void BuildSemantics(SemanticBuilder& builder) const override {
    if (!shared_) return;
    const auto w = shared_->controller.Word();
    builder.SetOwner(Semantics{
        .role = SemanticRole::TextField,
        .label = "Word Document Page " + std::to_string(w.ActivePage()) + " of " + std::to_string(w.PageCount()),
    });
  }

  std::optional<VisualResizeDrag> visual_resize_drag_;
  std::optional<TableResizeDrag> resize_drag_;
  std::optional<std::int64_t> drag_pointer_id_;
  std::optional<Point> last_hover_pos_;
  std::optional<std::pair<std::size_t, std::size_t>> hovered_equation_;
  std::optional<std::size_t> hovered_visual_block_;
  Point drag_pos_{};
  std::chrono::steady_clock::time_point last_click_time_{};
  Point last_click_pos_{};
  int click_count_ = 0;
  std::optional<double> blink_start_;
  bool caret_visible_ = true;
  struct PendingTap {
    std::int64_t pointer_id = 0;
    Point down_pos{};
    float down_scroll_x = 0.0F;
    float down_scroll_y = 0.0F;
    std::chrono::steady_clock::time_point down_time{};
    bool shift = false;
    bool ctrl_or_meta = false;
    bool is_touch = false;
  };
  std::optional<PendingTap> pending_tap_;
  struct PendingZoomScroll {
    float target_x = 0.0F;
    float target_y = 0.0F;
    float expected_max_x = 0.0F;
    float expected_max_y = 0.0F;
    int frames_left = 0;
  };
  std::optional<PendingZoomScroll> pending_zoom_scroll_;
};

struct WordRichSurfaceModifier {
  using Extension = WordRichExtension;
  std::shared_ptr<WordEditorState> shared;
  WordPaintLabels labels;
  std::uint64_t doc_rev = 0;
  std::uint64_t ui_rev = 0;
  bool operator==(const WordRichSurfaceModifier&) const = default;
};

WordRichExtension::WordRichExtension(ViewNode& node, const WordRichSurfaceModifier& mod)
    : shared_(mod.shared), labels_(mod.labels), client_(std::make_shared<WordRichClient>(mod.shared)) {
  client_->AttachNode(node);
}

void WordRichExtension::Update(ViewNode& node, const WordRichSurfaceModifier& mod) {
  shared_ = mod.shared;
  labels_ = mod.labels;
  if (client_) {
    client_->AttachNode(node);
    client_->UpdateShared(mod.shared);
  }
  InvalidatePaint();
}

} // namespace

[[huxerui::composable]]
View WordRichDocumentSurface(OfficeController controller, WordViewOptions options,
                                      WordEditorCallbacks callbacks) {
  const std::uint64_t d_rev = ControllerAccess::DocRevision(controller);
  const std::uint64_t u_rev = ControllerAccess::UiRevision(controller);

  auto scroll = UseScrollController();
  auto scroll_x = UseScrollController();
  auto content_h = UseState<float>(1180.0F);
  auto content_w = UseState<float>(0.0F);
  auto cursor_kind = UseState<PointerCursorKind>(
      options.editable ? PointerCursorKind::Text : PointerCursorKind::Default);
  auto app_handle = UseApplication();
  auto editor_handle = UseViewHandle();
  auto win = UseWindow();

  auto shared_state = UseState(std::make_shared<WordEditorState>(WordEditorState{
      .controller = controller,
      .options = options,
      .callbacks = callbacks,
      .scroll = scroll,
      .scroll_x = scroll_x,
      .content_height = content_h,
      .content_width = content_w,
      .cursor_kind = cursor_kind,
      .clipboard = app_handle.Clipboard(),
      .editor_handle = editor_handle,
      .window = win,
  }));
  std::shared_ptr<WordEditorState> shared = shared_state;
  shared->controller = controller;
  shared->options = options;
  shared->callbacks = std::move(callbacks);
  shared->scroll = scroll;
  shared->scroll_x = scroll_x;
  shared->content_height = content_h;
  shared->content_width = content_w;
  shared->cursor_kind = cursor_kind;
  shared->clipboard = app_handle.Clipboard();
  shared->editor_handle = editor_handle;
  shared->window = win;

  const float h_val = content_h;
  const float w_val = content_w;
  const PointerCursorKind cur_cursor = cursor_kind;
  auto drop_tasks = UseTaskScope();
  return Column {
    ScrollView(
        Canvas([](PaintContext&, Size) {}).With(Frame{
            .width = std::max(1.0F, w_val),
            .height = std::max(600.0F, h_val),
        }))
        .ScrollBothAxes()
        .FillViewport()
        .Controller(Axis::Vertical, scroll)
        .Controller(Axis::Horizontal, scroll_x)
        .With(ScrollBar(), Grow(), Background(Color::Transparent())),
  }.With(
      Grow(),
      CrossAlign(CrossAxisAlignment::Stretch),
      Focusable{},
      editor_handle,
      PointerCursor(cur_cursor),
      FileDropTarget::Accepts(FileDropOptions{.extensions = {"png", "jpg", "jpeg"}, .allows_multiple = false}),
      WordRichSurfaceModifier{shared, WordPaintLabels{
          UseString(strings::hf_header_label), UseString(strings::hf_header_first), UseString(strings::hf_header_even),
          UseString(strings::hf_footer_label), UseString(strings::hf_footer_first), UseString(strings::hf_footer_even),
          UseString(strings::btn_page_break), UseString(strings::btn_column_break),
          UseString(strings::break_continuous), UseString(strings::break_next),
          UseString(strings::toc_title), UseString(strings::toc_update), UseString(strings::reviewer),
          UseString(strings::comment_resolved, "{0}"), UseString(strings::chart_series_fmt, "{0}")}, d_rev, u_rev})
      .On<FileDropEvents::Dropped>([controller, drop_tasks, editable = options.editable](
                                       const std::vector<FileReference>& files, const FileDropEvent&) {
        if (!editable || files.empty()) return;
        FileReference ref = files.front();
        drop_tasks.Launch([controller, ref = std::move(ref)]() -> Task<void> {
          auto bytes = co_await ref.ReadBytesAsync();
          if (!bytes.Succeeded() || bytes->empty()) co_return;
          const std::string name = ref.Name();
          const std::string mime = name.ends_with(".jpg") || name.ends_with(".jpeg") ? "image/jpeg" : "image/png";
          controller.Word().InsertImage(std::move(bytes.Value()), name, name, mime);
        });
      })
      .On<ViewEvents::ContextMenuRequested>([shared](Point window_pos) {
        if (shared->last_ctx_is_table) {
          if (shared->callbacks.on_table_context_menu) {
            shared->callbacks.on_table_context_menu(
                shared->last_ctx_block, shared->last_ctx_row, shared->last_ctx_col, window_pos);
          }
        } else if (shared->callbacks.on_paragraph_context_menu) {
          shared->callbacks.on_paragraph_context_menu(shared->last_ctx_block, window_pos);
        }
      })
      .On<ViewEvents::ScrollInput>([controller](const ScrollInputEvent& ev) {
        return HandleScrollZoom(controller, ev);
      });
}

} // namespace huxerui::office::internal
