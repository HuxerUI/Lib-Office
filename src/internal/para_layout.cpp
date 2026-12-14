#include "internal/para_layout.h"
#include "internal/paint.h"

#include <algorithm>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <string>
#include <string_view>
#include <utility>

namespace huxerui::office::internal {
namespace {

struct CodeUnit {
  TextOffset offset = 0;
  char32_t cp = 0;
};

std::vector<CodeUnit> DecodeUtf16Positions(std::string_view s) {
  std::vector<CodeUnit> out;
  out.reserve(s.size());
  TextOffset u16 = 0;
  std::size_t i = 0;
  while (i < s.size()) {
    const auto c = static_cast<unsigned char>(s[i]);
    char32_t cp = 0;
    std::size_t n = 1;
    if (c < 0x80) {
      cp = c;
    } else if ((c >> 5) == 0x6 && i + 1 < s.size()) {
      cp = ((c & 0x1F) << 6) | (static_cast<unsigned char>(s[i + 1]) & 0x3F);
      n = 2;
    } else if ((c >> 4) == 0xE && i + 2 < s.size()) {
      cp = ((c & 0x0F) << 12) | ((static_cast<unsigned char>(s[i + 1]) & 0x3F) << 6) |
           (static_cast<unsigned char>(s[i + 2]) & 0x3F);
      n = 3;
    } else if ((c >> 3) == 0x1E && i + 3 < s.size()) {
      cp = ((c & 0x07) << 18) | ((static_cast<unsigned char>(s[i + 1]) & 0x3F) << 12) |
           ((static_cast<unsigned char>(s[i + 2]) & 0x3F) << 6) | (static_cast<unsigned char>(s[i + 3]) & 0x3F);
      n = 4;
    } else {
      cp = 0xFFFD;
    }
    out.push_back({u16, cp});
    u16 += (cp >= 0x10000) ? 2 : 1;
    i += n;
  }
  return out;
}

bool HasCharAt(const std::vector<CodeUnit>& units, TextOffset offset, char32_t ch) {
  auto it = std::lower_bound(units.begin(), units.end(), offset,
                             [](const CodeUnit& u, TextOffset o) { return u.offset < o; });
  return it != units.end() && it->offset == offset && it->cp == ch;
}

} // namespace

ParagraphIndentGeometry ComputeParagraphIndentGeometry(float content_width, float left_indent, float right_indent,
                                                       float first_line_indent, float min_width) {
  const float left = std::max(0.0F, left_indent);
  const float right = std::max(0.0F, right_indent);
  const float first_x = std::max(0.0F, left + first_line_indent);
  const float rest_x = left;
  const float origin = std::min(first_x, rest_x);
  ParagraphIndentGeometry g;
  g.origin_shift = origin;
  g.first_offset = first_x - origin;
  g.rest_offset = rest_x - origin;
  const float avail = content_width - origin - right;
  g.first_width = std::max(min_width, avail - g.first_offset);
  g.rest_width = std::max(min_width, avail - g.rest_offset);
  return g;
}

float ResolveLineAdvance(float natural_height, double line_spacing, ParagraphLineHeight height, float point_scale) {
  const float distance = std::max(0.1F, static_cast<float>(height.points) * point_scale);
  if (height.rule == LineHeightRule::Exact) return distance;
  if (height.rule == LineHeightRule::AtLeast) return std::max(natural_height, distance);
  const double safe_ls = std::isfinite(line_spacing) ? std::clamp(line_spacing, 0.1, 20.0) : 1.0;
  return natural_height * static_cast<float>(safe_ls);
}

std::vector<float> DistributeJustifyGaps(float extra_width, std::size_t gap_count) {
  std::vector<float> gaps(gap_count, 0.0F);
  if (gap_count == 0 || !(extra_width > 0.0F)) return gaps;
  const float each = extra_width / static_cast<float>(gap_count);
  std::fill(gaps.begin(), gaps.end(), each);
  return gaps;
}

float ResolveTabStopX(float current_x, std::span<const TabStop> stops, float zoom, float default_interval) {
  for (const auto& st : stops) {
    const float x = static_cast<float>(st.position_pt) * zoom;
    if (x > current_x + 0.5F) return x;
  }
  const float interval = std::max(1.0F, default_interval);
  return (std::floor(current_x / interval) + 1.0F) * interval;
}

TabAlign ResolveTabStopAlign(float current_x, std::span<const TabStop> stops, float zoom) {
  for (const auto& st : stops) {
    if (static_cast<float>(st.position_pt) * zoom > current_x + 0.5F) return st.align;
  }
  return TabAlign::Left;
}

LineBox ResolveLineBox(const ParagraphIndentGeometry& indent, const ParagraphExclusion& exclusion, bool first_line,
                       float line_top, float min_width) {
  LineBox b;
  b.x = first_line ? indent.first_offset : indent.rest_offset;
  b.width = first_line ? indent.first_width : indent.rest_width;
  if (exclusion.Active() && line_top < exclusion.until_y) {
    const float shift = std::max(0.0F, exclusion.left_cut - b.x);
    b.x += shift;
    b.width -= shift + std::max(0.0F, exclusion.right_cut);
  }
  b.width = std::max(min_width, b.width);
  return b;
}

static AttributedText SliceAttributedText(const AttributedText& text, TextRange range) {
  const TextOffset len = text.Length();
  range.start = std::clamp<TextOffset>(range.start, 0, len);
  range.end = std::clamp<TextOffset>(range.end, range.start, len);
  std::string body = text.TextInRange(range);
  std::vector<TextStyleRange> styles;
  for (const auto& sr : text.StyleRanges()) {
    const TextOffset s = std::max(sr.range.start, range.start);
    const TextOffset e = std::min(sr.range.end, range.end);
    if (s < e) styles.push_back({{s - range.start, e - range.start}, sr.style});
  }
  std::vector<TextLinkRange> links;
  for (const auto& lr : text.LinkRanges()) {
    const TextOffset s = std::max(lr.range.start, range.start);
    const TextOffset e = std::min(lr.range.end, range.end);
    if (s < e) links.push_back({{s - range.start, e - range.start}, lr.target});
  }
  return AttributedText::FromRanges(std::move(body), std::move(styles), std::move(links));
}

std::string FormatTabStopList(std::span<const TabStop> stops) {
  std::string out;
  for (const auto& s : stops) {
    if (!out.empty()) out += ", ";
    char buf[32];
    const double v = s.position_pt;
    if (std::fabs(v - std::round(v)) < 0.05) std::snprintf(buf, sizeof(buf), "%.0f", v);
    else std::snprintf(buf, sizeof(buf), "%.1f", v);
    out += buf;
    switch (s.align) {
      case TabAlign::Center: out += 'C'; break;
      case TabAlign::Right: out += 'R'; break;
      case TabAlign::Decimal: out += 'D'; break;
      default: out += 'L'; break;
    }
  }
  return out;
}

std::vector<TabStop> ParseTabStopList(std::string_view text) {
  std::vector<TabStop> out;
  std::size_t i = 0;
  while (i < text.size()) {
    while (i < text.size() && (text[i] == ' ' || text[i] == ',' || text[i] == ';' || text[i] == '\t')) ++i;
    if (i >= text.size()) break;
    std::size_t j = i;
    while (j < text.size() && ((text[j] >= '0' && text[j] <= '9') || text[j] == '.')) ++j;
    if (j == i) {
      while (i < text.size() && text[i] != ',' && text[i] != ';') ++i;
      continue;
    }
    double v = 0.0;
    try {
      v = std::stod(std::string(text.substr(i, j - i)));
    } catch (...) {
      i = j;
      continue;
    }
    TabStop ts;
    ts.position_pt = std::clamp(v, 0.0, 1584.0);
    while (j < text.size() && text[j] == ' ') ++j;
    if (j < text.size()) {
      const char a = static_cast<char>(text[j] & ~0x20);
      if (a == 'C') { ts.align = TabAlign::Center; ++j; }
      else if (a == 'R') { ts.align = TabAlign::Right; ++j; }
      else if (a == 'D') { ts.align = TabAlign::Decimal; ++j; }
      else if (a == 'L') { ++j; }
    }
    out.push_back(ts);
    i = j;
  }
  std::sort(out.begin(), out.end(), [](const TabStop& a, const TabStop& b) { return a.position_pt < b.position_pt; });
  return out;
}

ParagraphLayout::ParagraphLayout(TextLayout single) {
  const auto m = single.Metrics();
  length_ = 0;
  for (const auto& ln : single.Lines()) {
    lines_.push_back(ln);
    length_ = std::max(length_, ln.range.end);
  }
  metrics_ = m;
  segments_.push_back({{0, length_}, std::move(single), {0.0F, 0.0F}, 0});
}

ParagraphLayout ParagraphLayout::Build(TextMeasurer& measurer, const AttributedText& text, const TextStyle& style,
                                       const ParagraphLayoutParams& params) {
  const auto& g = params.indent;
  const std::string& plain = text.PlainText();
  const bool has_tabs = plain.find('\t') != std::string::npos;
  const bool justify = (params.align == ParagraphAlign::Justify);
  const bool spacing = params.height.rule != LineHeightRule::Multiple || std::fabs(params.line_spacing - 1.0) > 0.001;
  const bool split_indent = std::fabs(g.first_offset - g.rest_offset) > 0.1F;
  const bool excluded = params.exclusion.Active();
  const TextLayoutOptions lo{.align = ToTextAlign(params.align), .wrap = TextWrap::Word};
  const TextOffset len = text.Length();

  if ((!params.split_lines && !has_tabs && !justify && !spacing && !split_indent && !excluded) || !text.InlineObjects().empty()) {
    TextLayout tl = measurer.CreateTextLayout(text, style, g.rest_width, lo);
    ParagraphLayout pl(std::move(tl));
    pl.segments_.front().offset = {g.rest_offset, 0.0F};
    for (auto& ln : pl.lines_) ln.bounds.x += g.rest_offset;
    pl.metrics_.size.width += g.rest_offset;
    return pl;
  }

  const auto units = DecodeUtf16Positions(plain);
  struct LinePlan {
    TextRange range;
    float width = 0.0F;
    float x = 0.0F;
    bool hard_end = false;
  };
  std::vector<LinePlan> plan;

  {
    TextOffset pos = 0;
    float y_est = 0.0F;
    bool first = true;
    bool need_tail = false;
    while (plan.size() < 100000) {
      if (pos >= len && !need_tail && !first) break;
      const LineBox box = ResolveLineBox(g, params.exclusion, first, y_est, 1.0F);
      if (pos >= len) {
        plan.push_back({{len, len}, box.width, box.x, false});
        break;
      }
      const bool in_excl = params.exclusion.Active() && y_est < params.exclusion.until_y;
      const AttributedText remainder = (pos == 0) ? text : SliceAttributedText(text, {pos, len});
      TextLayout probe = measurer.CreateTextLayout(remainder, style, box.width, lo);
      const auto pl = probe.Lines();
      if (pl.empty()) {
        plan.push_back({{pos, len}, box.width, box.x, false});
        break;
      }
      bool done = false;
      for (std::size_t k = 0; k < pl.size(); ++k) {
        const TextRange r{pl[k].range.start + pos, pl[k].range.end + pos};
        const bool hard = HasCharAt(units, r.end, U'\n');
        plan.push_back({r, box.width, box.x, hard});
        y_est += ResolveLineAdvance(std::max(1.0F, pl[k].bounds.height), params.line_spacing, params.height, params.zoom);
        if (k + 1 == pl.size()) {
          done = true;
          break;
        }
        const bool stop = first || (in_excl && y_est >= params.exclusion.until_y);
        if (stop) {
          TextOffset next = hard ? r.end + 1 : r.end;
          if (next <= pos) next = pos + 1;
          pos = next;
          need_tail = hard && next >= len;
          break;
        }
      }
      if (done) break;
      first = false;
    }
  }

  ParagraphLayout out;
  out.length_ = len;
  float y = 0.0F;
  float max_right = 0.0F;
  const TextLayoutOptions line_lo{.align = (justify || has_tabs) ? TextAlign::Leading : ToTextAlign(params.align),
                                  .wrap = TextWrap::NoWrap};
  for (std::size_t li = 0; li < plan.size(); ++li) {
    const LinePlan& lp = plan[li];
    const AttributedText slice = SliceAttributedText(text, lp.range);
    TextLayout line_tl = measurer.CreateTextLayout(slice, style, lp.width, line_lo);
    const auto lm = line_tl.Metrics();
    const float natural_h = lm.size.height > 0.5F ? lm.size.height : style.font.Size() * 1.35F;
    const float adv = ResolveLineAdvance(natural_h, params.line_spacing, params.height, params.zoom);
    const float text_y = y + (adv - natural_h) * 0.5F;
    const bool last_line = (li + 1 == plan.size()) || lp.hard_end;
    const std::string_view line_text = slice.PlainText();
    const bool line_tabs = line_text.find('\t') != std::string_view::npos;

    std::vector<std::pair<TextRange, float>> chunks;
    if (line_tabs) {
      std::vector<TextOffset> bounds{0};
      const auto lu = DecodeUtf16Positions(line_text);
      for (const auto& u : lu) {
        if (u.cp == U'\t') bounds.push_back(u.offset + 1);
      }
      bounds.push_back(slice.Length());
      float x_rel = 0.0F;
      for (std::size_t k = 0; k + 1 < bounds.size(); ++k) {
        const TextRange cr{bounds[k], bounds[k + 1]};
        if (cr.start >= cr.end && k + 2 < bounds.size()) continue;
        const AttributedText piece = SliceAttributedText(slice, cr);
        TextLayout ptl = measurer.CreateTextLayout(piece, style, 100000.0F, line_lo);
        const bool ends_tab = (k + 2 < bounds.size());
        const TextOffset vis_end = ends_tab ? std::max<TextOffset>(0, piece.Length() - 1) : piece.Length();
        const float advance = ptl.CaretRect({vis_end, TextAffinity::Upstream}).x;
        float px = x_rel;
        if (k > 0) {
          const float margin_x = lp.x + g.origin_shift + x_rel;
          const float stop = ResolveTabStopX(margin_x, params.tab_stops, params.zoom, 36.0F * params.zoom);
          const TabAlign ta = ResolveTabStopAlign(margin_x, params.tab_stops, params.zoom);
          float target = stop - lp.x - g.origin_shift;
          if (ta == TabAlign::Right || ta == TabAlign::Decimal) target -= advance;
          else if (ta == TabAlign::Center) target -= advance * 0.5F;
          px = std::max(x_rel, target);
        }
        out.segments_.push_back({{lp.range.start + cr.start, lp.range.start + cr.end}, std::move(ptl),
                                 {lp.x + px, text_y}, li});
        x_rel = px + advance;
      }
      max_right = std::max(max_right, lp.x + x_rel);
    } else if (justify && !last_line) {
      const auto lu = DecodeUtf16Positions(line_text);
      std::vector<TextOffset> bounds{0};
      for (std::size_t k = 1; k < lu.size(); ++k) {
        if (lu[k - 1].cp == U' ' && lu[k].cp != U' ') bounds.push_back(lu[k].offset);
      }
      bounds.push_back(slice.Length());
      std::vector<TextLayout> pieces;
      std::vector<float> advances;
      float total = 0.0F;
      for (std::size_t k = 0; k + 1 < bounds.size(); ++k) {
        const AttributedText piece = SliceAttributedText(slice, {bounds[k], bounds[k + 1]});
        TextLayout ptl = measurer.CreateTextLayout(piece, style, 100000.0F, line_lo);
        float a = ptl.CaretRect({piece.Length(), TextAffinity::Upstream}).x;
        if (k + 2 == bounds.size()) {
          TextOffset trim = piece.Length();
          const std::string& pt = piece.PlainText();
          std::size_t bi = pt.size();
          while (bi > 0 && pt[bi - 1] == ' ') {
            --bi;
            --trim;
          }
          a = ptl.CaretRect({std::max<TextOffset>(0, trim), TextAffinity::Upstream}).x;
        }
        advances.push_back(a);
        total += a;
        pieces.push_back(std::move(ptl));
      }
      const auto gaps = DistributeJustifyGaps(lp.width - total, pieces.empty() ? 0 : pieces.size() - 1);
      float x_rel = 0.0F;
      for (std::size_t k = 0; k < pieces.size(); ++k) {
        out.segments_.push_back({{lp.range.start + bounds[k], lp.range.start + bounds[k + 1]}, std::move(pieces[k]),
                                 {lp.x + x_rel, text_y}, li});
        x_rel += advances[k] + (k < gaps.size() ? gaps[k] : 0.0F);
      }
      max_right = std::max(max_right, lp.x + lp.width);
    } else {
      const float right = line_tl.Lines().empty() ? 0.0F : (line_tl.Lines().front().bounds.x + line_tl.Lines().front().bounds.width);
      out.segments_.push_back({lp.range, line_tl, {lp.x, text_y}, li});
      max_right = std::max(max_right, lp.x + right);
    }

    TextLineMetrics ln;
    ln.range = lp.range;
    const Rect lb = line_tl.Lines().empty() ? Rect{0.0F, 0.0F, 0.0F, natural_h} : line_tl.Lines().front().bounds;
    ln.bounds = {lp.x + lb.x, y, std::max(lb.width, 1.0F), adv};
    ln.baseline = text_y + lm.first_baseline;
    out.lines_.push_back(ln);
    y += adv;
  }
  out.metrics_.size = {max_right, y};
  out.metrics_.line_count = out.lines_.size();
  out.metrics_.first_baseline = out.lines_.empty() ? 0.0F : out.lines_.front().baseline;
  out.metrics_.last_baseline = out.lines_.empty() ? 0.0F : out.lines_.back().baseline;
  return out;
}

void ParagraphLayout::Append(ParagraphLayout next, float gap) {
  const float y = metrics_.size.height + gap;
  const auto start = length_ + 1;
  for (auto& segment : next.segments_) {
    segment.line += lines_.size();
    segment.range.start += start;
    segment.range.end += start;
    segment.offset.y += y;
    segments_.push_back(std::move(segment));
  }
  for (auto line : next.lines_) {
    line.range.start += start;
    line.range.end += start;
    line.bounds.y += y;
    line.baseline += y;
    lines_.push_back(line);
  }
  length_ = start + next.length_;
  metrics_.size.width = std::max(metrics_.size.width, next.metrics_.size.width);
  metrics_.size.height = y + next.metrics_.size.height;
  metrics_.last_baseline = y + next.metrics_.last_baseline;
  metrics_.line_count = lines_.size();
}

TextLayoutMetrics ParagraphLayout::Metrics() const {
  return metrics_;
}

std::span<const TextLineMetrics> ParagraphLayout::Lines() const {
  return lines_;
}

std::size_t ParagraphLayout::SegmentFor(TextOffset offset, TextAffinity affinity) const {
  for (std::size_t i = 0; i < segments_.size(); ++i) {
    const auto& s = segments_[i];
    if (offset < s.range.start) return (i == 0) ? 0 : i - 1;
    if (offset < s.range.end) return i;
    if (offset == s.range.end) {
      if (affinity == TextAffinity::Downstream && i + 1 < segments_.size() &&
          segments_[i + 1].range.start == offset) {
        return i + 1;
      }
      return i;
    }
  }
  return segments_.empty() ? 0 : segments_.size() - 1;
}

std::size_t ParagraphLayout::LineIndex(TextPosition position) const {
  if (segments_.empty()) return 0;
  if (segments_.size() == 1) {
    const auto& s = segments_.front();
    const TextOffset local = std::clamp<TextOffset>(position.offset - s.range.start, 0, s.range.end - s.range.start);
    return s.layout.LineIndex({local, position.affinity});
  }
  return segments_[SegmentFor(position.offset, position.affinity)].line;
}

TextPosition ParagraphLayout::HitTest(Point point) const {
  if (segments_.empty()) return {};
  if (segments_.size() == 1) {
    const auto& s = segments_.front();
    const TextPosition p = s.layout.HitTest({point.x - s.offset.x, point.y - s.offset.y});
    return {p.offset + s.range.start, p.affinity};
  }
  if (lines_.empty()) return {};
  std::size_t li = lines_.size() - 1;
  for (std::size_t i = 0; i < lines_.size(); ++i) {
    if (point.y < lines_[i].bounds.y + lines_[i].bounds.height) {
      li = i;
      break;
    }
  }
  std::size_t best = segments_.size();
  float best_d = 1e30F;
  for (std::size_t i = 0; i < segments_.size(); ++i) {
    const auto& s = segments_[i];
    if (s.line != li) continue;
    const auto m = s.layout.Metrics();
    const float x0 = s.offset.x;
    const float x1 = s.offset.x + std::max(1.0F, m.size.width);
    const float d = (point.x < x0) ? (x0 - point.x) : ((point.x > x1) ? (point.x - x1) : 0.0F);
    if (d < best_d) {
      best_d = d;
      best = i;
    }
  }
  if (best == segments_.size()) best = segments_.size() - 1;
  const auto& s = segments_[best];
  const float seg_h = std::max(1.0F, s.layout.Metrics().size.height);
  const float ly = std::clamp(point.y - s.offset.y, 0.0F, seg_h - 0.5F);
  const TextPosition p = s.layout.HitTest({point.x - s.offset.x, ly});
  return {p.offset + s.range.start, p.affinity};
}

Rect ParagraphLayout::CaretRect(TextPosition position) const {
  if (segments_.empty()) return {};
  const auto& s = segments_[SegmentFor(position.offset, position.affinity)];
  const TextOffset local = std::clamp<TextOffset>(position.offset - s.range.start, 0, s.range.end - s.range.start);
  Rect r = s.layout.CaretRect({local, position.affinity});
  r.x += s.offset.x;
  r.y += s.offset.y;
  return r;
}

std::vector<Rect> ParagraphLayout::RangeRects(TextRange range) const {
  std::vector<Rect> out;
  for (const auto& s : segments_) {
    const TextOffset lo = std::max(range.start, s.range.start);
    const TextOffset hi = std::min(range.end, s.range.end);
    if (lo >= hi) continue;
    for (Rect r : s.layout.RangeRects({lo - s.range.start, hi - s.range.start})) {
      r.x += s.offset.x;
      r.y += s.offset.y;
      out.push_back(r);
    }
  }
  return out;
}

TextOffset ParagraphLayout::PreviousCaretOffset(TextOffset offset) const {
  if (offset <= 0 || segments_.empty()) return 0;
  const std::size_t i = SegmentFor(offset, TextAffinity::Upstream);
  const auto& s = segments_[i];
  if (offset > s.range.start) {
    return s.range.start + s.layout.PreviousCaretOffset(std::min(offset, s.range.end) - s.range.start);
  }
  return offset - 1;
}

TextOffset ParagraphLayout::NextCaretOffset(TextOffset offset) const {
  if (segments_.empty() || offset >= length_) return length_;
  const std::size_t i = SegmentFor(offset, TextAffinity::Downstream);
  const auto& s = segments_[i];
  if (offset >= s.range.start && offset < s.range.end) {
    return s.range.start + s.layout.NextCaretOffset(offset - s.range.start);
  }
  return std::min(length_, offset + 1);
}

void ParagraphLayout::Paint(PaintContext& paint, Point origin) const {
  for (const auto& s : segments_) {
    paint.DrawText({origin.x + s.offset.x, origin.y + s.offset.y}, s.layout);
  }
}

} // namespace huxerui::office::internal
