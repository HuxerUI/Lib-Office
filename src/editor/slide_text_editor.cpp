#include "editor/slide_text_editor.h"
#include "render/paint.h"
#include "editor/rich_text.h"
#include "core/text_util.h"

#include <huxerui/transfer.h>

#include <algorithm>
#include <cctype>
#include <cmath>
#include <numbers>

namespace huxerui::office::internal {

namespace {

AttributedText StyledSlideText(std::span<const OfficeParagraph> paragraphs, const TextStyle& base, float scale,
                               std::size_t ordinal = 1) {
  std::vector<TextSpan> spans;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    const auto& p = paragraphs[i];
    if (i) spans.emplace_back("\n");
    if (p.list) {
      TextSpanStyle marker;
      if (!p.runs.empty() && p.runs.front().font_size_pt) {
        marker.font = base.font.WithSize(std::max(1.0F, static_cast<float>(*p.runs.front().font_size_pt) * scale));
      }
      spans.push_back(TextSpan(p.list->is_ordered ? std::to_string(ordinal++) + ". " : "• ").Style(marker));
    } else ordinal = 1;
    for (const auto& run : p.runs) {
      if (run.text.empty() || run.is_deletion || run.hidden) continue;
      TextSpanStyle st;
      st.foreground = ParseHexColor(run.color_rgb, base.foreground);
      const auto size = run.font_size_pt ? std::max(1.0F, static_cast<float>(*run.font_size_pt) * scale) : base.font.Size();
      const bool east_asian = !run.east_asia_font.empty() && std::any_of(run.text.begin(), run.text.end(),
          [](unsigned char ch) { return ch >= 0xE3 && ch <= 0xEF; });
      const auto& family = east_asian ? run.east_asia_font : run.font_family;
      const auto font = family.empty() ? Font::System(size) : Font::Named(family, size);
      st.font = font.WithWeight(run.bold ? FontWeight::Bold : run.font_size_pt ? FontWeight::Regular : base.font.Weight())
                    .WithSlant(run.italic ? FontSlant::Italic : FontSlant::Normal);
      auto decoration = run.underline ? TextDecoration::Underline : TextDecoration::None;
      if (run.strikethrough) decoration = decoration | TextDecoration::StrikeThrough;
      st.decoration = decoration;
      spans.push_back(TextSpan(run.text).Style(st));
    }
  }
  return spans.empty() ? AttributedText("") : AttributedText(std::move(spans));
}

Point LineOffset(std::span<const Point> offsets, std::size_t index) {
  return index < offsets.size() ? offsets[index] : Point{};
}

} // namespace

Transform2D SlideTransform(Rect box, double degrees, bool flip_x, bool flip_y) {
  const float radians = static_cast<float>(degrees * std::numbers::pi / 180.0);
  const float c = std::cos(radians), s = std::sin(radians);
  const float x = box.x + box.width * 0.5F, y = box.y + box.height * 0.5F;
  const float fx = flip_x ? -1.0F : 1.0F, fy = flip_y ? -1.0F : 1.0F;
  return {.m11 = c * fx, .m12 = s * fx, .m21 = -s * fy, .m22 = c * fy,
          .translate_x = x - c * fx * x + s * fy * y, .translate_y = y - s * fx * x - c * fy * y};
}

SlideTextLayout::SlideTextLayout(TextMeasurer& measurer, const SlideTextBox& box,
                                 std::span<const OfficeParagraph> paragraphs, Transform2D object_transform)
    : box_(box), object_(object_transform), caret_color_(box.style.foreground) {
  const OfficeParagraph empty;
  if (paragraphs.empty()) paragraphs = std::span(&empty, 1);
  for (const auto& p : paragraphs) {
    bool found_color = false;
    for (const auto& r : p.runs) {
      if (!r.color_rgb.empty()) {
        caret_color_ = ParseHexColor(r.color_rgb, box.style.foreground);
        found_color = true;
        break;
      }
    }
    if (found_color) break;
  }
  float y = box.bounds.y;
  std::size_t ordinal = 1;
  TextOffset start = 0;
  for (const auto& p : paragraphs) {
    if (!paragraphs_.empty()) text_ += '\n';
    const auto plain = p.PlainText();
    text_ += plain;
    const auto end = start + static_cast<TextOffset>(Utf8ToUtf16Len(plain));
    const auto value = StyledSlideText(std::span(&p, 1), box.style, box.font_scale, ordinal);
    ordinal = p.list && p.list->is_ordered ? ordinal + 1 : 1;
    const auto marker = value.Length() - (end - start);
    const float indent = static_cast<float>(p.indent_left_pt + p.first_line_indent_pt) * box.scale;
    const float width = std::max(1.0F, box.bounds.width - indent - static_cast<float>(p.indent_right_pt) * box.scale);
    auto options = box.options;
    options.vertical_align = TextVerticalAlign::Top;
    if (p.align != ParagraphAlign::Default) options.align = ToTextAlign(p.align);
    // Resolve alignment once for both glyphs and hit testing, including backends with leading-only metrics.
    const float align = options.align == TextAlign::Center ? 0.5F : options.align == TextAlign::Trailing ? 1.0F : 0;
    options.align = TextAlign::Leading;
    auto layout = measurer.CreateTextLayout(value, box.style, width, options);
    y += static_cast<float>(p.space_before_pt) * box.scale;
    Paragraph para{std::move(layout), {box.bounds.x + indent, y}, start, end, marker, {}};
    if (align || p.line_height.rule == LineHeightRule::Exact || p.line_spacing != 1.0) {
      float height = 0;
      for (const auto& line : para.layout.Lines()) {
        const float x = align ? (width - line.bounds.width) * align - line.bounds.x : 0.0F;
        para.line_offsets.push_back({x, height - line.bounds.y});
        height += p.line_height.rule == LineHeightRule::Exact
                      ? std::max(1.0F, static_cast<float>(p.line_height.points) * box.scale)
                      : line.bounds.height * static_cast<float>(p.line_spacing);
      }
      y += height;
    } else {
      y += para.layout.Metrics().size.height;
    }
    y += static_cast<float>(p.space_after_pt) * box.scale;
    paragraphs_.push_back(std::move(para));
    start = end + 1;
  }
  const float extra = std::max(0.0F, box.bounds.height - (y - box.bounds.y));
  const float shift = box.options.vertical_align == TextVerticalAlign::Center ? extra * 0.5F :
                      box.options.vertical_align == TextVerticalAlign::Bottom ? extra : 0;
  for (auto& p : paragraphs_) p.origin.y += shift;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    TextOffset pos = paragraphs_[i].start;
    for (const auto& run : paragraphs[i].runs) {
      if (run.hidden || run.is_deletion) continue;
      const auto next = pos + static_cast<TextOffset>(Utf8ToUtf16Len(run.text));
      if (!run.hyperlink.empty()) {
        for (auto rect : RangeRects({pos, next})) links_.emplace_back(rect, run.hyperlink);
      }
      pos = next;
    }
  }
}

void SlideTextLayout::Paint(PaintContext& paint) const {
  paint.PushClip(box_.clip);
  paint.PushTransform(box_.orientation);
  if (selection && !selection->IsCollapsed()) {
    for (auto rect : RangeRects(selection->Range())) paint.DrawRect(rect, Color::Rgb(51, 126, 234, 0.30F));
  }
  for (const auto& p : paragraphs_) {
    if (p.line_offsets.empty()) {
      paint.DrawText(p.origin, p.layout);
      continue;
    }
    const auto lines = p.layout.Lines();
    for (std::size_t i = 0; i < lines.size(); ++i) {
      const auto& line = lines[i];
      const Point origin{p.origin.x + p.line_offsets[i].x, p.origin.y + p.line_offsets[i].y};
      const float clip_x = std::min(p.origin.x, origin.x + line.bounds.x);
      const float clip_right = std::max(p.origin.x + box_.bounds.width, origin.x + line.bounds.x + line.bounds.width);
      paint.PushClip({clip_x, origin.y + line.bounds.y, std::max(0.0F, clip_right - clip_x), line.bounds.height});
      paint.DrawText(origin, p.layout);
      paint.PopClip();
    }
  }
  if (composition) {
    for (auto rect : RangeRects(*composition)) {
      paint.DrawRect({rect.x, rect.y + rect.height - 1, rect.width, 1}, caret_color_);
    }
  }
  if (selection && selection->IsCollapsed() && show_caret) {
    auto rect = CaretRect({selection->active, selection->affinity});
    rect.width = std::max(rect.width, 1.5F);
    paint.DrawRect(rect, caret_color_);
  }
  paint.PopTransform();
  paint.PopClip();
}

void SlideTextLayout::Reflow(std::span<const OfficeParagraph> paragraphs) {
  if (auto measurer = TextMeasurer::Create()) {
    *this = SlideTextLayout(*measurer, box_, paragraphs, object_);
  }
}

bool SlideTextLayout::Contains(Point point, float inset) const {
  Rect inner = box_.clip;
  inner.x += inset;
  inner.y += inset;
  inner.width -= 2 * inset;
  inner.height -= 2 * inset;
  return inner.Contains(object_.Inverse(point).value_or(point));
}

Point SlideTextLayout::ToLocal(Point point) const {
  return box_.orientation.Inverse(object_.Inverse(point).value_or(point)).value_or(point);
}

Rect SlideTextLayout::ToStage(Rect rect) const {
  const auto map = [&](float x, float y) { return object_.Apply(box_.orientation.Apply({x, y})); };
  const auto a = map(rect.x, rect.y), b = map(rect.x + rect.width, rect.y);
  const auto c = map(rect.x, rect.y + rect.height), d = map(rect.x + rect.width, rect.y + rect.height);
  const float x = std::min({a.x, b.x, c.x, d.x}), y = std::min({a.y, b.y, c.y, d.y});
  return {x, y, std::max({a.x, b.x, c.x, d.x}) - x, std::max({a.y, b.y, c.y, d.y}) - y};
}

const std::string* SlideTextLayout::LinkAt(Point point) const {
  if (links_.empty() || !Contains(point)) return nullptr;
  const Point local = ToLocal(point);
  for (const auto& [rect, target] : links_) {
    if (rect.Contains(local)) return &target;
  }
  return nullptr;
}

const SlideTextLayout::Paragraph& SlideTextLayout::At(TextOffset offset) const {
  for (const auto& p : paragraphs_) {
    if (offset <= p.end) return p;
  }
  return paragraphs_.back();
}

TextPosition SlideTextLayout::HitTest(Point point) const {
  const Point local = ToLocal(point);
  const Paragraph* nearest = &paragraphs_.front();
  float nearest_x = 0, nearest_y = 0, distance = std::numeric_limits<float>::max();
  for (const auto& p : paragraphs_) {
    const auto lines = p.layout.Lines();
    for (std::size_t i = 0; i < lines.size(); ++i) {
      const auto& bounds = lines[i].bounds;
      const Point offset = LineOffset(p.line_offsets, i);
      const float center = p.origin.y + bounds.y + offset.y + bounds.height * 0.5F;
      if (std::fabs(local.y - center) >= distance) continue;
      distance = std::fabs(local.y - center);
      nearest = &p;
      nearest_x = offset.x;
      nearest_y = bounds.y + bounds.height * 0.5F;
    }
  }
  const auto& p = *nearest;
  auto hit = p.layout.HitTest({local.x - p.origin.x - nearest_x, nearest_y});
  hit.offset = std::clamp(p.start + hit.offset - p.marker, p.start, p.end);
  return hit;
}

Rect SlideTextLayout::CaretRect(TextPosition position) const {
  const auto& p = At(position.offset);
  position.offset = std::clamp(position.offset, p.start, p.end) - p.start + p.marker;
  Rect rect = p.layout.CaretRect(position);
  const auto offset = LineOffset(p.line_offsets, p.layout.LineIndex(position));
  rect.x += p.origin.x + offset.x;
  rect.y += p.origin.y + offset.y;
  return rect;
}

std::vector<Rect> SlideTextLayout::RangeRects(TextRange range) const {
  std::vector<Rect> rects;
  for (const auto& p : paragraphs_) {
    if (range.end <= p.start || range.start >= p.end) continue;
    const auto start = std::max(range.start, p.start) - p.start + p.marker;
    const auto end = std::min(range.end, p.end) - p.start + p.marker;
    for (auto rect : p.layout.RangeRects({start, end})) {
      const auto lines = p.layout.Lines();
      for (std::size_t i = 0; i < p.line_offsets.size(); ++i) {
        const auto& line = lines[i].bounds;
        if (rect.y + rect.height * 0.5F < line.y + line.height) {
          rect.x += p.line_offsets[i].x;
          rect.y += p.line_offsets[i].y;
          break;
        }
      }
      rect.x += p.origin.x;
      rect.y += p.origin.y;
      rects.push_back(rect);
    }
  }
  return rects;
}

TextOffset SlideTextLayout::AdjacentOffset(TextOffset offset, bool forward) const {
  const auto& p = At(offset);
  if (forward && offset == p.end) return std::min(offset + 1, Length());
  if (!forward && offset == p.start) return std::max<TextOffset>(0, offset - 1);
  const auto local = offset - p.start + p.marker;
  const auto next = forward ? p.layout.NextCaretOffset(local) : p.layout.PreviousCaretOffset(local);
  return std::clamp(p.start + next - p.marker, p.start, p.end);
}

TextRange SlideTextLayout::LineRange(TextPosition position) const {
  const auto& p = At(position.offset);
  position.offset = std::clamp(position.offset, p.start, p.end) - p.start + p.marker;
  if (p.layout.Lines().empty()) return {p.start, p.end};
  const auto line = p.layout.Lines()[p.layout.LineIndex(position)].range;
  return {std::max(p.start, line.start + p.start - p.marker), line.end + p.start - p.marker};
}

SlideTextClient::SlideTextClient(OfficeController controller) : controller_(std::move(controller)) {}

void SlideTextClient::Attach(std::shared_ptr<SlideTextLayout> layout, Point origin) {
  if (!ControllerAccess::SlideEdit(controller_)) layout.reset();
  if (layout != layout_) {
    if (layout_) {
      layout_->selection.reset();
      layout_->composition.reset();
    }
    layout_ = std::move(layout);
    if (composition_ && (!layout_ || composition_->revision != ControllerAccess::DocRevision(controller_))) {
      composition_.reset();
    }
    if (layout_ && composition_) layout_->Reflow(composition_->paragraphs);
    ++content_revision_;
    Update();
  }
  if (origin != origin_) {
    origin_ = origin;
    ++revision_;
  }
  if (layout_ && layout_->selection != Selection()) Update();
}

bool SlideTextClient::Active() const {
  return layout_ && ControllerAccess::SlideEdit(controller_).has_value();
}

void SlideTextClient::Close() {
  CancelComposition();
  ControllerAccess::SetSlideEdit(controller_, {});
  Attach({}, {});
}

Point SlideTextClient::Local(Point point) const {
  return {point.x - origin_.x, point.y - origin_.y};
}

Rect SlideTextClient::NodeRect(Rect rect) const {
  rect = layout_->ToStage(rect);
  rect.x += origin_.x;
  rect.y += origin_.y;
  return rect;
}

bool SlideTextClient::Contains(Point position) const {
  return Active() && layout_->Contains(Local(position), 3.0F);
}

void SlideTextClient::PlaceCaret(Point position, bool extend) {
  if (!Active()) return;
  CancelComposition();
  const auto hit = layout_->HitTest(Local(position));
  Select({extend ? Selection().anchor : hit.offset, hit.offset, hit.affinity});
}

bool SlideTextClient::Tick(double seconds, bool focused) {
  if (!Active()) return false;
  elapsed_ = std::fmod(elapsed_ + seconds, 1.0);
  const bool visible = focused && elapsed_ < 0.55;
  return std::exchange(layout_->show_caret, visible) != visible;
}

TextSelection SlideTextClient::Selection() const {
  if (composition_) return composition_->selection;
  const auto& edit = ControllerAccess::SlideEdit(controller_);
  return edit ? edit->selection : TextSelection{};
}

void SlideTextClient::Select(TextSelection selection) {
  if (!Active() || !Valid(selection.anchor) || !Valid(selection.active)) return;
  if (composition_) {
    composition_->selection = selection;
  } else {
    auto edit = *ControllerAccess::SlideEdit(controller_);
    if (edit.selection != selection) edit.typing_style.reset();
    edit.selection = selection;
    ControllerAccess::SetSlideEdit(controller_, std::move(edit));
  }
  Update();
}

void SlideTextClient::Update() {
  ++revision_;
  if (!Active()) return;
  layout_->selection = Selection();
  layout_->composition = composition_ ? std::optional{composition_->current} : std::nullopt;
  layout_->show_caret = true;
  elapsed_ = 0;
}

bool SlideTextClient::Valid(TextOffset offset) const {
  if (!layout_ || offset < 0 || offset > layout_->Length()) return false;
  const auto& text = layout_->Text();
  const auto byte = Utf16OffsetToUtf8Byte(text, offset);
  return Utf8ToUtf16Len(std::string_view(text).substr(0, byte)) == static_cast<std::size_t>(offset);
}

TextInputConfiguration SlideTextClient::Configuration() const {
  return {.action = TextInputAction::Newline, .multiline = true};
}

TextInputState SlideTextClient::State() const {
  // Commands from the toolbar can change the document before the next geometry pass.
  // Publish a selection and composition from the same layout snapshot as the text.
  if (!layout_) return {session_, revision_, content_revision_};
  return {session_, revision_, content_revision_, layout_->selection.value_or(TextSelection{}), layout_->composition};
}

TextInputState SlideTextClient::BeginTextInput(TextInputSessionId session) {
  session_ = session;
  Update();
  return State();
}

void SlideTextClient::EndTextInput(TextInputSessionId session, TextInputEndReason) {
  if (session_ != session) return;
  session_ = 0;
  CancelComposition();
}

TextInputContext SlideTextClient::QueryTextInputContext(TextInputSessionId id, TextOffset start, TextOffset length) const {
  if (!Active() || id != session_) return {TextInputResultCode::SessionMismatch, id};
  if (length < 0 || !Valid(start)) return {TextInputResultCode::Rejected, id};
  const auto end = start + std::min(length, layout_->Length() - start);
  if (!Valid(end)) return {TextInputResultCode::Rejected, id};
  const auto& text = layout_->Text();
  const auto first = Utf16OffsetToUtf8Byte(text, start);
  return {TextInputResultCode::Ok, id, start, layout_->Length(),
          text.substr(first, Utf16OffsetToUtf8Byte(text, end) - first), State().selection, State().composition};
}

TextInputGeometry SlideTextClient::QueryTextInputGeometry(TextInputSessionId id, TextRange range) const {
  if (!Active() || id != session_) return {TextInputResultCode::SessionMismatch, id};
  if (!Valid(range.start) || !Valid(range.end) || range.start > range.end) return {TextInputResultCode::Rejected, id};
  auto rects = layout_->RangeRects(range);
  for (auto& rect : rects) rect = NodeRect(rect);
  return {TextInputResultCode::Ok, id, NodeRect(layout_->CaretRect({range.end, Selection().affinity})), std::move(rects)};
}

TextInputPositionResult SlideTextClient::QueryTextInputPosition(TextInputSessionId id, Point point) const {
  if (!Active() || id != session_) return {TextInputResultCode::SessionMismatch, id};
  return {TextInputResultCode::Ok, id, layout_->HitTest(Local(point))};
}

bool SlideTextClient::Replace(TextRange range, std::string_view text, bool soft, bool typing) {
  if (!ControllerAccess::ReplaceSlideText(controller_, range, text, soft, typing)) return false;
  if (const auto* paragraphs = ControllerAccess::SlideParagraphs(controller_)) layout_->Reflow(*paragraphs);
  ++content_revision_;
  Update();
  return true;
}

void SlideTextClient::CancelComposition() {
  if (!composition_) return;
  composition_.reset();
  if (Active()) {
    if (const auto* paragraphs = ControllerAccess::SlideParagraphs(controller_)) layout_->Reflow(*paragraphs);
  }
  ++content_revision_;
  Update();
}

bool SlideTextClient::Apply(const TextInputCommand& cmd) {
  const auto sel = Selection();
  auto target = cmd.target.value_or(composition_ ? composition_->current : sel.Range());
  if (cmd.kind == TextInputCommandKind::BeginComposition && composition_) return false;
  if (cmd.kind == TextInputCommandKind::CommitText && composition_ && cmd.target) return false;
  if (cmd.kind == TextInputCommandKind::UpdateComposition && composition_ && cmd.target &&
      cmd.coordinate_space != TextInputCoordinateSpace::Composition) return false;
  if (cmd.target && cmd.coordinate_space == TextInputCoordinateSpace::Composition) {
    if (!composition_ || target.start < 0 || target.end > composition_->current.end - composition_->current.start) return false;
    target.start += composition_->current.start;
    target.end += composition_->current.start;
  }
  if (target.start > target.end || !Valid(target.start) || !Valid(target.end)) return false;
  switch (cmd.kind) {
    case TextInputCommandKind::SetSelection:
      if (!cmd.selection_after) return false;
      break;
    case TextInputCommandKind::BeginComposition:
    case TextInputCommandKind::UpdateComposition: {
      if (!composition_) {
        const auto* paragraphs = ControllerAccess::SlideParagraphs(controller_);
        if (!paragraphs) return false;
        composition_ = Composition{target, target, sel, *paragraphs, ControllerAccess::DocRevision(controller_)};
      }
      if (cmd.kind == TextInputCommandKind::UpdateComposition) {
        if (target.start < composition_->current.start || target.end > composition_->current.end) return false;
        ReplaceNestedRange(composition_->paragraphs, ParagraphBreakStyle::Inherit, target.start, target.end,
                           cmd.text, ControllerAccess::SlideEdit(controller_)->typing_style);
        const auto end = target.start + static_cast<TextOffset>(WordReplacementUtf16Length(cmd.text));
        composition_->current.end += end - target.end;
        composition_->selection = {composition_->current.end, composition_->current.end};
        layout_->Reflow(composition_->paragraphs);
        ++content_revision_;
      }
      Update();
      break;
    }
    case TextInputCommandKind::CancelComposition:
      CancelComposition();
      break;
    case TextInputCommandKind::FinishComposition:
    case TextInputCommandKind::CommitText: {
      const bool finish = cmd.kind == TextInputCommandKind::FinishComposition;
      if (!composition_ && finish) return true;
      if (composition_) {
        const auto range = composition_->original;
        const auto current = composition_->current;
        if (finish) {
          const auto preview = QueryTextInputContext(session_, current.start, current.end - current.start);
          composition_.reset();
          if (!Replace(range, preview.text)) return false;
          Select(sel);
        } else {
          composition_.reset();
          if (!Replace(range, cmd.text)) return false;
        }
      } else if (!Replace(target, cmd.text, false, true)) return false;
      break;
    }
    case TextInputCommandKind::DeleteSurrounding: {
      if (cmd.delete_before < 0 || cmd.delete_after < 0) return false;
      const auto range = sel.Range();
      auto start = range.start;
      auto end = range.end;
      if (cmd.delete_unit == TextInputUnit::Utf16CodeUnit) {
        start -= std::min(start, cmd.delete_before);
        end += std::min(layout_->Length() - end, cmd.delete_after);
        if (!Valid(start) || !Valid(end)) return false;
      } else {
        const auto& text = layout_->Text();
        auto left = Utf16OffsetToUtf8Byte(text, start);
        auto right = Utf16OffsetToUtf8Byte(text, end);
        const auto continuation = [&](std::size_t i) { return (text[i] & 0xC0) == 0x80; };
        for (auto n = cmd.delete_before; n && left; --n) {
          do { --left; } while (left && continuation(left));
        }
        for (auto n = cmd.delete_after; n && right < text.size(); --n) {
          do { ++right; } while (right < text.size() && continuation(right));
        }
        start = static_cast<TextOffset>(Utf8ToUtf16Len(std::string_view(text).substr(0, left)));
        end = static_cast<TextOffset>(Utf8ToUtf16Len(std::string_view(text).substr(0, right)));
      }
      if (start == range.start && end == range.end) break;
      auto next = sel;
      next.anchor -= range.start - start;
      next.active -= range.start - start;
      if (composition_) {
        if (start < composition_->current.start || end > composition_->current.end) return false;
        auto erase = [&](TextOffset first, TextOffset last) {
          if (first == last) return;
          ReplaceNestedRange(composition_->paragraphs, ParagraphBreakStyle::Inherit, first, last, {}, {});
          composition_->current.end -= last - first;
        };
        erase(range.end, end);
        erase(start, range.start);
        layout_->Reflow(composition_->paragraphs);
        ++content_revision_;
      } else {
        if (end != range.end && !Replace({range.end, end}, {})) return false;
        if (start != range.start && !Replace({start, range.start}, {})) return false;
      }
      Select(next);
      break;
    }
  }
  if (cmd.selection_after) {
    if (!Valid(cmd.selection_after->anchor) || !Valid(cmd.selection_after->active)) return false;
    Select(*cmd.selection_after);
  }
  return true;
}

TextInputApplyResult SlideTextClient::ApplyTextInput(const TextInputCommandBatch& batch) {
  if (!Active() || !session_ || session_ != batch.session_id) return {TextInputResultCode::SessionMismatch};
  if (batch.commands.empty()) return {TextInputResultCode::Rejected};
  const auto& first = batch.commands.front();
  // Keep ordinary typing coalesced. A multi-command callback must commit or roll back as a unit.
  const bool atomic = batch.commands.size() > 1 || first.kind == TextInputCommandKind::DeleteSurrounding ||
                      (first.selection_after && first.kind != TextInputCommandKind::SetSelection);
  if (!atomic) return {Apply(first) ? TextInputResultCode::Ok : TextInputResultCode::Rejected};
  auto preview = composition_;
  const auto revision = revision_;
  const auto content = content_revision_;
  if (!controller_.RunTransaction([&] {
        for (const auto& command : batch.commands) {
          if (!Apply(command)) return false;
        }
        return true;
      })) {
    composition_ = std::move(preview);
    if (composition_) layout_->Reflow(composition_->paragraphs);
    else if (const auto* paragraphs = ControllerAccess::SlideParagraphs(controller_)) layout_->Reflow(*paragraphs);
    Update();
    revision_ = revision;
    content_revision_ = content;
    return {TextInputResultCode::Rejected};
  }
  if (composition_) composition_->revision = ControllerAccess::DocRevision(controller_);
  return {TextInputResultCode::Ok};
}

TextPosition SlideTextLayout::Vertical(TextPosition position, bool down) const {
  const auto& p = At(position.offset);
  const auto caret = CaretRect(position);
  auto index = static_cast<std::size_t>(&p - paragraphs_.data());
  const auto line = p.layout.LineIndex({position.offset - p.start + p.marker, position.affinity});
  std::size_t target = line;
  if (down) {
    if (line + 1 < p.layout.Lines().size()) ++target;
    else if (index + 1 < paragraphs_.size()) { ++index; target = 0; }
    else return {Length()};
  } else {
    if (line > 0) --target;
    else if (index > 0) {
      const auto& previous = paragraphs_[--index];
      if (previous.layout.Lines().empty()) return {previous.end};
      target = previous.layout.Lines().size() - 1;
    }
    else return {};
  }
  const auto& next = paragraphs_[index];
  if (next.layout.Lines().empty()) return {next.start};
  const auto bounds = next.layout.Lines()[target].bounds;
  auto hit = next.layout.HitTest({caret.x - next.origin.x - LineOffset(next.line_offsets, target).x,
                                  bounds.y + bounds.height * 0.5F});
  hit.offset = std::clamp(next.start + hit.offset - next.marker, next.start, next.end);
  return hit;
}

TextInputKeyResult SlideTextClient::HandleTextKey(const KeyEvent& event) {
  using Result = TextInputKeyResult;
  if (!Active() || event.type != KeyEventType::Down) return Result::Unhandled;
  if (event.key == Key::Escape) {
    if (composition_) CancelComposition();
    else Close();
    return Result::Handled;
  }
  if (composition_) return Result::Unhandled;
  const auto sel = Selection();
  auto range = sel.Range();
  const bool ctrl = event.modifiers.control || event.modifiers.meta;
  const bool shift = event.modifiers.shift;
  if (ctrl && (event.key == Key::B || event.key == Key::I || event.key == Key::U)) {
    const auto toggle = event.key == Key::B ? SlideTextToggle::Bold :
                        event.key == Key::I ? SlideTextToggle::Italic : SlideTextToggle::Underline;
    ControllerAccess::FormatSlideText(controller_, toggle);
    return Result::Handled;
  }
  if (ctrl && event.key == Key::A) {
    Select({0, layout_->Length()});
    return Result::Handled;
  }
  if (ctrl && (event.key == Key::Z || event.key == Key::Y)) {
    if (shift || event.key == Key::Y) controller_.Redo();
    else controller_.Undo();
    if (const auto* paragraphs = ControllerAccess::SlideParagraphs(controller_)) layout_->Reflow(*paragraphs);
    ++content_revision_;
    Update();
    return Result::Handled;
  }
  TextPosition pos{sel.active, sel.affinity};
  switch (event.key) {
    case Key::ArrowLeft:
    case Key::ArrowRight: {
      const bool right = event.key == Key::ArrowRight;
      pos.offset = !shift && !sel.IsCollapsed() ? (right ? range.end : range.start)
                                                : layout_->AdjacentOffset(pos.offset, right);
      pos.affinity = right ? TextAffinity::Upstream : TextAffinity::Downstream;
      break;
    }
    case Key::Home:
    case Key::End: {
      const auto line = ctrl ? TextRange{0, layout_->Length()} : layout_->LineRange(pos);
      pos = event.key == Key::Home ? TextPosition{line.start} : TextPosition{line.end, TextAffinity::Upstream};
      break;
    }
    case Key::ArrowUp:
    case Key::ArrowDown:
      pos = layout_->Vertical(pos, event.key == Key::ArrowDown);
      break;
    case Key::Backspace:
    case Key::Delete:
      if (sel.IsCollapsed()) {
        if (event.key == Key::Backspace) range.start = layout_->AdjacentOffset(range.start, false);
        else range.end = layout_->AdjacentOffset(range.end, true);
      }
      Replace(range, {});
      return Result::Handled;
    case Key::Enter:
      Replace(range, "\n", shift);
      return Result::Handled;
    default:
      if (ctrl || event.modifiers.alt || event.text.empty() || static_cast<unsigned char>(event.text.front()) < 32) {
        return Result::Unhandled;
      }
      Replace(range, event.text, false, true);
      return Result::Handled;
  }
  Select({shift ? sel.anchor : pos.offset, pos.offset, pos.affinity});
  return Result::Handled;
}

TextEditingActionStatus SlideTextClient::GetTextEditingActionStatus(TextEditingAction action, const Clipboard& cb) const {
  using Status = TextEditingActionStatus;
  if (!Active() || composition_) return Status::Disabled;
  if (action == TextEditingAction::SelectAll) return layout_->Length() ? Status::Handle : Status::Disabled;
  if (action == TextEditingAction::Paste) return cb.SupportsSynchronousText() ? Status::Handle : Status::UseDefault;
  return Selection().IsCollapsed() ? Status::Disabled : Status::Handle;
}

void SlideTextClient::PerformTextEditingAction(TextEditingAction action, const Clipboard& cb) {
  if (GetTextEditingActionStatus(action, cb) != TextEditingActionStatus::Handle) return;
  if (action == TextEditingAction::SelectAll) {
    Select({0, layout_->Length()});
    return;
  }
  if (action == TextEditingAction::Paste) {
    const auto text = cb.ReadText();
    if (!text || text->empty() || !controller_.PasteRichAtSelection(*text, false)) return;
  } else {
    const auto text = controller_.CopySelectionText();
    if (text.empty() || !cb.WriteText(text) || action != TextEditingAction::Cut) return;
    Replace(Selection().Range(), {});
    return;
  }
  if (const auto* paragraphs = ControllerAccess::SlideParagraphs(controller_)) layout_->Reflow(*paragraphs);
  ++content_revision_;
  Update();
}

bool SlideTextClient::ClearSelection() {
  if (!Active() || Selection().IsCollapsed()) return false;
  const auto pos = Selection().active;
  Select({pos, pos, Selection().affinity});
  return true;
}

bool SlideTextClient::SelectWord(Point position) {
  if (!Active() || !layout_->Length()) return false;
  const auto hit = layout_->HitTest(Local(position));
  auto start = hit.offset == layout_->Length() ? layout_->AdjacentOffset(hit.offset, false) : hit.offset;
  auto end = layout_->AdjacentOffset(start, true);
  const auto& text = layout_->Text();
  const auto word = [&](TextOffset pos) {
    const auto byte = Utf16OffsetToUtf8Byte(text, pos);
    if (byte >= text.size()) return false;
    const auto ch = static_cast<unsigned char>(text[byte]);
    return std::isalnum(ch) || ch == '_';
  };
  if (word(start)) {
    while (start > 0) {
      const auto previous = layout_->AdjacentOffset(start, false);
      if (previous == start || !word(previous)) break;
      start = previous;
    }
    while (end < layout_->Length() && word(end)) {
      const auto next = layout_->AdjacentOffset(end, true);
      if (next == end) break;
      end = next;
    }
  }
  Select({start, end});
  return true;
}

bool SlideTextClient::ExtendSelection(Point position, bool start_handle) {
  if (!Active()) return false;
  const auto hit = layout_->HitTest(Local(position));
  const auto range = Selection().Range();
  if (start_handle) Select({range.end, std::min(range.end, hit.offset), hit.affinity});
  else Select({range.start, std::max(range.start, hit.offset), hit.affinity});
  return true;
}

std::optional<TextSelectionGeometry> SlideTextClient::QuerySelectionGeometry() const {
  if (!Active()) return {};
  const auto range = State().selection.Range();
  if (range.start == range.end) return {};
  TextSelectionGeometry geometry;
  geometry.start = NodeRect(layout_->CaretRect({range.start}));
  geometry.end = NodeRect(layout_->CaretRect({range.end, TextAffinity::Upstream}));
  const auto rects = layout_->RangeRects(range);
  if (!rects.empty()) geometry.toolbar_anchor = NodeRect(rects.front());
  return geometry;
}

Color SlideTextClient::SelectionHandleColor() const noexcept {
  return Color::Rgb(210, 71, 38);
}

} // namespace huxerui::office::internal
