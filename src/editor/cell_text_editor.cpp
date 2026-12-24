#include "editor/cell_text_editor.h"

#include "controller/controller_access.h"
#include "editor/rich_text.h"
#include "core/text_util.h"

#include <huxerui/huxerui.h>
#include <huxerui/transfer.h>

#include <algorithm>
#include <cctype>
#include <cmath>

namespace huxerui::office::internal {

Font MakeCellFont(std::string_view family, float size_px, FontWeight weight, FontSlant slant) {
  if (family == "Consolas" || family == "Courier New" || family == "Cascadia Mono" || family == "Monospace") {
    return Font::Monospace(size_px).WithWeight(weight).WithSlant(slant);
  }
  if (!family.empty() && family != "System") {
    return Font::Named(std::string(family), size_px).WithWeight(weight).WithSlant(slant);
  }
  return Font::System(size_px).WithWeight(weight).WithSlant(slant);
}

TextLayout LayoutCellText(TextMeasurer& measurer, std::string_view text, std::span<const OfficeRun> runs,
                          const TextStyle& base, float width, TextLayoutOptions options, float zoom) {
  std::vector<TextSpan> spans;
  for (const auto& run : runs) {
    if (run.text.empty()) continue;
    TextSpanStyle style;
    const float size = run.font_size_pt ? std::max(1.0F, static_cast<float>(*run.font_size_pt / 0.75) * zoom)
                                        : base.font.Size();
    const auto weight = run.bold ? FontWeight::Bold : FontWeight::Regular;
    const auto slant = run.italic ? FontSlant::Italic : FontSlant::Normal;
    style.font = run.font_family.empty() ? base.font.WithSize(size).WithWeight(weight).WithSlant(slant)
                                         : MakeCellFont(run.font_family, size, weight, slant);
    style.foreground = ParseHexColor(run.color_rgb, base.foreground);
    auto decoration = run.underline ? TextDecoration::Underline : TextDecoration::None;
    if (run.strikethrough) decoration = decoration | TextDecoration::StrikeThrough;
    style.decoration = decoration;
    spans.push_back(TextSpan(run.text).Style(style));
  }
  auto value = spans.empty() ? AttributedText(std::string(text)) : AttributedText(std::move(spans));
  return measurer.CreateTextLayout(value, base, width, options);
}

namespace {

TextOffset Length(std::string_view text) {
  return static_cast<TextOffset>(Utf8ToUtf16Len(text));
}

bool Valid(std::string_view text, TextOffset offset) {
  if (offset < 0) return false;
  return Length(text.substr(0, Utf16OffsetToUtf8Byte(text, offset))) == offset;
}

bool Valid(std::string_view text, TextRange range) {
  return range.start <= range.end && Valid(text, range.start) && Valid(text, range.end);
}

void ReplaceText(TextEditingValue& value, TextRange target, std::string_view text) {
  const auto first = Utf16OffsetToUtf8Byte(value.text, target.start);
  const auto last = Utf16OffsetToUtf8Byte(value.text, target.end);
  value.text.replace(first, last - first, text);
  const auto end = target.start + Length(text);
  value.selection = {end, end};
}

bool DeleteSurrounding(CellEditBuffer& draft, TextEditingValue& value, const TextInputCommand& cmd) {
  if (cmd.delete_before < 0 || cmd.delete_after < 0) return false;
  const auto range = value.selection.Range();
  const auto& text = value.text;
  auto first = range.start;
  auto last = range.end;
  if (cmd.delete_unit == TextInputUnit::Utf16CodeUnit) {
    first -= std::min(first, cmd.delete_before);
    last += std::min(Length(text) - last, cmd.delete_after);
    if (!Valid(text, {first, last})) return false;
  } else {
    auto left = Utf16OffsetToUtf8Byte(text, first);
    auto right = Utf16OffsetToUtf8Byte(text, last);
    const auto continuation = [&](std::size_t i) { return (text[i] & 0xC0) == 0x80; };
    for (auto n = cmd.delete_before; n && left; --n) {
      do { --left; } while (left && continuation(left));
    }
    for (auto n = cmd.delete_after; n && right < text.size(); --n) {
      do { ++right; } while (right < text.size() && continuation(right));
    }
    first = Length(std::string_view(text).substr(0, left));
    last = Length(std::string_view(text).substr(0, right));
  }
  if (value.composition) {
    if (first < value.composition->start || last > value.composition->end) return false;
    value.composition->end -= (range.start - first) + (last - range.end);
  } else if (!draft.rich_runs.empty()) {
    // Delete the two sides independently so repeated characters inside the selection keep their styles.
    const std::pair<std::size_t, std::size_t> matches[] = {
        {Utf16OffsetToUtf8Byte(text, first), Utf16OffsetToUtf8Byte(text, range.start)},
        {Utf16OffsetToUtf8Byte(text, range.end), Utf16OffsetToUtf8Byte(text, last)},
    };
    ReplaceRunMatches(draft.rich_runs, matches, {});
  }
  auto selection = value.selection;
  ReplaceText(value, {range.end, last}, {});
  ReplaceText(value, {first, range.start}, {});
  selection.anchor -= range.start - first;
  selection.active -= range.start - first;
  value.selection = selection;
  return true;
}

bool ApplyCommand(CellEditBuffer& draft, const TextInputCommand& cmd) {
  using Kind = TextInputCommandKind;
  auto value = draft.value;
  auto& composition = value.composition;
  auto range = cmd.target.value_or(composition.value_or(value.selection.Range()));
  if (cmd.coordinate_space == TextInputCoordinateSpace::Composition) {
    if (!composition || !cmd.target || range.start < 0 || range.end > composition->end - composition->start ||
        range.start > range.end) return false;
    range.start += composition->start;
    range.end += composition->start;
  } else if (composition && cmd.target) {
    return false;
  }
  if (!Valid(value.text, range)) return false;
  switch (cmd.kind) {
    case Kind::SetSelection:
      if (!cmd.selection_after || cmd.target || !cmd.text.empty()) return false;
      break;
    case Kind::BeginComposition:
      if (composition || !cmd.target) return false;
      composition = range;
      break;
    case Kind::UpdateComposition:
      if (!composition) composition = range;
      ReplaceText(value, range, cmd.text);
      composition->end += value.selection.active - range.end;
      value.selection = {composition->end, composition->end};
      break;
    case Kind::CommitText:
      if (composition && cmd.target) return false;
      ReplaceText(value, range, cmd.text);
      composition.reset();
      break;
    case Kind::FinishComposition:
      composition.reset();
      break;
    case Kind::CancelComposition:
      if (composition) value = draft.Confirmed();
      break;
    case Kind::DeleteSurrounding:
      if (!DeleteSurrounding(draft, value, cmd)) return false;
      if (!composition) {
        draft.value.text = value.text;
        draft.typing_style.reset();
      }
      break;
  }
  if (cmd.selection_after) {
    if (!Valid(value.text, cmd.selection_after->Range())) return false;
    value.selection = *cmd.selection_after;
  }
  draft.Update(std::move(value), range);
  return true;
}

class CellTextClient final : public TextInputClient, public TextSelectionClient {
public:
  CellTextClient(OfficeController controller, CellPosition position)
      : controller_(std::move(controller)), position_(position) {}

  const CellEditSession* Edit() const {
    const auto* edit = ControllerAccess::CellEdit(controller_);
    return edit && edit->in_grid && edit->position == position_ ? edit : nullptr;
  }

  void Prepare(Rect bounds, TextMeasurer& measurer) {
    const auto* edit = Edit();
    if (!edit) return;
    const auto doc = ControllerAccess::SharedDoc(controller_);
    const auto* book = doc ? doc->AsWorkbook() : nullptr;
    if (!book || edit->sheet >= book->sheets.size()) return;
    const auto& sheet = book->sheets[edit->sheet];
    const auto* cell = sheet.CellAt(position_.row, position_.col);
    const float zoom = controller_.Zoom();
    const bool dark = controller_.ThemeMode() == OfficeThemeMode::Dark;
    const Color default_bg = dark ? Color::Rgb(30, 34, 42) : Color::White();
    const Color cell_bg = (cell && !cell->fill_rgb.empty()) ? ParseHexColor(cell->fill_rgb, default_bg) : default_bg;
    const float bg_lum = 0.299F * cell_bg.red + 0.587F * cell_bg.green + 0.114F * cell_bg.blue;
    const Color fallback_ink = (bg_lum < 0.45F) ? Color::Rgb(229, 234, 242) : Color::Rgb(31, 35, 40);
    Color resolved_ink = (cell && !cell->text_rgb.empty()) ? ParseHexColor(cell->text_rgb, fallback_ink) : fallback_ink;
    const float fg_lum = 0.299F * resolved_ink.red + 0.587F * resolved_ink.green + 0.114F * resolved_ink.blue;
    if (std::fabs(fg_lum - bg_lum) < 0.24F) {
      resolved_ink = fallback_ink;
    }
    const float size = static_cast<float>((cell && cell->font_size_pt ? *cell->font_size_pt :
                                            sheet.normal_font_size_pt) / 0.75) * zoom;
    const auto& family = cell && !cell->font_family.empty() ? cell->font_family : sheet.normal_font_family;
    const auto font = MakeCellFont(family, size, cell && cell->bold ? FontWeight::Bold : FontWeight::Regular,
                                   cell && cell->italic ? FontSlant::Italic : FontSlant::Normal);
    const TextStyle base{font, resolved_ink,
                         cell && cell->underline ? TextDecoration::Underline : TextDecoration::None};
    const auto align = cell && cell->align != ParagraphAlign::Default ? ToTextAlign(cell->align) : TextAlign::Leading;
    const auto wrap = cell && cell->wrap_text ? TextWrap::Word : TextWrap::NoWrap;
    const float indent = cell ? cell->indent_level * 10.0F * zoom : 0;
    const float left = 3 + (align == TextAlign::Leading ? indent : 0);
    const float right = 2 + (align == TextAlign::Trailing ? indent : 0);
    bounds_ = bounds;
    const float width = std::max(1.0F, bounds.width - left - right);
    const auto& value = edit->value;
    const auto preview = value.composition ? edit->PreviewRuns() : std::vector<OfficeRun>{};
    layout_ = LayoutCellText(measurer, value.text, value.composition ? preview : edit->rich_runs, base, width,
                             {.align = align, .wrap = wrap}, zoom);
    const float spare = bounds.height - layout_->Metrics().size.height;
    origin_ = {bounds.x + left, bounds.y + spare * 0.5F};
    if (cell && cell->vertical_align == TableVerticalAlign::Top) origin_.y = bounds.y;
    if (cell && cell->vertical_align == TableVerticalAlign::Bottom) origin_.y = bounds.y + spare;
    auto caret = layout_->CaretRect({value.selection.active, value.selection.affinity});
    const auto reveal = [](float offset, float start, float size, float limit) {
      return std::clamp(offset, 2.0F - start, std::max(2.0F - start, limit - start - size - 2.0F));
    };
    scroll_.x = reveal(scroll_.x, origin_.x - bounds.x + caret.x, 2, bounds.width);
    scroll_.y = reveal(scroll_.y, origin_.y - bounds.y + caret.y, caret.height, bounds.height);
    if (spare >= 0) scroll_.y = 0;
    if (layout_->Lines().size() <= 1 && (layout_->Lines().empty() || layout_->Lines()[0].bounds.width < width - 2)) {
      scroll_.x = 0;
    }
    origin_.x += scroll_.x;
    origin_.y += scroll_.y;
    selection_ = value.selection;
    composition_ = value.composition;
    rendered_text_ = value.text;
  }

  void Paint(PaintContext& paint, bool caret_visible) const {
    if (!layout_) return;
    paint.PushClip(bounds_);
    auto accent = SelectionHandleColor();
    if (!selection_.IsCollapsed()) {
      auto highlight = accent;
      highlight.alpha = 0.24F;
      for (auto rect : layout_->RangeRects(selection_.Range())) paint.DrawRect(NodeRect(rect), highlight);
    }
    paint.DrawText(origin_, *layout_);
    if (composition_) {
      for (auto rect : layout_->RangeRects(*composition_)) {
        rect.y += rect.height - 1;
        rect.height = 1;
        paint.DrawRect(NodeRect(rect), accent);
      }
    }
    if (caret_visible && selection_.IsCollapsed()) {
      auto rect = NodeRect(layout_->CaretRect({selection_.active, selection_.affinity}));
      rect.width = 1.5F;
      paint.DrawRect(rect, accent);
    }
    paint.PopClip();
  }

  TextInputConfiguration Configuration() const override {
    return {.action = TextInputAction::Done, .multiline = true};
  }

  TextInputState State() const override {
    // Formula references and toolbar edits can arrive between geometry passes.
    const auto* edit = Edit();
    if (edit && published_ != edit->value) {
      if (published_.text != edit->value.text) ++content_revision_;
      published_ = edit->value;
      ++revision_;
    }
    return {session_, revision_, content_revision_, published_.selection, published_.composition};
  }

  TextInputState BeginTextInput(TextInputSessionId id) override {
    session_ = id;
    ++revision_;
    return State();
  }

  void EndTextInput(TextInputSessionId id, TextInputEndReason) override {
    if (id != session_) return;
    session_ = 0;
    if (const auto* edit = Edit(); edit && edit->value.composition) {
      ControllerAccess::UpdateCellEdit(controller_, edit->Confirmed(), CellEditSource::Grid, edit->pick_references);
    }
  }

  TextInputApplyResult ApplyTextInput(const TextInputCommandBatch& batch) override {
    const auto* edit = Edit();
    if (!edit || !session_ || session_ != batch.session_id) return {TextInputResultCode::SessionMismatch};
    if (batch.commands.empty()) return {TextInputResultCode::Rejected};
    CellEditBuffer next = *edit;
    for (const auto& cmd : batch.commands) {
      if (!ApplyCommand(next, cmd)) return {TextInputResultCode::Rejected};
    }
    Publish(std::move(next));
    return {TextInputResultCode::Ok};
  }

  TextInputContext QueryTextInputContext(TextInputSessionId id, TextOffset start, TextOffset length) const override {
    const auto* edit = Edit();
    if (!edit || id != session_) return {TextInputResultCode::SessionMismatch, id};
    const auto& value = edit->value;
    if (length < 0 || !Valid(value.text, start)) return {TextInputResultCode::Rejected, id};
    const auto total = Length(value.text);
    const auto end = start + std::min(length, total - start);
    if (!Valid(value.text, end)) return {TextInputResultCode::Rejected, id};
    const auto first = Utf16OffsetToUtf8Byte(value.text, start);
    return {TextInputResultCode::Ok, id, start, total,
            value.text.substr(first, Utf16OffsetToUtf8Byte(value.text, end) - first), value.selection, value.composition};
  }

  TextInputGeometry QueryTextInputGeometry(TextInputSessionId id, TextRange range) const override {
    if (!Edit() || id != session_) return {TextInputResultCode::SessionMismatch, id};
    if (!layout_ || !Valid(rendered_text_, range)) return {TextInputResultCode::Rejected, id};
    auto rects = layout_->RangeRects(range);
    for (auto& rect : rects) rect = NodeRect(rect);
    return {TextInputResultCode::Ok, id, NodeRect(layout_->CaretRect({range.end, selection_.affinity})), std::move(rects)};
  }

  TextInputPositionResult QueryTextInputPosition(TextInputSessionId id, Point point) const override {
    if (!Edit() || id != session_ || !layout_) return {TextInputResultCode::SessionMismatch, id};
    return {TextInputResultCode::Ok, id, Hit(point)};
  }

  TextInputKeyResult HandleTextKey(const KeyEvent& event) override {
    using Result = TextInputKeyResult;
    const auto* edit = Edit();
    if (!edit || !layout_ || event.type != KeyEventType::Down) return Result::Unhandled;
    if (ControllerAccess::HandleCellEditKey(controller_, event)) return Result::Handled;
    if (edit->value.composition) {
      if (event.key != Key::Escape) return Result::Unhandled;
      ControllerAccess::UpdateCellEdit(controller_, edit->Confirmed(), CellEditSource::Grid, edit->pick_references);
      return Result::Handled;
    }
    const auto sel = edit->value.selection;
    auto range = sel.Range();
    const bool ctrl = event.modifiers.control || event.modifiers.meta;
    const bool shift = event.modifiers.shift;
    if (ctrl && event.key == Key::A) {
      Select({0, Length(edit->value.text)});
      return Result::Handled;
    }
    TextPosition pos{sel.active, sel.affinity};
    const auto lines = layout_->Lines();
    switch (event.key) {
      case Key::ArrowLeft:
      case Key::ArrowRight: {
        const bool right = event.key == Key::ArrowRight;
        if (!shift && !sel.IsCollapsed()) pos.offset = right ? range.end : range.start;
        else if (ctrl) pos.offset = WordBoundary(pos.offset, right);
        else pos.offset = right ? layout_->NextCaretOffset(pos.offset) : layout_->PreviousCaretOffset(pos.offset);
        pos.affinity = right ? TextAffinity::Upstream : TextAffinity::Downstream;
        break;
      }
      case Key::Home:
      case Key::End: {
        const auto line = ctrl || lines.empty() ? TextRange{0, Length(edit->value.text)}
                                                : lines[layout_->LineIndex(pos)].range;
        pos = event.key == Key::Home ? TextPosition{line.start} : TextPosition{line.end, TextAffinity::Upstream};
        break;
      }
      case Key::ArrowUp:
      case Key::ArrowDown: {
        const bool down = event.key == Key::ArrowDown;
        const auto index = layout_->LineIndex(pos);
        if (lines.empty() || (down ? index + 1 >= lines.size() : !index)) {
          pos = {down ? Length(edit->value.text) : 0};
        } else {
          const auto bounds = lines[down ? index + 1 : index - 1].bounds;
          pos = layout_->HitTest({layout_->CaretRect(pos).x, bounds.y + bounds.height * 0.5F});
        }
        break;
      }
      case Key::Backspace:
      case Key::Delete:
        if (sel.IsCollapsed()) {
          if (event.key == Key::Backspace) {
            range.start = ctrl ? WordBoundary(range.start, false) : layout_->PreviousCaretOffset(range.start);
          } else {
            range.end = ctrl ? WordBoundary(range.end, true) : layout_->NextCaretOffset(range.end);
          }
        }
        Replace(range, {});
        return Result::Handled;
      case Key::Enter:
        if (event.modifiers.alt) {
          Replace(range, "\n");
        } else if (ControllerAccess::CommitCellEdit(controller_)) {
          // Software keyboard actions go directly to the input client, bypassing KeyIntercept.
          controller_.Spreadsheet().MoveCellSelection(shift ? -1 : 1, 0);
        }
        return Result::Handled;
      default:
        if (ctrl || event.modifiers.alt || event.text.empty() || static_cast<unsigned char>(event.text.front()) < 32) {
          return Result::Unhandled;
        }
        Replace(range, event.text);
        return Result::Handled;
    }
    Select({shift ? sel.anchor : pos.offset, pos.offset, pos.affinity});
    return Result::Handled;
  }

  TextEditingActionStatus GetTextEditingActionStatus(TextEditingAction action, const Clipboard& cb) const override {
    using Status = TextEditingActionStatus;
    const auto* edit = Edit();
    if (!edit || edit->value.composition) return Status::Disabled;
    if (action == TextEditingAction::SelectAll) return edit->value.text.empty() ? Status::Disabled : Status::Handle;
    if (action == TextEditingAction::Paste) return cb.SupportsSynchronousText() ? Status::Handle : Status::UseDefault;
    return edit->value.selection.IsCollapsed() ? Status::Disabled : Status::Handle;
  }

  void PerformTextEditingAction(TextEditingAction action, const Clipboard& cb) override {
    if (GetTextEditingActionStatus(action, cb) != TextEditingActionStatus::Handle) return;
    const auto& value = Edit()->value;
    if (action == TextEditingAction::SelectAll) {
      Select({0, Length(value.text)});
    } else if (action == TextEditingAction::Paste) {
      if (const auto text = cb.ReadText(); text && !text->empty()) controller_.PasteRichAtSelection(*text);
    } else {
      const auto range = value.selection.Range();
      const auto text = controller_.CopySelectionText();
      if (!text.empty() && cb.WriteText(text) && action == TextEditingAction::Cut) Replace(range, {});
    }
  }

  void Place(Point point, bool extend) {
    const auto* edit = Edit();
    if (!layout_ || !edit || edit->value.composition) return;
    const auto hit = Hit(point);
    Select({extend ? edit->value.selection.anchor : hit.offset, hit.offset, hit.affinity});
  }

  bool ClearSelection() override {
    const auto* edit = Edit();
    if (!edit || edit->value.selection.IsCollapsed()) return false;
    const auto sel = edit->value.selection;
    Select({sel.active, sel.active, sel.affinity});
    return true;
  }

  bool SelectWord(Point point) override {
    if (!Edit() || !layout_ || rendered_text_.empty()) return false;
    auto start = Hit(point).offset;
    if (start == Length(rendered_text_)) start = layout_->PreviousCaretOffset(start);
    const auto end = layout_->NextCaretOffset(start);
    Select({WordBoundary(end, false), WordBoundary(start, true)});
    return true;
  }

  bool ExtendSelection(Point point, bool start_handle) override {
    if (!Edit() || !layout_) return false;
    const auto hit = Hit(point);
    const auto range = Edit()->value.selection.Range();
    if (start_handle) Select({range.end, std::min(range.end, hit.offset), hit.affinity});
    else Select({range.start, std::max(range.start, hit.offset), hit.affinity});
    return true;
  }

  std::optional<TextSelectionGeometry> QuerySelectionGeometry() const override {
    if (!Edit() || !layout_ || selection_.IsCollapsed()) return {};
    const auto range = selection_.Range();
    TextSelectionGeometry geometry;
    geometry.start = NodeRect(layout_->CaretRect({range.start}));
    geometry.end = NodeRect(layout_->CaretRect({range.end, TextAffinity::Upstream}));
    const auto rects = layout_->RangeRects(range);
    if (!rects.empty()) geometry.toolbar_anchor = NodeRect(rects.front());
    return geometry;
  }

  Color SelectionHandleColor() const noexcept override {
    return controller_.ThemeMode() == OfficeThemeMode::Dark ? Color::Rgb(52, 168, 108) : Color::Rgb(33, 115, 70);
  }

private:
  TextOffset WordBoundary(TextOffset pos, bool right) const {
    const auto word = [&](TextOffset offset) {
      const auto byte = Utf16OffsetToUtf8Byte(rendered_text_, offset);
      if (byte >= rendered_text_.size()) return false;
      const auto ch = static_cast<unsigned char>(rendered_text_[byte]);
      return std::isalnum(ch) || ch == '_';
    };
    auto next = right ? layout_->NextCaretOffset(pos) : layout_->PreviousCaretOffset(pos);
    if (!word(right ? pos : next)) return next;
    while (pos != next) {
      pos = next;
      next = right ? layout_->NextCaretOffset(pos) : layout_->PreviousCaretOffset(pos);
      if (!word(right ? pos : next)) break;
    }
    return pos;
  }

  void Publish(CellEditBuffer next) {
    ControllerAccess::PublishCellEdit(controller_, std::move(next));
  }

  void Replace(TextRange range, std::string_view text) {
    CellEditBuffer next = *Edit();
    if (!Valid(next.value.text, range)) return;
    auto value = next.value;
    ReplaceText(value, range, text);
    next.Update(std::move(value), range);
    Publish(std::move(next));
  }

  void Select(TextSelection selection) {
    const auto* edit = Edit();
    if (!edit || edit->value.composition || !Valid(edit->value.text, selection.Range())) return;
    auto value = edit->value;
    value.selection = selection;
    ControllerAccess::UpdateCellEdit(controller_, std::move(value), CellEditSource::Grid, edit->pick_references);
  }

  TextPosition Hit(Point point) const {
    return layout_->HitTest({point.x - origin_.x, point.y - origin_.y});
  }

  Rect NodeRect(Rect rect) const {
    rect.x += origin_.x;
    rect.y += origin_.y;
    return rect;
  }

  OfficeController controller_;
  CellPosition position_;
  TextInputSessionId session_ = 0;
  mutable TextEditingValue published_;
  mutable std::uint64_t revision_ = 0;
  mutable std::uint64_t content_revision_ = 0;
  Rect bounds_{};
  Point origin_{};
  Point scroll_{};
  std::optional<TextLayout> layout_;
  std::string rendered_text_;
  TextSelection selection_;
  std::optional<TextRange> composition_;
};

class CellTextExtension;

struct CellTextModifier {
  using Extension = CellTextExtension;
  OfficeController controller;
  CellPosition position;
  ViewHandle handle;
  std::uint64_t document;
  std::uint64_t revision;
  bool operator==(const CellTextModifier&) const = default;
};

class CellTextExtension final : public NodeExtension {
public:
  CellTextExtension(ViewNode&, const CellTextModifier& mod)
      : mod_(mod), client_(std::make_shared<CellTextClient>(mod.controller, mod.position)) {}

  void Update(ViewNode&, const CellTextModifier& mod) {
    if (mod.controller != mod_.controller || mod.position != mod_.position) {
      client_ = std::make_shared<CellTextClient>(mod.controller, mod.position);
      drag_.reset();
    }
    mod_ = mod;
    dirty_ = true;
    elapsed_ = 0;
    InvalidatePaint();
  }

  std::shared_ptr<TextInputClient> GetTextInputClient() noexcept override { return client_; }

  TextSelectionClient* GetTextSelectionClient() noexcept override { return client_.get(); }

  PaintInvalidation PrepareGeometry(ViewNode& node, TextMeasurer& measurer) override {
    if (!dirty_ && bounds_ == node.ContentBounds()) return PaintInvalidation::None;
    dirty_ = false;
    bounds_ = node.ContentBounds();
    client_->Prepare(bounds_, measurer);
    return PaintInvalidation::Foreground;
  }

  void PaintAboveContent(const ViewNode&, PaintContext& paint) const override {
    client_->Paint(paint, focused_ && elapsed_ < 0.55);
  }

  bool HitTest(ViewNode& node, Point point) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(point);
  }

  PointerResult OnPointer(ViewNode&, const PointerEvent& event) override {
    if (drag_ && event.pointer_id == *drag_) {
      if (event.type == PointerEventType::Move) client_->Place(event.position, true);
      if (event.type == PointerEventType::Up || event.type == PointerEventType::Cancel) drag_.reset();
      return PointerResult::Handled;
    }
    if (event.type != PointerEventType::Down || event.changed_button == PointerButton::Secondary) {
      return PointerResult::Ignored;
    }
    (void)mod_.handle.RequestFocus(false);
    client_->Place(event.position, event.modifiers.shift);
    if (event.device_kind == PointerDeviceKind::Touch) return PointerResult::Handled;
    drag_ = event.pointer_id;
    return PointerResult::Capture;
  }

  void OnFocusChanged(ViewNode&, bool focused, bool) override {
    focused_ = focused;
    elapsed_ = 0;
    if (!focused) drag_.reset();
    InvalidatePaint();
  }

  FrameResult OnFrame(ViewNode&, const FrameInfo& frame) override {
    if (!focused_ || !client_->State().selection.IsCollapsed()) return {};
    const bool visible = elapsed_ < 0.55;
    elapsed_ = std::fmod(elapsed_ + frame.delta_time, 1.1);
    if (visible != (elapsed_ < 0.55)) InvalidatePaint();
    return {.needs_frame = true};
  }

private:
  CellTextModifier mod_;
  std::shared_ptr<CellTextClient> client_;
  std::optional<std::int64_t> drag_;
  Rect bounds_{};
  bool dirty_ = true;
  bool focused_ = false;
  double elapsed_ = 0;
};

} // namespace

View CellTextField(OfficeController controller, CellPosition position, ViewHandle handle) {
  const bool dark = controller.ThemeMode() == OfficeThemeMode::Dark;
  const Color accent = dark ? Color::Rgb(52, 168, 108) : Color::Rgb(33, 115, 70);
  const Color border = ControllerAccess::CellEditValid(controller) ? accent : Color::Rgb(217, 48, 37);
  Color bg = dark ? Color::Rgb(30, 34, 42) : Color::White();
  if (const auto doc = ControllerAccess::SharedDoc(controller); doc && doc->AsWorkbook()) {
    const auto* edit = ControllerAccess::CellEdit(controller);
    const std::size_t si = edit ? edit->sheet : controller.Spreadsheet().ActiveSheetIndex();
    if (si < doc->AsWorkbook()->sheets.size()) {
      if (const auto* cell = doc->AsWorkbook()->sheets[si].CellAt(position.row, position.col);
          cell && !cell->fill_rgb.empty()) {
        bg = ParseHexColor(cell->fill_rgb, bg);
      }
    }
  }
  return Column {}.Key("office.sheet.editor").With(
      Focusable{}, handle, PointerCursor(PointerCursorKind::Text),
      Background(bg), Border(border, 2.0F),
      CellTextModifier{controller, position, handle, ControllerAccess::DocRevision(controller),
                       ControllerAccess::UiRevision(controller)});
}

} // namespace huxerui::office::internal
