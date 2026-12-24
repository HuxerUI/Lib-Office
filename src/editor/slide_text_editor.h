#pragma once

#include "controller/controller_access.h"

#include <huxerui/office/controller.h>
#include <huxerui/paint.h>
#include <huxerui/text_input.h>

#include <map>
#include <span>

namespace huxerui::office::internal {

struct SlideTextBox {
  Rect clip;
  Rect bounds;
  TextStyle style;
  TextLayoutOptions options;
  float scale = 1;
  float font_scale = 1;
  Transform2D orientation;
};

Transform2D SlideTransform(Rect box, double degrees, bool flip_x = false, bool flip_y = false);

class SlideTextLayout {
public:
  SlideTextLayout(TextMeasurer& measurer, const SlideTextBox& box, std::span<const OfficeParagraph> paragraphs,
                  Transform2D object_transform = {});

  void Paint(PaintContext& paint) const;

  bool Contains(Point stage_point, float inset = 0) const;

  void Reflow(std::span<const OfficeParagraph> paragraphs);

  std::optional<TextSelection> selection;
  std::optional<TextRange> composition;
  bool show_caret = true;

  const std::string* LinkAt(Point stage_point) const;

  TextPosition HitTest(Point stage_point) const;

  Rect CaretRect(TextPosition position) const;

  std::vector<Rect> RangeRects(TextRange range) const;

  TextOffset AdjacentOffset(TextOffset offset, bool forward) const;

  TextRange LineRange(TextPosition position) const;

  TextPosition Vertical(TextPosition position, bool down) const;

  Rect ToStage(Rect rect) const;

  const std::string& Text() const { return text_; }

  TextOffset Length() const { return paragraphs_.back().end; }

private:
  struct Paragraph {
    TextLayout layout;
    Point origin;
    TextOffset start;
    TextOffset end;
    TextOffset marker;
    std::vector<Point> line_offsets;
  };

  const Paragraph& At(TextOffset offset) const;

  Point ToLocal(Point stage_point) const;

  SlideTextBox box_;
  Transform2D object_;
  Color caret_color_;
  std::string text_;
  std::vector<Paragraph> paragraphs_;
  std::vector<std::pair<Rect, std::string>> links_;
};

using SlideCell = std::pair<std::size_t, std::size_t>;

struct SlideElementText {
  std::shared_ptr<SlideTextLayout> body;
  std::map<SlideCell, std::shared_ptr<SlideTextLayout>> cells;
};

struct SlideTextScene {
  std::vector<SlideElementText> elements;

  std::shared_ptr<SlideTextLayout> Find(std::size_t index, std::optional<SlideCell> cell = {}) const {
    if (index >= elements.size()) return {};
    const auto& item = elements[index];
    if (!cell) return item.body;
    const auto it = item.cells.find(*cell);
    return it == item.cells.end() ? nullptr : it->second;
  }
};

class SlideTextClient final : public TextInputClient, public TextSelectionClient {
public:
  explicit SlideTextClient(OfficeController controller);

  void Attach(std::shared_ptr<SlideTextLayout> layout, Point origin);

  bool Active() const;

  void Close();

  bool Contains(Point position) const;

  void PlaceCaret(Point position, bool extend);

  bool Tick(double seconds, bool focused);

  TextInputConfiguration Configuration() const override;

  TextInputState State() const override;

  TextInputState BeginTextInput(TextInputSessionId session) override;

  void EndTextInput(TextInputSessionId session, TextInputEndReason reason) override;

  TextInputApplyResult ApplyTextInput(const TextInputCommandBatch& batch) override;

  TextInputContext QueryTextInputContext(TextInputSessionId id, TextOffset start, TextOffset length) const override;

  TextInputGeometry QueryTextInputGeometry(TextInputSessionId id, TextRange range) const override;

  TextInputPositionResult QueryTextInputPosition(TextInputSessionId id, Point point) const override;

  TextInputKeyResult HandleTextKey(const KeyEvent& event) override;

  TextEditingActionStatus GetTextEditingActionStatus(TextEditingAction action, const Clipboard& cb) const override;

  void PerformTextEditingAction(TextEditingAction action, const Clipboard& cb) override;

  bool ClearSelection() override;

  bool SelectWord(Point position) override;

  bool ExtendSelection(Point position, bool start_handle) override;

  std::optional<TextSelectionGeometry> QuerySelectionGeometry() const override;

  Color SelectionHandleColor() const noexcept override;

private:
  struct Composition {
    TextRange original;
    TextRange current;
    TextSelection selection;
    std::vector<OfficeParagraph> paragraphs;
    std::uint64_t revision;
  };

  TextSelection Selection() const;

  void Select(TextSelection selection);

  void Update();

  bool Replace(TextRange range, std::string_view text, bool soft = false, bool typing = false);

  bool Apply(const TextInputCommand& command);

  void CancelComposition();

  Point Local(Point position) const;

  Rect NodeRect(Rect rect) const;

  bool Valid(TextOffset offset) const;

  OfficeController controller_;
  std::shared_ptr<SlideTextLayout> layout_;
  Point origin_;
  TextInputSessionId session_ = 0;
  std::uint64_t revision_ = 0;
  std::uint64_t content_revision_ = 0;
  std::optional<Composition> composition_;
  double elapsed_ = 0;
};

} // namespace huxerui::office::internal
