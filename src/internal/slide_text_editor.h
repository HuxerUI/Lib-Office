#pragma once

#include <huxerui/office/controller.h>
#include <huxerui/paint.h>
#include <huxerui/text_input.h>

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

  bool Contains(Point stage_point) const;

  const std::string* LinkAt(Point stage_point) const;

  TextPosition HitTest(Point stage_point) const;

  Rect CaretRect(TextPosition position) const;

  std::vector<Rect> RangeRects(TextRange range) const;

  TextOffset AdjacentOffset(TextOffset offset, bool forward) const;

  TextRange LineRange(TextPosition position) const;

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
  std::string text_;
  std::vector<Paragraph> paragraphs_;
  std::vector<std::pair<Rect, std::string>> links_;
};

struct SlideTextScene {
  std::vector<std::optional<SlideTextLayout>> elements;

  const SlideTextLayout* Find(std::size_t index) const {
    return index < elements.size() && elements[index] ? &*elements[index] : nullptr;
  }
};

} // namespace huxerui::office::internal
