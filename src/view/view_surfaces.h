#pragma once

#include <cstddef>
#include <cstdint>
#include <functional>
#include <optional>
#include <string>
#include <string_view>

#include <huxerui/geometry.h>
#include <huxerui/office/view.h>
#include <huxerui/paint.h>
#include <huxerui/view.h>

namespace huxerui::office::internal {

inline bool HandleScrollZoom(const OfficeController& controller, const ScrollInputEvent& event) {
  if (event.phase == ScrollPhase::Cancel || !event.modifiers.control) return false;
  if (event.kind == ScrollInputKind::Momentum) return true;
  if (event.delta_y < 0.0F) controller.ZoomIn();
  else if (event.delta_y > 0.0F) controller.ZoomOut();
  return true;
}

struct WordRulerPage {
  Rect paper;
  EdgeInsets margins;
  float point_scale = 1.0F;
  std::size_t section = 0;
  float window_x = 0.0F;
  bool operator==(const WordRulerPage&) const = default;
};

struct WordEditorCallbacks {
  std::function<void(WordRulerPage)> on_ruler_page;
  std::function<void(HeaderFooterVariant)> on_running_variant;
  std::function<void(std::size_t block_idx, Point window_pos)> on_paragraph_context_menu;
  std::function<void(std::size_t block_idx, std::size_t row, std::size_t col, Point window_pos)> on_table_context_menu;
  std::function<void(Point window_pos)> on_selection_toolbar;
  std::function<void()> on_dismiss_selection_toolbar;
  std::function<void(std::string_view url)> on_link_activated;
  std::function<void(const OfficeVideo& video, Point window_pos)> on_play_video;
  std::function<void(std::size_t block_idx, std::size_t expr_idx, std::string expr, Point window_pos)> on_edit_equation;
};

View WordRichDocumentSurface(OfficeController controller, WordViewOptions options,
                             WordEditorCallbacks callbacks = {});

enum class SpreadsheetContextTarget : std::uint8_t {
  Cell = 0,
  RowHeader,
  ColHeader,
  Chart,
};

struct SpreadsheetSurfaceCallbacks {
  std::function<void(SpreadsheetContextTarget target, std::uint32_t row, std::uint32_t col, Point window_pos)> on_context_menu;
  std::function<void(std::uint32_t col, Point window_pos)> on_filter_column;
  std::function<void(std::size_t chart_index, Point window_pos)> on_edit_chart;
};

View SpreadsheetGridSurface(OfficeController controller, SpreadsheetViewOptions options,
                            SpreadsheetSurfaceCallbacks callbacks = {});

struct SlideStageCallbacks {
  std::function<void(std::optional<std::size_t> element_index, Point window_pos)> on_context_menu;
  std::function<void(std::size_t element_index, Rect stage_local_rect)> on_double_click_element;
};

struct SlidePaintLabels {
  std::string image;
  std::string series;
  bool operator==(const SlidePaintLabels&) const = default;
};

SlidePaintLabels UseSlidePaintLabels();

struct SlideTextScene;

void PaintSlideContentWithAnim(const SlidePaintLabels& labels, PaintContext& paint, const OfficeDocument& doc,
                               const Slide& slide, const Presentation& pres, Rect stage_rect,
                               std::optional<std::size_t> skip_element,
                               std::optional<std::size_t> revealed_anim_steps, float step_elapsed_ms,
                               const SlideTextScene* scene = nullptr);

void PaintSlideContent(const SlidePaintLabels& labels, PaintContext& paint, const OfficeDocument& doc, const Slide& slide,
                       const Presentation& pres, Rect stage_rect,
                       std::optional<std::size_t> skip_element = std::nullopt);

View SlideStageSurface(OfficeController controller, bool editable,
                       SlideStageCallbacks callbacks = {});

StringResource SlideTransitionLabel(SlideTransitionEffect effect);

View SlideshowPlayerSurface(OfficeController controller);

} // namespace huxerui::office::internal
