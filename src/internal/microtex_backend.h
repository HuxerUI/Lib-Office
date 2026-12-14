#pragma once

#include <huxerui/color.h>
#include <huxerui/paint.h>
#include <huxerui/text.h>

#include <cstdint>
#include <functional>
#include <span>
#include <string>
#include <string_view>
#include <vector>

namespace huxerui::office::internal {

// Provided by CMake-generated microtex_fonts_embedded.cpp (~480 KB Computer Modern / AMS .ttf bundle).
std::span<const std::uint8_t> FindEmbeddedMicroTeXFont(std::string_view path_or_name) noexcept;

struct MicroTeXMetrics {
  float width = 0.0F;
  float height = 0.0F;
  float depth = 0.0F;
  bool ok = false;
};

struct MicroTeXVectorCallbacks {
  // Draws a single glyph from an embedded Computer Modern / AMS TrueType font at baseline (x, y).
  // sx and sy are the horizontal/vertical scale factors relative to font_size_pt (usually 1.0, 1.0).
  std::function<void(std::string_view font_key, std::span<const std::uint8_t> font_bytes,
                     std::uint32_t codepoint, float x, float baseline_y, float font_size_pt,
                     float scale_x, float scale_y)> draw_glyph;
  // Draws fallback UTF-8 text (e.g. CJK or unrecognized text inside \text{...}) at baseline (x, y).
  std::function<void(std::string_view utf8, bool bold, bool italic,
                     float x, float baseline_y, float font_size_pt)> draw_text;
  std::function<void(float x1, float y1, float x2, float y2, float thickness)> draw_line;
  std::function<void(float x, float y, float w, float h)> fill_rect;
  std::function<void(float x, float y, float w, float h, float thickness)> stroke_rect;
};

// Converts either native LaTeX (passed through) or linearized OMML/math syntax to MicroTeX LaTeX.
std::string ConvertExpressionToLaTeX(std::string_view expr);

// Measures a math expression using MicroTeX's TeXBox layout engine (thread-safe).
MicroTeXMetrics MeasureMicroTeX(std::string_view expr, float text_size, float max_width = 0.0F);

// Renders a math expression using MicroTeX into generic vector callbacks (used by PDF export).
bool RenderMicroTeXVector(std::string_view expr, float text_size, float max_width,
                          float origin_x, float origin_y, const MicroTeXVectorCallbacks& cb);

// Pre-shaped equation layout batch built during PrepareGeometry/Layout and painted in O(1) without re-parsing MicroTeX.
struct MicroTeXLayoutBatch {
  struct TextItem {
    float x = 0.0F;
    float y = 0.0F;
    float anchor_x = 0.0F;
    float sx_ratio = 1.0F;
    huxerui::TextLayout layout;
  };
  struct LineItem {
    float x1 = 0.0F;
    float y1 = 0.0F;
    float x2 = 0.0F;
    float y2 = 0.0F;
    float width = 1.0F;
    huxerui::Color color{};
  };
  struct RectItem {
    huxerui::Rect rect{};
    huxerui::Color color{};
    float border_width = 0.0F; // 0 => filled rect, >0 => stroked border
    float corner_radius = 0.0F;
  };

  float width = 0.0F;
  float height = 0.0F;
  float depth = 0.0F;
  bool ok = false;
  std::vector<TextItem> texts;
  std::vector<LineItem> lines;
  std::vector<RectItem> rects;

  void Paint(huxerui::PaintContext& paint, float origin_x, float origin_y) const;
};

// Builds a pre-shaped HuxerUI TextLayout batch from cached MicroTeX display commands (zero work during OnPaint).
MicroTeXLayoutBatch BuildMicroTeXLayoutBatch(huxerui::TextMeasurer& measurer, std::string_view expr,
                                             float text_size_px, float max_width_px, huxerui::Color ink);

// Renders a math expression using cached MicroTeX display commands directly onto a HuxerUI PaintContext.
bool RenderMicroTeXToPaintContext(huxerui::PaintContext& paint, std::string_view expr,
                                  float text_size_px, float max_width_px,
                                  float origin_x, float origin_y, huxerui::Color ink);

} // namespace huxerui::office::internal
