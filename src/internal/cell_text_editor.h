#pragma once

#include "internal/paint.h"
#include <huxerui/office/controller.h>
#include <huxerui/view.h>

#include <span>

namespace huxerui::office::internal {

Font MakeCellFont(std::string_view family, float size_px, FontWeight weight, FontSlant slant);

TextLayout LayoutCellText(TextMeasurer& measurer, std::string_view text, std::span<const OfficeRun> runs,
                          const TextStyle& base, float width, TextLayoutOptions options, float zoom);

View CellTextField(OfficeController controller, CellPosition position, ViewHandle handle);

} // namespace huxerui::office::internal
