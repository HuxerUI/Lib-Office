#pragma once

#include <cstddef>
#include <functional>

#include <huxerui/geometry.h>
#include <huxerui/office/view.h>
#include <huxerui/view.h>

namespace huxerui::office::internal {

struct WordEditorCallbacks {
  std::function<void(std::size_t block_idx, Point window_pos)> on_paragraph_context_menu;
  std::function<void(std::size_t block_idx, std::size_t row, std::size_t col, Point window_pos)> on_table_context_menu;
  std::function<void(Point window_pos)> on_selection_toolbar;
  std::function<void()> on_dismiss_selection_toolbar;
  std::function<void(std::string_view url)> on_link_activated;
  std::function<void(const OfficeVideo& video, Point window_pos)> on_play_video;
};

View WordRichDocumentSurface(OfficeController controller, WordViewOptions options,
                                      WordEditorCallbacks callbacks = {});

} // namespace huxerui::office::internal
