#pragma once

#include <cstddef>

namespace huxerui::office::internal {

// A zero count requests a fresh column. A line taller than the full page must still advance.
template <class Height>
std::size_t FitWordLines(std::size_t remaining, float available, float capacity, bool at_top,
                         bool keep_together, bool widow_control, Height height) {
  if (!remaining || height(remaining) <= available) return remaining;
  if (!at_top && keep_together && height(remaining) <= capacity) return 0;
  std::size_t count = 0;
  while (count < remaining && height(count + 1) <= available) ++count;
  if (widow_control && count < remaining) {
    if (remaining - count == 1 && count >= 3) --count;
    if (!at_top && (count < 2 || remaining - count < 2)) return 0;
  }
  return count || !at_top ? count : 1;
}

} // namespace huxerui::office::internal
