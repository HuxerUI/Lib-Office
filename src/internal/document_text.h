#pragma once

#include <huxerui/app.h>
#include <huxerui_office_resources.h>

#include <stdexcept>
#include <string>
#include <string_view>

namespace huxerui::office::internal {

// Event handlers resolve the current locale without subscribing to composition changes.
inline std::string ActionText(const StringVariant& text) {
  return UseService<Resources>()->GetString(text);
}

// Document defaults are captured at creation. Headless callers retain the English defaults.
inline std::string DocumentText(const StringVariant& text, std::string_view fallback) {
  try {
    return ActionText(text);
  } catch (const std::logic_error&) {
    return std::string(fallback);
  }
}

} // namespace huxerui::office::internal
