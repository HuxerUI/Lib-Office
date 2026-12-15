#pragma once

#include <huxerui/environment.h>
#include <huxerui/office/view.h>
#include <huxerui/view.h>

#include <functional>
#include <optional>

namespace huxerui::office::internal {

/// Resolves the effective ViewportClass from explicit view/controller overrides or HuxerUI's UseViewportClass().
inline ViewportClass ResolveOfficeViewport(const OfficeController& controller,
                                           OfficeLayoutMode opt_override = OfficeLayoutMode::Auto) {
  const OfficeLayoutMode mode = (opt_override != OfficeLayoutMode::Auto) ? opt_override : controller.LayoutMode();
  switch (mode) {
    case OfficeLayoutMode::Expanded: return ViewportClass::Expanded;
    case OfficeLayoutMode::Medium: return ViewportClass::Medium;
    case OfficeLayoutMode::Compact: return ViewportClass::Compact;
    case OfficeLayoutMode::Auto: break;
  }
  return UseViewportClass();
}

View BuildMediumRibbonView(OfficeController controller, OfficeRibbonCallbacks callbacks);

View BuildCompactTopBarView(OfficeController controller, OfficeRibbonCallbacks callbacks);

View BuildMediumStatusBarView(OfficeController controller);

View BuildCompactBottomBarView(OfficeController controller);

View BuildCompactImeAccessoryBarView(OfficeController controller,
                                     std::optional<ViewHandle> editor_focus_anchor = std::nullopt,
                                     std::function<Rect(float)> editor_bar_anchor_rect = {});

View BuildCompactSearchBarView(OfficeController controller, std::function<void()> on_close);

View BuildCompactFormulaBarView(OfficeController controller);

View BuildCompactSlideFilmstripView(OfficeController controller, bool editable);

View BuildCompactDocumentViewport(OfficeController controller, View surface, Views bottom_chrome,
                                  std::string root_key);

} // namespace huxerui::office::internal
