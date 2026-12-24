#pragma once

#include "document_actions.h"

namespace clear_office {

struct ShellPalette {
  huxerui::Color accent;
  huxerui::Color accent_fill;
  huxerui::Color danger;
  huxerui::Color chrome_bg;
  huxerui::Color active_tab_bg;
  huxerui::Color inactive_tab_bg;
  huxerui::Color shell_bg;
  huxerui::Color surface;
  huxerui::Color border;
  huxerui::Color ink;
  huxerui::Color ink_secondary;
  huxerui::Color ink_muted;
  huxerui::Color chip_active_bg;
  huxerui::Color chip_active_border;
};

struct ShellPanels {
  huxerui::State<bool> outline;
  huxerui::State<bool> inspector;
  huxerui::State<bool> search;
};

ShellPalette ResolveShellPalette(huxerui::office::OfficeThemeMode mode, DocumentFormat format);

huxerui::View OfficeTitleBar(DocumentActions actions, ShellPanels panels, ShellPalette palette,
                             huxerui::ViewportClass viewport, std::string toast);

huxerui::View OfficeShell(DocumentActions actions, ShellPanels panels);

huxerui::View WithDocumentDialogs(huxerui::View content, DocumentActions actions, ShellPalette palette);

} // namespace clear_office
