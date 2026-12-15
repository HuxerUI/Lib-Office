#pragma once

/// @file
/// @brief Composable Office workspaces, navigation, commands and inspector views.
///
/// Include <huxerui/office/view.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Register Install() in application_hooks and use a retained OfficeController during composition.

#include <functional>

#include <huxerui/event.h>
#include <huxerui/view.h>
#include <huxerui/office/controller.h>

namespace huxerui::office {

/// @brief Host callbacks wired into OfficeRibbonView's File menu and shortcut actions.
struct OfficeRibbonCallbacks {
  /// Triggered when the user selects Open from the File menu.
  std::function<void()> on_open;
  /// Triggered when the user selects Save As from the File menu.
  std::function<void()> on_save_as;
  /// Triggered when the user creates a new blank Word, Spreadsheet, or Presentation document.
  std::function<void(DocumentFormat)> on_new_document;
  /// Triggered when the user selects Print (falls back to built-in PrintService when empty).
  std::function<void()> on_print;
  /// Triggered when the user selects Export PDF from the File menu (falls back to built-in PDF save picker when empty).
  std::function<void()> on_export_pdf;
};

/// @brief Events shared by the mounted Office views of a controller session.
///
/// Subscribe with View::On on OfficeView or an individual Office component. Each attached handler
/// observes the same session, including commands from other views or controller handles. Handlers
/// run synchronously on the application thread. Copy borrowed strings and selections to retain them.
/// @code{.cpp}
/// using namespace huxerui::office;
/// OfficeController session(OfficeDocument::CreateWorkbook());
/// auto view = OfficeView(session).On<OfficeEvents::CellSelected>([](const CellSelection& range) {
///   auto address = range.Address();
/// });
/// @endcode
struct OfficeEvents {
  /// Activated link target. Ctrl/Command-click in the editor or click during a slideshow.
  /// The host decides how to handle the target. Office views never open it automatically.
  struct LinkActivated : Event<void(std::string_view)> {};
  /// New one-based cell or range coordinates when the spreadsheet selection changes.
  struct CellSelected : Event<void(const CellSelection&)> {};
  /// Successful single-cell edit with one-based row, column and the input before evaluation.
  /// Formula-bar commits use the same event. Bulk edits report DocumentChanged once.
  struct CellEdited : Event<void(std::uint32_t, std::uint32_t, std::string_view)> {};
  /// Zero-based worksheet index after a change of active sheet.
  struct SheetChanged : Event<void(std::size_t)> {};
  /// Zero-based slide index after navigation in the editor or slideshow.
  struct SlideChanged : Event<void(std::size_t)> {};
  /// Zero-based heading block index chosen in WordOutlineView.
  struct OutlineSelected : Event<void(std::size_t)> {};
  /// An editing command, undo or redo completed. Loading, saving and changing view settings are excluded.
  struct DocumentChanged : Event<void()> {};
};

/// @brief Registers Lib-Office's underlying platform integrations (HuxerUI::Print and HuxerUI::Media).
///
/// Add this hook once to AppOptions::application_hooks in applications that use OfficeView().
/// @param context Application context receiving platform service registrations.
void Install(ApplicationContext& context);

/// @brief Display and editing options for WordCanvasView().
struct WordViewOptions {
  /// Enable text editing and caret interaction in the Word canvas.
  bool editable = true;
  /// Show the horizontal centimeter ruler above the A4 paper canvas in PageLayout mode.
  bool show_ruler = true;
  /// Base page card width in logical DIPs at 100% zoom in PageLayout mode.
  float page_width = 794.0F;

  bool operator==(const WordViewOptions&) const = default;
};

/// @brief Display and grid geometry options for SpreadsheetGridView().
struct SpreadsheetViewOptions {
  /// Enable interactive cell editing controls when true.
  bool editable = true;
  /// Base row height in logical DIPs at 100% zoom.
  float row_height = 30.0F;
  /// Base data column width in logical DIPs at 100% zoom.
  float default_col_width = 124.0F;
  /// Base row-number header column width in logical DIPs at 100% zoom.
  float row_header_width = 52.0F;
  /// Minimum virtualized rows shown even on sparse or empty sheets.
  std::uint32_t min_display_rows = 40;
  /// Minimum columns shown even on sparse or empty sheets.
  std::uint32_t min_display_cols = 12;

  bool operator==(const SpreadsheetViewOptions&) const = default;
};

/// @brief Display and editing options for Presentation views inside OfficeView().
struct PresentationViewOptions {
  /// Enable live slide title, body, notes, and slide-deck structure editing when true.
  bool editable = true;
  /// Include SlideThumbnailListView beside SlideStageView when true.
  bool show_thumbnails = true;
  /// Include SlideNotesView below SlideStageView when true and enabled on the controller.
  bool show_notes = true;

  bool operator==(const PresentationViewOptions&) const = default;
};

/// @brief Aggregate view options passed to OfficeView().
struct OfficeViewOptions {
  /// Word surface options.
  WordViewOptions word;
  /// Spreadsheet surface options.
  SpreadsheetViewOptions spreadsheet;
  /// Presentation surface options.
  PresentationViewOptions presentation;
  /// Optional layout breakpoint override; Auto follows controller.LayoutMode() and HuxerUI ViewportClass.
  OfficeLayoutMode layout_mode = OfficeLayoutMode::Auto;

  bool operator==(const OfficeViewOptions&) const = default;
};

/// @brief Renders the primary workspace view matching controller.Format() (Word, Spreadsheet, or Presentation).
/// @param controller Active session controller created with UseOfficeController().
/// @param options Per-format layout and editing options.
/// @return Composed HuxerUI View filling available space.
View OfficeView(OfficeController controller, OfficeViewOptions options = {});

/// @brief Renders a rich Word editor surface with A4 PageLayout or WebFlow mode, interactive ruler,
/// cross-paragraph/table selection, embedded media/charts, tracked changes, and context menus.
/// @param controller Active Word session controller.
/// @param options Page width, ruler, and editing flags.
/// @return Composed Word canvas View.
View WordCanvasView(OfficeController controller, WordViewOptions options = {});

/// @brief Renders a clickable document heading outline sidebar synchronized with WordCanvasView().
/// @param controller Active Word session controller.
/// @return Composed outline sidebar View.
View WordOutlineView(OfficeController controller);

/// @brief Renders the active cell address box and editable "fx" formula bar with click-to-insert cell references.
/// @param controller Active spreadsheet session controller.
/// @param editable Enable formula editing and row insertion controls when true.
/// @return Composed formula bar View.
View SpreadsheetFormulaBar(OfficeController controller, bool editable = true);

/// @brief Renders a canvas-virtualized spreadsheet grid with draggable scrollbars, fill handle, frozen panes,
/// merged cells, conditional formatting, AutoFilter, hide/unhide rows/cols, and floating charts.
/// @param controller Active spreadsheet session controller.
/// @param options Grid geometry and editing options.
/// @return Composed spreadsheet grid View.
View SpreadsheetGridView(OfficeController controller, SpreadsheetViewOptions options = {});

/// @brief Renders the bottom worksheet tab bar with rename, color, duplicate, delete, and add-sheet actions.
/// @param controller Active spreadsheet session controller.
/// @param allow_add Show the "+ Sheet" button when true.
/// @return Composed tab bar View.
View SpreadsheetTabBar(OfficeController controller, bool allow_add = true);

/// @brief Renders the left numbered slide thumbnail navigator with drag-to-reorder, add, duplicate, and delete controls.
/// @param controller Active presentation session controller.
/// @param editable Show deck structure buttons when true.
/// @return Composed slide thumbnail sidebar View.
View SlideThumbnailListView(OfficeController controller, bool editable = true);

/// @brief Renders the freeform slide stage canvas supporting shapes, tables, media, charts, marquee multi-select,
/// alignment guides, rotation handles, in-place text/table editing, Slide Sorter, and presentation mode.
/// @param controller Active presentation session controller.
/// @param editable Enable interactive stage editing when true.
/// @return Composed slide stage View.
View SlideStageView(OfficeController controller, bool editable = true);

/// @brief Renders the bottom speaker notes panel for the active slide.
/// @param controller Active presentation session controller.
/// @param editable Allow editing and saving speaker notes when true.
/// @return Composed speaker notes View.
View SlideNotesView(OfficeController controller, bool editable = true);

/// @brief Renders a WPS/Office-style tabbed Ribbon command bar adapting to controller.Format().
/// @param controller Active session controller.
/// @param callbacks Optional File-menu callbacks for Open, Save As, New Document, and Print.
/// @return Composed Ribbon View with Home, Insert, Layout, Review, View, and contextual tabs.
View OfficeRibbonView(OfficeController controller, OfficeRibbonCallbacks callbacks = {});

/// @brief Renders a live Find & Replace bar with match counts, navigation and a comments toggle.
/// The bar preserves the controller's formula, note and result limit settings and previews matching comments.
/// @param controller Active session controller.
/// @param on_close Optional callback invoked when the user closes the bar via its close button, Escape, or Back.
/// @return Composed search bar View.
View OfficeSearchBar(OfficeController controller, std::function<void()> on_close = {});

/// @brief Renders a bottom status bar with format/dirty state, document or selection metrics, and zoom controls.
/// @param controller Active session controller.
/// @return Composed status bar View.
View OfficeStatusBar(OfficeController controller);

/// @brief Renders a tabbed right-hand inspector showing metadata, comments/revisions, Markdown, JSON, and LLM chunks.
/// @param controller Active session controller.
/// @return Composed inspector drawer View.
View OfficeInspectorView(OfficeController controller);

} // namespace huxerui::office
