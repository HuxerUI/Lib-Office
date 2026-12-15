#pragma once

/// @file
/// @brief Slide editing, element selection and playback controls.
///
/// Include <huxerui/office/presentation/controller.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Element indices refer to the active slide. Geometry uses points and rotation uses degrees.

#include <memory>
#include <utility>

#include <huxerui/office/presentation/model.h>

namespace huxerui::office {

namespace internal {
struct ControllerImpl;
} // namespace internal

/// @brief Placement of selected elements within the slide or selection bounds.
enum class SlideAlignment : std::uint8_t {
  /// Align the left edges.
  Left,
  /// Align the horizontal centers.
  Center,
  /// Align the right edges.
  Right,
  /// Align the top edges.
  Top,
  /// Align the vertical centers.
  Middle,
  /// Align the bottom edges.
  Bottom,
  /// Space three or more elements along the horizontal axis.
  DistributeHorizontal,
  /// Space three or more elements along the vertical axis.
  DistributeVertical,
};

/// @brief Position and size in slide points.
struct SlideBounds {
  /// Horizontal offset from the left edge.
  double x_pt;
  /// Vertical offset from the top edge.
  double y_pt;
  /// Element width in points.
  double width_pt;
  /// Element height in points.
  double height_pt;
};

/// @brief Only supplied fields are applied to the element.
struct SlideElementStyle {
  /// Fill color as RGB hex digits.
  std::optional<std::string> fill_rgb;
  /// Outline color as RGB hex digits.
  std::optional<std::string> stroke_rgb;
  /// Text color as RGB hex digits.
  std::optional<std::string> text_rgb;
  /// Text size in points.
  std::optional<double> font_size_pt;
  /// Paragraph alignment within the element.
  std::optional<ParagraphAlign> align;
};

/// @brief Only supplied fields are applied to the selection.
struct SlideElementAppearance {
  /// Opacity from 0.1 to 1.0.
  std::optional<double> opacity;
  /// Enable or disable the drop shadow.
  std::optional<bool> has_shadow;
  /// Use a dashed outline.
  std::optional<bool> dashed_stroke;
  /// End color of the gradient as RGB hex digits.
  std::optional<std::string> gradient_end_rgb;
  /// Linear gradient angle in degrees clockwise from left-to-right (0..360).
  std::optional<double> gradient_angle_deg;
  /// Suppress the element outline.
  std::optional<bool> borderless;
};

/// @brief Presentation commands on a shared Office session.
/// Index-producing edits return a zero-based index on success and std::nullopt on failure.
/// Commands operate on the current document, including after OfficeController::Load().
/// Invoke mutations on the application thread when bound to a view.
/// @code{.cpp}
/// using namespace huxerui::office;
/// OfficeController session(OfficeDocument::CreatePresentation());
/// auto slides = session.Presentation();
/// slides.SetTheme(SlideTheme::OfficeBlue);
/// if (slides.AddSlide("Results")) {
///   slides.SetLayout(SlideLayout::TwoColumn);
///   slides.SetTransition(SlideTransitionEffect::Fade);
/// }
/// @endcode
class PresentationController final {
public:
  /// @brief Returns the 0-based active slide index.
  /// @return Zero-based position in Presentation::slides.
  std::size_t ActiveSlideIndex() const;

  /// @brief Switches the active slide by 0-based index.
  /// @param slide_index Zero-based position in the presentation.
  void SetActiveSlide(std::size_t slide_index) const;

  /// @brief Advances to the next slide when not already on the last slide.
  void NextSlide() const;

  /// @brief Moves to the previous slide when not already on the first slide.
  void PrevSlide() const;

  /// @brief Returns whether the speaker notes panel is shown.
  /// @return True when the speaker notes pane is enabled.
  bool ShowSpeakerNotes() const;

  /// @brief Toggles speaker notes panel visibility.
  /// @param show Show the speaker notes pane.
  void SetShowSpeakerNotes(bool show) const;

  /// @brief Appends a new slide and selects it, recording an Undo snapshot.
  /// @param title UTF-8 title to display.
  /// @param body Initial content for the body placeholder.
  /// @return Zero-based slide index, or std::nullopt outside a presentation.
  std::optional<std::size_t> AddSlide(std::string title = "New Slide", std::string body = {}) const;

  /// @brief Duplicates the active slide and inserts the copy directly after it.
  /// @return Zero-based index of the copy, or std::nullopt if there is no active slide.
  std::optional<std::size_t> DuplicateActiveSlide() const;

  /// @brief Deletes the active slide when more than one slide exists, recording an Undo snapshot.
  /// @return True if the slide was removed. The last slide cannot be deleted.
  bool DeleteActiveSlide() const;

  /// @brief Moves the active slide by delta (-1 for up, +1 for down), recording an Undo snapshot.
  /// @param delta Signed number of positions to move.
  /// @return True if the destination falls within the slide list and the move succeeded.
  bool MoveActiveSlide(int delta) const;

  /// @brief Sets the built-in layout on the active slide.
  /// @param layout Built-in slide layout.
  /// @return True if the active slide exists and its settings were updated.
  bool SetLayout(SlideLayout layout) const;

  /// @brief Adds a new text box element to the active slide.
  /// @param text UTF-8 content to insert.
  /// @return True if the element was added to the active slide.
  bool AddTextBox(std::string text = "New callout box") const;

  /// @brief Adds a structured table element to the active slide.
  /// @param rows Initial number of rows.
  /// @param cols Initial number of columns.
  /// @return True if the element was added to the active slide.
  bool AddTable(std::size_t rows = 3, std::size_t cols = 3) const;

  /// @brief Inserts a row inside a table element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param row_index Zero-based table row index.
  /// @param below Insert after the row when true, or before it when false.
  /// @return True if the element contains a table and the insertion succeeded.
  bool InsertTableRow(std::size_t element_index, std::size_t row_index, bool below = true) const;

  /// @brief Deletes a row inside a table element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param row_index Zero-based table row index.
  /// @return False for an invalid row or when the table has only one row.
  bool DeleteTableRow(std::size_t element_index, std::size_t row_index) const;

  /// @brief Inserts a column inside a table element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param col_index Zero-based table column index.
  /// @param right Insert after the column when true, or before it when false.
  /// @return True if the element contains a table and the insertion succeeded.
  bool InsertTableColumn(std::size_t element_index, std::size_t col_index, bool right = true) const;

  /// @brief Deletes a column inside a table element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param col_index Zero-based table column index.
  /// @return False if the element has no table or the table has only one column.
  bool DeleteTableColumn(std::size_t element_index, std::size_t col_index) const;

  /// @brief Sets or clears the fill RGB hex color on a cell inside a slide table element.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param fill_rgb Fill color as six RGB hex digits.
  /// @return True if the table cell exists and was updated.
  bool SetTableCellFill(std::size_t element_index, std::size_t row, std::size_t col, std::string fill_rgb) const;

  /// @brief Merges a rectangular cell range [r0..r1] x [c0..c1] inside a slide table element.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param range Inclusive, zero-based table cell bounds.
  /// @return True when the requested cells were merged.
  bool MergeTableCells(std::size_t element_index, TableCellRange range) const;

  /// @brief Edits a cell inside a table element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param row Zero-based row within the table.
  /// @param col Zero-based column within the table.
  /// @param text Replacement text for the table cell.
  /// @return True if the table cell exists and was updated.
  bool EditActiveTableCell(std::size_t element_index, std::size_t row, std::size_t col, std::string text) const;

  /// @brief Adds an embedded PNG/JPEG picture element to the active slide.
  /// @param encoded_bytes Encoded image file contents, such as PNG or JPEG bytes.
  /// @param filename Original image file name including its extension.
  /// @param caption Descriptive image caption.
  /// @param content_type MIME type of the encoded image.
  /// @return True if the element was added to the active slide.
  bool AddImage(Bytes encoded_bytes, std::string filename,
                std::string caption = {}, std::string content_type = "image/png") const;

  /// @brief Adds a video media player element to the active slide.
  /// @param title UTF-8 title to display.
  /// @param source_path Local file path or URL used for playback.
  /// @param duration Playback duration label for display, such as "01:30".
  /// @return True if the element was added to the active slide.
  bool AddVideo(std::string title, std::string source_path, std::string duration = "02:15") const;

  /// @brief Inserts an embedded or linked video on the active slide.
  /// @param video Title, dimensions and MIME type. Set media_id to reuse an existing asset or
  ///              source_path to link a file or URL. Leave both empty when supplying encoded_bytes.
  /// @param encoded_bytes Complete encoded video file to embed. The document owns the new asset.
  /// @return True if the video was added. Invalid sources leave the presentation unchanged.
  bool AddVideo(OfficeVideo video, Bytes encoded_bytes = {}) const;

  /// @brief Adds a visual data chart element to the active slide.
  /// @param kind Chart family to display.
  /// @param title UTF-8 title to display.
  /// @return True if the element was added to the active slide.
  bool AddChart(ChartKind kind, std::string title) const;

  /// @brief Updates title, chart kind, categories, values, and data-label visibility of a slide chart element.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param title UTF-8 title to display.
  /// @param kind Chart family to display.
  /// @param categories Category labels in display order.
  /// @param values Primary series values in category order.
  /// @param show_data_labels Show values next to the plotted points.
  /// @return True if the element is a chart and its settings were applied.
  bool EditChart(std::size_t element_index, std::string title, ChartKind kind,
                 std::vector<std::string> categories, std::vector<double> values,
                 bool show_data_labels = false) const;

  /// @brief Changes the chart kind of a chart element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param kind Chart family to display.
  /// @return True if the element is a chart and its settings were applied.
  bool SetChartKind(std::size_t element_index, ChartKind kind) const;

  /// @brief Removes an element by index from the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @return True if the target element exists and the operation succeeded.
  bool RemoveElement(std::size_t element_index) const;

  /// @brief Returns the 0-based index of the currently selected element on the active slide, if any.
  /// @return Zero-based element index or std::nullopt when the selection is empty.
  std::optional<std::size_t> SelectedElementIndex() const;

  /// @brief Selects (or deselects when nullopt) an element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  void SelectElement(std::optional<std::size_t> element_index) const;

  /// @brief Returns all 0-based selected element indices on the active slide (supports multi-select).
  /// @return Selected element indices in the active slide.
  std::vector<std::size_t> SelectedElements() const;

  /// @brief Sets the multi-selection list of element indices on the active slide.
  /// @param indices Zero-based indices in the active slide.
  void SetSelectedElements(std::vector<std::size_t> indices) const;

  /// @brief Translates a group of slide elements by (dx_pt, dy_pt) in a single Undo step.
  /// @param indices Zero-based indices in the active slide.
  /// @param dx_pt Horizontal displacement in points, positive to the right.
  /// @param dy_pt Vertical displacement in points, positive downwards.
  /// @return True if at least one valid element was moved.
  bool MoveElementsBy(const std::vector<std::size_t>& indices, double dx_pt, double dy_pt) const;

  /// @brief Deletes all currently selected elements on the active slide in a single Undo step.
  /// @return True if the selected elements support this operation and it was applied.
  bool RemoveSelectedElements() const;

  /// @brief Aligns or distributes selected elements.
  /// @param mode Direction of alignment or distribution.
  /// @return True if the selected elements support this operation and it was applied.
  bool AlignElements(SlideAlignment mode) const;

  /// @brief Sets the clockwise rotation angle in degrees on a slide element.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param rotation_deg Absolute rotation in degrees.
  /// @return True if the target element exists and the operation succeeded.
  bool RotateElement(std::size_t element_index, double rotation_deg) const;

  /// @brief Rotates all currently selected slide elements by delta_deg degrees in a single Undo step.
  /// @param delta_deg Rotation increment in degrees.
  /// @return True if the selected elements support this operation and it was applied.
  bool RotateSelectedElementsBy(double delta_deg) const;

  /// @brief Moves an element forward (+1) or backward (-1) by one z-order step on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param forward Move towards the front when true, or towards the back when false.
  /// @return True if the element moved to a different stacking position.
  bool StepElementZ(std::size_t element_index, bool forward) const;

  /// @brief Toggles the hidden state on the active slide.
  /// @return True if the active slide exists and its settings were updated.
  bool ToggleActiveSlideHidden() const;

  /// @brief Updates the freeform position and size (in slide points) of an element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param bounds New position and dimensions in slide points.
  /// @return True if the target element exists and the operation succeeded.
  bool SetElementBounds(std::size_t element_index, SlideBounds bounds) const;

  /// @brief Moves an element to the top (to_front=true) or bottom (to_front=false) of the slide z-order.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param to_front Move to the front when true, or to the back when false.
  /// @return True if the element moved to a different stacking position.
  bool ReorderElementZ(std::size_t element_index, bool to_front) const;

  /// @brief Duplicates an element on the active slide with a small diagonal offset and selects the copy.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @return True if the target element exists and the operation succeeded.
  bool DuplicateElement(std::size_t element_index) const;

  /// @brief Adds a styled geometric vector shape (Rectangle, RoundedRect, Ellipse, ArrowRight, Badge) to the active slide.
  /// @param kind Shape geometry.
  /// @param text Text displayed inside the shape.
  /// @param fill_rgb Fill color as six RGB hex digits.
  /// @param stroke_rgb Outline color as six RGB hex digits.
  /// @return True if the element was added to the active slide.
  bool AddShape(SlideShapeKind kind, std::string text = {},
                std::string fill_rgb = {}, std::string stroke_rgb = {}) const;

  /// @brief Updates plain text inside a slide element (syncing slide.title when editing a Title element).
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param text Replacement UTF-8 text.
  /// @return True if the target element exists and the operation succeeded.
  bool EditElementText(std::size_t element_index, std::string text) const;

  /// @brief Updates visual styling (fill, stroke, text color, font size, alignment) on a slide element.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param style Fields to update. Omitted fields retain their current values.
  /// @return True if the target element exists and the operation succeeded.
  bool StyleElement(std::size_t element_index, const SlideElementStyle& style) const;

  /// @brief Updates advanced visual appearance (opacity, drop shadow, dashed stroke, gradient, borderless) on selected slide elements.
  /// @param appearance Changes to apply to each selected element.
  /// @return True if the selected elements support this operation and it was applied.
  bool SetSelectedElementAppearance(const SlideElementAppearance& appearance) const;

  /// @brief Applies a two-stop linear gradient fill with an explicit angle to an element on the active slide.
  /// @param element_index Zero-based index in the active slide's element list.
  /// @param start_rgb Start stop color as six RGB hex digits.
  /// @param end_rgb End stop color as six RGB hex digits (empty clears the gradient to solid fill).
  /// @param angle_deg Clockwise gradient angle in degrees (0 = left-to-right, 90 = top-to-bottom).
  /// @return True if the target element exists and was updated.
  bool SetElementGradient(std::size_t element_index, std::string start_rgb,
                          std::string end_rgb, double angle_deg = 90.0) const;

  /// @brief Adds a snapping elbow connector anchored between two sibling elements on the active slide.
  /// @param from_index Zero-based index of the start shape.
  /// @param to_index Zero-based index of the destination shape.
  /// @param from_site Connection site on the start shape (0 = top, 1 = right, 2 = bottom, 3 = left).
  /// @param to_site Connection site on the destination shape (0 = top, 1 = right, 2 = bottom, 3 = left).
  /// @param stroke_rgb Optional outline color as six RGB hex digits.
  /// @return Zero-based index of the newly added connector element, or std::nullopt on invalid endpoints.
  std::optional<std::size_t> ConnectElements(std::size_t from_index, std::size_t to_index,
                                             std::uint8_t from_site = 1, std::uint8_t to_site = 3,
                                             std::string stroke_rgb = {}) const;

  /// @brief Toggles bold text formatting across paragraphs of the currently selected slide elements.
  /// @return True if the selection contained a text run to format.
  bool ToggleSelectedElementBold() const;

  /// @brief Toggles italic text formatting across paragraphs of the currently selected slide elements.
  /// @return True if the selection contained a text run to format.
  bool ToggleSelectedElementItalic() const;

  /// @brief Toggles underline text formatting across paragraphs of the currently selected slide elements.
  /// @return True if the selection contained a text run to format.
  bool ToggleSelectedElementUnderline() const;

  /// @brief Toggles bulleted or numbered list markers across paragraphs of the currently selected slide elements.
  /// @param ordered Use numbered items when true, or bullets when false.
  /// @return True if the selection contained a paragraph to format.
  bool ToggleSelectedElementBullets(bool ordered = false) const;

  /// @brief Groups two or more currently selected slide elements so they move together as one logical unit.
  /// @return True if the selected elements were combined into a group.
  bool GroupSelectedElements() const;

  /// @brief Ungroups all logical groups intersecting the current slide element selection.
  /// @return True if a selected group was expanded.
  bool UngroupSelectedElements() const;

  /// @brief Moves a slide directly from from_index to to_index (for thumbnail drag-to-reorder).
  /// @param from_index Zero-based source slide index.
  /// @param to_index Zero-based destination slide index.
  /// @return True if both indices are valid and distinct.
  bool MoveSlideTo(std::size_t from_index, std::size_t to_index) const;

  /// @brief Sets the transition effect on the active slide.
  /// @param transition Effect used when advancing to the slide.
  /// @return True if the active slide exists and its settings were updated.
  bool SetTransition(SlideTransitionEffect transition) const;

  /// @brief Sets a custom slide background RGB hex (or empty to follow theme) on the active slide.
  /// @param background_rgb Slide background as six RGB hex digits.
  /// @return True if the active slide exists and its settings were updated.
  bool SetActiveSlideBackground(std::string background_rgb) const;

  /// @brief Switches presentation aspect ratio between 16:9 widescreen and 4:3 standard.
  /// @param widescreen_16_9 Select 16:9 when true, or 4:3 when false.
  /// @return True if the deck settings were applied to a loaded presentation.
  bool SetAspectRatio(bool widescreen_16_9) const;

  /// @brief Returns whether PowerPoint Slide Sorter grid mode is active.
  /// @return True when the slide overview is enabled.
  bool SlideSorterMode() const;

  /// @brief Toggles PowerPoint Slide Sorter grid overview mode.
  /// @param enabled True to enable this mode, false to turn it off.
  void SetSlideSorterMode(bool enabled) const;

  /// @brief Updates the active slide's title, recording an Undo snapshot.
  /// @param title UTF-8 title to display.
  /// @return True if the text was updated on the active slide.
  bool EditActiveSlideTitle(std::string title) const;

  /// @brief Updates the active slide's body text, recording an Undo snapshot.
  /// @param body_text UTF-8 body text with newlines separating paragraphs.
  /// @return True if the text was updated on the active slide.
  bool EditActiveSlideBody(std::string body_text) const;

  /// @brief Updates the active slide's speaker notes, recording an Undo snapshot.
  /// @param notes_text Speaker notes, or an empty string to clear them.
  /// @return True if the text was updated on the active slide.
  bool EditActiveSlideNotes(std::string notes_text) const;

  /// @brief Reads the presentation color scheme.
  /// @return Active palette, defaulting to SlideTheme::WpsCoral outside a presentation.
  SlideTheme Theme() const;

  /// @brief Sets the active presentation visual theme.
  /// @param theme Color scheme for the presentation.
  /// @return True if the deck settings were applied to a loaded presentation.
  bool SetTheme(SlideTheme theme) const;

  /// @brief Returns whether presentation slideshow mode is active.
  /// @return True during a slide show.
  bool IsPresenting() const;

  /// @brief Enters or exits distraction-free presentation slideshow mode.
  /// @param presenting True to start the slide show, false to exit it.
  void SetPresenting(bool presenting) const;

  /// @brief Sets the click-step entrance animation on all currently selected slide elements.
  /// @param anim Entrance effect assigned to each selected element.
  /// @return True if the selected elements support this operation and it was applied.
  bool SetSelectedElementAnimation(EntranceAnimation anim) const;

  /// @brief Sets the animation trigger, duration, and delay on all currently selected animated elements.
  /// @param trigger Start condition (OnClick, WithPrevious, or AfterPrevious).
  /// @param duration_ms Playback duration in milliseconds (clamped to 100..10000).
  /// @param delay_ms Start delay in milliseconds (clamped to 0..10000).
  /// @return True if at least one selected element was updated.
  bool SetSelectedElementAnimationTiming(AnimationTrigger trigger, std::uint32_t duration_ms,
                                         std::uint32_t delay_ms) const;

  /// @brief Moves an animated element earlier (delta < 0) or later (delta > 0) in the slide animation timeline.
  /// @param element_index Zero-based element index on the active slide.
  /// @param delta Signed shift in the animation timeline (-1 for earlier, +1 for later).
  /// @return True if the timeline order changed.
  bool MoveElementAnimationOrder(std::size_t element_index, int delta) const;

  /// @brief Updates presentation-wide Slide Master settings (logo, header, footer, colors, slide numbers).
  /// @param master Presentation-wide settings for shared slide decorations.
  /// @return True if the deck settings were applied to a loaded presentation.
  bool UpdateSlideMaster(SlideMaster master) const;

  /// @brief Resets placeholder elements on the active slide to inherit typography and bounds from SlideMaster.
  /// @return True if the active slide existed and at least one placeholder or background was reset.
  bool ResetSlidePlaceholdersToMaster() const;

  /// @brief Returns whether slideshow Presenter View (next-slide preview, notes, timer) is enabled.
  /// @return True when presenter controls and previews are enabled.
  bool PresenterViewMode() const;

  /// @brief Enables or disables slideshow Presenter View.
  /// @param enabled True to enable this mode, false to turn it off.
  void SetPresenterViewMode(bool enabled) const;

  /// @brief Returns whether slide canvas alignment gridlines and center guides are visible.
  /// @return True when canvas gridlines are displayed.
  bool ShowSlideGrid() const;

  /// @brief Toggles slide canvas alignment gridlines and center guides.
  /// @param show True to display alignment gridlines on the slide stage.
  void SetShowSlideGrid(bool show) const;

  /// @brief Returns whether visual Slide Master editing mode is currently active.
  /// @return True when editing shared SlideMaster::elements directly on the stage.
  bool SlideMasterEditMode() const;

  /// @brief Enters or exits visual Slide Master editing mode.
  /// @param enabled True to edit shared master artwork elements on the slide canvas.
  void SetSlideMasterEditMode(bool enabled) const;

  /// @brief Appends a shared visual element to Presentation::master.elements.
  /// @param element Visual element (logo, shape, accent bar, watermark) shared across all slides.
  /// @return Zero-based index into SlideMaster::elements, or std::nullopt outside a presentation.
  std::optional<std::size_t> AddMasterElement(SlideElement element) const;

  /// @brief Updates an existing shared Slide Master element by 0-based index.
  /// @param master_element_index Zero-based index in Presentation::master.elements.
  /// @param element Replacement element definition.
  /// @return True when updated.
  bool UpdateMasterElement(std::size_t master_element_index, SlideElement element) const;

  /// @brief Removes a shared Slide Master element by 0-based index.
  /// @param master_element_index Zero-based index in Presentation::master.elements.
  /// @return True when removed.
  bool DeleteMasterElement(std::size_t master_element_index) const;

  /// @brief Creates or updates a named SlideLayoutTemplate on the Slide Master.
  /// @param layout_tpl Layout template definition (name, kind, background_rgb, elements).
  /// @return Zero-based index in Presentation::master.layouts, or std::nullopt outside a presentation.
  std::optional<std::size_t> UpsertMasterLayout(SlideLayoutTemplate layout_tpl) const;

  /// @brief Applies a SlideMaster layout template by index to the active slide (updating layout kind, name, background, and inherited artwork).
  /// @param layout_index Zero-based index in Presentation::master.layouts.
  /// @return True when the layout template existed and was applied.
  bool ApplyMasterLayoutToActiveSlide(std::size_t layout_index) const;

  /// @brief Assigns a linear MotionPath animation with displacement (dx_pt, dy_pt) to selected elements.
  /// @param dx_pt Horizontal travel distance in typographic points.
  /// @param dy_pt Vertical travel distance in typographic points.
  /// @return True when at least one selected element was updated.
  bool SetSelectedElementMotionPath(double dx_pt, double dy_pt) const;

  /// @brief Inserts an embedded or linked audio playback clip on the active slide.
  /// @param audio Audio metadata (title, loop, play_across_slides, auto_play, mime_type).
  /// @param encoded_bytes Optional encoded audio bytes (MP3/WAV/M4A) to embed inside the package.
  /// @return True when the audio element was added to the active slide.
  bool AddAudio(OfficeAudio audio, Bytes encoded_bytes = {}) const;

  /// @brief Returns whether stage-level animation timeline preview playback is currently active.
  /// @return True while playing the active slide's animation sequence on the editing stage.
  bool IsAnimationPreviewPlaying() const;

  /// @brief Returns the current playhead timestamp in milliseconds during animation timeline preview.
  /// @return Elapsed preview time in milliseconds (0 when stopped).
  double AnimationPreviewElapsedMs() const;

  /// @brief Computes total sequential playback duration in milliseconds for all animations on the active slide.
  /// @return Total preview timeline length in milliseconds, or 0 when the active slide has no animations.
  double AnimationTimelineTotalMs() const;

  /// @brief Starts live animation timeline preview playback from t = 0 on the active slide.
  /// @return True if the active slide has at least one animated element and preview started.
  bool StartAnimationPreview() const;

  /// @brief Stops stage animation timeline preview playback and restores normal editing display.
  void StopAnimationPreview() const;

  /// @brief Advances the animation preview playhead by delta_ms milliseconds, stopping automatically at the end.
  /// @param delta_ms Positive elapsed time step in milliseconds.
  /// @return True if playback remains active after advancing, false when stopped or completed.
  bool StepAnimationPreview(double delta_ms) const;

  /// @brief Seeks the animation preview playhead to elapsed_ms milliseconds and enables preview mode.
  /// @param elapsed_ms Target timestamp in milliseconds, clamped to [0, AnimationTimelineTotalMs()].
  /// @return True if the active slide has animations and the playhead was positioned.
  bool SeekAnimationPreview(double elapsed_ms) const;

  /// @brief Inserts an editable SmartArt diagram element onto the active slide.
  /// @param layout Visual SmartArt diagram layout (Process, List, Cycle, Hierarchy, Pyramid).
  /// @param items Initial node labels (uses 3 default steps when empty).
  /// @return Zero-based index of the created element, or std::nullopt outside a presentation.
  std::optional<std::size_t> AddSmartArt(SmartArtLayout layout = SmartArtLayout::Process,
                                         std::vector<std::string> items = {}) const;

  /// @brief Changes the layout family of an editable SmartArt element and reflows its nodes.
  /// @param element_index Zero-based element index on the active slide.
  /// @param layout New SmartArt layout preset.
  /// @return True when updated.
  bool SetSmartArtLayout(std::size_t element_index, SmartArtLayout layout) const;

  /// @brief Appends a new editable node to a SmartArt diagram and reflows its layout.
  /// @param element_index Zero-based element index on the active slide.
  /// @param text Node display text.
  /// @param fill_rgb Optional six-digit RGB fill color (empty uses palette default).
  /// @return True when added.
  bool AddSmartArtNode(std::size_t element_index, std::string text, std::string fill_rgb = {}) const;

  /// @brief Updates text and optional color on a node inside a SmartArt diagram and reflows it.
  /// @param element_index Zero-based element index on the active slide.
  /// @param node_index Zero-based index in SmartArtDiagram::nodes.
  /// @param text Replacement display text.
  /// @param fill_rgb Optional replacement six-digit RGB fill color (std::nullopt keeps existing).
  /// @return True when updated.
  bool EditSmartArtNode(std::size_t element_index, std::size_t node_index, std::string text,
                        std::optional<std::string> fill_rgb = std::nullopt) const;

  /// @brief Removes a node from a SmartArt diagram (keeping at least one node) and reflows it.
  /// @param element_index Zero-based element index on the active slide.
  /// @param node_index Zero-based index in SmartArtDiagram::nodes.
  /// @return True when removed.
  bool RemoveSmartArtNode(std::size_t element_index, std::size_t node_index) const;

  /// @brief Reorders a node inside a SmartArt diagram by delta (-1 earlier, +1 later) and reflows it.
  /// @param element_index Zero-based element index on the active slide.
  /// @param node_index Zero-based index in SmartArtDiagram::nodes.
  /// @param delta Signed shift (-1 or +1).
  /// @return True when the node moved.
  bool MoveSmartArtNode(std::size_t element_index, std::size_t node_index, int delta) const;

  /// @brief Sets normalized edge crop fractions (0..0.90) on a picture element on the active slide.
  /// @param element_index Zero-based element index on the active slide.
  /// @param crop Normalized left/top/right/bottom crop fractions.
  /// @return True when the target element is a picture and its crop was updated.
  bool SetElementCrop(std::size_t element_index, SlidePictureCrop crop) const;

private:
  friend class OfficeController;

  explicit PresentationController(std::shared_ptr<internal::ControllerImpl> impl) : impl_(std::move(impl)) {}

  std::shared_ptr<internal::ControllerImpl> impl_;
};

} // namespace huxerui::office
