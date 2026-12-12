#include "internal/controller_state.h"

namespace huxerui::office {

std::size_t OfficeController::ActiveSlideIndex() const { (void)state_->ObserveUi(); return state_->active_slide; }
void OfficeController::SetActiveSlide(std::size_t slide_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return;
  if (slide_index >= state_->doc->PresentationData()->slides.size()) return;
  if (state_->active_slide != slide_index) {
    state_->active_slide = slide_index;
    state_->selected_slide_element.reset();
    state_->NotifyUiChanged();
  }
}

void OfficeController::NextSlide() const {
  if (!state_->doc || !state_->doc->PresentationData()) return;
  if (state_->active_slide + 1 < state_->doc->PresentationData()->slides.size()) {
    state_->active_slide += 1;
    state_->NotifyUiChanged();
  }
}

void OfficeController::PrevSlide() const {
  if (state_->active_slide > 0) { state_->active_slide -= 1; state_->NotifyUiChanged(); }
}

bool OfficeController::ShowSpeakerNotes() const { (void)state_->ObserveUi(); return state_->show_speaker_notes; }
void OfficeController::SetShowSpeakerNotes(bool show) const {
  if (state_->show_speaker_notes != show) { state_->show_speaker_notes = show; state_->NotifyUiChanged(); }
}

std::size_t OfficeController::AddSlide(std::string title, std::string body) const {
  if (!state_->doc) return 0;
  state_->PushUndoAndDetach();
  const std::size_t idx = state_->doc->AddSlide(std::move(title), std::move(body));
  state_->active_slide = idx;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return idx;
}

std::size_t OfficeController::DuplicateActiveSlide() const {
  if (!state_->doc || !state_->doc->PresentationData()) return 0;
  const auto& cur_slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= cur_slides.size()) return 0;
  state_->PushUndoAndDetach();
  auto& slides = state_->doc->PresentationData()->slides;
  Slide copy = slides[state_->active_slide];
  const std::size_t insert_pos = state_->active_slide + 1;
  slides.insert(slides.begin() + static_cast<std::ptrdiff_t>(insert_pos), std::move(copy));
  for (std::size_t i = 0; i < slides.size(); ++i) slides[i].index = static_cast<std::uint32_t>(i + 1);
  state_->active_slide = insert_pos;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return insert_pos;
}

bool OfficeController::SetActiveSlideLayout(std::string layout_name) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].layout_name = std::move(layout_name);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddTextBoxToActiveSlide(std::string text) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  SlideElement el;
  el.kind = SlideElementKind::TextBox;
  el.id = std::to_string(sl.elements.size() + 10);
  el.name = "TextBox " + el.id;
  const double shift = static_cast<double>(sl.elements.size() % 5) * 18.0;
  el.x_pt = 96.0 + shift;
  el.y_pt = 320.0 + shift * 0.5;
  el.width_pt = 340.0;
  el.height_pt = 76.0;
  OfficeParagraph p;
  p.runs.push_back(OfficeRun{.text = std::move(text)});
  el.paragraphs.push_back(std::move(p));
  sl.elements.push_back(std::move(el));
  state_->selected_slide_element = sl.elements.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddTableToActiveSlide(std::size_t rows, std::size_t cols) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  rows = std::clamp<std::size_t>(rows, 1, 10);
  cols = std::clamp<std::size_t>(cols, 1, 8);
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  OfficeTable tbl;
  for (std::size_t r = 0; r < rows; ++r) {
    OfficeTableRow row;
    row.is_header_row = (r == 0);
    for (std::size_t c = 0; c < cols; ++c) {
      OfficeTableCell cell;
      cell.is_header = (r == 0);
      OfficeParagraph p;
      p.runs.push_back(OfficeRun{
          .text = (r == 0) ? ("Header " + std::to_string(c + 1)) : ("Item " + std::to_string(r) + "." + std::to_string(c + 1)),
          .bold = (r == 0),
      });
      cell.paragraphs.push_back(std::move(p));
      row.cells.push_back(std::move(cell));
    }
    tbl.rows.push_back(std::move(row));
  }
  SlideElement el;
  el.kind = SlideElementKind::Table;
  el.id = std::to_string(sl.elements.size() + 20);
  el.name = "Table " + el.id;
  el.x_pt = 72.0;
  el.y_pt = 210.0;
  el.width_pt = 520.0;
  el.height_pt = std::clamp(static_cast<double>(rows) * 34.0 + 14.0, 96.0, 260.0);
  el.table = std::move(tbl);
  sl.elements.push_back(std::move(el));
  state_->selected_slide_element = sl.elements.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideTableCell(std::size_t element_index, std::size_t row, std::size_t col,
                                                std::string text) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& cur_slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= cur_slides.size()) return false;
  const auto& cur_els = cur_slides[state_->active_slide].elements;
  if (element_index >= cur_els.size() || !cur_els[element_index].table) return false;
  const auto& cur_tbl = *cur_els[element_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;
  if (cur_tbl.rows[row].cells[col].PlainText() == text) return false;
  state_->PushUndoAndDetach();
  auto& cell = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table->rows[row].cells[col];
  if (cell.paragraphs.empty()) cell.paragraphs.emplace_back();
  cell.paragraphs.resize(1);
  OfficeRun base = cell.paragraphs[0].runs.empty() ? OfficeRun{} : cell.paragraphs[0].runs.front();
  base.text = std::move(text);
  cell.paragraphs[0].runs = {std::move(base)};
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::string OfficeController::PresentationTheme() const {
  (void)state_->ObserveDoc();
  if (!state_->doc || !state_->doc->PresentationData()) return "wps_coral";
  return state_->doc->PresentationData()->theme_id.empty() ? "wps_coral"
                                                           : state_->doc->PresentationData()->theme_id;
}

bool OfficeController::SetPresentationTheme(std::string theme_id) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->theme_id = std::move(theme_id);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::IsPresenting() const { (void)state_->ObserveMeta(); return state_->is_presenting; }
void OfficeController::SetPresenting(bool presenting) const {
  if (state_->is_presenting != presenting) { state_->is_presenting = presenting; state_->NotifyMetaChanged(); }
}

bool OfficeController::SetSelectedSlideElementAnimation(EntranceAnimation anim) const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx < els.size()) els[idx].entrance_animation = anim;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::UpdateSlideMaster(SlideMaster master) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->master = std::move(master);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::PresenterViewMode() const {
  (void)state_->ObserveUi();
  return state_->presenter_view_mode;
}

void OfficeController::SetPresenterViewMode(bool enabled) const {
  if (state_->presenter_view_mode != enabled) {
    state_->presenter_view_mode = enabled;
    state_->NotifyUiChanged();
  }
}

bool OfficeController::InsertSlideTableRow(std::size_t element_index, std::size_t row_index, bool below) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  if (!slides[state_->active_slide].elements[element_index].table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = *state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table;
  const std::size_t cols = std::max<std::size_t>(1, tbl.ColCount());
  OfficeTableRow nr;
  for (std::size_t c = 0; c < cols; ++c) {
    nr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = ""}}}}});
  }
  const std::size_t pos = std::min(tbl.rows.size(), below ? (row_index + 1) : row_index);
  tbl.rows.insert(tbl.rows.begin() + static_cast<std::ptrdiff_t>(pos), std::move(nr));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteSlideTableRow(std::size_t element_index, std::size_t row_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[state_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->rows.size() <= 1 || row_index >= tbl_opt->rows.size()) return false;
  state_->PushUndoAndDetach();
  auto& rows = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table->rows;
  rows.erase(rows.begin() + static_cast<std::ptrdiff_t>(row_index));
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::InsertSlideTableColumn(std::size_t element_index, std::size_t col_index, bool right) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  if (!slides[state_->active_slide].elements[element_index].table) return false;
  state_->PushUndoAndDetach();
  auto& tbl = *state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table;
  for (auto& r : tbl.rows) {
    const std::size_t pos = std::min(r.cells.size(), right ? (col_index + 1) : col_index);
    r.cells.insert(r.cells.begin() + static_cast<std::ptrdiff_t>(pos),
                   OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = r.is_header_row ? "Col" : ""}}}},
                                   .is_header = r.is_header_row});
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DeleteSlideTableColumn(std::size_t element_index, std::size_t col_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[state_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->ColCount() <= 1) return false;
  state_->PushUndoAndDetach();
  auto& tbl = *state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table;
  for (auto& r : tbl.rows) {
    if (r.cells.size() > 1 && col_index < r.cells.size()) {
      r.cells.erase(r.cells.begin() + static_cast<std::ptrdiff_t>(col_index));
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSlideTableCellFill(std::size_t element_index, std::size_t row, std::size_t col,
                                             std::string fill_rgb) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[state_->active_slide].elements[element_index].table;
  if (!tbl_opt || row >= tbl_opt->rows.size() || col >= tbl_opt->rows[row].cells.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index]
      .table->rows[row].cells[col].background_rgb = std::move(fill_rgb);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MergeSlideTableCells(std::size_t element_index, std::size_t r0, std::size_t c0,
                                            std::size_t r1, std::size_t c1) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[state_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->rows.empty()) return false;
  if (r0 > r1) std::swap(r0, r1);
  if (c0 > c1) std::swap(c0, c1);
  if (r0 == r1 && c0 == c1) return false;
  if (r1 >= tbl_opt->rows.size()) return false;
  for (std::size_t r = r0; r <= r1; ++r) {
    if (c1 >= tbl_opt->rows[r].cells.size()) return false;
  }
  state_->PushUndoAndDetach();
  auto& tbl = *state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].table;
  auto& anchor = tbl.rows[r0].cells[c0];
  std::string merged = anchor.PlainText();
  for (std::size_t r = r0; r <= r1; ++r) {
    for (std::size_t c = c0; c <= c1; ++c) {
      if (r == r0 && c == c0) continue;
      const std::string t = tbl.rows[r].cells[c].PlainText();
      if (!t.empty()) {
        if (!merged.empty()) merged += " ";
        merged += t;
      }
      tbl.rows[r].cells[c].paragraphs.clear();
      tbl.rows[r].cells[c].col_span = 1;
      tbl.rows[r].cells[c].row_span = 1;
      tbl.rows[r].cells[c].is_merged_continuation = true;
    }
  }
  anchor.col_span = static_cast<std::uint32_t>(c1 - c0 + 1);
  anchor.row_span = static_cast<std::uint32_t>(r1 - r0 + 1);
  anchor.is_merged_continuation = false;
  anchor.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(merged)}}}};
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddImageToActiveSlide(Bytes encoded_bytes, std::string filename,
                                             std::string caption, std::string content_type) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& media = state_->doc->Media();
  const std::string id = "slide_img_" + std::to_string(media.size() + 1);
  MediaAsset asset;
  asset.id = id;
  asset.filename = filename.empty() ? (id + ".png") : std::move(filename);
  asset.part_path = "ppt/media/" + asset.filename;
  asset.content_type = content_type.empty() ? "image/png" : std::move(content_type);
  asset.alt_text = caption.empty() ? asset.filename : caption;
  asset.byte_size = encoded_bytes.size();
  asset.bytes = std::move(encoded_bytes);
  media.push_back(std::move(asset));

  SlideElement el;
  el.kind = SlideElementKind::Picture;
  el.name = asset.alt_text;
  el.x_pt = 520.0;
  el.y_pt = 150.0;
  el.width_pt = 340.0;
  el.height_pt = 220.0;
  el.image_id = id;
  el.alt_text = std::move(caption);
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.push_back(std::move(el));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddVideoToActiveSlide(std::string title, std::string source_path, std::string duration) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  SlideElement el;
  el.kind = SlideElementKind::Video;
  el.name = title.empty() ? "Slide Video" : title;
  el.x_pt = 500.0;
  el.y_pt = 160.0;
  el.width_pt = 360.0;
  el.height_pt = 210.0;
  el.video = OfficeVideo{
      .title = title.empty() ? "Slide Video" : std::move(title),
      .source_path = std::move(source_path),
      .duration_text = duration.empty() ? "02:15" : std::move(duration),
  };
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.push_back(std::move(el));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddChartToActiveSlide(ChartKind kind, std::string title) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  SlideElement el;
  el.kind = SlideElementKind::Chart;
  el.name = title.empty() ? "Slide Chart" : title;
  el.x_pt = 480.0;
  el.y_pt = 150.0;
  el.width_pt = 400.0;
  el.height_pt = 250.0;
  el.chart = OfficeChart{
      .kind = kind,
      .title = title.empty() ? "Quarterly Growth" : std::move(title),
      .categories = {"Q1", "Q2", "Q3", "Q4"},
      .values = {34.0, 58.0, 74.0, 96.0},
      .height_pt = 175.0,
  };
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.push_back(std::move(el));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditSlideChart(std::size_t element_index, std::string title, ChartKind kind,
                                      std::vector<std::string> categories, std::vector<double> values,
                                      bool show_data_labels) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  if (!slides[state_->active_slide].elements[element_index].chart) return false;
  state_->PushUndoAndDetach();
  auto& el = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index];
  auto& ch = *el.chart;
  ch.title = std::move(title);
  el.name = ch.title.empty() ? "Slide Chart" : ch.title;
  ch.kind = kind;
  if (!categories.empty()) ch.categories = std::move(categories);
  if (!values.empty()) ch.values = std::move(values);
  ch.show_data_labels = show_data_labels;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSlideChartKind(std::size_t element_index, ChartKind kind) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  if (!slides[state_->active_slide].elements[element_index].chart) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].chart->kind = kind;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RemoveSlideElement(std::size_t element_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  els.erase(els.begin() + static_cast<std::ptrdiff_t>(element_index));
  if (state_->selected_slide_element) {
    if (*state_->selected_slide_element == element_index) state_->selected_slide_element.reset();
    else if (*state_->selected_slide_element > element_index) *state_->selected_slide_element -= 1;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> OfficeController::SelectedSlideElementIndex() const {
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->PresentationData()) return std::nullopt;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || !state_->selected_slide_element) return std::nullopt;
  if (*state_->selected_slide_element >= slides[state_->active_slide].elements.size()) return std::nullopt;
  return state_->selected_slide_element;
}

void OfficeController::SelectSlideElement(std::optional<std::size_t> element_index) const {
  if (element_index && state_->doc && state_->doc->PresentationData()) {
    const auto& slides = state_->doc->PresentationData()->slides;
    if (state_->active_slide >= slides.size() || *element_index >= slides[state_->active_slide].elements.size()) {
      element_index.reset();
    }
  }
  std::vector<std::size_t> next_multi;
  if (element_index) next_multi.push_back(*element_index);
  if (state_->selected_slide_element != element_index || state_->selected_slide_elements != next_multi) {
    state_->selected_slide_element = element_index;
    state_->selected_slide_elements = std::move(next_multi);
    state_->NotifyUiChanged();
  }
}

std::vector<std::size_t> OfficeController::SelectedSlideElements() const {
  (void)state_->ObserveUi();
  if (!state_->doc || !state_->doc->PresentationData()) return {};
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return {};
  const std::size_t cnt = slides[state_->active_slide].elements.size();
  std::vector<std::size_t> out;
  for (std::size_t idx : state_->selected_slide_elements) {
    if (idx < cnt) out.push_back(idx);
  }
  if (out.empty() && state_->selected_slide_element && *state_->selected_slide_element < cnt) {
    out.push_back(*state_->selected_slide_element);
  }
  return out;
}

void OfficeController::SetSelectedSlideElements(std::vector<std::size_t> indices) const {
  std::vector<std::size_t> clean;
  if (state_->doc && state_->doc->PresentationData()) {
    const auto& slides = state_->doc->PresentationData()->slides;
    if (state_->active_slide < slides.size()) {
      const std::size_t cnt = slides[state_->active_slide].elements.size();
      for (std::size_t idx : indices) {
        if (idx < cnt && std::find(clean.begin(), clean.end(), idx) == clean.end()) {
          clean.push_back(idx);
        }
      }
    }
  }
  const std::optional<std::size_t> primary = clean.empty() ? std::nullopt : std::optional<std::size_t>(clean.back());
  if (state_->selected_slide_elements != clean || state_->selected_slide_element != primary) {
    state_->selected_slide_elements = std::move(clean);
    state_->selected_slide_element = primary;
    state_->NotifyUiChanged();
  }
}

bool OfficeController::MoveSlideElementsBy(const std::vector<std::size_t>& indices,
                                           double dx_pt, double dy_pt) const {
  if (indices.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return false;
  state_->PushUndoAndDetach();
  const auto& pres = *state_->doc->PresentationData();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  // Expand move set with all sibling elements sharing any selected element's non-empty group_id
  std::vector<std::size_t> expanded;
  std::vector<std::string> group_ids;
  for (std::size_t idx : indices) {
    if (idx < els.size()) {
      if (std::find(expanded.begin(), expanded.end(), idx) == expanded.end()) expanded.push_back(idx);
      if (!els[idx].group_id.empty() &&
          std::find(group_ids.begin(), group_ids.end(), els[idx].group_id) == group_ids.end()) {
        group_ids.push_back(els[idx].group_id);
      }
    }
  }
  for (const auto& gid : group_ids) {
    for (std::size_t k = 0; k < els.size(); ++k) {
      if (els[k].group_id == gid && std::find(expanded.begin(), expanded.end(), k) == expanded.end()) {
        expanded.push_back(k);
      }
    }
  }
  bool any = false;
  for (std::size_t idx : expanded) {
    auto& el = els[idx];
    if (el.width_pt <= 1.0) el.width_pt = 320.0;
    if (el.height_pt <= 1.0) el.height_pt = 80.0;
    el.x_pt = std::clamp(el.x_pt + dx_pt, -el.width_pt * 0.5, std::max(-el.width_pt * 0.5, pres.slide_width_pt - 24.0));
    el.y_pt = std::clamp(el.y_pt + dy_pt, -el.height_pt * 0.5, std::max(-el.height_pt * 0.5, pres.slide_height_pt - 24.0));
    any = true;
  }
  if (!any) return false;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RemoveSelectedSlideElements() const {
  std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  std::sort(sel.begin(), sel.end(), std::greater<std::size_t>());
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx < els.size()) {
      els.erase(els.begin() + static_cast<std::ptrdiff_t>(idx));
    }
  }
  state_->selected_slide_element.reset();
  state_->selected_slide_elements.clear();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AlignSelectedSlideElements(std::string_view mode) const {
  std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  const auto& pres = *state_->doc->PresentationData();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  auto ensure_dims = [](SlideElement& el) {
    if (el.width_pt <= 1.0) el.width_pt = 320.0;
    if (el.height_pt <= 1.0) el.height_pt = 80.0;
  };
  for (std::size_t idx : sel) ensure_dims(els[idx]);

  if (sel.size() == 1) {
    auto& el = els[sel[0]];
    if (mode == "left") el.x_pt = 48.0;
    else if (mode == "center") el.x_pt = (pres.slide_width_pt - el.width_pt) * 0.5;
    else if (mode == "right") el.x_pt = pres.slide_width_pt - el.width_pt - 48.0;
    else if (mode == "top") el.y_pt = 36.0;
    else if (mode == "middle") el.y_pt = (pres.slide_height_pt - el.height_pt) * 0.5;
    else if (mode == "bottom") el.y_pt = pres.slide_height_pt - el.height_pt - 36.0;
  } else {
    double min_x = els[sel[0]].x_pt;
    double max_r = els[sel[0]].x_pt + els[sel[0]].width_pt;
    double min_y = els[sel[0]].y_pt;
    double max_b = els[sel[0]].y_pt + els[sel[0]].height_pt;
    for (std::size_t idx : sel) {
      min_x = std::min(min_x, els[idx].x_pt);
      max_r = std::max(max_r, els[idx].x_pt + els[idx].width_pt);
      min_y = std::min(min_y, els[idx].y_pt);
      max_b = std::max(max_b, els[idx].y_pt + els[idx].height_pt);
    }
    const double mid_x = (min_x + max_r) * 0.5;
    const double mid_y = (min_y + max_b) * 0.5;

    if (mode == "left") {
      for (std::size_t idx : sel) els[idx].x_pt = min_x;
    } else if (mode == "center") {
      for (std::size_t idx : sel) els[idx].x_pt = mid_x - els[idx].width_pt * 0.5;
    } else if (mode == "right") {
      for (std::size_t idx : sel) els[idx].x_pt = max_r - els[idx].width_pt;
    } else if (mode == "top") {
      for (std::size_t idx : sel) els[idx].y_pt = min_y;
    } else if (mode == "middle") {
      for (std::size_t idx : sel) els[idx].y_pt = mid_y - els[idx].height_pt * 0.5;
    } else if (mode == "bottom") {
      for (std::size_t idx : sel) els[idx].y_pt = max_b - els[idx].height_pt;
    } else if (mode == "distribute_h" && sel.size() >= 3) {
      std::sort(sel.begin(), sel.end(), [&](std::size_t a, std::size_t b) { return els[a].x_pt < els[b].x_pt; });
      double total_w = 0.0;
      for (std::size_t idx : sel) total_w += els[idx].width_pt;
      const double span = (els[sel.back()].x_pt + els[sel.back()].width_pt) - els[sel.front()].x_pt;
      const double gap = (span - total_w) / static_cast<double>(sel.size() - 1);
      double cur_x = els[sel.front()].x_pt;
      for (std::size_t idx : sel) {
        els[idx].x_pt = cur_x;
        cur_x += els[idx].width_pt + gap;
      }
    } else if (mode == "distribute_v" && sel.size() >= 3) {
      std::sort(sel.begin(), sel.end(), [&](std::size_t a, std::size_t b) { return els[a].y_pt < els[b].y_pt; });
      double total_h = 0.0;
      for (std::size_t idx : sel) total_h += els[idx].height_pt;
      const double span = (els[sel.back()].y_pt + els[sel.back()].height_pt) - els[sel.front()].y_pt;
      const double gap = (span - total_h) / static_cast<double>(sel.size() - 1);
      double cur_y = els[sel.front()].y_pt;
      for (std::size_t idx : sel) {
        els[idx].y_pt = cur_y;
        cur_y += els[idx].height_pt + gap;
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RotateSlideElement(std::size_t element_index, double rotation_deg) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  double deg = std::fmod(rotation_deg, 360.0);
  if (deg < 0.0) deg += 360.0;
  state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index].rotation_deg = deg;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MoveResizeSlideElement(std::size_t element_index, double x_pt, double y_pt,
                                              double width_pt, double height_pt) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  const auto& pres = *state_->doc->PresentationData();
  auto& el = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index];
  el.width_pt = std::clamp(width_pt, 48.0, std::max(48.0, pres.slide_width_pt));
  el.height_pt = std::clamp(height_pt, 28.0, std::max(28.0, pres.slide_height_pt));
  el.x_pt = std::clamp(x_pt, -el.width_pt * 0.5, std::max(-el.width_pt * 0.5, pres.slide_width_pt - 24.0));
  el.y_pt = std::clamp(y_pt, -el.height_pt * 0.5, std::max(-el.height_pt * 0.5, pres.slide_height_pt - 24.0));
  state_->selected_slide_element = element_index;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ReorderSlideElementZ(std::size_t element_index, bool to_front) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return false;
  const std::size_t n = slides[state_->active_slide].elements.size();
  if (element_index >= n || n <= 1) return false;
  const std::size_t target = to_front ? (n - 1) : 0;
  if (element_index == target) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  SlideElement item = std::move(els[element_index]);
  els.erase(els.begin() + static_cast<std::ptrdiff_t>(element_index));
  els.insert(els.begin() + static_cast<std::ptrdiff_t>(target), std::move(item));
  state_->selected_slide_element = target;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::DuplicateSlideElement(std::size_t element_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& pres = *state_->doc->PresentationData();
  auto& els = pres.slides[state_->active_slide].elements;
  SlideElement copy = els[element_index];
  if (copy.width_pt <= 1.0 || copy.height_pt <= 1.0) {
    copy.x_pt = 96.0;
    copy.y_pt = 160.0;
    copy.width_pt = 320.0;
    copy.height_pt = 90.0;
  }
  copy.x_pt = std::min(pres.slide_width_pt - 48.0, copy.x_pt + 22.0);
  copy.y_pt = std::min(pres.slide_height_pt - 36.0, copy.y_pt + 22.0);
  copy.id = std::to_string(els.size() + 50);
  els.push_back(std::move(copy));
  state_->selected_slide_element = els.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::AddShapeToActiveSlide(SlideShapeKind kind, std::string text,
                                             std::string fill_rgb, std::string stroke_rgb) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  const double shift = static_cast<double>(sl.elements.size() % 6) * 20.0;
  SlideElement el;
  el.kind = SlideElementKind::Shape;
  el.shape_kind = kind;
  el.id = std::to_string(sl.elements.size() + 80);
  el.x_pt = 140.0 + shift;
  el.y_pt = 220.0 + shift * 0.6;
  switch (kind) {
    case SlideShapeKind::Rectangle:
      el.name = "Rectangle";
      el.width_pt = 210.0;
      el.height_pt = 110.0;
      el.fill_rgb = fill_rgb.empty() ? "EBF3FE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "2B579A" : std::move(stroke_rgb);
      el.text_rgb = "1E3A5F";
      if (text.empty()) text = "Process Step";
      break;
    case SlideShapeKind::RoundedRect:
      el.name = "Rounded Rectangle";
      el.width_pt = 230.0;
      el.height_pt = 104.0;
      el.fill_rgb = fill_rgb.empty() ? "FFF4EE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "D24726" : std::move(stroke_rgb);
      el.text_rgb = "7C2D12";
      if (text.empty()) text = "Highlight Card";
      break;
    case SlideShapeKind::Ellipse:
      el.name = "Ellipse";
      el.width_pt = 156.0;
      el.height_pt = 156.0;
      el.fill_rgb = fill_rgb.empty() ? "E8F5EE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "217346" : std::move(stroke_rgb);
      el.text_rgb = "14532D";
      if (text.empty()) text = "Core Node";
      break;
    case SlideShapeKind::ArrowRight:
      el.name = "Right Arrow";
      el.width_pt = 190.0;
      el.height_pt = 76.0;
      el.fill_rgb = fill_rgb.empty() ? "2B579A" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "1E3A5F" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "Next";
      break;
    case SlideShapeKind::Line:
      el.name = "Line";
      el.width_pt = 240.0;
      el.height_pt = 28.0;
      el.fill_rgb = "";
      el.stroke_rgb = stroke_rgb.empty() ? "2B579A" : std::move(stroke_rgb);
      el.text_rgb = "1E3A5F";
      break;
    case SlideShapeKind::DoubleArrow:
      el.name = "Double Arrow";
      el.width_pt = 220.0;
      el.height_pt = 64.0;
      el.fill_rgb = fill_rgb.empty() ? "217346" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "14532D" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "Sync";
      break;
    case SlideShapeKind::Connector:
      el.name = "Connector";
      el.width_pt = 200.0;
      el.height_pt = 76.0;
      el.fill_rgb = "";
      el.stroke_rgb = stroke_rgb.empty() ? "D24726" : std::move(stroke_rgb);
      el.text_rgb = "7C2D12";
      break;
    case SlideShapeKind::Badge:
    default:
      el.name = "Badge";
      el.width_pt = 160.0;
      el.height_pt = 44.0;
      el.fill_rgb = fill_rgb.empty() ? "D24726" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "B8391B" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "KEY MILESTONE";
      break;
  }
  el.align = ParagraphAlign::Center;
  el.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = std::move(text), .bold = true}}});
  sl.elements.push_back(std::move(el));
  state_->selected_slide_element = sl.elements.size() - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditSlideElementText(std::size_t element_index, std::string text) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& sl = state_->doc->PresentationData()->slides[state_->active_slide];
  auto& el = sl.elements[element_index];
  if (el.kind == SlideElementKind::Title) {
    sl.title = text;
  }
  const bool was_bold = !el.paragraphs.empty() && !el.paragraphs.front().runs.empty() && el.paragraphs.front().runs.front().bold;
  const bool was_italic = !el.paragraphs.empty() && !el.paragraphs.front().runs.empty() && el.paragraphs.front().runs.front().italic;
  const bool was_under = !el.paragraphs.empty() && !el.paragraphs.front().runs.empty() && el.paragraphs.front().runs.front().underline;
  const auto prev_list = !el.paragraphs.empty() ? el.paragraphs.front().list : std::nullopt;
  el.paragraphs.clear();
  std::size_t p = 0;
  while (p <= text.size()) {
    const std::size_t nl = text.find('\n', p);
    std::string line = (nl == std::string::npos) ? text.substr(p) : text.substr(p, nl - p);
    if (!line.empty() && line.back() == '\r') line.pop_back();
    OfficeParagraph para;
    para.list = prev_list;
    para.runs.push_back(OfficeRun{.text = std::move(line), .bold = was_bold, .italic = was_italic, .underline = was_under});
    el.paragraphs.push_back(std::move(para));
    if (nl == std::string::npos) break;
    p = nl + 1;
  }
  state_->dirty = true;
  state_->RefreshSearch();
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::StyleSlideElement(std::size_t element_index,
                                         std::optional<std::string> fill_rgb,
                                         std::optional<std::string> stroke_rgb,
                                         std::optional<std::string> text_rgb,
                                         std::optional<double> font_size_pt,
                                         std::optional<ParagraphAlign> align) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size() || element_index >= slides[state_->active_slide].elements.size()) return false;
  state_->PushUndoAndDetach();
  auto& el = state_->doc->PresentationData()->slides[state_->active_slide].elements[element_index];
  if (fill_rgb.has_value()) el.fill_rgb = std::move(*fill_rgb);
  if (stroke_rgb.has_value()) el.stroke_rgb = std::move(*stroke_rgb);
  if (text_rgb.has_value()) el.text_rgb = std::move(*text_rgb);
  if (font_size_pt.has_value()) el.font_size_pt = std::clamp(*font_size_pt, 8.0, 72.0);
  if (align.has_value()) el.align = *align;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MoveSlideTo(std::size_t from_index, std::size_t to_index) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const std::size_t n = state_->doc->PresentationData()->slides.size();
  if (from_index >= n || to_index >= n || from_index == to_index) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->MoveSlide(from_index, to_index)) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->active_slide = to_index;
  state_->selected_slide_element.reset();
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveSlideTransition(std::string transition) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].transition = std::move(transition);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetActiveSlideBackground(std::string background_rgb) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  state_->doc->PresentationData()->slides[state_->active_slide].background_rgb = std::move(background_rgb);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetPresentationAspectRatio(bool widescreen_16_9) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  state_->PushUndoAndDetach();
  auto& p = *state_->doc->PresentationData();
  p.slide_width_pt = widescreen_16_9 ? 960.0 : 720.0;
  p.slide_height_pt = 540.0;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SlideSorterMode() const { (void)state_->ObserveUi(); return state_->slide_sorter_mode; }
void OfficeController::SetSlideSorterMode(bool enabled) const {
  if (state_->slide_sorter_mode != enabled) { state_->slide_sorter_mode = enabled; state_->NotifyUiChanged(); }
}

bool OfficeController::DeleteActiveSlide() const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->DeleteSlide(state_->active_slide)) { state_->RollbackUndoDetach(); return false; }
  const std::size_t count = state_->doc->PresentationData()->slides.size();
  if (state_->active_slide >= count) state_->active_slide = count - 1;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::MoveActiveSlide(int delta) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto count = static_cast<int>(state_->doc->PresentationData()->slides.size());
  const int target = static_cast<int>(state_->active_slide) + delta;
  if (target < 0 || target >= count) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->MoveSlide(state_->active_slide, static_cast<std::size_t>(target))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->active_slide = static_cast<std::size_t>(target);
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideTitle(std::string title) const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->SetSlideTitle(state_->active_slide, std::move(title))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideBody(std::string body_text) const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->SetSlideBodyText(state_->active_slide, std::move(body_text))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::EditActiveSlideNotes(std::string notes_text) const {
  if (!state_->doc) return false;
  state_->PushUndoAndDetach();
  if (!state_->doc->SetSlideNotes(state_->active_slide, std::move(notes_text))) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::StepSlideElementZ(std::size_t element_index, bool forward) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return false;
  const std::size_t n = slides[state_->active_slide].elements.size();
  if (element_index >= n) return false;
  const std::size_t target = forward ? (element_index + 1) : (element_index > 0 ? element_index - 1 : 0);
  if (target >= n || target == element_index) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  std::swap(els[element_index], els[target]);
  state_->selected_slide_element = target;
  state_->selected_slide_elements = {target};
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::RotateSelectedSlideElementsBy(double delta_deg) const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  const auto& slides = state_->doc->PresentationData()->slides;
  if (state_->active_slide >= slides.size()) return false;
  std::vector<std::size_t> targets = state_->selected_slide_elements;
  if (targets.empty() && state_->selected_slide_element.has_value()) {
    targets.push_back(*state_->selected_slide_element);
  }
  if (targets.empty()) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  bool changed = false;
  for (std::size_t idx : targets) {
    if (idx < els.size()) {
      double next = std::fmod(els[idx].rotation_deg + delta_deg, 360.0);
      if (next > 180.0) next -= 360.0;
      if (next < -180.0) next += 360.0;
      els[idx].rotation_deg = next;
      changed = true;
    }
  }
  if (!changed) {
    state_->RollbackUndoDetach();
    return false;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleActiveSlideHidden() const {
  if (!state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& s = state_->doc->PresentationData()->slides[state_->active_slide];
  s.hidden = !s.hidden;
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::SetSelectedSlideElementAppearance(std::optional<double> opacity,
                                                         std::optional<bool> has_shadow,
                                                         std::optional<bool> dashed_stroke,
                                                         std::optional<std::string> gradient_end_rgb,
                                                         std::optional<bool> borderless) const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx >= els.size()) continue;
    auto& el = els[idx];
    if (opacity.has_value()) el.opacity = std::clamp(*opacity, 0.1, 1.0);
    if (has_shadow.has_value()) el.has_shadow = *has_shadow;
    if (dashed_stroke.has_value()) el.dashed_stroke = *dashed_stroke;
    if (gradient_end_rgb.has_value()) el.gradient_end_rgb = *gradient_end_rgb;
    if (borderless.has_value()) el.borderless = *borderless;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedSlideElementBold() const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  const auto& els_ro = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  bool all_on = true;
  bool any_run = false;
  for (std::size_t idx : sel) {
    if (idx >= els_ro.size()) continue;
    for (const auto& p : els_ro[idx].paragraphs) {
      for (const auto& r : p.runs) { any_run = true; if (!r.bold) all_on = false; }
    }
  }
  if (!any_run) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx >= els.size()) continue;
    for (auto& p : els[idx].paragraphs) for (auto& r : p.runs) r.bold = !all_on;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedSlideElementItalic() const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  const auto& els_ro = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  bool all_on = true;
  bool any_run = false;
  for (std::size_t idx : sel) {
    if (idx >= els_ro.size()) continue;
    for (const auto& p : els_ro[idx].paragraphs) {
      for (const auto& r : p.runs) { any_run = true; if (!r.italic) all_on = false; }
    }
  }
  if (!any_run) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx >= els.size()) continue;
    for (auto& p : els[idx].paragraphs) for (auto& r : p.runs) r.italic = !all_on;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedSlideElementUnderline() const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  const auto& els_ro = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  bool all_on = true;
  bool any_run = false;
  for (std::size_t idx : sel) {
    if (idx >= els_ro.size()) continue;
    for (const auto& p : els_ro[idx].paragraphs) {
      for (const auto& r : p.runs) { any_run = true; if (!r.underline) all_on = false; }
    }
  }
  if (!any_run) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx >= els.size()) continue;
    for (auto& p : els[idx].paragraphs) for (auto& r : p.runs) r.underline = !all_on;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::ToggleSelectedSlideElementBullets(bool ordered) const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  const auto& els_ro = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  bool all_matching = true;
  bool any_para = false;
  for (std::size_t idx : sel) {
    if (idx >= els_ro.size()) continue;
    for (const auto& p : els_ro[idx].paragraphs) {
      any_para = true;
      if (!p.list.has_value() || p.list->is_ordered != ordered) all_matching = false;
    }
  }
  if (!any_para) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx >= els.size()) continue;
    for (auto& p : els[idx].paragraphs) {
      if (all_matching) {
        p.list.reset();
      } else {
        ListInfo li;
        li.is_ordered = ordered;
        li.level = 0;
        li.marker = ordered ? "1." : "\xE2\x80\xA2";
        p.list = std::move(li);
      }
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::GroupSelectedSlideElements() const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.size() < 2 || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  std::size_t max_id = 0;
  for (const auto& el : els) {
    if (el.group_id.rfind("grp_", 0) == 0) {
      try {
        max_id = std::max<std::size_t>(max_id, std::stoull(el.group_id.substr(4)));
      } catch (...) {
      }
    }
  }
  const std::string gid = "grp_" + std::to_string(max_id + 1);
  for (std::size_t idx : sel) {
    if (idx < els.size()) els[idx].group_id = gid;
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

bool OfficeController::UngroupSelectedSlideElements() const {
  const std::vector<std::size_t> sel = SelectedSlideElements();
  if (sel.empty() || !state_->doc || !state_->doc->PresentationData()) return false;
  if (state_->active_slide >= state_->doc->PresentationData()->slides.size()) return false;
  const auto& els_ro = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  std::vector<std::string> gids;
  for (std::size_t idx : sel) {
    if (idx < els_ro.size() && !els_ro[idx].group_id.empty()) {
      if (std::find(gids.begin(), gids.end(), els_ro[idx].group_id) == gids.end()) {
        gids.push_back(els_ro[idx].group_id);
      }
    }
  }
  if (gids.empty()) return false;
  state_->PushUndoAndDetach();
  auto& els = state_->doc->PresentationData()->slides[state_->active_slide].elements;
  for (auto& el : els) {
    if (std::find(gids.begin(), gids.end(), el.group_id) != gids.end()) {
      el.group_id.clear();
    }
  }
  state_->dirty = true;
  state_->NotifyDocChanged();
  return true;
}

} // namespace huxerui::office
