#include "internal/controller_impl.h"
#include "internal/rich_text.h"
#include "internal/text_util.h"
#include "internal/document_text.h"
#include "internal/video.h"

#include <cmath>

namespace huxerui::office {

namespace strings = huxerui_office::strings;
using internal::DocumentText;

std::size_t PresentationController::ActiveSlideIndex() const { (void)impl_->ObserveUi(); return impl_->active_slide; }

void PresentationController::SetActiveSlide(std::size_t slide_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return;
  if (slide_index >= impl_->doc->AsPresentation()->slides.size()) return;
  if (impl_->active_slide != slide_index) {
    impl_->active_slide = slide_index;
    impl_->selected_slide_element.reset();
    impl_->selected_slide_elements.clear();
    impl_->anim_preview_playing = false;
    impl_->anim_preview_elapsed_ms = 0.0;
    impl_->NotifyUiChanged();
  }
}

void PresentationController::NextSlide() const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return;
  if (impl_->active_slide + 1 < impl_->doc->AsPresentation()->slides.size()) {
    impl_->active_slide += 1;
    impl_->NotifyUiChanged();
  }
}

void PresentationController::PrevSlide() const {
  if (impl_->active_slide > 0) { impl_->active_slide -= 1; impl_->NotifyUiChanged(); }
}

bool PresentationController::ShowSpeakerNotes() const { (void)impl_->ObserveUi(); return impl_->show_speaker_notes; }

void PresentationController::SetShowSpeakerNotes(bool show) const {
  if (impl_->show_speaker_notes != show) { impl_->show_speaker_notes = show; impl_->NotifyUiChanged(); }
}

std::optional<std::size_t> PresentationController::AddSlide(std::string title, std::string body) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return std::nullopt;
  impl_->PushUndoAndDetach();
  const std::size_t idx = impl_->doc->AddSlide(std::move(title), std::move(body)).value();
  impl_->active_slide = idx;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return idx;
}

std::optional<std::size_t> PresentationController::DuplicateActiveSlide() const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return std::nullopt;
  const auto& cur_slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= cur_slides.size()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& slides = impl_->doc->AsPresentation()->slides;
  Slide copy = slides[impl_->active_slide];
  const std::size_t insert_pos = impl_->active_slide + 1;
  slides.insert(slides.begin() + static_cast<std::ptrdiff_t>(insert_pos), std::move(copy));
  for (std::size_t i = 0; i < slides.size(); ++i) slides[i].index = static_cast<std::uint32_t>(i + 1);
  impl_->active_slide = insert_pos;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return insert_pos;
}

bool PresentationController::SetLayout(SlideLayout layout) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->slides[impl_->active_slide].layout_name = SlideLayoutName(layout);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddTextBox(std::string text) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& sl = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  SlideElement el;
  el.kind = SlideElementKind::TextBox;
  el.id = std::to_string(sl.elements.size() + 10);
  el.name = DocumentText(StringVariant::Format(strings::doc_textbox_fmt, el.id), "TextBox " + el.id);
  const double shift = static_cast<double>(sl.elements.size() % 5) * 18.0;
  el.x_pt = 96.0 + shift;
  el.y_pt = 320.0 + shift * 0.5;
  el.width_pt = 340.0;
  el.height_pt = 76.0;
  OfficeParagraph p;
  p.runs.push_back(OfficeRun{.text = std::move(text)});
  el.paragraphs.push_back(std::move(p));
  sl.elements.push_back(std::move(el));
  impl_->selected_slide_element = sl.elements.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddTable(std::size_t rows, std::size_t cols) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  rows = std::clamp<std::size_t>(rows, 1, 10);
  cols = std::clamp<std::size_t>(cols, 1, 8);
  impl_->PushUndoAndDetach();
  auto& sl = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  OfficeTable tbl;
  for (std::size_t r = 0; r < rows; ++r) {
    OfficeTableRow row;
    row.is_header_row = (r == 0);
    for (std::size_t c = 0; c < cols; ++c) {
      OfficeTableCell cell;
      cell.is_header = (r == 0);
      OfficeParagraph p;
      p.runs.push_back(OfficeRun{
          .text = (r == 0)
                      ? DocumentText(StringVariant::Format(strings::doc_header_fmt, c + 1), "Header " + std::to_string(c + 1))
                      : DocumentText(StringVariant::Format(strings::doc_item_fmt, r, c + 1),
                                     "Item " + std::to_string(r) + "." + std::to_string(c + 1)),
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
  el.name = DocumentText(StringVariant::Format(strings::doc_table_fmt, el.id), "Table " + el.id);
  el.x_pt = 72.0;
  el.y_pt = 210.0;
  el.width_pt = 520.0;
  el.height_pt = std::clamp(static_cast<double>(rows) * 34.0 + 14.0, 96.0, 260.0);
  el.table = std::move(tbl);
  sl.elements.push_back(std::move(el));
  impl_->selected_slide_element = sl.elements.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace {

void ReplaceParagraphText(std::vector<OfficeParagraph>& paragraphs, std::string_view text) {
  std::string old;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i) old += '\n';
    old += paragraphs[i].PlainText();
  }
  if (old == text && !paragraphs.empty()) return;
  std::size_t prefix = 0;
  while (prefix < old.size() && prefix < text.size() && old[prefix] == text[prefix]) ++prefix;
  const auto continuation = [](char c) { return (static_cast<unsigned char>(c) & 0xC0) == 0x80; };
  while (prefix && prefix < old.size() && continuation(old[prefix])) --prefix;
  std::size_t a = old.size(), b = text.size();
  while (a > prefix && b > prefix && old[a - 1] == text[b - 1]) { --a; --b; }
  while (a < old.size() && continuation(old[a])) { ++a; ++b; }
  const std::string_view before(old);
  internal::ReplaceNestedRange(paragraphs, internal::ParagraphBreakStyle::Inherit,
                               internal::Utf8ToUtf16Len(before.substr(0, prefix)),
                               internal::Utf8ToUtf16Len(before.substr(0, a)), text.substr(prefix, b - prefix), {});
}

} // namespace

bool PresentationController::EditActiveTableCell(std::size_t element_index, std::size_t row, std::size_t col,
                                                 std::string text) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& cur_slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= cur_slides.size()) return false;
  const auto& cur_els = cur_slides[impl_->active_slide].elements;
  if (element_index >= cur_els.size() || !cur_els[element_index].table) return false;
  const auto& cur_tbl = *cur_els[element_index].table;
  if (row >= cur_tbl.rows.size() || col >= cur_tbl.rows[row].cells.size()) return false;
  const auto& original = cur_tbl.rows[row].cells[col];
  if (original.is_merged_continuation || original.PlainText() == text) return false;
  impl_->PushUndoAndDetach();
  auto& cell = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].table->rows[row].cells[col];
  ReplaceParagraphText(cell.paragraphs, text);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

SlideTheme PresentationController::Theme() const {
  (void)impl_->ObserveDoc();
  const auto* pres = impl_->doc ? impl_->doc->AsPresentation() : nullptr;
  return pres ? pres->theme : SlideTheme::WpsCoral;
}

bool PresentationController::SetTheme(SlideTheme theme) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->theme = theme;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::IsPresenting() const { (void)impl_->ObserveMeta(); return impl_->is_presenting; }

void PresentationController::SetPresenting(bool presenting) const {
  if (impl_->is_presenting == presenting) return;
  impl_->is_presenting = presenting;
  if (presenting) {
    impl_->slide_edit.reset();
    impl_->typing_coalesce_active = false;
  }
  impl_->NotifyMetaChanged();
}

bool PresentationController::SetSelectedElementAnimation(EntranceAnimation anim) const {
  const std::vector<std::size_t> sel = SelectedElements();
  if (sel.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  std::uint32_t max_ord = 0;
  for (const auto& e : els) {
    if (e.entrance_animation != EntranceAnimation::None) max_ord = std::max(max_ord, e.animation_order);
  }
  for (std::size_t idx : sel) {
    if (idx < els.size()) {
      els[idx].entrance_animation = anim;
      if (anim == EntranceAnimation::None) {
        els[idx].animation_order = 0;
      } else if (els[idx].animation_order == 0) {
        els[idx].animation_order = ++max_ord;
      }
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetSelectedElementAnimationTiming(AnimationTrigger trigger, std::uint32_t duration_ms,
                                                               std::uint32_t delay_ms) const {
  const std::vector<std::size_t> sel = SelectedElements();
  if (sel.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  bool changed = false;
  for (std::size_t idx : sel) {
    if (idx < els.size()) {
      els[idx].animation_trigger = trigger;
      els[idx].animation_duration_ms = std::clamp<std::uint32_t>(duration_ms, 100, 10000);
      els[idx].animation_delay_ms = std::clamp<std::uint32_t>(delay_ms, 0, 10000);
      changed = true;
    }
  }
  if (!changed) { impl_->RollbackUndoDetach(); return false; }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::MoveElementAnimationOrder(std::size_t element_index, int delta) const {
  if (delta == 0 || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  if (element_index >= els.size() || els[element_index].entrance_animation == EntranceAnimation::None) return false;

  std::vector<std::size_t> order;
  for (std::size_t i = 0; i < els.size(); ++i) {
    if (els[i].entrance_animation != EntranceAnimation::None) order.push_back(i);
  }
  std::stable_sort(order.begin(), order.end(), [&](std::size_t a, std::size_t b) {
    const std::uint32_t oa = els[a].animation_order ? els[a].animation_order : 1000000u + static_cast<std::uint32_t>(a);
    const std::uint32_t ob = els[b].animation_order ? els[b].animation_order : 1000000u + static_cast<std::uint32_t>(b);
    return oa < ob;
  });
  auto it = std::find(order.begin(), order.end(), element_index);
  if (it == order.end()) return false;
  const std::ptrdiff_t cur_pos = it - order.begin();
  const std::ptrdiff_t new_pos = std::clamp<std::ptrdiff_t>(cur_pos + delta, 0, static_cast<std::ptrdiff_t>(order.size()) - 1);
  if (cur_pos == new_pos) return false;

  impl_->PushUndoAndDetach();
  auto& live_els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  const std::size_t moving = order[static_cast<std::size_t>(cur_pos)];
  order.erase(order.begin() + cur_pos);
  order.insert(order.begin() + new_pos, moving);
  for (std::size_t k = 0; k < order.size(); ++k) {
    live_els[order[k]].animation_order = static_cast<std::uint32_t>(k + 1);
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::UpdateSlideMaster(SlideMaster master) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->master = std::move(master);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::PresenterViewMode() const {
  (void)impl_->ObserveUi();
  return impl_->presenter_view_mode;
}

void PresentationController::SetPresenterViewMode(bool enabled) const {
  if (impl_->presenter_view_mode != enabled) {
    impl_->presenter_view_mode = enabled;
    impl_->NotifyUiChanged();
  }
}

bool PresentationController::InsertTableRow(std::size_t element_index, std::size_t row_index, bool below) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  if (!slides[impl_->active_slide].elements[element_index].table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = *impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].table;
  const std::size_t cols = std::max<std::size_t>(1, tbl.ColCount());
  OfficeTableRow nr;
  for (std::size_t c = 0; c < cols; ++c) {
    nr.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = ""}}}}});
  }
  const std::size_t pos = std::min(tbl.rows.size(), below ? (row_index + 1) : row_index);
  tbl.rows.insert(tbl.rows.begin() + static_cast<std::ptrdiff_t>(pos), std::move(nr));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::DeleteTableRow(std::size_t element_index, std::size_t row_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[impl_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->rows.size() <= 1 || row_index >= tbl_opt->rows.size()) return false;
  impl_->PushUndoAndDetach();
  auto& rows = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].table->rows;
  rows.erase(rows.begin() + static_cast<std::ptrdiff_t>(row_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::InsertTableColumn(std::size_t element_index, std::size_t col_index, bool right) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  if (!slides[impl_->active_slide].elements[element_index].table) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = *impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].table;
  for (auto& r : tbl.rows) {
    const auto header = r.is_header_row ? DocumentText(strings::doc_col, "Col") : "";
    const std::size_t pos = std::min(r.cells.size(), right ? (col_index + 1) : col_index);
    r.cells.insert(r.cells.begin() + static_cast<std::ptrdiff_t>(pos),
                   OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = header}}}},
                                   .is_header = r.is_header_row});
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::DeleteTableColumn(std::size_t element_index, std::size_t col_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[impl_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->ColCount() <= 1) return false;
  impl_->PushUndoAndDetach();
  auto& tbl = *impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].table;
  for (auto& r : tbl.rows) {
    if (r.cells.size() > 1 && col_index < r.cells.size()) {
      r.cells.erase(r.cells.begin() + static_cast<std::ptrdiff_t>(col_index));
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetTableCellFill(std::size_t element_index, std::size_t row, std::size_t col,
                                              std::string fill_rgb) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[impl_->active_slide].elements[element_index].table;
  if (!tbl_opt || row >= tbl_opt->rows.size() || col >= tbl_opt->rows[row].cells.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index]
      .table->rows[row].cells[col].background_rgb = std::move(fill_rgb);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::MergeTableCells(std::size_t element_index, TableCellRange range) const {
  auto [r0, c0, r1, c1] = range;
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  const auto& tbl_opt = slides[impl_->active_slide].elements[element_index].table;
  if (!tbl_opt || tbl_opt->rows.empty()) return false;
  if (r0 > r1) std::swap(r0, r1);
  if (c0 > c1) std::swap(c0, c1);
  if (r0 == r1 && c0 == c1) return false;
  if (r1 >= tbl_opt->rows.size()) return false;
  for (std::size_t r = r0; r <= r1; ++r) {
    if (c1 >= tbl_opt->rows[r].cells.size()) return false;
  }
  impl_->PushUndoAndDetach();
  auto& tbl = *impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].table;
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
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddImage(Bytes encoded_bytes, std::string filename,
                                      std::string caption, std::string content_type) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& media = impl_->doc->Media();
  const std::string id = "slide_img_" + std::to_string(media.size() + 1);
  MediaAsset asset;
  asset.id = id;
  asset.filename = filename.empty() ? (id + ".png") : std::move(filename);
  asset.part_path = "ppt/media/" + asset.filename;
  asset.content_type = content_type.empty() ? "image/png" : std::move(content_type);
  asset.alt_text = caption.empty() ? asset.filename : caption;
  asset.byte_size = encoded_bytes.size();
  asset.bytes = std::move(encoded_bytes);
  const std::string el_name = asset.alt_text;
  media.push_back(std::move(asset));

  SlideElement el;
  el.kind = SlideElementKind::Picture;
  el.name = el_name;
  el.x_pt = 520.0;
  el.y_pt = 150.0;
  el.width_pt = 340.0;
  el.height_pt = 220.0;
  el.image_id = id;
  el.alt_text = std::move(caption);
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  els.push_back(std::move(el));
  impl_->selected_slide_element = els.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddVideo(std::string title, std::string source_path, std::string duration) const {
  return AddVideo(OfficeVideo{.title = std::move(title), .source_path = std::move(source_path),
                              .duration_text = duration.empty() ? "02:15" : std::move(duration),
                              .width_pt = 360.0, .height_pt = 210.0});
}

bool PresentationController::AddVideo(OfficeVideo video, Bytes encoded_bytes) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size() ||
      !internal::VideoAccess::CanInsert(*impl_->doc, video, encoded_bytes)) return false;
  impl_->PushUndoAndDetach();
  if (video.title.empty()) video.title = DocumentText(strings::doc_slide_video, "Slide Video");
  if (!encoded_bytes.empty()) internal::VideoAccess::Embed(*impl_->doc, video, std::move(encoded_bytes));
  SlideElement el;
  el.kind = SlideElementKind::Video;
  el.name = video.title;
  el.x_pt = 500.0;
  el.y_pt = 160.0;
  el.width_pt = video.width_pt;
  el.height_pt = video.height_pt;
  el.video = std::move(video);
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  els.push_back(std::move(el));
  impl_->selected_slide_element = els.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddChart(ChartKind kind, std::string title) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  SlideElement el;
  el.kind = SlideElementKind::Chart;
  el.name = title.empty() ? DocumentText(strings::doc_slide_chart, "Slide Chart") : title;
  el.x_pt = 480.0;
  el.y_pt = 150.0;
  el.width_pt = 400.0;
  el.height_pt = 250.0;
  el.chart = OfficeChart{
      .kind = kind,
      .title = title.empty() ? DocumentText(strings::doc_quarterly_growth, "Quarterly Growth") : std::move(title),
      .categories = {"Q1", "Q2", "Q3", "Q4"},
      .values = {34.0, 58.0, 74.0, 96.0},
      .height_pt = 175.0,
  };
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  els.push_back(std::move(el));
  impl_->selected_slide_element = els.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::EditChart(std::size_t element_index, std::string title, ChartKind kind,
                                       std::vector<std::string> categories, std::vector<double> values,
                                       bool show_data_labels) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  if (!slides[impl_->active_slide].elements[element_index].chart) return false;
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  auto& ch = *el.chart;
  ch.title = std::move(title);
  el.name = ch.title.empty() ? DocumentText(strings::doc_slide_chart, "Slide Chart") : ch.title;
  ch.kind = kind;
  if (!categories.empty()) ch.categories = std::move(categories);
  if (!values.empty()) ch.values = std::move(values);
  ch.show_data_labels = show_data_labels;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetChartKind(std::size_t element_index, ChartKind kind) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  if (!slides[impl_->active_slide].elements[element_index].chart) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].chart->kind = kind;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace {

std::pair<double, double> ElementConnectionSitePt(const SlideElement& el, std::uint8_t site) {
  const double w = el.width_pt > 1.0 ? el.width_pt : 200.0;
  const double h = el.height_pt > 1.0 ? el.height_pt : 80.0;
  switch (site % 4) {
    case 0: return {el.x_pt + w * 0.5, el.y_pt};
    case 1: return {el.x_pt + w, el.y_pt + h * 0.5};
    case 2: return {el.x_pt + w * 0.5, el.y_pt + h};
    case 3: return {el.x_pt, el.y_pt + h * 0.5};
    default: return {el.x_pt + w * 0.5, el.y_pt + h * 0.5};
  }
}

void ReflowAttachedConnectors(Slide& slide) {
  auto& els = slide.elements;
  for (std::size_t i = 0; i < els.size(); ++i) {
    auto& conn = els[i];
    if (!conn.connect_start_element && !conn.connect_end_element) continue;
    const bool valid_s = conn.connect_start_element && *conn.connect_start_element < els.size() && *conn.connect_start_element != i;
    const bool valid_e = conn.connect_end_element && *conn.connect_end_element < els.size() && *conn.connect_end_element != i;
    if (!valid_s && !valid_e) continue;
    std::pair<double, double> p0{conn.x_pt, conn.y_pt + conn.height_pt * 0.5};
    std::pair<double, double> p1{conn.x_pt + conn.width_pt, conn.y_pt + conn.height_pt * 0.5};
    if (valid_s) p0 = ElementConnectionSitePt(els[*conn.connect_start_element], conn.connect_start_site);
    if (valid_e) p1 = ElementConnectionSitePt(els[*conn.connect_end_element], conn.connect_end_site);
    const double min_x = std::min(p0.first, p1.first);
    const double max_x = std::max(p0.first, p1.first);
    const double min_y = std::min(p0.second, p1.second);
    const double max_y = std::max(p0.second, p1.second);
    conn.x_pt = min_x;
    conn.y_pt = min_y;
    conn.width_pt = std::max(12.0, max_x - min_x);
    conn.height_pt = std::max(12.0, max_y - min_y);
    conn.flip_horizontal = (p1.first < p0.first);
    conn.flip_vertical = (p1.second < p0.second);
  }
}

void AdjustConnectorsAfterErase(Slide& slide, std::size_t removed_idx) {
  auto fix = [removed_idx](std::optional<std::size_t>& ref) {
    if (!ref) return;
    if (*ref == removed_idx) ref.reset();
    else if (*ref > removed_idx) *ref -= 1;
  };
  for (auto& el : slide.elements) {
    fix(el.connect_start_element);
    fix(el.connect_end_element);
  }
}

} // namespace

bool PresentationController::RemoveElement(std::size_t element_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  impl_->PushUndoAndDetach();
  auto& slide = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  slide.elements.erase(slide.elements.begin() + static_cast<std::ptrdiff_t>(element_index));
  AdjustConnectorsAfterErase(slide, element_index);
  ReflowAttachedConnectors(slide);
  if (impl_->selected_slide_element) {
    if (*impl_->selected_slide_element == element_index) impl_->selected_slide_element.reset();
    else if (*impl_->selected_slide_element > element_index) *impl_->selected_slide_element -= 1;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> PresentationController::SelectedElementIndex() const {
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsPresentation()) return std::nullopt;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || !impl_->selected_slide_element) return std::nullopt;
  if (*impl_->selected_slide_element >= slides[impl_->active_slide].elements.size()) return std::nullopt;
  return impl_->selected_slide_element;
}

void PresentationController::SelectElement(std::optional<std::size_t> element_index) const {
  if (element_index && impl_->doc && impl_->doc->AsPresentation()) {
    const auto& slides = impl_->doc->AsPresentation()->slides;
    if (impl_->active_slide >= slides.size() || *element_index >= slides[impl_->active_slide].elements.size()) {
      element_index.reset();
    }
  }
  std::vector<std::size_t> next_multi;
  if (element_index) next_multi.push_back(*element_index);
  if (impl_->selected_slide_element != element_index || impl_->selected_slide_elements != next_multi) {
    impl_->selected_slide_element = element_index;
    impl_->selected_slide_elements = std::move(next_multi);
    impl_->NotifyUiChanged();
  }
}

std::vector<std::size_t> PresentationController::SelectedElements() const {
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsPresentation()) return {};
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size()) return {};
  const std::size_t cnt = slides[impl_->active_slide].elements.size();
  std::vector<std::size_t> out;
  for (std::size_t idx : impl_->selected_slide_elements) {
    if (idx < cnt) out.push_back(idx);
  }
  if (out.empty() && impl_->selected_slide_element && *impl_->selected_slide_element < cnt) {
    out.push_back(*impl_->selected_slide_element);
  }
  return out;
}

void PresentationController::SetSelectedElements(std::vector<std::size_t> indices) const {
  std::vector<std::size_t> clean;
  if (impl_->doc && impl_->doc->AsPresentation()) {
    const auto& slides = impl_->doc->AsPresentation()->slides;
    if (impl_->active_slide < slides.size()) {
      const std::size_t cnt = slides[impl_->active_slide].elements.size();
      for (std::size_t idx : indices) {
        if (idx < cnt && std::find(clean.begin(), clean.end(), idx) == clean.end()) {
          clean.push_back(idx);
        }
      }
    }
  }
  const std::optional<std::size_t> primary = clean.empty() ? std::nullopt : std::optional<std::size_t>(clean.back());
  if (impl_->selected_slide_elements != clean || impl_->selected_slide_element != primary) {
    impl_->selected_slide_elements = std::move(clean);
    impl_->selected_slide_element = primary;
    impl_->NotifyUiChanged();
  }
}

bool PresentationController::MoveElementsBy(const std::vector<std::size_t>& indices,
                                            double dx_pt, double dy_pt) const {
  if (indices.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size()) return false;
  impl_->PushUndoAndDetach();
  const auto& pres = *impl_->doc->AsPresentation();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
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
  if (!any) { impl_->RollbackUndoDetach(); return false; }
  ReflowAttachedConnectors(impl_->doc->AsPresentation()->slides[impl_->active_slide]);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::RemoveSelectedElements() const {
  std::vector<std::size_t> sel = SelectedElements();
  if (sel.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  std::sort(sel.begin(), sel.end(), std::greater<std::size_t>());
  impl_->PushUndoAndDetach();
  auto& slide = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  for (std::size_t idx : sel) {
    if (idx < slide.elements.size()) {
      slide.elements.erase(slide.elements.begin() + static_cast<std::ptrdiff_t>(idx));
      AdjustConnectorsAfterErase(slide, idx);
    }
  }
  ReflowAttachedConnectors(slide);
  impl_->selected_slide_element.reset();
  impl_->selected_slide_elements.clear();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AlignElements(SlideAlignment mode) const {
  std::vector<std::size_t> sel = SelectedElements();
  if (sel.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  const auto& pres = *impl_->doc->AsPresentation();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  auto ensure_dims = [](SlideElement& el) {
    if (el.width_pt <= 1.0) el.width_pt = 320.0;
    if (el.height_pt <= 1.0) el.height_pt = 80.0;
  };
  for (std::size_t idx : sel) ensure_dims(els[idx]);

  if (sel.size() == 1) {
    auto& el = els[sel[0]];
    if (mode == SlideAlignment::Left) el.x_pt = 48.0;
    else if (mode == SlideAlignment::Center) el.x_pt = (pres.slide_width_pt - el.width_pt) * 0.5;
    else if (mode == SlideAlignment::Right) el.x_pt = pres.slide_width_pt - el.width_pt - 48.0;
    else if (mode == SlideAlignment::Top) el.y_pt = 36.0;
    else if (mode == SlideAlignment::Middle) el.y_pt = (pres.slide_height_pt - el.height_pt) * 0.5;
    else if (mode == SlideAlignment::Bottom) el.y_pt = pres.slide_height_pt - el.height_pt - 36.0;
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

    if (mode == SlideAlignment::Left) {
      for (std::size_t idx : sel) els[idx].x_pt = min_x;
    } else if (mode == SlideAlignment::Center) {
      for (std::size_t idx : sel) els[idx].x_pt = mid_x - els[idx].width_pt * 0.5;
    } else if (mode == SlideAlignment::Right) {
      for (std::size_t idx : sel) els[idx].x_pt = max_r - els[idx].width_pt;
    } else if (mode == SlideAlignment::Top) {
      for (std::size_t idx : sel) els[idx].y_pt = min_y;
    } else if (mode == SlideAlignment::Middle) {
      for (std::size_t idx : sel) els[idx].y_pt = mid_y - els[idx].height_pt * 0.5;
    } else if (mode == SlideAlignment::Bottom) {
      for (std::size_t idx : sel) els[idx].y_pt = max_b - els[idx].height_pt;
    } else if (mode == SlideAlignment::DistributeHorizontal && sel.size() >= 3) {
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
    } else if (mode == SlideAlignment::DistributeVertical && sel.size() >= 3) {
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
  ReflowAttachedConnectors(impl_->doc->AsPresentation()->slides[impl_->active_slide]);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::RotateElement(std::size_t element_index, double rotation_deg) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  impl_->PushUndoAndDetach();
  double deg = std::fmod(rotation_deg, 360.0);
  if (deg < 0.0) deg += 360.0;
  impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].rotation_deg = deg;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetElementBounds(std::size_t element_index, SlideBounds bounds) const {
  const auto [x_pt, y_pt, width_pt, height_pt] = bounds;
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  impl_->PushUndoAndDetach();
  const auto& pres = *impl_->doc->AsPresentation();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  el.width_pt = std::clamp(width_pt, 48.0, std::max(48.0, pres.slide_width_pt));
  el.height_pt = std::clamp(height_pt, 28.0, std::max(28.0, pres.slide_height_pt));
  el.x_pt = std::clamp(x_pt, -el.width_pt * 0.5, std::max(-el.width_pt * 0.5, pres.slide_width_pt - 24.0));
  el.y_pt = std::clamp(y_pt, -el.height_pt * 0.5, std::max(-el.height_pt * 0.5, pres.slide_height_pt - 24.0));
  if (el.smart_art.has_value()) el.RebuildSmartArtChildren();
  ReflowAttachedConnectors(impl_->doc->AsPresentation()->slides[impl_->active_slide]);
  impl_->selected_slide_element = element_index;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::ReorderElementZ(std::size_t element_index, bool to_front) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size()) return false;
  const std::size_t n = slides[impl_->active_slide].elements.size();
  if (element_index >= n || n <= 1) return false;
  const std::size_t target = to_front ? (n - 1) : 0;
  if (element_index == target) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  auto remap_idx = [&](std::optional<std::size_t>& ref) {
    if (!ref) return;
    const std::size_t old = *ref;
    if (old == element_index) ref = target;
    else if (element_index < target && old > element_index && old <= target) ref = old - 1;
    else if (target < element_index && old >= target && old < element_index) ref = old + 1;
  };
  SlideElement item = std::move(els[element_index]);
  els.erase(els.begin() + static_cast<std::ptrdiff_t>(element_index));
  els.insert(els.begin() + static_cast<std::ptrdiff_t>(target), std::move(item));
  for (auto& el : els) {
    remap_idx(el.connect_start_element);
    remap_idx(el.connect_end_element);
  }
  impl_->selected_slide_element = target;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::DuplicateElement(std::size_t element_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  impl_->PushUndoAndDetach();
  auto& pres = *impl_->doc->AsPresentation();
  auto& els = pres.slides[impl_->active_slide].elements;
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
  impl_->selected_slide_element = els.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddShape(SlideShapeKind kind, std::string text,
                                      std::string fill_rgb, std::string stroke_rgb) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& sl = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  const double shift = static_cast<double>(sl.elements.size() % 6) * 20.0;
  SlideElement el;
  el.kind = SlideElementKind::Shape;
  el.shape_kind = kind;
  el.id = std::to_string(sl.elements.size() + 80);
  el.x_pt = 140.0 + shift;
  el.y_pt = 220.0 + shift * 0.6;
  switch (kind) {
    case SlideShapeKind::Rectangle:
      el.name = DocumentText(strings::shape_rect, "Rectangle");
      el.width_pt = 210.0;
      el.height_pt = 110.0;
      el.fill_rgb = fill_rgb.empty() ? "EBF3FE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "2B579A" : std::move(stroke_rgb);
      el.text_rgb = "1E3A5F";
      if (text.empty()) text = DocumentText(strings::doc_step, "Process Step");
      break;
    case SlideShapeKind::RoundedRect:
      el.name = DocumentText(strings::shape_round_rect, "Rounded Rectangle");
      el.width_pt = 230.0;
      el.height_pt = 104.0;
      el.fill_rgb = fill_rgb.empty() ? "FFF4EE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "D24726" : std::move(stroke_rgb);
      el.text_rgb = "7C2D12";
      if (text.empty()) text = DocumentText(strings::doc_card, "Highlight Card");
      break;
    case SlideShapeKind::Ellipse:
      el.name = DocumentText(strings::shape_ellipse, "Ellipse");
      el.width_pt = 156.0;
      el.height_pt = 156.0;
      el.fill_rgb = fill_rgb.empty() ? "E8F5EE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "217346" : std::move(stroke_rgb);
      el.text_rgb = "14532D";
      if (text.empty()) text = DocumentText(strings::doc_node, "Core Node");
      break;
    case SlideShapeKind::ArrowRight:
      el.name = DocumentText(strings::shape_arrow, "Right Arrow");
      el.width_pt = 190.0;
      el.height_pt = 76.0;
      el.fill_rgb = fill_rgb.empty() ? "2B579A" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "1E3A5F" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = DocumentText(strings::doc_next, "Next");
      break;
    case SlideShapeKind::Line:
      el.name = DocumentText(strings::shape_line, "Line");
      el.width_pt = 240.0;
      el.height_pt = 28.0;
      el.fill_rgb = "";
      el.stroke_rgb = stroke_rgb.empty() ? "2B579A" : std::move(stroke_rgb);
      el.text_rgb = "1E3A5F";
      break;
    case SlideShapeKind::DoubleArrow:
      el.name = DocumentText(strings::shape_double_arrow, "Double Arrow");
      el.width_pt = 220.0;
      el.height_pt = 64.0;
      el.fill_rgb = fill_rgb.empty() ? "217346" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "14532D" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = DocumentText(strings::doc_sync, "Sync");
      break;
    case SlideShapeKind::Connector:
      el.name = DocumentText(strings::shape_connector, "Connector");
      el.width_pt = 200.0;
      el.height_pt = 76.0;
      el.fill_rgb = "";
      el.stroke_rgb = stroke_rgb.empty() ? "D24726" : std::move(stroke_rgb);
      el.text_rgb = "7C2D12";
      break;
    case SlideShapeKind::Triangle:
      el.name = "Triangle";
      el.width_pt = 160.0;
      el.height_pt = 140.0;
      el.fill_rgb = fill_rgb.empty() ? "FEF3C7" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "D97706" : std::move(stroke_rgb);
      el.text_rgb = "78350F";
      if (text.empty()) text = "Triangle";
      break;
    case SlideShapeKind::Diamond:
      el.name = "Diamond";
      el.width_pt = 170.0;
      el.height_pt = 130.0;
      el.fill_rgb = fill_rgb.empty() ? "EDE9FE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "7C3AED" : std::move(stroke_rgb);
      el.text_rgb = "4C1D95";
      if (text.empty()) text = "Decision";
      break;
    case SlideShapeKind::Pentagon:
      el.name = "Pentagon";
      el.width_pt = 160.0;
      el.height_pt = 148.0;
      el.fill_rgb = fill_rgb.empty() ? "DBEAFE" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "2563EB" : std::move(stroke_rgb);
      el.text_rgb = "1E3A8A";
      if (text.empty()) text = "Stage";
      break;
    case SlideShapeKind::Hexagon:
      el.name = "Hexagon";
      el.width_pt = 176.0;
      el.height_pt = 140.0;
      el.fill_rgb = fill_rgb.empty() ? "CCFBF1" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "0D9488" : std::move(stroke_rgb);
      el.text_rgb = "134E4A";
      if (text.empty()) text = "Module";
      break;
    case SlideShapeKind::Star5:
      el.name = "Star";
      el.width_pt = 148.0;
      el.height_pt = 148.0;
      el.fill_rgb = fill_rgb.empty() ? "FDE68A" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "D97706" : std::move(stroke_rgb);
      el.text_rgb = "78350F";
      if (text.empty()) text = "Key";
      break;
    case SlideShapeKind::CalloutRect:
      el.name = "Callout";
      el.width_pt = 220.0;
      el.height_pt = 112.0;
      el.fill_rgb = fill_rgb.empty() ? "EFF6FF" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "2563EB" : std::move(stroke_rgb);
      el.text_rgb = "1E3A5F";
      if (text.empty()) text = "Callout Note";
      break;
    case SlideShapeKind::ArrowLeft:
      el.name = "Left Arrow";
      el.width_pt = 190.0;
      el.height_pt = 76.0;
      el.fill_rgb = fill_rgb.empty() ? "2B579A" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "1E3A5F" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "Back";
      break;
    case SlideShapeKind::ArrowUp:
      el.name = "Up Arrow";
      el.width_pt = 88.0;
      el.height_pt = 160.0;
      el.fill_rgb = fill_rgb.empty() ? "217346" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "14532D" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "Up";
      break;
    case SlideShapeKind::ArrowDown:
      el.name = "Down Arrow";
      el.width_pt = 88.0;
      el.height_pt = 160.0;
      el.fill_rgb = fill_rgb.empty() ? "D24726" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "9A3412" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = "Down";
      break;
    case SlideShapeKind::Cloud:
      el.name = "Cloud";
      el.width_pt = 210.0;
      el.height_pt = 128.0;
      el.fill_rgb = fill_rgb.empty() ? "F1F5F9" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "64748B" : std::move(stroke_rgb);
      el.text_rgb = "1E293B";
      if (text.empty()) text = "Cloud";
      break;
    case SlideShapeKind::Badge:
    default:
      el.name = DocumentText(strings::shape_badge, "Badge");
      el.width_pt = 160.0;
      el.height_pt = 44.0;
      el.fill_rgb = fill_rgb.empty() ? "D24726" : std::move(fill_rgb);
      el.stroke_rgb = stroke_rgb.empty() ? "B8391B" : std::move(stroke_rgb);
      el.text_rgb = "FFFFFF";
      if (text.empty()) text = DocumentText(strings::doc_milestone, "KEY MILESTONE");
      break;
  }
  el.align = ParagraphAlign::Center;
  el.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = std::move(text), .bold = true}}});
  sl.elements.push_back(std::move(el));
  impl_->selected_slide_element = sl.elements.size() - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

namespace internal {

const std::optional<SlideTextEdit>& ControllerAccess::SlideEdit(const OfficeController& ctrl) {
  (void)ctrl.impl_->ObserveUi();
  return ctrl.impl_->slide_edit;
}

void ControllerAccess::SetSlideEdit(const OfficeController& ctrl, std::optional<SlideTextEdit> edit) {
  auto& state = *ctrl.impl_;
  if (state.slide_edit == edit) return;
  state.typing_coalesce_active = false;
  state.slide_edit = std::move(edit);
  state.NotifyUiChanged();
}

static auto& EditParagraphs(auto& element, const SlideTextEdit& edit) {
  if (edit.cell) return element.table->rows[edit.cell->first].cells[edit.cell->second].paragraphs;
  return element.paragraphs;
}

const std::vector<OfficeParagraph>* ControllerAccess::SlideParagraphs(const OfficeController& ctrl) {
  const auto& edit = SlideEdit(ctrl);
  const auto* doc = ctrl.Document();
  const auto* deck = doc ? doc->AsPresentation() : nullptr;
  if (!edit || !deck || edit->slide >= deck->slides.size()) return nullptr;
  const auto& elements = deck->slides[edit->slide].elements;
  if (edit->element >= elements.size()) return nullptr;
  const auto& element = elements[edit->element];
  if (edit->cell) {
    const auto [r, c] = *edit->cell;
    if (!element.table || r >= element.table->rows.size()) return nullptr;
    const auto& cells = element.table->rows[r].cells;
    if (c >= cells.size() || cells[c].is_merged_continuation) return nullptr;
  }
  return &EditParagraphs(element, *edit);
}

bool ControllerAccess::ReplaceSlideText(const OfficeController& ctrl, TextRange range, std::string_view text,
                                        bool soft_break, bool typing, bool rich) {
  auto& state = *ctrl.impl_;
  if (!SlideParagraphs(ctrl) || range.start < 0 || range.start > range.end) return false;
  if (range.start == range.end && text.empty()) return true;
  auto& edit = *state.slide_edit;
  typing = typing && range.start == range.end && text.find_first_of("\r\n") == std::string_view::npos;
  if (typing && state.CanCoalesceTyping(edit.element, range.start)) state.DetachForCoalescedTyping();
  else state.PushUndoAndDetach(true);
  auto& slide = state.doc->AsPresentation()->slides[edit.slide];
  auto& element = slide.elements[edit.element];
  const auto style = soft_break ? ParagraphBreakStyle::SoftBreak : ParagraphBreakStyle::Inherit;
  std::span<const std::vector<OfficeRun>> runs;
  if (rich) runs = state.rich_clipboard_lines;
  ReplaceNestedRange(EditParagraphs(element, edit), style, range.start, range.end, text, edit.typing_style, runs);
  if (rich) edit.typing_style.reset();
  if (element.kind == SlideElementKind::Title) slide.title = element.PlainText();
  const auto caret = range.start + static_cast<TextOffset>(WordReplacementUtf16Length(text));
  edit.selection = {caret, caret};
  if (typing) state.MarkTyping(edit.element, caret);
  state.dirty = true;
  state.NotifyDocChanged();
  return true;
}

SlideTextStyle ControllerAccess::ActiveSlideStyle(const OfficeController& ctrl) {
  SlideTextStyle result;
  const auto* doc = ctrl.Document();
  const auto* deck = doc ? doc->AsPresentation() : nullptr;
  const auto slide = ctrl.Presentation().ActiveSlideIndex();
  const auto index = ctrl.Presentation().SelectedElementIndex();
  if (!index || !deck || slide >= deck->slides.size() || *index >= deck->slides[slide].elements.size()) return result;
  const auto& element = deck->slides[slide].elements[*index];
  result.align = element.align;
  const auto& edit = SlideEdit(ctrl);
  const auto* paragraphs = edit ? SlideParagraphs(ctrl) : &element.paragraphs;
  if (paragraphs && !paragraphs->empty()) {
    const auto [i, offset] = LocateParagraph(*paragraphs, edit ? edit->selection.Range().start : 0);
    const auto& paragraph = (*paragraphs)[i];
    if (edit && paragraph.align != ParagraphAlign::Default) result.align = paragraph.align;
    result.bullets = paragraph.list.has_value();
    const auto probe = edit && edit->selection.IsCollapsed() && offset ? offset - 1 : offset;
    result.run = SampleRunAtParagraphOffset(paragraph, probe);
  }
  if (edit && edit->typing_style) result.run = *edit->typing_style;
  if (result.run.color_rgb.empty()) result.run.color_rgb = element.text_rgb;
  if (!result.run.font_size_pt) result.run.font_size_pt = element.font_size_pt;
  return result;
}

bool ControllerAccess::FormatSlideText(const OfficeController& ctrl, SlideTextToggle toggle,
                                       const SlideElementStyle& style) {
  auto& state = *ctrl.impl_;
  if (!state.slide_edit) {
    const auto ppt = ctrl.Presentation();
    switch (toggle) {
      case SlideTextToggle::Bold: return ppt.ToggleSelectedElementBold();
      case SlideTextToggle::Italic: return ppt.ToggleSelectedElementItalic();
      case SlideTextToggle::Underline: return ppt.ToggleSelectedElementUnderline();
      case SlideTextToggle::Bullets: return ppt.ToggleSelectedElementBullets(false);
      case SlideTextToggle::None:
        const auto index = ppt.SelectedElementIndex();
        return index && ppt.StyleElement(*index, style);
    }
  }
  if (!SlideParagraphs(ctrl)) return false;
  const auto current = ActiveSlideStyle(ctrl);
  auto change = [&](OfficeRun& run) {
    if (toggle == SlideTextToggle::Bold) run.bold = !current.run.bold;
    if (toggle == SlideTextToggle::Italic) run.italic = !current.run.italic;
    if (toggle == SlideTextToggle::Underline) run.underline = !current.run.underline;
    if (style.text_rgb) run.color_rgb = *style.text_rgb;
    if (style.font_size_pt) run.font_size_pt = std::clamp(*style.font_size_pt, 1.0, 400.0);
  };
  auto edit = *state.slide_edit;
  const auto range = edit.selection.Range();
  const bool paragraph_style = style.align || toggle == SlideTextToggle::Bullets;
  if (!paragraph_style && edit.selection.IsCollapsed()) {
    edit.typing_style = current.run;
    edit.typing_style->text.clear();
    change(*edit.typing_style);
    SetSlideEdit(ctrl, std::move(edit));
    return true;
  }

  state.PushUndoAndDetach(true);
  auto& element = state.doc->AsPresentation()->slides[edit.slide].elements[edit.element];
  auto& paragraphs = EditParagraphs(element, edit);
  if (paragraphs.empty()) paragraphs.emplace_back();
  const auto [first, start] = LocateParagraph(paragraphs, range.start);
  const auto [last, end] = LocateParagraph(paragraphs, range.end);
  for (auto i = first; i <= last; ++i) {
    if (first != last && i == last && !end) break;
    auto& paragraph = paragraphs[i];
    if (style.align) paragraph.align = *style.align;
    if (toggle == SlideTextToggle::Bullets) {
      if (current.bullets) paragraph.list.reset();
      else paragraph.list = ListInfo{.marker = "\xE2\x80\xA2"};
    }
    if (!paragraph_style) {
      const auto from = i == first ? start : 0;
      const auto to = i == last ? end : Utf8ToUtf16Len(paragraph.PlainText());
      if (from < to) MutateRunRange(paragraph, from, to, true, change);
    }
  }
  state.dirty = true;
  state.NotifyDocChanged();
  return true;
}

} // namespace internal

bool PresentationController::EditElementText(std::size_t element_index, std::string text) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  impl_->PushUndoAndDetach();
  auto& sl = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  auto& el = sl.elements[element_index];
  if (el.kind == SlideElementKind::Diagram && el.smart_art.has_value()) {
    std::vector<SmartArtNode> next_nodes;
    std::size_t p = 0;
    std::size_t idx = 0;
    while (p <= text.size()) {
      const std::size_t nl = text.find('\n', p);
      std::string line = (nl == std::string::npos) ? text.substr(p) : text.substr(p, nl - p);
      if (!line.empty()) {
        std::string prev_fill = (idx < el.smart_art->nodes.size()) ? el.smart_art->nodes[idx].fill_rgb : std::string{};
        next_nodes.push_back(SmartArtNode{.text = std::move(line), .fill_rgb = std::move(prev_fill)});
        ++idx;
      }
      if (nl == std::string::npos) break;
      p = nl + 1;
    }
    if (!next_nodes.empty()) {
      el.smart_art->nodes = std::move(next_nodes);
      el.RebuildSmartArtChildren();
      impl_->dirty = true;
      impl_->NotifyDocChanged();
      return true;
    }
  }
  if (el.kind == SlideElementKind::Title) {
    sl.title = text;
  }
  ReplaceParagraphText(el.paragraphs, text);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::StyleElement(std::size_t element_index, const SlideElementStyle& style) const {
  const auto& [fill_rgb, stroke_rgb, text_rgb, font_size_pt, align] = style;
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  if (fill_rgb.has_value()) el.fill_rgb = std::move(*fill_rgb);
  if (stroke_rgb.has_value()) el.stroke_rgb = std::move(*stroke_rgb);
  if (text_rgb.has_value()) el.text_rgb = std::move(*text_rgb);
  if (font_size_pt.has_value()) el.font_size_pt = std::clamp(*font_size_pt, 8.0, 72.0);
  if (align.has_value()) el.align = *align;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::MoveSlideTo(std::size_t from_index, std::size_t to_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const std::size_t n = impl_->doc->AsPresentation()->slides.size();
  if (from_index >= n || to_index >= n || from_index == to_index) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->MoveSlide(from_index, to_index)) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->active_slide = to_index;
  impl_->selected_slide_element.reset();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetTransition(SlideTransitionEffect transition) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->slides[impl_->active_slide].transition = transition;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetActiveSlideBackground(std::string background_rgb) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->slides[impl_->active_slide].background_rgb = std::move(background_rgb);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetAspectRatio(bool widescreen_16_9) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  impl_->PushUndoAndDetach();
  auto& p = *impl_->doc->AsPresentation();
  p.slide_width_pt = widescreen_16_9 ? 960.0 : 720.0;
  p.slide_height_pt = 540.0;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SlideSorterMode() const { (void)impl_->ObserveUi(); return impl_->slide_sorter_mode; }

void PresentationController::SetSlideSorterMode(bool enabled) const {
  if (impl_->slide_sorter_mode != enabled) { impl_->slide_sorter_mode = enabled; impl_->NotifyUiChanged(); }
}

bool PresentationController::DeleteActiveSlide() const {
  if (!impl_->doc) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->DeleteSlide(impl_->active_slide)) { impl_->RollbackUndoDetach(); return false; }
  const std::size_t count = impl_->doc->AsPresentation()->slides.size();
  if (impl_->active_slide >= count) impl_->active_slide = count - 1;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::MoveActiveSlide(int delta) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto count = static_cast<int>(impl_->doc->AsPresentation()->slides.size());
  const int target = static_cast<int>(impl_->active_slide) + delta;
  if (target < 0 || target >= count) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->MoveSlide(impl_->active_slide, static_cast<std::size_t>(target))) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->active_slide = static_cast<std::size_t>(target);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::EditActiveSlideTitle(std::string title) const {
  if (!impl_->doc) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->SetSlideTitle(impl_->active_slide, std::move(title))) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::EditActiveSlideBody(std::string body_text) const {
  if (!impl_->doc) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->SetSlideBodyText(impl_->active_slide, std::move(body_text))) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::EditActiveSlideNotes(std::string notes_text) const {
  if (!impl_->doc) return false;
  impl_->PushUndoAndDetach();
  if (!impl_->doc->SetSlideNotes(impl_->active_slide, std::move(notes_text))) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::StepElementZ(std::size_t element_index, bool forward) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size()) return false;
  const std::size_t n = slides[impl_->active_slide].elements.size();
  if (element_index >= n) return false;
  const std::size_t target = forward ? (element_index + 1) : (element_index > 0 ? element_index - 1 : 0);
  if (target >= n || target == element_index) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  std::swap(els[element_index], els[target]);
  auto remap_swap = [&](std::optional<std::size_t>& ref) {
    if (!ref) return;
    if (*ref == element_index) ref = target;
    else if (*ref == target) ref = element_index;
  };
  for (auto& el : els) {
    remap_swap(el.connect_start_element);
    remap_swap(el.connect_end_element);
  }
  impl_->selected_slide_element = target;
  impl_->selected_slide_elements = {target};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::RotateSelectedElementsBy(double delta_deg) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size()) return false;
  std::vector<std::size_t> targets = impl_->selected_slide_elements;
  if (targets.empty() && impl_->selected_slide_element.has_value()) {
    targets.push_back(*impl_->selected_slide_element);
  }
  if (targets.empty()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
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
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::ToggleActiveSlideHidden() const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& s = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  s.hidden = !s.hidden;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetSelectedElementAppearance(const SlideElementAppearance& appearance) const {
  const auto& [opacity, has_shadow, dashed_stroke, gradient_end_rgb, gradient_angle_deg, borderless] = appearance;
  const std::vector<std::size_t> sel = SelectedElements();
  if (sel.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  for (std::size_t idx : sel) {
    if (idx >= els.size()) continue;
    auto& el = els[idx];
    if (opacity.has_value()) el.opacity = std::clamp(*opacity, 0.1, 1.0);
    if (has_shadow.has_value()) el.has_shadow = *has_shadow;
    if (dashed_stroke.has_value()) el.dashed_stroke = *dashed_stroke;
    if (gradient_end_rgb.has_value()) el.gradient_end_rgb = *gradient_end_rgb;
    if (gradient_angle_deg.has_value() && std::isfinite(*gradient_angle_deg)) {
      double deg = std::fmod(*gradient_angle_deg, 360.0);
      if (deg < 0.0) deg += 360.0;
      el.gradient_angle_deg = deg;
    }
    if (borderless.has_value()) el.borderless = *borderless;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetElementGradient(std::size_t element_index, std::string start_rgb,
                                                std::string end_rgb, double angle_deg) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  el.fill_rgb = std::move(start_rgb);
  el.gradient_end_rgb = std::move(end_rgb);
  if (std::isfinite(angle_deg)) {
    double deg = std::fmod(angle_deg, 360.0);
    if (deg < 0.0) deg += 360.0;
    el.gradient_angle_deg = deg;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> PresentationController::ConnectElements(std::size_t from_index, std::size_t to_index,
                                                                   std::uint8_t from_site, std::uint8_t to_site,
                                                                   std::string stroke_rgb) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return std::nullopt;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size()) return std::nullopt;
  const std::size_t count = slides[impl_->active_slide].elements.size();
  if (from_index >= count || to_index >= count || from_index == to_index) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& slide = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  SlideElement conn;
  conn.kind = SlideElementKind::Shape;
  conn.shape_kind = SlideShapeKind::Connector;
  conn.id = std::to_string(slide.elements.size() + 120);
  conn.name = DocumentText(strings::shape_connector, "Connector");
  conn.stroke_rgb = stroke_rgb.empty() ? "D24726" : std::move(stroke_rgb);
  conn.connect_start_element = from_index;
  conn.connect_start_site = static_cast<std::uint8_t>(from_site % 4);
  conn.connect_end_element = to_index;
  conn.connect_end_site = static_cast<std::uint8_t>(to_site % 4);
  slide.elements.push_back(std::move(conn));
  ReflowAttachedConnectors(slide);
  const std::size_t idx = slide.elements.size() - 1;
  impl_->selected_slide_element = idx;
  impl_->selected_slide_elements = {idx};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return idx;
}

namespace {

bool ToggleSelectedRunStyle(internal::ControllerImpl& impl, const std::vector<std::size_t>& selection,
                            bool OfficeRun::*style) {
  if (selection.empty()) return false;
  const auto& elements = impl.doc->AsPresentation()->slides[impl.active_slide].elements;
  bool any_run = false;
  bool all_on = true;
  for (auto index : selection) {
    for (const auto& paragraph : elements[index].paragraphs) {
      for (const auto& run : paragraph.runs) {
        any_run = true;
        if (!(run.*style)) all_on = false;
      }
    }
  }
  if (!any_run) return false;

  impl.PushUndoAndDetach();
  auto& editable = impl.doc->AsPresentation()->slides[impl.active_slide].elements;
  for (auto index : selection) {
    for (auto& paragraph : editable[index].paragraphs) {
      for (auto& run : paragraph.runs) run.*style = !all_on;
    }
  }
  impl.dirty = true;
  impl.NotifyDocChanged();
  return true;
}

} // namespace

bool PresentationController::ToggleSelectedElementBold() const {
  return ToggleSelectedRunStyle(*impl_, SelectedElements(), &OfficeRun::bold);
}

bool PresentationController::ToggleSelectedElementItalic() const {
  return ToggleSelectedRunStyle(*impl_, SelectedElements(), &OfficeRun::italic);
}

bool PresentationController::ToggleSelectedElementUnderline() const {
  return ToggleSelectedRunStyle(*impl_, SelectedElements(), &OfficeRun::underline);
}

bool PresentationController::ToggleSelectedElementBullets(bool ordered) const {
  const std::vector<std::size_t> sel = SelectedElements();
  if (sel.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  const auto& els_ro = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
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
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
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
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::GroupSelectedElements() const {
  const std::vector<std::size_t> sel = SelectedElements();
  if (sel.size() < 2 || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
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
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::UngroupSelectedElements() const {
  const std::vector<std::size_t> sel = SelectedElements();
  if (sel.empty() || !impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  const auto& els_ro = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  std::vector<std::string> gids;
  for (std::size_t idx : sel) {
    if (idx < els_ro.size() && !els_ro[idx].group_id.empty()) {
      if (std::find(gids.begin(), gids.end(), els_ro[idx].group_id) == gids.end()) {
        gids.push_back(els_ro[idx].group_id);
      }
    }
  }
  if (gids.empty()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  for (auto& el : els) {
    if (std::find(gids.begin(), gids.end(), el.group_id) != gids.end()) {
      el.group_id.clear();
    }
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::ShowSlideGrid() const {
  (void)impl_->ObserveUi();
  return impl_->show_slide_grid;
}

void PresentationController::SetShowSlideGrid(bool show) const {
  if (impl_->show_slide_grid != show) {
    impl_->show_slide_grid = show;
    impl_->NotifyUiChanged();
  }
}

bool PresentationController::SlideMasterEditMode() const {
  (void)impl_->ObserveUi();
  return impl_->slide_master_edit_mode;
}

void PresentationController::SetSlideMasterEditMode(bool enabled) const {
  if (impl_->slide_master_edit_mode == enabled) return;
  impl_->slide_master_edit_mode = enabled;
  impl_->NotifyUiChanged();
}

std::optional<std::size_t> PresentationController::AddMasterElement(SlideElement element) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->master.elements;
  if (element.id.empty()) element.id = "master_" + std::to_string(els.size() + 1);
  els.push_back(std::move(element));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return els.size() - 1;
}

bool PresentationController::UpdateMasterElement(std::size_t master_element_index, SlideElement element) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (master_element_index >= impl_->doc->AsPresentation()->master.elements.size()) return false;
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->master.elements[master_element_index] = std::move(element);
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::DeleteMasterElement(std::size_t master_element_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (master_element_index >= impl_->doc->AsPresentation()->master.elements.size()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->master.elements;
  els.erase(els.begin() + static_cast<std::ptrdiff_t>(master_element_index));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetSelectedElementMotionPath(double dx_pt, double dy_pt) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& pres0 = *impl_->doc->AsPresentation();
  if (impl_->active_slide >= pres0.slides.size()) return false;
  std::vector<std::size_t> targets = impl_->selected_slide_elements;
  if (targets.empty() && impl_->selected_slide_element.has_value()) {
    targets.push_back(*impl_->selected_slide_element);
  }
  if (targets.empty()) return false;
  impl_->PushUndoAndDetach();
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  bool any = false;
  for (std::size_t idx : targets) {
    if (idx < els.size()) {
      els[idx].entrance_animation = EntranceAnimation::MotionPath;
      els[idx].motion_dx_pt = std::clamp(dx_pt, -960.0, 960.0);
      els[idx].motion_dy_pt = std::clamp(dy_pt, -540.0, 540.0);
      any = true;
    }
  }
  if (!any) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddAudio(OfficeAudio audio, Bytes encoded_bytes) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return false;
  if (audio.title.empty()) audio.title = "Audio Clip";
  impl_->PushUndoAndDetach();
  if (!encoded_bytes.empty()) {
    auto& media = impl_->doc->Media();
    const std::string id = "audio_" + std::to_string(media.size() + 1);
    std::string ext = ".mp3";
    if (audio.mime_type.find("wav") != std::string::npos) ext = ".wav";
    else if (audio.mime_type.find("ogg") != std::string::npos) ext = ".ogg";
    else if (audio.mime_type.find("mp4") != std::string::npos || audio.mime_type.find("m4a") != std::string::npos) ext = ".m4a";
    MediaAsset asset;
    asset.id = id;
    asset.part_path = "ppt/media/" + id + ext;
    asset.content_type = audio.mime_type.empty() ? "audio/mpeg" : audio.mime_type;
    asset.bytes = std::move(encoded_bytes);
    media.push_back(std::move(asset));
    audio.media_id = id;
  }
  auto& els = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements;
  SlideElement el;
  el.kind = SlideElementKind::Audio;
  el.name = audio.title;
  el.x_pt = 60.0;
  el.y_pt = 420.0;
  el.width_pt = 220.0;
  el.height_pt = 48.0;
  el.fill_rgb = "EEF2FF";
  el.stroke_rgb = "4F46E5";
  el.audio = std::move(audio);
  els.push_back(std::move(el));
  impl_->selected_slide_element = els.size() - 1;
  impl_->selected_slide_elements = {els.size() - 1};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::IsAnimationPreviewPlaying() const {
  (void)impl_->ObserveUi();
  return impl_->anim_preview_playing;
}

double PresentationController::AnimationPreviewElapsedMs() const {
  (void)impl_->ObserveUi();
  return impl_->anim_preview_elapsed_ms;
}

double PresentationController::AnimationTimelineTotalMs() const {
  (void)impl_->ObserveDoc();
  (void)impl_->ObserveUi();
  if (!impl_->doc || !impl_->doc->AsPresentation()) return 0.0;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size()) return 0.0;
  const Slide& sl = slides[impl_->active_slide];
  std::vector<std::size_t> animated;
  for (std::size_t i = 0; i < sl.elements.size(); ++i) {
    if (sl.elements[i].entrance_animation != EntranceAnimation::None) animated.push_back(i);
  }
  if (animated.empty()) return 0.0;
  std::stable_sort(animated.begin(), animated.end(), [&](std::size_t a, std::size_t b) {
    const std::uint32_t oa = sl.elements[a].animation_order ? sl.elements[a].animation_order : 1000000u + static_cast<std::uint32_t>(a);
    const std::uint32_t ob = sl.elements[b].animation_order ? sl.elements[b].animation_order : 1000000u + static_cast<std::uint32_t>(b);
    return oa < ob;
  });
  constexpr double kStepGapMs = 250.0;
  std::vector<double> step_totals;
  double prev_start = 0.0;
  double prev_end = 0.0;
  for (std::size_t idx : animated) {
    const auto& el = sl.elements[idx];
    const double dur = static_cast<double>(std::clamp<std::uint32_t>(el.animation_duration_ms, 100, 10000));
    const double delay = static_cast<double>(std::clamp<std::uint32_t>(el.animation_delay_ms, 0, 10000));
    double start_ms = 0.0;
    if (step_totals.empty() || el.animation_trigger == AnimationTrigger::OnClick) {
      step_totals.push_back(0.0);
      start_ms = delay;
      prev_start = start_ms;
      prev_end = start_ms + dur;
    } else if (el.animation_trigger == AnimationTrigger::WithPrevious) {
      start_ms = prev_start + delay;
      prev_end = std::max(prev_end, start_ms + dur);
    } else {
      start_ms = prev_end + delay;
      prev_start = start_ms;
      prev_end = start_ms + dur;
    }
    step_totals.back() = std::max(step_totals.back(), start_ms + dur);
  }
  double total = 0.0;
  for (std::size_t i = 0; i < step_totals.size(); ++i) {
    if (i > 0) total += kStepGapMs;
    total += step_totals[i];
  }
  return total;
}

bool PresentationController::StartAnimationPreview() const {
  if (AnimationTimelineTotalMs() <= 0.0) return false;
  impl_->anim_preview_playing = true;
  impl_->anim_preview_elapsed_ms = 0.0;
  impl_->NotifyUiChanged();
  return true;
}

void PresentationController::StopAnimationPreview() const {
  if (!impl_->anim_preview_playing && impl_->anim_preview_elapsed_ms == 0.0) return;
  impl_->anim_preview_playing = false;
  impl_->anim_preview_elapsed_ms = 0.0;
  impl_->NotifyUiChanged();
}

bool PresentationController::StepAnimationPreview(double delta_ms) const {
  if (!impl_->anim_preview_playing) return false;
  const double total = AnimationTimelineTotalMs();
  if (total <= 0.0) {
    impl_->anim_preview_playing = false;
    impl_->anim_preview_elapsed_ms = 0.0;
    impl_->NotifyUiChanged();
    return false;
  }
  const double safe_dt = (std::isfinite(delta_ms) && delta_ms > 0.0) ? delta_ms : 0.0;
  impl_->anim_preview_elapsed_ms += safe_dt;
  if (impl_->anim_preview_elapsed_ms >= total) {
    impl_->anim_preview_playing = false;
    impl_->anim_preview_elapsed_ms = 0.0;
    impl_->NotifyUiChanged();
    return false;
  }
  impl_->NotifyUiChanged();
  return true;
}

bool PresentationController::SeekAnimationPreview(double elapsed_ms) const {
  const double total = AnimationTimelineTotalMs();
  if (total <= 0.0) return false;
  impl_->anim_preview_playing = true;
  impl_->anim_preview_elapsed_ms = std::clamp(std::isfinite(elapsed_ms) ? elapsed_ms : 0.0, 0.0, total);
  impl_->NotifyUiChanged();
  return true;
}

bool PresentationController::ResetSlidePlaceholdersToMaster() const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  auto& pres = *impl_->doc->AsPresentation();
  if (impl_->active_slide >= pres.slides.size()) return false;
  impl_->PushUndoAndDetach();
  auto& wpres = *impl_->doc->AsPresentation();
  auto& sl = wpres.slides[impl_->active_slide];
  const auto& master = wpres.master;
  bool changed = false;
  if (!sl.background_rgb.empty()) {
    sl.background_rgb.clear();
    changed = true;
  }
  for (auto& el : sl.elements) {
    const bool is_ph = (el.kind == SlideElementKind::Title || el.kind == SlideElementKind::Subtitle ||
                        el.kind == SlideElementKind::Body || !el.placeholder_type.empty());
    if (!is_ph) continue;
    const std::string role = !el.placeholder_type.empty()
                                 ? el.placeholder_type
                                 : (el.kind == SlideElementKind::Title ? "title" : "body");
    if (const SlideElement* mph = master.FindPlaceholder(role)) {
      if (mph->width_pt > 1.0 && mph->height_pt > 1.0) {
        el.x_pt = mph->x_pt;
        el.y_pt = mph->y_pt;
        el.width_pt = mph->width_pt;
        el.height_pt = mph->height_pt;
      }
    }
    el.font_size_pt.reset();
    el.text_rgb.clear();
    for (auto& p : el.paragraphs) {
      for (auto& r : p.runs) {
        r.font_size_pt.reset();
        r.color_rgb.clear();
        if (!master.font_family.empty()) r.font_family = master.font_family;
        else r.font_family.clear();
      }
    }
    changed = true;
  }
  if (!changed) {
    impl_->RollbackUndoDetach();
    return false;
  }
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> PresentationController::UpsertMasterLayout(SlideLayoutTemplate layout_tpl) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return std::nullopt;
  if (layout_tpl.name.empty()) layout_tpl.name = "Custom Layout";
  impl_->PushUndoAndDetach();
  auto& layouts = impl_->doc->AsPresentation()->master.layouts;
  for (std::size_t i = 0; i < layouts.size(); ++i) {
    if (layouts[i].name == layout_tpl.name) {
      layouts[i] = std::move(layout_tpl);
      impl_->dirty = true;
      impl_->NotifyDocChanged();
      return i;
    }
  }
  layouts.push_back(std::move(layout_tpl));
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return layouts.size() - 1;
}

bool PresentationController::ApplyMasterLayoutToActiveSlide(std::size_t layout_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& pres_ro = *impl_->doc->AsPresentation();
  if (impl_->active_slide >= pres_ro.slides.size() || layout_index >= pres_ro.master.layouts.size()) return false;
  const SlideLayoutTemplate tpl = pres_ro.master.layouts[layout_index];
  (void)SetLayout(tpl.kind);
  impl_->PushUndoAndDetach();
  auto& slide = impl_->doc->AsPresentation()->slides[impl_->active_slide];
  slide.layout_name = tpl.name;
  slide.layout_part = "ppt/slideLayouts/slideLayout" + std::to_string(layout_index + 1) + ".xml";
  if (!tpl.background_rgb.empty()) {
    slide.inherited_background_rgb = tpl.background_rgb;
  }
  slide.inherited_elements = tpl.elements;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

std::optional<std::size_t> PresentationController::AddSmartArt(SmartArtLayout layout,
                                                               std::vector<std::string> items) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return std::nullopt;
  if (impl_->active_slide >= impl_->doc->AsPresentation()->slides.size()) return std::nullopt;
  impl_->PushUndoAndDetach();
  auto& pres = *impl_->doc->AsPresentation();
  auto& els = pres.slides[impl_->active_slide].elements;
  SlideElement el;
  el.kind = SlideElementKind::Diagram;
  el.name = "SmartArt " + std::to_string(els.size() + 1);
  el.x_pt = 90.0;
  el.y_pt = 150.0;
  el.width_pt = std::max(360.0, pres.slide_width_pt - 180.0);
  el.height_pt = 240.0;
  SmartArtDiagram sa;
  sa.layout = layout;
  if (items.empty()) {
    items = {"Plan", "Build", "Launch"};
  }
  for (std::string& item : items) {
    sa.nodes.push_back(SmartArtNode{.text = std::move(item)});
  }
  el.smart_art = std::move(sa);
  el.RebuildSmartArtChildren();
  els.push_back(std::move(el));
  const std::size_t idx = els.size() - 1;
  impl_->selected_slide_element = idx;
  impl_->selected_slide_elements = {idx};
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return idx;
}

bool PresentationController::SetSmartArtLayout(std::size_t element_index, SmartArtLayout layout) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  if (!slides[impl_->active_slide].elements[element_index].smart_art.has_value()) return false;
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  el.smart_art->layout = layout;
  el.RebuildSmartArtChildren();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::AddSmartArtNode(std::size_t element_index, std::string text, std::string fill_rgb) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  if (!slides[impl_->active_slide].elements[element_index].smart_art.has_value()) return false;
  if (text.empty()) text = "Step";
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  el.smart_art->nodes.push_back(SmartArtNode{.text = std::move(text), .fill_rgb = std::move(fill_rgb)});
  el.RebuildSmartArtChildren();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::EditSmartArtNode(std::size_t element_index, std::size_t node_index, std::string text,
                                              std::optional<std::string> fill_rgb) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  const auto& cur = slides[impl_->active_slide].elements[element_index];
  if (!cur.smart_art.has_value() || node_index >= cur.smart_art->nodes.size()) return false;
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  el.smart_art->nodes[node_index].text = std::move(text);
  if (fill_rgb.has_value()) el.smart_art->nodes[node_index].fill_rgb = std::move(*fill_rgb);
  el.RebuildSmartArtChildren();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::RemoveSmartArtNode(std::size_t element_index, std::size_t node_index) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  const auto& cur = slides[impl_->active_slide].elements[element_index];
  if (!cur.smart_art.has_value() || cur.smart_art->nodes.size() <= 1 || node_index >= cur.smart_art->nodes.size()) {
    return false;
  }
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  el.smart_art->nodes.erase(el.smart_art->nodes.begin() + static_cast<std::ptrdiff_t>(node_index));
  el.RebuildSmartArtChildren();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::MoveSmartArtNode(std::size_t element_index, std::size_t node_index, int delta) const {
  if (!impl_->doc || !impl_->doc->AsPresentation() || delta == 0) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  const auto& cur = slides[impl_->active_slide].elements[element_index];
  if (!cur.smart_art.has_value() || node_index >= cur.smart_art->nodes.size()) return false;
  const std::ptrdiff_t target = static_cast<std::ptrdiff_t>(node_index) + (delta < 0 ? -1 : 1);
  if (target < 0 || static_cast<std::size_t>(target) >= cur.smart_art->nodes.size()) return false;
  impl_->PushUndoAndDetach();
  auto& el = impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index];
  std::swap(el.smart_art->nodes[node_index], el.smart_art->nodes[static_cast<std::size_t>(target)]);
  el.RebuildSmartArtChildren();
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

bool PresentationController::SetElementCrop(std::size_t element_index, SlidePictureCrop crop) const {
  if (!impl_->doc || !impl_->doc->AsPresentation()) return false;
  const auto& slides = impl_->doc->AsPresentation()->slides;
  if (impl_->active_slide >= slides.size() || element_index >= slides[impl_->active_slide].elements.size()) return false;
  if (slides[impl_->active_slide].elements[element_index].kind != SlideElementKind::Picture) return false;
  crop.left = std::clamp(crop.left, 0.0, 0.90);
  crop.right = std::clamp(crop.right, 0.0, 0.90);
  crop.top = std::clamp(crop.top, 0.0, 0.90);
  crop.bottom = std::clamp(crop.bottom, 0.0, 0.90);
  if (crop.left + crop.right > 0.90) {
    const double s = 0.90 / (crop.left + crop.right);
    crop.left *= s;
    crop.right *= s;
  }
  if (crop.top + crop.bottom > 0.90) {
    const double s = 0.90 / (crop.top + crop.bottom);
    crop.top *= s;
    crop.bottom *= s;
  }
  impl_->PushUndoAndDetach();
  impl_->doc->AsPresentation()->slides[impl_->active_slide].elements[element_index].crop = crop;
  impl_->dirty = true;
  impl_->NotifyDocChanged();
  return true;
}

} // namespace huxerui::office
