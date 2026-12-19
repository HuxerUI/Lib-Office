#include "internal/text_format_actions.h"

#include <algorithm>

namespace huxerui::office::internal {

OfficeRun TextFormatActions::ActiveRun() const {
  if (ctrl.Format() == DocumentFormat::Docx) return ctrl.Word().ActiveRunStyle();
  if (ctrl.Format() == DocumentFormat::Pptx) return ControllerAccess::ActiveSlideStyle(ctrl).run;
  OfficeRun run;
  const auto* doc = ctrl.Document();
  const auto* workbook = doc ? doc->AsWorkbook() : nullptr;
  if (!workbook) return run;
  const auto index = ctrl.Spreadsheet().ActiveSheetIndex();
  if (index >= workbook->sheets.size()) return run;
  const auto sel = ctrl.Spreadsheet().ActiveCellSelection();
  if (const auto* cell = workbook->sheets[index].CellAt(sel.anchor_row, sel.anchor_col)) {
    run.bold = cell->bold;
    run.italic = cell->italic;
    run.underline = cell->underline;
    run.font_family = cell->font_family;
    run.font_size_pt = cell->font_size_pt;
    run.color_rgb = cell->text_rgb;
  }
  if (const auto* edit = ControllerAccess::CellEdit(ctrl); edit && edit->CanFormat()) {
    const auto style = edit->ActiveStyle();
    run.bold = style.bold;
    run.italic = style.italic;
    run.underline = style.underline;
    if (!style.font_family.empty()) run.font_family = style.font_family;
    if (style.font_size_pt) run.font_size_pt = style.font_size_pt;
    if (!style.color_rgb.empty()) run.color_rgb = style.color_rgb;
  }
  return run;
}

bool TextFormatActions::CanFormat() const {
  const auto* draft = ControllerAccess::CellEdit(ctrl);
  return !draft || draft->CanFormat();
}

void TextFormatActions::Toggle(TextToggle toggle) const {
  if (!CanFormat()) return;
  const DocumentFormat fmt = ctrl.Format();
  if (fmt == DocumentFormat::Docx) {
    if (toggle == TextToggle::Bold) ctrl.Word().ToggleBold();
    else if (toggle == TextToggle::Italic) ctrl.Word().ToggleItalic();
    else if (toggle == TextToggle::Underline) ctrl.Word().ToggleUnderline();
    else if (toggle == TextToggle::Strike) ctrl.Word().ToggleStrike();
  } else if (fmt == DocumentFormat::Xlsx) {
    if (toggle == TextToggle::Bold) ctrl.Spreadsheet().ToggleActiveCellBold();
    else if (toggle == TextToggle::Italic) ctrl.Spreadsheet().ToggleActiveCellItalic();
    else if (toggle == TextToggle::Underline) ctrl.Spreadsheet().ToggleActiveCellUnderline();
  } else if (fmt == DocumentFormat::Pptx) {
    if (toggle == TextToggle::Bold) ControllerAccess::FormatSlideText(ctrl, SlideTextToggle::Bold);
    else if (toggle == TextToggle::Italic) ControllerAccess::FormatSlideText(ctrl, SlideTextToggle::Italic);
    else if (toggle == TextToggle::Underline) ControllerAccess::FormatSlideText(ctrl, SlideTextToggle::Underline);
  }
}

void TextFormatActions::AdjustFontSize(double delta) const {
  if (ctrl.Format() == DocumentFormat::Docx) {
    ctrl.Word().AdjustFontSize(delta);
    return;
  }
  const bool slide = ctrl.Format() == DocumentFormat::Pptx;
  const auto current = ActiveRun().font_size_pt.value_or(slide ? 18.0 : 11.0);
  SetFontSize(std::clamp(current + delta, slide ? 10.0 : 8.0, slide ? 96.0 : 72.0));
}

void TextFormatActions::SetFontSize(double pt) const {
  if (!CanFormat()) return;
  if (ctrl.Format() == DocumentFormat::Docx) ctrl.Word().SetFontSize(pt);
  else if (ctrl.Format() == DocumentFormat::Xlsx) ctrl.Spreadsheet().SetActiveCellFontSize(pt);
  else if (ctrl.Format() == DocumentFormat::Pptx) {
    ControllerAccess::FormatSlideText(ctrl, SlideTextToggle::None, {.font_size_pt = pt});
  }
}

void TextFormatActions::SetFontFamily(std::string family) const {
  if (!CanFormat()) return;
  if (ctrl.Format() == DocumentFormat::Docx) ctrl.Word().SetFontFamily(std::move(family));
  else if (ctrl.Format() == DocumentFormat::Xlsx) ctrl.Spreadsheet().SetActiveCellFontFamily(std::move(family));
}

void TextFormatActions::SetColor(std::string rgb) const {
  if (!CanFormat()) return;
  const DocumentFormat fmt = ctrl.Format();
  if (fmt == DocumentFormat::Docx) {
    ctrl.Word().SetColor(std::move(rgb));
  } else if (fmt == DocumentFormat::Xlsx) {
    ctrl.Spreadsheet().SetActiveCellTextColor(std::move(rgb));
  } else if (fmt == DocumentFormat::Pptx) {
    ControllerAccess::FormatSlideText(ctrl, SlideTextToggle::None, {.text_rgb = std::move(rgb)});
  }
}

void TextFormatActions::SetAlign(ParagraphAlign align) const {
  const DocumentFormat fmt = ctrl.Format();
  if (fmt == DocumentFormat::Docx) {
    ctrl.Word().SetAlign(align);
  } else if (fmt == DocumentFormat::Xlsx) {
    ctrl.Spreadsheet().SetActiveCellAlign(align);
  } else if (fmt == DocumentFormat::Pptx) {
    ControllerAccess::FormatSlideText(ctrl, SlideTextToggle::None, {.align = align});
  }
}

} // namespace huxerui::office::internal
