#include "internal/view_mobile.h"

#include "internal/controller_access.h"
#include "internal/document_text.h"
#include "internal/view_chrome.h"
#include "internal/view_surfaces.h"

#include <huxerui/animation.h>
#include <huxerui/app.h>
#include <huxerui/clipboard.h>
#include <huxerui/color.h>
#include <huxerui/gesture.h>
#include <huxerui/huxerui.h>
#include <huxerui/indication.h>
#include <huxerui/presentation.h>
#include <huxerui/resource.h>
#include <huxerui/scroll.h>
#include <huxerui/task.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/window.h>

#include <algorithm>
#include <array>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <functional>
#include <string>
#include <utility>
#include <vector>

namespace huxerui::office::internal {

using namespace huxerui;
namespace strings = huxerui_office::strings;
#define Tr(k) UseString(k)

namespace {

struct ActiveTextStyleState {
  bool bold = false;
  bool italic = false;
  bool underline = false;
  bool strikethrough = false;
  double font_size_pt = 11.0;
};

Indication TouchRipple(const OfficePalette& pal, bool accented = false) {
  const Color tint = accented ? Color::Rgb(255, 255, 255, 0.22F)
                              : Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.14F};
  return Indication{
      .hover = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.05F}},
      .press = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.10F}},
      .ripple = RippleEffect{.color = tint},
  };
}

ThemeDefinition MakeSheetTheme(const OfficePalette& pal) {
  BottomSheetStyle style = BottomSheetStyle::Default();
  style.scrim = Color::Rgb(15, 23, 42, 0.44F);
  style.background = pal.surface;
  style.corner_radii = CornerRadii::Top(18.0F);
  style.drag_handle = pal.border_strong;
  style.drag_handle_size = Size{40.0F, 4.0F};
  style.drag_handle_padding = EdgeInsets{.top = 10.0F, .bottom = 4.0F};
  style.maximum_width = 560.0F;
  style.enter = TweenSpec{.duration = 0.24, .easing = Easing::EaseOut};
  style.exit = TweenSpec{.duration = 0.18, .easing = Easing::EaseIn};
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

ActiveTextStyleState ReadActiveTextStyle(const OfficeController& ctrl) {
  ActiveTextStyleState st;
  const DocumentFormat fmt = ctrl.Format();
  if (fmt == DocumentFormat::Docx) {
    const OfficeRun run = ctrl.Word().ActiveRunStyle();
    st.bold = run.bold;
    st.italic = run.italic;
    st.underline = run.underline;
    st.strikethrough = run.strikethrough;
    st.font_size_pt = run.font_size_pt.value_or(11.0);
  } else if (fmt == DocumentFormat::Xlsx) {
    const OfficeDocument* doc = ctrl.Document();
    const Workbook* wb = doc ? doc->AsWorkbook() : nullptr;
    const std::size_t si = ctrl.Spreadsheet().ActiveSheetIndex();
    const CellSelection sel = ctrl.Spreadsheet().ActiveCellSelection();
    if (wb && si < wb->sheets.size()) {
      if (const OfficeCell* c = wb->sheets[si].CellAt(sel.anchor_row, sel.anchor_col)) {
        st.bold = c->bold;
        st.italic = c->italic;
        st.underline = c->underline;
        st.font_size_pt = c->font_size_pt.value_or(11.0);
      }
    }
  } else if (fmt == DocumentFormat::Pptx) {
    st.font_size_pt = 18.0;
    const OfficeDocument* doc = ctrl.Document();
    const Presentation* pres = doc ? doc->AsPresentation() : nullptr;
    const std::size_t sli = ctrl.Presentation().ActiveSlideIndex();
    const auto el_idx = ctrl.Presentation().SelectedElementIndex();
    if (pres && sli < pres->slides.size() && el_idx.has_value() && *el_idx < pres->slides[sli].elements.size()) {
      const SlideElement& el = pres->slides[sli].elements[*el_idx];
      if (el.font_size_pt.has_value()) st.font_size_pt = *el.font_size_pt;
      if (!el.paragraphs.empty() && !el.paragraphs[0].runs.empty()) {
        const OfficeRun& r = el.paragraphs[0].runs[0];
        st.bold = r.bold;
        st.italic = r.italic;
        st.underline = r.underline;
        if (!el.font_size_pt.has_value() && r.font_size_pt.has_value()) {
          st.font_size_pt = *r.font_size_pt;
        }
      }
    }
  }
  return st;
}

void ApplyTextFormatToggle(const OfficeController& ctrl, int kind) {
  const DocumentFormat fmt = ctrl.Format();
  if (fmt == DocumentFormat::Docx) {
    if (kind == 0) ctrl.Word().ToggleBold();
    else if (kind == 1) ctrl.Word().ToggleItalic();
    else if (kind == 2) ctrl.Word().ToggleUnderline();
    else if (kind == 3) ctrl.Word().ToggleStrike();
  } else if (fmt == DocumentFormat::Xlsx) {
    if (kind == 0) ctrl.Spreadsheet().ToggleActiveCellBold();
    else if (kind == 1) ctrl.Spreadsheet().ToggleActiveCellItalic();
    else if (kind == 2) ctrl.Spreadsheet().ToggleActiveCellUnderline();
  } else if (fmt == DocumentFormat::Pptx) {
    if (kind == 0) ctrl.Presentation().ToggleSelectedElementBold();
    else if (kind == 1) ctrl.Presentation().ToggleSelectedElementItalic();
    else if (kind == 2) ctrl.Presentation().ToggleSelectedElementUnderline();
  }
}

void ApplyFontSizeDelta(const OfficeController& ctrl, double delta) {
  const DocumentFormat fmt = ctrl.Format();
  const double cur = ReadActiveTextStyle(ctrl).font_size_pt;
  if (fmt == DocumentFormat::Docx) {
    ctrl.Word().AdjustFontSize(delta);
  } else if (fmt == DocumentFormat::Xlsx) {
    ctrl.Spreadsheet().SetActiveCellFontSize(std::clamp(cur + delta, 8.0, 72.0));
  } else if (fmt == DocumentFormat::Pptx) {
    if (const auto el = ctrl.Presentation().SelectedElementIndex()) {
      ctrl.Presentation().StyleElement(*el, SlideElementStyle{.font_size_pt = std::clamp(cur + delta, 10.0, 96.0)});
    }
  }
}

void ApplyTextColorHex(const OfficeController& ctrl, std::string rgb) {
  const DocumentFormat fmt = ctrl.Format();
  if (fmt == DocumentFormat::Docx) {
    ctrl.Word().SetColor(std::move(rgb));
  } else if (fmt == DocumentFormat::Xlsx) {
    ctrl.Spreadsheet().SetActiveCellTextColor(std::move(rgb));
  } else if (fmt == DocumentFormat::Pptx) {
    if (const auto el = ctrl.Presentation().SelectedElementIndex()) {
      ctrl.Presentation().StyleElement(*el, SlideElementStyle{.text_rgb = std::move(rgb)});
    }
  }
}

void ApplyAlign(const OfficeController& ctrl, ParagraphAlign align) {
  const DocumentFormat fmt = ctrl.Format();
  if (fmt == DocumentFormat::Docx) {
    ctrl.Word().SetAlign(align);
  } else if (fmt == DocumentFormat::Xlsx) {
    ctrl.Spreadsheet().SetActiveCellAlign(align);
  } else if (fmt == DocumentFormat::Pptx) {
    if (const auto el = ctrl.Presentation().SelectedElementIndex()) {
      ctrl.Presentation().StyleElement(*el, SlideElementStyle{.align = align});
    }
  }
}

View SheetContentContainer(const BottomSheetContext& sheet, std::string title, std::string done_label,
                           View body, const OfficePalette& pal) {
  return Column {
    Row {
      Text(std::move(title))
          .Style(TextStyle{Font::System(15.0F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Grow()),
      Row {
        Text(std::move(done_label))
            .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
      }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)),
             Background(pal.accent_soft),
             CornerRadius(10.0F),
             TouchRipple(pal),
             PointerCursor(PointerCursorKind::Hand))
          .OnClick([sheet] { sheet.Dismiss(); }),
    }.With(CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    std::move(body),
  }.With(
      Spacing(10.0F),
      Padding(EdgeInsets{.top = 6.0F, .right = 16.0F, .bottom = 18.0F, .left = 16.0F}),
      SafeAreaPadding{.top = false, .right = false, .bottom = true, .left = false},
      CrossAlign(CrossAxisAlignment::Stretch));
}

View TouchActionTile(std::string label, IconKind icon, const OfficePalette& pal,
                     std::function<void()> on_tap, bool active = false) {
  return Row {
    OfficeIcon(icon, active ? pal.accent_ink : pal.accent, 16.0F),
    Text(std::move(label))
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(12.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Medium),
                         active ? pal.accent_ink : pal.ink})
        .With(Grow()),
  }.With(
      Grow(),
      Frame{.height = 44.0F},
      Spacing(8.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      Background(active ? pal.accent_soft : pal.surface_alt),
      Border(active ? pal.accent_border : pal.hairline, 1.0F),
      CornerRadius(12.0F),
      CrossAlign(CrossAxisAlignment::Center),
      TouchRipple(pal),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_tap));
}

View TouchListRow(std::string label, IconKind icon, const OfficePalette& pal,
                  std::function<void()> on_tap, bool checked = false) {
  Views items;
  items.Add(OfficeIcon(icon, checked ? pal.accent : pal.ink_secondary, 16.0F));
  items.Add(Text(std::move(label))
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{Font::System(13.0F).WithWeight(checked ? FontWeight::SemiBold : FontWeight::Regular),
                                 checked ? pal.accent_ink : pal.ink})
                .With(Grow()));
  if (checked) {
    items.Add(OfficeIcon(IconKind::Check, pal.accent, 14.0F));
  }
  return Row { std::move(items) }.With(
      Frame{.height = 44.0F},
      Spacing(10.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      Background(checked ? pal.accent_soft : Color::Transparent()),
      CornerRadius(10.0F),
      CrossAlign(CrossAxisAlignment::Center),
      TouchRipple(pal),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_tap));
}

[[huxerui::composable]]
View FormatBottomSheetBody(BottomSheetContext sheet, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  const ActiveTextStyleState style_st = ReadActiveTextStyle(controller);

  Views body;
  body.Add(
      Row {
        TouchActionTile("B", IconKind::Brush, pal, [controller] { ApplyTextFormatToggle(controller, 0); }, style_st.bold),
        TouchActionTile("I", IconKind::Brush, pal, [controller] { ApplyTextFormatToggle(controller, 1); }, style_st.italic),
        TouchActionTile("U", IconKind::Brush, pal, [controller] { ApplyTextFormatToggle(controller, 2); }, style_st.underline),
      }.With(Spacing(8.0F)));

  body.Add(
      Row {
        Text(Tr(strings::mob_font_size))
            .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Medium), pal.ink})
            .With(Grow()),
        MiniToggle("-", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { ApplyFontSizeDelta(controller, -1.0); }, 38.0F),
        Text(std::to_string(static_cast<int>(std::round(style_st.font_size_pt))) + " pt")
            .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink})
            .With(Padding(EdgeInsets::Symmetric(10.0F, 0.0F))),
        MiniToggle("+", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [controller] { ApplyFontSizeDelta(controller, 1.0); }, 38.0F),
      }.With(CrossAlign(CrossAxisAlignment::Center),
             Padding(EdgeInsets::Symmetric(12.0F, 8.0F)),
             Background(pal.surface_alt),
             CornerRadius(12.0F)));

  body.Add(
      Row {
        TouchActionTile("L", IconKind::AlignLeft, pal, [controller] { ApplyAlign(controller, ParagraphAlign::Left); }),
        TouchActionTile("C", IconKind::AlignCenter, pal, [controller] { ApplyAlign(controller, ParagraphAlign::Center); }),
        TouchActionTile("R", IconKind::AlignRight, pal, [controller] { ApplyAlign(controller, ParagraphAlign::Right); }),
      }.With(Spacing(8.0F)));

  static constexpr std::array<std::pair<const char*, Color>, 6> kSwatches = {{
      {"111827", Color::Rgb(17, 24, 39)},
      {"2B579A", Color::Rgb(43, 87, 154)},
      {"217346", Color::Rgb(33, 115, 70)},
      {"D24726", Color::Rgb(210, 71, 38)},
      {"7C3AED", Color::Rgb(124, 58, 237)},
      {"D97706", Color::Rgb(217, 119, 6)},
  }};
  Views sw_row;
  sw_row.Add(Text(Tr(strings::mob_color)).Style(TextStyle{Font::System(12.5F), pal.ink_secondary}).With(Grow()));
  for (const auto& [hex, col] : kSwatches) {
    std::string h(hex);
    sw_row.Add(
        Column {}.With(
            Frame{.width = 28.0F, .height = 28.0F},
            Background(col),
            Border(pal.hairline, 1.5F),
            CornerRadius(14.0F),
            TouchRipple(pal, true),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, h] { ApplyTextColorHex(controller, h); }));
  }
  body.Add(Row { std::move(sw_row) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)));

  if (fmt == DocumentFormat::Xlsx) {
    body.Add(
        Row {
          TouchActionTile("0.00", IconKind::FormulaFx, pal,
                          [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Fixed2); }),
          TouchActionTile("%", IconKind::FormulaFx, pal,
                          [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Percent); }),
        }.With(Spacing(8.0F)));
  }

  return SheetContentContainer(
      sheet, Tr(strings::mob_format), Tr(strings::mob_done),
      Column { std::move(body) }.With(Spacing(10.0F), CrossAlign(CrossAxisAlignment::Stretch)),
      pal);
}

[[huxerui::composable]]
View InsertBottomSheetBody(BottomSheetContext sheet, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  Views body;
  if (fmt == DocumentFormat::Docx) {
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_table), IconKind::Table, pal,
                      [controller, sheet] { controller.Word().InsertTable(3, 3); sheet.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_equation), IconKind::FormulaFx, pal,
                      [controller, sheet] { controller.Word().InsertEquation("E = mc^2"); sheet.Dismiss(); }),
    }.With(Spacing(8.0F)));
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_page_break), IconKind::PageBreak, pal,
                      [controller, sheet] { controller.Word().InsertPageBreak(); sheet.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_comment), IconKind::Comment, pal,
                      [controller, sheet] { controller.Word().AddComment("Reviewer", "Note"); sheet.Dismiss(); }),
    }.With(Spacing(8.0F)));
  } else if (fmt == DocumentFormat::Xlsx) {
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_autosum), IconKind::AutoSum, pal,
                      [controller, sheet] { controller.Spreadsheet().AutoSumActiveCell(); sheet.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_chart), IconKind::Chart, pal,
                      [controller, sheet] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Bar); sheet.Dismiss(); }),
    }.With(Spacing(8.0F)));
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_ins_row), IconKind::RowPlus, pal,
                      [controller, sheet] { controller.Spreadsheet().InsertRowAtSelection(); sheet.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_ins_col), IconKind::ColPlus, pal,
                      [controller, sheet] { controller.Spreadsheet().InsertColumnAtSelection(); sheet.Dismiss(); }),
    }.With(Spacing(8.0F)));
  } else if (fmt == DocumentFormat::Pptx) {
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_new_slide), IconKind::SlidePlus, pal,
                      [controller, sheet] { AddDefaultSlide(controller); sheet.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_duplicate), IconKind::Duplicate, pal,
                      [controller, sheet] { controller.Presentation().DuplicateActiveSlide(); sheet.Dismiss(); }),
    }.With(Spacing(8.0F)));
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_word_shape), IconKind::TextBox, pal,
                      [controller, sheet] { controller.Presentation().AddShape(SlideShapeKind::RoundedRect); sheet.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_table), IconKind::Table, pal,
                      [controller, sheet] { controller.Presentation().AddTable(3, 3); sheet.Dismiss(); }),
    }.With(Spacing(8.0F)));
  }
  return SheetContentContainer(
      sheet, Tr(strings::mob_insert), Tr(strings::mob_done),
      Column { std::move(body) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Stretch)),
      pal);
}

[[huxerui::composable]]
View NavBottomSheetBody(BottomSheetContext sheet, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  Views list;
  bool has_items = false;
  std::string title = Tr(strings::mob_outline);
  if (fmt == DocumentFormat::Docx) {
    const auto outline = controller.Word().Outline();
    for (const auto& item : outline) {
      has_items = true;
      const float indent = static_cast<float>(std::max<std::uint32_t>(1, item.level) - 1) * 14.0F;
      const std::size_t blk = item.block_index;
      list.Add(
          Row {
            Text(item.title.empty() ? "(Heading)" : item.title)
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{Font::System(13.0F).WithWeight(item.level <= 1 ? FontWeight::SemiBold : FontWeight::Regular), pal.ink}),
          }.With(
              Padding(EdgeInsets{.top = 10.0F, .right = 12.0F, .bottom = 10.0F, .left = 12.0F + indent}),
              Background(pal.surface_alt),
              CornerRadius(10.0F),
              TouchRipple(pal),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([controller, blk, sheet] {
                ControllerAccess::SelectOutline(controller, blk);
                sheet.Dismiss();
              }));
    }
  } else if (fmt == DocumentFormat::Xlsx) {
    title = Tr(strings::mob_sheets);
    if (const auto* wb = controller.Document() ? controller.Document()->AsWorkbook() : nullptr) {
      const std::size_t active_sh = controller.Spreadsheet().ActiveSheetIndex();
      for (std::size_t si = 0; si < wb->sheets.size(); ++si) {
        has_items = true;
        const bool active = (si == active_sh);
        list.Add(TouchListRow(wb->sheets[si].name, IconKind::Grid, pal, [controller, si, sheet] {
          controller.Spreadsheet().SetActiveSheet(si);
          sheet.Dismiss();
        }, active));
      }
    }
  } else if (fmt == DocumentFormat::Pptx) {
    title = Tr(strings::btn_notes);
    const std::size_t active_sl = controller.Presentation().ActiveSlideIndex();
    if (const auto* p = controller.Document() ? controller.Document()->AsPresentation() : nullptr) {
      if (active_sl < p->slides.size()) {
        has_items = true;
        const std::string nt = p->slides[active_sl].NotesText();
        list.Add(Text(nt.empty() ? Tr(strings::ppt_no_notes) : nt)
                     .Style(TextStyle{Font::System(13.0F), nt.empty() ? pal.ink_muted : pal.ink})
                     .With(Padding(12.0F), Background(pal.surface_alt), CornerRadius(10.0F)));
      }
    }
  }
  if (!has_items) {
    list.Add(Text(Tr(strings::nav_empty)).Style(TextStyle{Font::System(12.5F), pal.ink_muted}).With(Padding(10.0F)));
  }
  return SheetContentContainer(
      sheet, std::move(title), Tr(strings::mob_done),
      ScrollView(Column { std::move(list) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Stretch)))
          .With(Frame{.max_height = 280.0F}, ScrollBar()),
      pal);
}

[[huxerui::composable]]
View ViewBottomSheetBody(BottomSheetContext sheet, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficeThemeMode tm = controller.ThemeMode();
  const OfficePalette pal = PaletteFor(fmt, tm);
  auto scene = UseSceneTransition();
  const int pct = static_cast<int>(std::round(controller.Zoom() * 100.0F));
  Views body;
  body.Add(Row {
    MiniToggle("-", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [controller] { controller.ZoomOut(); }, 46.0F),
    Text(std::to_string(pct) + "%")
        .Align(TextAlign::Center)
        .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink})
        .With(Grow()),
    MiniToggle("+", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [controller] { controller.ZoomIn(); }, 46.0F),
  }.With(CrossAlign(CrossAxisAlignment::Center), Padding(EdgeInsets::Symmetric(10.0F, 8.0F)),
         Background(pal.surface_alt), CornerRadius(12.0F)));
  body.Add(Row {
    TouchActionTile(Tr(strings::theme_light), IconKind::Palette, pal,
                    [controller] { controller.SetThemeMode(OfficeThemeMode::Light); }, tm == OfficeThemeMode::Light),
    TouchActionTile(Tr(strings::theme_dark), IconKind::Palette, pal,
                    [controller] { controller.SetThemeMode(OfficeThemeMode::Dark); }, tm == OfficeThemeMode::Dark),
    TouchActionTile(Tr(strings::theme_eyecare), IconKind::Palette, pal,
                    [controller] { controller.SetThemeMode(OfficeThemeMode::EyeCare); }, tm == OfficeThemeMode::EyeCare),
  }.With(Spacing(6.0F)));
  if (fmt == DocumentFormat::Docx) {
    const bool is_web = (controller.Word().LayoutMode() == WordLayoutMode::WebFlow);
    body.Add(Row {
      TouchActionTile(Tr(strings::mob_reflow), IconKind::WebLayout, pal,
                      [controller, scene] {
                        scene.Run(TransitionSpec{FadeTransition{}, TweenSpec{.duration = 0.18}},
                                  [controller] { controller.Word().SetLayoutMode(WordLayoutMode::WebFlow); });
                      }, is_web),
      TouchActionTile(Tr(strings::mob_a4_page), IconKind::PageLayout, pal,
                      [controller, scene] {
                        scene.Run(TransitionSpec{FadeTransition{}, TweenSpec{.duration = 0.18}},
                                  [controller] { controller.Word().SetLayoutMode(WordLayoutMode::PageLayout); });
                      }, !is_web),
    }.With(Spacing(8.0F)));
  } else if (fmt == DocumentFormat::Xlsx) {
    const bool gl = controller.Spreadsheet().ShowGridLines();
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_gridlines), IconKind::Grid, pal,
                      [controller, gl] { controller.Spreadsheet().SetShowGridLines(!gl); }, gl),
      TouchActionTile(Tr(strings::btn_freeze), IconKind::Freeze, pal,
                      [controller] { controller.Spreadsheet().ToggleFreezeTopRow(); },
                      controller.Spreadsheet().IsTopRowFrozen()),
    }.With(Spacing(8.0F)));
  }
  return SheetContentContainer(
      sheet, Tr(strings::mob_view), Tr(strings::mob_done),
      Column { std::move(body) }.With(Spacing(10.0F), CrossAlign(CrossAxisAlignment::Stretch)),
      pal);
}

[[huxerui::composable]]
View InfoBottomSheetBody(BottomSheetContext sheet, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  const DocumentStats st = controller.Stats();
  std::string stat_line;
  if (fmt == DocumentFormat::Docx) {
    stat_line = UseString(StringVariant::Format(
        strings::status_word_fmt, controller.Word().ActivePage(),
        controller.Word().PageCount(), st.word_count, st.paragraph_count));
  } else if (fmt == DocumentFormat::Xlsx) {
    stat_line = UseString(StringVariant::Format(strings::status_sheet_fmt, st.sheet_count, st.cell_count));
  } else if (fmt == DocumentFormat::Pptx) {
    const SlideVisualTheme t = ResolveSlideTheme(controller.Presentation().Theme());
    stat_line = UseString(StringVariant::Format(
        strings::status_slide_fmt, controller.Presentation().ActiveSlideIndex() + 1,
        std::max<std::size_t>(1, st.slide_count), Tr(t.name)));
  } else {
    stat_line = Tr(strings::status_ready);
  }
  return SheetContentContainer(
      sheet, Tr(strings::mob_info), Tr(strings::mob_done),
      Column {
        Text(stat_line)
            .Style(TextStyle{Font::System(13.0F), pal.ink})
            .With(Padding(12.0F), Background(pal.surface_alt), CornerRadius(10.0F)),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Stretch)),
      pal);
}

std::vector<OfficeMenuOption> BuildMediumFileMenuOptions(const OfficeController& ctrl,
                                                         const OfficeRibbonCallbacks& callbacks,
                                                         std::string open_lbl, std::string save_as_lbl,
                                                         std::string pdf_lbl, std::string print_lbl,
                                                         std::string new_word_lbl, std::string new_sheet_lbl,
                                                         std::string new_slide_lbl, std::string theme_light,
                                                         std::string theme_dark, std::string theme_eyecare) {
  std::vector<OfficeMenuOption> opts;
  if (callbacks.on_open) {
    opts.push_back(OfficeMenuOption{.label = std::move(open_lbl), .icon = IconKind::FileMenu, .on_select = callbacks.on_open});
  }
  if (callbacks.on_new_document) {
    auto cb = callbacks.on_new_document;
    opts.push_back(OfficeMenuOption{.label = std::move(new_word_lbl), .icon = IconKind::PageLayout,
                                    .on_select = [cb] { cb(DocumentFormat::Docx); }});
    opts.push_back(OfficeMenuOption{.label = std::move(new_sheet_lbl), .icon = IconKind::Grid,
                                    .on_select = [cb] { cb(DocumentFormat::Xlsx); }});
    opts.push_back(OfficeMenuOption{.label = std::move(new_slide_lbl), .icon = IconKind::SlidePlus,
                                    .on_select = [cb] { cb(DocumentFormat::Pptx); }});
  }
  opts.push_back(OfficeMenuOption{.is_divider = true});
  if (callbacks.on_save_as) {
    opts.push_back(OfficeMenuOption{.label = std::move(save_as_lbl), .icon = IconKind::Check, .on_select = callbacks.on_save_as});
  }
  if (callbacks.on_export_pdf) {
    opts.push_back(OfficeMenuOption{.label = std::move(pdf_lbl), .icon = IconKind::PageLayout, .on_select = callbacks.on_export_pdf});
  }
  if (callbacks.on_print) {
    opts.push_back(OfficeMenuOption{.label = std::move(print_lbl), .icon = IconKind::Printer, .on_select = callbacks.on_print});
  }
  opts.push_back(OfficeMenuOption{.is_divider = true});
  const OfficeThemeMode tm = ctrl.ThemeMode();
  opts.push_back(OfficeMenuOption{.label = std::move(theme_light), .checked = (tm == OfficeThemeMode::Light),
                                  .on_select = [ctrl] { ctrl.SetThemeMode(OfficeThemeMode::Light); }});
  opts.push_back(OfficeMenuOption{.label = std::move(theme_dark), .checked = (tm == OfficeThemeMode::Dark),
                                  .on_select = [ctrl] { ctrl.SetThemeMode(OfficeThemeMode::Dark); }});
  opts.push_back(OfficeMenuOption{.label = std::move(theme_eyecare), .checked = (tm == OfficeThemeMode::EyeCare),
                                  .on_select = [ctrl] { ctrl.SetThemeMode(OfficeThemeMode::EyeCare); }});
  return opts;
}

[[huxerui::composable]]
View FormatPopupCard(PopupContext ctx, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  const ActiveTextStyleState style_st = ReadActiveTextStyle(controller);

  static constexpr std::array<std::pair<const char*, Color>, 6> kSwatches = {{
      {"111827", Color::Rgb(17, 24, 39)},
      {"2B579A", Color::Rgb(43, 87, 154)},
      {"217346", Color::Rgb(33, 115, 70)},
      {"D24726", Color::Rgb(210, 71, 38)},
      {"7C3AED", Color::Rgb(124, 58, 237)},
      {"D97706", Color::Rgb(217, 119, 6)},
  }};
  Views sw_row;
  sw_row.Add(Text(Tr(strings::mob_color)).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}).With(Grow()));
  for (const auto& [hex, col] : kSwatches) {
    std::string h(hex);
    sw_row.Add(
        Column {}.With(
            Frame{.width = 24.0F, .height = 24.0F},
            Background(col),
            Border(pal.hairline, 1.5F),
            CornerRadius(12.0F),
            TouchRipple(pal, true),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, h] { ApplyTextColorHex(controller, h); }));
  }

  Views body;
  body.Add(Row {
    Text(Tr(strings::mob_format))
        .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink})
        .With(Grow()),
    Row {
      Text(Tr(strings::mob_done)).Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
    }.With(Padding(EdgeInsets::Symmetric(10.0F, 4.0F)), Background(pal.accent_soft), CornerRadius(8.0F),
           TouchRipple(pal), PointerCursor(PointerCursorKind::Hand))
        .OnClick([ctx] { ctx.Dismiss(); }),
  }.With(CrossAlign(CrossAxisAlignment::Center)));
  body.Add(Row {
    Text(Tr(strings::mob_font_size)).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}).With(Grow()),
    MiniToggle("-", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [controller] { ApplyFontSizeDelta(controller, -1.0); }, 34.0F),
    Text(std::to_string(static_cast<int>(std::round(style_st.font_size_pt))) + " pt")
        .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink})
        .With(Padding(EdgeInsets::Symmetric(8.0F, 0.0F))),
    MiniToggle("+", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [controller] { ApplyFontSizeDelta(controller, 1.0); }, 34.0F),
  }.With(CrossAlign(CrossAxisAlignment::Center)));
  body.Add(Row {
    TouchActionTile("L", IconKind::AlignLeft, pal, [controller] { ApplyAlign(controller, ParagraphAlign::Left); }),
    TouchActionTile("C", IconKind::AlignCenter, pal, [controller] { ApplyAlign(controller, ParagraphAlign::Center); }),
    TouchActionTile("R", IconKind::AlignRight, pal, [controller] { ApplyAlign(controller, ParagraphAlign::Right); }),
  }.With(Spacing(6.0F)));
  body.Add(Row { std::move(sw_row) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));
  if (fmt == DocumentFormat::Xlsx) {
    body.Add(Row {
      TouchActionTile("0.00", IconKind::FormulaFx, pal,
                      [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Fixed2); }),
      TouchActionTile("%", IconKind::FormulaFx, pal,
                      [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Percent); }),
    }.With(Spacing(6.0F)));
  }

  return Column { std::move(body) }
      .Key("office.mobile.popup.format")
      .With(
          Frame{.width = 304.0F},
          Spacing(8.0F),
          Padding(12.0F),
          Background(pal.surface),
          Border(pal.hairline, 1.0F),
          CornerRadius(14.0F),
          Shadow{.color = Color::Rgb(15, 23, 42, 0.22F), .blur_radius = 18.0F},
          CrossAlign(CrossAxisAlignment::Stretch),
          Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
              .Opacity(0.0F, 1.0F)
              .Scale(0.94F, 1.0F)
              .Offset({0.0F, 10.0F}, {}));
}

[[huxerui::composable]]
View InsertPopupCard(PopupContext ctx, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  Views body;
  body.Add(Row {
    Text(Tr(strings::mob_insert))
        .Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink})
        .With(Grow()),
    Row {
      Text(Tr(strings::mob_done)).Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
    }.With(Padding(EdgeInsets::Symmetric(10.0F, 4.0F)), Background(pal.accent_soft), CornerRadius(8.0F),
           TouchRipple(pal), PointerCursor(PointerCursorKind::Hand))
        .OnClick([ctx] { ctx.Dismiss(); }),
  }.With(CrossAlign(CrossAxisAlignment::Center)));
  if (fmt == DocumentFormat::Docx) {
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_table), IconKind::Table, pal,
                      [controller, ctx] { controller.Word().InsertTable(3, 3); ctx.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_equation), IconKind::FormulaFx, pal,
                      [controller, ctx] { controller.Word().InsertEquation("E = mc^2"); ctx.Dismiss(); }),
    }.With(Spacing(6.0F)));
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_page_break), IconKind::PageBreak, pal,
                      [controller, ctx] { controller.Word().InsertPageBreak(); ctx.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_comment), IconKind::Comment, pal,
                      [controller, ctx] { controller.Word().AddComment("Reviewer", "Note"); ctx.Dismiss(); }),
    }.With(Spacing(6.0F)));
  } else if (fmt == DocumentFormat::Xlsx) {
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_autosum), IconKind::AutoSum, pal,
                      [controller, ctx] { controller.Spreadsheet().AutoSumActiveCell(); ctx.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_chart), IconKind::Chart, pal,
                      [controller, ctx] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Bar); ctx.Dismiss(); }),
    }.With(Spacing(6.0F)));
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_ins_row), IconKind::RowPlus, pal,
                      [controller, ctx] { controller.Spreadsheet().InsertRowAtSelection(); ctx.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_ins_col), IconKind::ColPlus, pal,
                      [controller, ctx] { controller.Spreadsheet().InsertColumnAtSelection(); ctx.Dismiss(); }),
    }.With(Spacing(6.0F)));
  } else if (fmt == DocumentFormat::Pptx) {
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_new_slide), IconKind::SlidePlus, pal,
                      [controller, ctx] { AddDefaultSlide(controller); ctx.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_duplicate), IconKind::Duplicate, pal,
                      [controller, ctx] { controller.Presentation().DuplicateActiveSlide(); ctx.Dismiss(); }),
    }.With(Spacing(6.0F)));
    body.Add(Row {
      TouchActionTile(Tr(strings::btn_word_shape), IconKind::TextBox, pal,
                      [controller, ctx] { controller.Presentation().AddShape(SlideShapeKind::RoundedRect); ctx.Dismiss(); }),
      TouchActionTile(Tr(strings::btn_table), IconKind::Table, pal,
                      [controller, ctx] { controller.Presentation().AddTable(3, 3); ctx.Dismiss(); }),
    }.With(Spacing(6.0F)));
  }
  return Column { std::move(body) }
      .Key("office.mobile.popup.insert")
      .With(
          Frame{.width = 296.0F},
          Spacing(8.0F),
          Padding(12.0F),
          Background(pal.surface),
          Border(pal.hairline, 1.0F),
          CornerRadius(14.0F),
          Shadow{.color = Color::Rgb(15, 23, 42, 0.22F), .blur_radius = 18.0F},
          CrossAlign(CrossAxisAlignment::Stretch),
          Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
              .Opacity(0.0F, 1.0F)
              .Scale(0.94F, 1.0F)
              .Offset({0.0F, 10.0F}, {}));
}

[[huxerui::composable]]
View CompactTopBarInner(OfficeController controller, OfficeRibbonCallbacks callbacks) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  auto popup = UsePopup();
  auto file_anchor = UseViewHandle();
  auto scene = UseSceneTransition();
  auto win = UseWindow();

  const std::string open_lbl = Tr(strings::menu_file_open);
  const std::string save_as_lbl = Tr(strings::menu_file_save_as);
  const std::string pdf_lbl = Tr(strings::btn_export_pdf);
  const std::string print_lbl = Tr(strings::menu_file_print);
  const std::string new_word_lbl = Tr(strings::menu_file_new_word);
  const std::string new_sheet_lbl = Tr(strings::menu_file_new_sheet);
  const std::string new_slide_lbl = Tr(strings::menu_file_new_slide);
  const std::string theme_light = Tr(strings::theme_light);
  const std::string theme_dark = Tr(strings::theme_dark);
  const std::string theme_eyecare = Tr(strings::theme_eyecare);

  Views items;
  items.Add(
      Row {
        OfficeIcon(IconKind::FileMenu, pal.ink, 18.0F),
      }.Key("office.mobile.top.file")
          .With(
              file_anchor,
              Frame{.width = 36.0F, .height = 36.0F},
              MainAlign(MainAxisAlignment::Center),
              CrossAlign(CrossAxisAlignment::Center),
              CornerRadius(10.0F),
              TouchRipple(pal),
              PointerCursor(PointerCursorKind::Hand))
          .OnClick([popup, file_anchor, pal, controller, callbacks, open_lbl, save_as_lbl, pdf_lbl, print_lbl,
                    new_word_lbl, new_sheet_lbl, new_slide_lbl, theme_light, theme_dark, theme_eyecare] {
            auto opts = BuildMediumFileMenuOptions(controller, callbacks, open_lbl, save_as_lbl, pdf_lbl, print_lbl,
                                                   new_word_lbl, new_sheet_lbl, new_slide_lbl,
                                                   theme_light, theme_dark, theme_eyecare);
            ShowOfficeMenuPopup(popup, file_anchor, pal, std::move(opts), 220.0F, AnchorSide::Below);
          }));

  if (fmt == DocumentFormat::Docx) {
    const bool is_web = (controller.Word().LayoutMode() == WordLayoutMode::WebFlow);
    items.Add(
        Row {
          Text(is_web ? Tr(strings::mob_a4_page) : Tr(strings::mob_reflow))
              .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Medium), pal.ink_secondary}),
        }.Key("office.mobile.top.reflow")
            .With(
                Frame{.height = 32.0F},
                Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                CrossAlign(CrossAxisAlignment::Center),
                Background(pal.surface_alt),
                CornerRadius(16.0F),
                TouchRipple(pal),
                PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, is_web, scene] {
              scene.Run(TransitionSpec{FadeTransition{}, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut}},
                        [controller, is_web] {
                          controller.Word().SetLayoutMode(is_web ? WordLayoutMode::PageLayout : WordLayoutMode::WebFlow);
                        });
            }));
  } else if (fmt == DocumentFormat::Pptx) {
    items.Add(
        Row {
          OfficeIcon(IconKind::Play, pal.accent, 14.0F),
          Text(Tr(strings::btn_present))
              .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
        }.With(
            Frame{.height = 32.0F},
            Spacing(5.0F),
            Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
            CrossAlign(CrossAxisAlignment::Center),
            Background(pal.accent_soft),
            CornerRadius(16.0F),
            TouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, scene, win] {
              win.HideKeyboard();
              scene.Run(TransitionSpec{ScaleFadeTransition{.incoming_scale = 0.96F}, TweenSpec{.duration = 0.22}},
                        [controller] {
                          controller.Presentation().SetPresenting(!controller.Presentation().IsPresenting());
                        });
            }));
  }

  items.Add(Spacer());

  items.Add(
      Row {
        MiniIconToggle(IconKind::Undo, pal, false, controller.CanUndo(), [controller] { controller.Undo(); }, 36.0F),
        MiniIconToggle(IconKind::Redo, pal, false, controller.CanRedo(), [controller] { controller.Redo(); }, 36.0F),
      }.Key("office.mobile.top.undo_redo")
          .With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Center)));

  return Column {
    Row { std::move(items) }.With(
        Frame{.height = 49.0F},
        Spacing(6.0F),
        Padding(EdgeInsets::Symmetric(8.0F, 0.0F)),
        Background(pal.surface),
        CrossAlign(CrossAxisAlignment::Center)),
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
  }.Key("office.ribbon.compact")
      .With(CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View CompactImeAccessoryBarInner(OfficeController controller,
                                 std::optional<ViewHandle> editor_focus_anchor,
                                 std::function<Rect(float)> editor_bar_anchor_rect) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  auto popup = UsePopup();
  auto ime_fmt_anchor = UseViewHandle();
  auto ime_ins_anchor = UseViewHandle();
  auto win = UseWindow();

  const ActiveTextStyleState style_st = ReadActiveTextStyle(controller);
  auto ime_text_btn = [&](std::string key, std::string label, bool active, FontWeight weight,
                          FontSlant slant, TextDecoration deco, std::function<void()> on_tap,
                          float min_w = 34.0F) {
    return Row {
      Text(std::move(label))
          .LineLimit(1)
          .Style(TextStyle{Font::System(13.0F).WithWeight(weight).WithSlant(slant),
                           active ? pal.accent_ink : pal.ink, deco}),
    }.Key(std::move(key))
        .With(
            Frame{.height = 34.0F, .min_width = min_w},
            Padding(EdgeInsets::Symmetric(8.0F, 0.0F)),
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(active ? pal.accent_soft : Color::Transparent()),
            CornerRadius(8.0F),
            TouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
        .OnClick(std::move(on_tap));
  };
  auto ime_icon_btn = [&](std::string key, IconKind icon, bool active, std::function<void()> on_tap,
                          std::optional<ViewHandle> anchor = std::nullopt) {
    View btn = Row {
      OfficeIcon(icon, active ? pal.accent : pal.ink_secondary, 17.0F),
    }.Key(std::move(key))
        .With(
            Frame{.width = 36.0F, .height = 34.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(active ? pal.accent_soft : Color::Transparent()),
            CornerRadius(8.0F),
            TouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
        .OnClick(std::move(on_tap));
    if (anchor.has_value()) {
      btn = std::move(btn).With(*anchor);
    }
    return btn;
  };

  auto show_ime_popup = [popup, editor_focus_anchor, editor_bar_anchor_rect](
                            const ViewHandle& fallback_anchor, float approx_x, PopupFactory factory) {
    const PopupOptions opts{
        .placement = {AnchorSide::Above, AnchorAlignment::Start},
        .gap = 8.0F,
        .viewport_margin = 8.0F,
        .dismiss_on_outside_press = true,
        .dismiss_on_cancel = true,
        .retain_anchor_focus = true,
    };
    if (editor_focus_anchor.has_value() && editor_bar_anchor_rect) {
      popup.ShowAtAnchor(*editor_focus_anchor, editor_bar_anchor_rect(approx_x), std::move(factory), opts);
    } else {
      popup.Show(fallback_anchor, std::move(factory), opts);
    }
  };

  Views tools;
  tools.Add(ime_icon_btn(
      "office.mobile.ime.format", IconKind::Brush, false,
      [show_ime_popup, ime_fmt_anchor, controller] {
        show_ime_popup(ime_fmt_anchor, 6.0F,
                       [controller](PopupContext ctx) -> View { return FormatPopupCard(ctx, controller); });
      },
      ime_fmt_anchor));
  tools.Add(ime_icon_btn(
      "office.mobile.ime.insert", IconKind::ParaPlus, false,
      [show_ime_popup, ime_ins_anchor, controller] {
        show_ime_popup(ime_ins_anchor, 45.0F,
                       [controller](PopupContext ctx) -> View { return InsertPopupCard(ctx, controller); });
      },
      ime_ins_anchor));
  tools.Add(Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)));
  tools.Add(ime_text_btn("office.mobile.ime.bold", "B", style_st.bold, FontWeight::Bold, FontSlant::Normal,
                         TextDecoration::None, [controller] { ApplyTextFormatToggle(controller, 0); }, 32.0F));
  tools.Add(ime_text_btn("office.mobile.ime.italic", "I", style_st.italic, FontWeight::SemiBold, FontSlant::Italic,
                         TextDecoration::None, [controller] { ApplyTextFormatToggle(controller, 1); }, 32.0F));
  tools.Add(ime_text_btn("office.mobile.ime.underline", "U", style_st.underline, FontWeight::SemiBold,
                         FontSlant::Normal, TextDecoration::Underline,
                         [controller] { ApplyTextFormatToggle(controller, 2); }, 32.0F));
  if (fmt == DocumentFormat::Docx) {
    tools.Add(ime_text_btn("office.mobile.ime.size_down", "A-", false, FontWeight::Medium, FontSlant::Normal,
                           TextDecoration::None, [controller] { ApplyFontSizeDelta(controller, -1.0); }, 34.0F));
    tools.Add(ime_text_btn("office.mobile.ime.size_up", "A+", false, FontWeight::SemiBold, FontSlant::Normal,
                           TextDecoration::None, [controller] { ApplyFontSizeDelta(controller, 1.0); }, 34.0F));
    tools.Add(ime_icon_btn("office.mobile.ime.bullet", IconKind::BulletList, false,
                           [controller] { controller.Word().ToggleList(false); }));
    tools.Add(ime_icon_btn("office.mobile.ime.numlist", IconKind::NumberList, false,
                           [controller] { controller.Word().ToggleList(true); }));
    tools.Add(ime_text_btn("office.mobile.ime.strike", "S", style_st.strikethrough, FontWeight::Medium,
                           FontSlant::Normal, TextDecoration::StrikeThrough,
                           [controller] { ApplyTextFormatToggle(controller, 3); }, 32.0F));
  } else if (fmt == DocumentFormat::Xlsx) {
    tools.Add(ime_icon_btn("office.mobile.ime.autosum", IconKind::AutoSum, false,
                           [controller] { controller.Spreadsheet().AutoSumActiveCell(); }));
    tools.Add(ime_text_btn("office.mobile.ime.num2", "0.00", false, FontWeight::Medium, FontSlant::Normal,
                           TextDecoration::None,
                           [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Fixed2); }, 40.0F));
    tools.Add(ime_text_btn("office.mobile.ime.pct", "%", false, FontWeight::SemiBold, FontSlant::Normal,
                           TextDecoration::None,
                           [controller] { controller.Spreadsheet().FormatNumber(NumberFormatPreset::Percent); }, 32.0F));
    tools.Add(ime_icon_btn("office.mobile.ime.add_row", IconKind::RowPlus, false,
                           [controller] { controller.Spreadsheet().InsertRowAtSelection(); }));
    tools.Add(ime_icon_btn("office.mobile.ime.add_col", IconKind::ColPlus, false,
                           [controller] { controller.Spreadsheet().InsertColumnAtSelection(); }));
  } else if (fmt == DocumentFormat::Pptx) {
    tools.Add(ime_text_btn("office.mobile.ime.size_down", "A-", false, FontWeight::Medium, FontSlant::Normal,
                           TextDecoration::None, [controller] { ApplyFontSizeDelta(controller, -1.0); }, 34.0F));
    tools.Add(ime_text_btn("office.mobile.ime.size_up", "A+", false, FontWeight::SemiBold, FontSlant::Normal,
                           TextDecoration::None, [controller] { ApplyFontSizeDelta(controller, 1.0); }, 34.0F));
    tools.Add(ime_icon_btn("office.mobile.ime.shape", IconKind::TextBox, false,
                           [controller] { controller.Presentation().AddShape(SlideShapeKind::RoundedRect); }));
    tools.Add(ime_icon_btn("office.mobile.ime.slide", IconKind::SlidePlus, false,
                           [controller] { AddDefaultSlide(controller); }));
  }

  return Column {
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      ScrollView(Row { std::move(tools) }.With(Spacing(3.0F), Padding(EdgeInsets{.right = 6.0F, .left = 10.0F}),
                                               CrossAlign(CrossAxisAlignment::Center)))
          .ScrollAxis(Axis::Horizontal)
          .With(Grow(), Frame{.height = 42.0F}),
      Column {}.With(Frame{.width = 1.0F, .height = 22.0F}, Background(pal.hairline)),
      Row {
        OfficeIcon(IconKind::ChevronDown, pal.ink_secondary, 18.0F),
      }.Key("office.mobile.ime.dismiss")
          .With(
              Frame{.width = 40.0F, .height = 36.0F},
              MainAlign(MainAxisAlignment::Center),
              CrossAlign(CrossAxisAlignment::Center),
              CornerRadius(8.0F),
              TouchRipple(pal),
              PointerCursor(PointerCursorKind::Hand))
          .OnClick([win] { win.HideKeyboard(); }),
    }.With(Frame{.height = 43.0F}, Spacing(4.0F), Padding(EdgeInsets{.right = 4.0F}),
           CrossAlign(CrossAxisAlignment::Center)),
  }.Key("office.mobile.ime_bar")
      .With(
          Background(pal.surface),
          CrossAlign(CrossAxisAlignment::Stretch),
          Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.16, .easing = Easing::EaseOut})}
              .Opacity(0.0F, 1.0F)
              .Offset({0.0F, 10.0F}, {}));
}

[[huxerui::composable]]
View CompactBottomBarInner(OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  auto sheets = UseBottomSheet();
  auto win = UseWindow();

  const std::optional<Rect> kb = win.KeyboardBounds();
  if (kb.has_value() && kb->height > 1.0F) {
    if (fmt == DocumentFormat::Docx && controller.CompactEditMode()) {
      return Column {}.Key("office.statusbar.compact.word_ime_owned");
    }
    return CompactImeAccessoryBarInner(std::move(controller), std::nullopt, {});
  }

  auto make_nav_btn = [&](std::string key, std::string label, IconKind icon, bool primary, std::function<void()> on_tap) {
    return Column {
      OfficeIcon(icon, primary ? pal.accent : pal.ink_secondary, 18.0F),
      Text(std::move(label))
          .LineLimit(1)
          .Style(TextStyle{Font::System(11.0F).WithWeight(primary ? FontWeight::SemiBold : FontWeight::Medium),
                           primary ? pal.accent_ink : pal.ink_secondary}),
    }.Key(std::move(key))
        .With(
            Grow(),
            Frame{.height = 50.0F},
            Spacing(3.0F),
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            CornerRadius(12.0F),
            TouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
        .OnClick(std::move(on_tap));
  };

  const std::string nav_lbl = (fmt == DocumentFormat::Xlsx) ? Tr(strings::mob_sheets)
                              : (fmt == DocumentFormat::Pptx ? Tr(strings::btn_notes) : Tr(strings::mob_outline));
  const IconKind nav_icon = (fmt == DocumentFormat::Xlsx) ? IconKind::Grid
                            : (fmt == DocumentFormat::Pptx ? IconKind::Notes : IconKind::BulletList);

  return Column {
    Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
    Row {
      make_nav_btn("office.mobile.bottom.format", Tr(strings::mob_format), IconKind::Brush, true, [sheets, controller] {
        sheets.Show([controller](BottomSheetContext s) -> View { return FormatBottomSheetBody(s, controller); });
      }),
      make_nav_btn("office.mobile.bottom.insert", Tr(strings::mob_insert), IconKind::ParaPlus, false, [sheets, controller] {
        sheets.Show([controller](BottomSheetContext s) -> View { return InsertBottomSheetBody(s, controller); });
      }),
      make_nav_btn("office.mobile.bottom.nav", nav_lbl, nav_icon, false, [sheets, controller] {
        sheets.Show([controller](BottomSheetContext s) -> View { return NavBottomSheetBody(s, controller); });
      }),
      make_nav_btn("office.mobile.bottom.view", Tr(strings::mob_view), IconKind::Palette, false, [sheets, controller] {
        sheets.Show([controller](BottomSheetContext s) -> View { return ViewBottomSheetBody(s, controller); });
      }),
      make_nav_btn("office.mobile.bottom.info", Tr(strings::mob_info), IconKind::Search, false, [sheets, controller] {
        sheets.Show([controller](BottomSheetContext s) -> View { return InfoBottomSheetBody(s, controller); });
      }),
    }.With(
        Frame{.min_height = 56.0F},
        Spacing(2.0F),
        Padding(EdgeInsets::Symmetric(6.0F, 3.0F)),
        SafeAreaPadding{.top = false, .right = false, .bottom = true, .left = false},
        CrossAlign(CrossAxisAlignment::Center)),
  }.Key("office.statusbar.compact")
      .With(
          Background(pal.surface),
          CrossAlign(CrossAxisAlignment::Stretch),
          Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.16, .easing = Easing::EaseOut})}
              .Opacity(0.0F, 1.0F)
              .Offset({0.0F, 8.0F}, {}));
}

[[huxerui::composable]]
View FloatingContextPillBody(PopupContext ctx, OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  auto app_handle = UseApplication();

  auto copy_sel = [controller, app_handle](bool cut) {
    const std::string t = cut ? controller.CutSelectionText() : controller.CopySelectionText();
    if (!t.empty()) {
      if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
        (void)cb->WriteText(t);
      }
    }
  };
  auto paste_sel = [controller, app_handle] {
    if (auto cb = app_handle.Clipboard(); cb && cb->SupportsSynchronousText()) {
      if (auto sys = cb->ReadText(); sys && !sys->empty()) {
        controller.PasteRichAtSelection(*sys, false);
      }
    }
  };

  Views items;
  bool first = true;
  auto add_action = [&](std::string label, std::function<void()> act, bool danger = false) {
    if (!first) {
      items.Add(Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)));
    }
    first = false;
    items.Add(
        Row {
          Text(std::move(label))
              .LineLimit(1)
              .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Medium),
                               danger ? pal.danger : pal.ink}),
        }.With(
            Frame{.height = 38.0F},
            Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            CornerRadius(8.0F),
            TouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([ctx, fn = std::move(act)] {
              ctx.Dismiss();
              fn();
            }));
  };

  if (fmt == DocumentFormat::Docx) {
    add_action(Tr(strings::ctx_cut), [copy_sel] { copy_sel(true); });
    add_action(Tr(strings::ctx_copy), [copy_sel] { copy_sel(false); });
    add_action(Tr(strings::ctx_paste), [paste_sel] { paste_sel(); });
    add_action(Tr(strings::ctx_add_comment), [controller] { controller.Word().AddComment("Reviewer", "Review note"); });
    add_action(Tr(strings::ctx_clear_format), [controller] { controller.Word().ClearFormatting(); });
    add_action(Tr(strings::ctx_delete_para), [controller] { controller.Word().DeleteSelectedBlock(); }, true);
  } else if (fmt == DocumentFormat::Xlsx) {
    const CellSelection sel = controller.Spreadsheet().ActiveCellSelection();
    add_action(Tr(strings::ctx_copy), [copy_sel] { copy_sel(false); });
    add_action(Tr(strings::ctx_paste), [paste_sel] { paste_sel(); });
    add_action(Tr(strings::ctx_insert_row_below), [controller] { controller.Spreadsheet().InsertRowAtSelection(); });
    add_action(Tr(strings::ctx_insert_col_right), [controller] { controller.Spreadsheet().InsertColumnAtSelection(); });
    add_action(Tr(strings::ctx_merge_cells), [controller] { controller.Spreadsheet().ToggleMergeAndCenterSelection(); });
    add_action(Tr(strings::btn_autosum), [controller] { controller.Spreadsheet().AutoSumActiveCell(); });
    add_action(Tr(strings::ctx_clear_format), [controller, sel] {
      controller.Spreadsheet().EditCell(sel.anchor_row, sel.anchor_col, "");
    }, true);
  } else if (fmt == DocumentFormat::Pptx) {
    const auto sel_el = controller.Presentation().SelectedElementIndex();
    if (sel_el.has_value()) {
      const std::size_t ei = *sel_el;
      add_action(Tr(strings::ctx_dup_element), [controller, ei] { controller.Presentation().DuplicateElement(ei); });
      add_action(Tr(strings::ctx_bring_front), [controller, ei] { controller.Presentation().ReorderElementZ(ei, true); });
      add_action(Tr(strings::ctx_send_back), [controller, ei] { controller.Presentation().ReorderElementZ(ei, false); });
      add_action(Tr(strings::ctx_del_element), [controller] { controller.Presentation().RemoveSelectedElements(); }, true);
    } else {
      add_action(Tr(strings::ctx_new_slide), [controller] { AddDefaultSlide(controller); });
      add_action(Tr(strings::ctx_dup_slide), [controller] { controller.Presentation().DuplicateActiveSlide(); });
      add_action(Tr(strings::btn_word_shape), [controller] { controller.Presentation().AddShape(SlideShapeKind::RoundedRect); });
      add_action(Tr(strings::btn_table), [controller] { controller.Presentation().AddTable(3, 3); });
      add_action(Tr(strings::ctx_present_from_here), [controller] { controller.Presentation().SetPresenting(true); });
    }
  }

  return ScrollView(Row { std::move(items) }.With(
                        Spacing(1.0F),
                        Padding(EdgeInsets::Symmetric(4.0F, 1.0F)),
                        CrossAlign(CrossAxisAlignment::Center)))
      .ScrollAxis(Axis::Horizontal)
      .Key("office.mobile.floating_context")
      .With(
          Frame{.height = 40.0F, .max_width = 340.0F},
          Background(pal.surface),
          Border(pal.border_strong, 1.0F),
          CornerRadius(20.0F),
          Shadow{.color = Color::Rgb(15, 23, 42, 0.24F), .blur_radius = 16.0F},
          Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.16, .easing = Easing::EaseOut})}
              .Opacity(0.0F, 1.0F)
              .Scale(0.92F, 1.0F)
              .Offset({0.0F, 6.0F}, {}));
}

[[huxerui::composable]]
View CompactDocumentViewportInner(OfficeController controller, View surface, Views bottom_chrome,
                                  std::string root_key) {
  auto popup = UsePopup();
  auto hud_visible = UseState(false);
  auto hud_seq = UseState<std::uint64_t>(0);
  auto live_pinch_scale = UseState<float>(1.0F);
  auto hud_tasks = UseTaskScope();

  auto show_zoom_hud = [hud_visible, hud_seq] {
    hud_visible = true;
    const std::uint64_t next = static_cast<std::uint64_t>(hud_seq) + 1U;
    hud_seq = next;
  };
  auto schedule_hide_hud = [hud_visible, hud_seq, hud_tasks] {
    const std::uint64_t token = static_cast<std::uint64_t>(hud_seq) + 1U;
    hud_seq = token;
    hud_tasks.Launch([hud_visible, hud_seq, token]() -> Task<void> {
      co_await Delay(std::chrono::milliseconds(900));
      if (static_cast<std::uint64_t>(hud_seq) == token) {
        hud_visible = false;
      }
    });
  };

  const float cur_live_scale = live_pinch_scale;
  View scaled_surface = Column { std::move(surface) }
      .Key("office.mobile.scale_preview")
      .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch), Scale(cur_live_scale));

  View gesture_surface = Column { std::move(scaled_surface) }
      .Key("office.mobile.gesture_surface")
      .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch), ClipChildren{}, TransformGesture{}, LongPressGesture{})
      .On<TransformEvents::Started>([live_pinch_scale, show_zoom_hud](const TransformEvent&) {
        live_pinch_scale = 1.0F;
        show_zoom_hud();
      })
      .On<TransformEvents::Changed>([controller, live_pinch_scale, show_zoom_hud](const TransformEvent& ev) {
        if (std::fabs(ev.scale - 1.0F) > 0.001F) {
          const float base_z = std::max(0.1F, controller.Zoom());
          const float cur_s = live_pinch_scale;
          const float next_s = std::clamp(cur_s * ev.scale, 0.5F / base_z, 3.0F / base_z);
          live_pinch_scale = next_s;
        }
        show_zoom_hud();
      })
      .On<TransformEvents::Ended>([controller, live_pinch_scale, schedule_hide_hud](const TransformEvent&) {
        const float cur_s = live_pinch_scale;
        const float final_z = std::clamp(controller.Zoom() * cur_s, 0.5F, 3.0F);
        live_pinch_scale = 1.0F;
        if (std::fabs(final_z - controller.Zoom()) > 0.005F) {
          controller.SetZoom(final_z);
        }
        schedule_hide_hud();
      })
      .On<TransformEvents::Canceled>([live_pinch_scale, schedule_hide_hud](const TransformEvent&) {
        live_pinch_scale = 1.0F;
        schedule_hide_hud();
      })
      .On<LongPressEvents::Started>([popup, controller](const LongPressEvent& ev) {
        popup.ShowAt(
            ev.window_position,
            [controller](PopupContext ctx) -> View {
              return FloatingContextPillBody(ctx, controller);
            },
            PopupOptions{
                .placement = {AnchorSide::Above, AnchorAlignment::Center},
                .gap = 14.0F,
                .viewport_margin = 10.0F,
                .dismiss_on_outside_press = true,
                .dismiss_on_cancel = true,
                .retain_anchor_focus = true,
            });
      });

  Views stack_layers;
  stack_layers.Add(std::move(gesture_surface));

  if (static_cast<bool>(hud_visible)) {
    const int zoom_pct = static_cast<int>(std::round(controller.Zoom() * cur_live_scale * 100.0F));
    stack_layers.Add(
        Column {
          Row {
            Spacer(),
            Row {
              Text(std::to_string(zoom_pct) + "%")
                  .Style(TextStyle{Font::Monospace(12.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
            }.Key("office.mobile.zoom_hud")
                .With(
                    Padding(EdgeInsets::Symmetric(14.0F, 6.0F)),
                    Background(Color::Rgb(15, 23, 42, 0.82F)),
                    Border(Color::Rgb(255, 255, 255, 0.16F), 1.0F),
                    CornerRadius(16.0F),
                    Shadow{.color = Color::Rgb(0, 0, 0, 0.25F), .blur_radius = 10.0F},
                    Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.16, .easing = Easing::EaseOut})}
                        .Opacity(0.0F, 1.0F)
                        .Scale(0.92F, 1.0F)),
            Spacer(),
          }.With(Padding(EdgeInsets{.top = 12.0F})),
        }.With(CrossAlign(CrossAxisAlignment::Stretch)));
  }

  Views col;
  col.Add(Stack { std::move(stack_layers) }
              .With(Grow(), Align(HorizontalAlignment::Stretch, VerticalAlignment::Stretch)));
  if (bottom_chrome.Size() > 0) {
    col.Add(Column { std::move(bottom_chrome) }.With(CrossAlign(CrossAxisAlignment::Stretch)));
  }

  return Column { std::move(col) }
      .Key(std::move(root_key))
      .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

} // namespace

[[huxerui::composable]]
View BuildCompactDocumentViewport(OfficeController controller, View surface, Views bottom_chrome,
                                  std::string root_key) {
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  return Theme {
      MakeSheetTheme(pal),
      CompactDocumentViewportInner(std::move(controller), std::move(surface), std::move(bottom_chrome),
                                   std::move(root_key)),
  };
}

[[huxerui::composable]]
View BuildMediumRibbonView(OfficeController controller, OfficeRibbonCallbacks callbacks) {
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  auto popup = UsePopup();
  auto scene = UseSceneTransition();
  auto file_anchor = UseViewHandle();
  auto insert_anchor = UseViewHandle();
  auto more_anchor = UseViewHandle();

  const bool can_undo = controller.CanUndo();
  const bool can_redo = controller.CanRedo();
  const ActiveTextStyleState style_st = ReadActiveTextStyle(controller);

  const std::string open_lbl = Tr(strings::menu_file_open);
  const std::string save_as_lbl = Tr(strings::menu_file_save_as);
  const std::string pdf_lbl = Tr(strings::btn_export_pdf);
  const std::string print_lbl = Tr(strings::menu_file_print);
  const std::string new_word_lbl = Tr(strings::menu_file_new_word);
  const std::string new_sheet_lbl = Tr(strings::menu_file_new_sheet);
  const std::string new_slide_lbl = Tr(strings::menu_file_new_slide);
  const std::string theme_light = Tr(strings::theme_light);
  const std::string theme_dark = Tr(strings::theme_dark);
  const std::string theme_eyecare = Tr(strings::theme_eyecare);
  const std::string lbl_insert = Tr(strings::mob_insert);
  const std::string lbl_table = Tr(strings::btn_table);
  const std::string lbl_equation = Tr(strings::btn_equation);
  const std::string lbl_page_break = Tr(strings::btn_page_break);
  const std::string lbl_comment = Tr(strings::btn_comment);
  const std::string lbl_autosum = Tr(strings::btn_autosum);
  const std::string lbl_add_row = Tr(strings::btn_ins_row);
  const std::string lbl_add_col = Tr(strings::btn_ins_col);
  const std::string lbl_chart = Tr(strings::btn_chart);
  const std::string lbl_new_sheet = Tr(strings::btn_new_sheet);
  const std::string lbl_new_slide = Tr(strings::btn_new_slide);
  const std::string lbl_dup = Tr(strings::btn_duplicate);
  const std::string lbl_shape = Tr(strings::btn_word_shape);
  const std::string lbl_align = Tr(strings::mob_alignment);
  const std::string lbl_track = Tr(strings::btn_track_changes);
  const std::string lbl_gridlines = Tr(strings::btn_gridlines);
  const std::string lbl_freeze = Tr(strings::btn_freeze);
  const std::string lbl_notes = Tr(strings::btn_notes);
  const std::string size_str = std::to_string(static_cast<int>(std::round(style_st.font_size_pt))) + " pt";

  Views bar;
  bar.Add(
      Row {
        OfficeIcon(IconKind::FileMenu, Color::White(), 13.0F),
        Text(Tr(strings::tab_file)).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
      }.Key("office.ribbon.medium.file")
          .With(
              file_anchor,
              Frame{.height = 28.0F},
              Spacing(5.0F),
              Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
              Background(pal.accent),
              CornerRadius(6.0F),
              CrossAlign(CrossAxisAlignment::Center),
              TouchRipple(pal, true),
              PointerCursor(PointerCursorKind::Hand))
          .OnClick([popup, file_anchor, pal, controller, callbacks, open_lbl, save_as_lbl, pdf_lbl, print_lbl,
                    new_word_lbl, new_sheet_lbl, new_slide_lbl, theme_light, theme_dark, theme_eyecare] {
            auto opts = BuildMediumFileMenuOptions(controller, callbacks, open_lbl, save_as_lbl, pdf_lbl, print_lbl,
                                                   new_word_lbl, new_sheet_lbl, new_slide_lbl,
                                                   theme_light, theme_dark, theme_eyecare);
            ShowOfficeMenuPopup(popup, file_anchor, pal, std::move(opts), 210.0F, AnchorSide::Below);
          }));

  bar.Add(Column {}.With(Frame{.width = 1.0F, .height = 20.0F}, Background(pal.hairline)));
  bar.Add(MiniIconToggle(IconKind::Undo, pal, false, can_undo, [controller] { controller.Undo(); }, 28.0F));
  bar.Add(MiniIconToggle(IconKind::Redo, pal, false, can_redo, [controller] { controller.Redo(); }, 28.0F));
  bar.Add(Column {}.With(Frame{.width = 1.0F, .height = 20.0F}, Background(pal.hairline)));

  bar.Add(MiniToggle("B", pal, style_st.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [controller] { ApplyTextFormatToggle(controller, 0); }, 28.0F));
  bar.Add(MiniToggle("I", pal, style_st.italic, true, FontWeight::SemiBold, FontSlant::Italic, TextDecoration::None,
                     [controller] { ApplyTextFormatToggle(controller, 1); }, 28.0F));
  bar.Add(MiniToggle("U", pal, style_st.underline, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::Underline,
                     [controller] { ApplyTextFormatToggle(controller, 2); }, 28.0F));

  bar.Add(MiniToggle("-", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [controller] { ApplyFontSizeDelta(controller, -1.0); }, 24.0F));
  bar.Add(Text(size_str)
              .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::Medium), pal.ink})
              .With(Padding(EdgeInsets::Symmetric(4.0F, 0.0F))));
  bar.Add(MiniToggle("+", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                     [controller] { ApplyFontSizeDelta(controller, 1.0); }, 24.0F));

  bar.Add(Column {}.With(Frame{.width = 1.0F, .height = 20.0F}, Background(pal.hairline)));

  bar.Add(
      Row {
        Text("+ " + lbl_insert).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Medium), pal.ink}),
      }.With(
          insert_anchor,
          Frame{.height = 28.0F},
          Padding(EdgeInsets::Symmetric(9.0F, 0.0F)),
          Background(pal.surface_alt),
          Border(pal.hairline, 1.0F),
          CornerRadius(6.0F),
          CrossAlign(CrossAxisAlignment::Center),
          TouchRipple(pal),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([popup, insert_anchor, pal, controller, fmt, lbl_table, lbl_equation, lbl_page_break, lbl_comment,
                    lbl_autosum, lbl_add_row, lbl_add_col, lbl_chart, lbl_new_sheet, lbl_new_slide, lbl_dup, lbl_shape] {
            std::vector<OfficeMenuOption> opts;
            if (fmt == DocumentFormat::Docx) {
              opts.push_back({.label = lbl_table, .icon = IconKind::Table,
                              .on_select = [controller] { controller.Word().InsertTable(3, 3); }});
              opts.push_back({.label = lbl_equation, .icon = IconKind::FormulaFx,
                              .on_select = [controller] { controller.Word().InsertEquation("E = mc^2"); }});
              opts.push_back({.label = lbl_page_break, .icon = IconKind::PageBreak,
                              .on_select = [controller] { controller.Word().InsertPageBreak(); }});
              opts.push_back({.label = lbl_comment, .icon = IconKind::Comment,
                              .on_select = [controller] { controller.Word().AddComment("Reviewer", "Note"); }});
            } else if (fmt == DocumentFormat::Xlsx) {
              opts.push_back({.label = lbl_autosum, .icon = IconKind::AutoSum,
                              .on_select = [controller] { controller.Spreadsheet().AutoSumActiveCell(); }});
              opts.push_back({.label = lbl_add_row, .icon = IconKind::RowPlus,
                              .on_select = [controller] { controller.Spreadsheet().InsertRowAtSelection(); }});
              opts.push_back({.label = lbl_add_col, .icon = IconKind::ColPlus,
                              .on_select = [controller] { controller.Spreadsheet().InsertColumnAtSelection(); }});
              opts.push_back({.label = lbl_chart, .icon = IconKind::Chart,
                              .on_select = [controller] { controller.Spreadsheet().InsertChartFromSelection(ChartKind::Bar); }});
              opts.push_back({.label = lbl_new_sheet, .icon = IconKind::SheetPlus,
                              .on_select = [controller] { controller.Spreadsheet().AddSheet(""); }});
            } else if (fmt == DocumentFormat::Pptx) {
              opts.push_back({.label = lbl_new_slide, .icon = IconKind::SlidePlus,
                              .on_select = [controller] { AddDefaultSlide(controller); }});
              opts.push_back({.label = lbl_dup, .icon = IconKind::Duplicate,
                              .on_select = [controller] { controller.Presentation().DuplicateActiveSlide(); }});
              opts.push_back({.label = lbl_shape, .icon = IconKind::TextBox,
                              .on_select = [controller] { controller.Presentation().AddShape(SlideShapeKind::RoundedRect); }});
              opts.push_back({.label = lbl_table, .icon = IconKind::Table,
                              .on_select = [controller] { controller.Presentation().AddTable(3, 3); }});
            }
            ShowOfficeMenuPopup(popup, insert_anchor, pal, std::move(opts), 200.0F, AnchorSide::Below);
          }));

  if (fmt == DocumentFormat::Docx) {
    const bool is_web = (controller.Word().LayoutMode() == WordLayoutMode::WebFlow);
    bar.Add(MiniToggle(is_web ? Tr(strings::mob_a4_page) : Tr(strings::mob_reflow), pal, is_web, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [controller, is_web, scene] {
                         scene.Run(TransitionSpec{FadeTransition{}, TweenSpec{.duration = 0.18}},
                                   [controller, is_web] {
                                     controller.Word().SetLayoutMode(is_web ? WordLayoutMode::PageLayout : WordLayoutMode::WebFlow);
                                   });
                       }, 74.0F));
  } else if (fmt == DocumentFormat::Xlsx) {
    bar.Add(MiniToggle("fx", pal, controller.Spreadsheet().ShowFormulaBar(), true, FontWeight::Bold,
                       FontSlant::Italic, TextDecoration::None,
                       [controller] {
                         controller.Spreadsheet().SetShowFormulaBar(!controller.Spreadsheet().ShowFormulaBar());
                       }, 32.0F));
  } else if (fmt == DocumentFormat::Pptx) {
    bar.Add(MiniToggle(Tr(strings::btn_present), pal, controller.Presentation().IsPresenting(), true, FontWeight::SemiBold,
                       FontSlant::Normal, TextDecoration::None,
                       [controller, scene] {
                         scene.Run(TransitionSpec{ScaleFadeTransition{.incoming_scale = 0.96F}, TweenSpec{.duration = 0.22}},
                                   [controller] {
                                     controller.Presentation().SetPresenting(!controller.Presentation().IsPresenting());
                                   });
                       }, 64.0F));
  }

  bar.Add(Spacer());
  bar.Add(
      Row {
        Text("...").Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::Bold), pal.ink}),
      }.With(
          more_anchor,
          Frame{.width = 30.0F, .height = 28.0F},
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(pal.surface_alt),
          CornerRadius(6.0F),
          TouchRipple(pal),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick([popup, more_anchor, pal, controller, fmt, lbl_align, lbl_track, lbl_gridlines, lbl_freeze, lbl_notes] {
            std::vector<OfficeMenuOption> opts;
            opts.push_back({.label = lbl_align + ": Left", .icon = IconKind::AlignLeft,
                            .on_select = [controller] { ApplyAlign(controller, ParagraphAlign::Left); }});
            opts.push_back({.label = lbl_align + ": Center", .icon = IconKind::AlignCenter,
                            .on_select = [controller] { ApplyAlign(controller, ParagraphAlign::Center); }});
            opts.push_back({.label = lbl_align + ": Right", .icon = IconKind::AlignRight,
                            .on_select = [controller] { ApplyAlign(controller, ParagraphAlign::Right); }});
            opts.push_back({.is_divider = true});
            if (fmt == DocumentFormat::Docx) {
              opts.push_back({.label = lbl_track, .icon = IconKind::TrackEdit,
                              .checked = controller.Word().TrackChangesRecording(),
                              .on_select = [controller] {
                                controller.Word().SetTrackChangesRecording(!controller.Word().TrackChangesRecording());
                              }});
            } else if (fmt == DocumentFormat::Xlsx) {
              opts.push_back({.label = lbl_gridlines, .icon = IconKind::Grid,
                              .checked = controller.Spreadsheet().ShowGridLines(),
                              .on_select = [controller] {
                                controller.Spreadsheet().SetShowGridLines(!controller.Spreadsheet().ShowGridLines());
                              }});
              opts.push_back({.label = lbl_freeze, .icon = IconKind::Freeze,
                              .on_select = [controller] { controller.Spreadsheet().ToggleFreezeTopRow(); }});
            } else if (fmt == DocumentFormat::Pptx) {
              opts.push_back({.label = lbl_notes, .icon = IconKind::Notes,
                              .checked = controller.Presentation().ShowSpeakerNotes(),
                              .on_select = [controller] {
                                controller.Presentation().SetShowSpeakerNotes(!controller.Presentation().ShowSpeakerNotes());
                              }});
            }
            ShowOfficeMenuPopup(popup, more_anchor, pal, std::move(opts), 210.0F, AnchorSide::Below);
          }));

  return Row { std::move(bar) }
      .Key("office.ribbon.medium")
      .With(
          Frame{.height = 42.0F},
          Spacing(6.0F),
          Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
          Background(pal.surface),
          Border(pal.hairline, 1.0F),
          CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
View BuildCompactTopBarView(OfficeController controller, OfficeRibbonCallbacks callbacks) {
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  return Theme {
      MakeSheetTheme(pal),
      CompactTopBarInner(std::move(controller), std::move(callbacks)),
  };
}

[[huxerui::composable]]
View BuildMediumStatusBarView(OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficeThemeMode theme_mode = controller.ThemeMode();
  const OfficePalette pal = PaletteFor(fmt, theme_mode);
  const DocumentStats st = controller.Stats();
  const float zoom = controller.Zoom();
  const int pct = static_cast<int>(std::round(zoom * 100.0F));

  std::string summary;
  if (fmt == DocumentFormat::Docx) {
    summary = UseString(StringVariant::Format(strings::status_word_fmt, controller.Word().ActivePage(),
                                              controller.Word().PageCount(), st.word_count, st.paragraph_count));
  } else if (fmt == DocumentFormat::Xlsx) {
    summary = UseString(StringVariant::Format(strings::status_sheet_fmt, st.sheet_count, st.cell_count));
  } else if (fmt == DocumentFormat::Pptx) {
    const SlideVisualTheme t = ResolveSlideTheme(controller.Presentation().Theme());
    summary = UseString(StringVariant::Format(strings::status_slide_fmt,
                                              controller.Presentation().ActiveSlideIndex() + 1,
                                              std::max<std::size_t>(1, st.slide_count), Tr(t.name)));
  } else {
    summary = Tr(strings::status_ready);
  }

  return Row {
    Text(summary)
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
        .With(Grow()),
    MiniIconToggle(IconKind::ZoomMinus, pal, false, zoom > 0.51F, [controller] { controller.ZoomOut(); }, 22.0F),
    MiniToggle(std::to_string(pct) + "%", pal, false, true, FontWeight::Medium, FontSlant::Normal,
               TextDecoration::None, [controller] { controller.ResetZoom(); }, 44.0F),
    MiniIconToggle(IconKind::ZoomPlus, pal, false, zoom < 2.99F, [controller] { controller.ZoomIn(); }, 22.0F),
  }.Key("office.statusbar.medium")
      .With(
          Frame{.height = 26.0F},
          Spacing(6.0F),
          Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
          Background(pal.chrome_bg),
          Border(pal.hairline, 1.0F),
          CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
View BuildCompactBottomBarView(OfficeController controller) {
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  return Theme {
      MakeSheetTheme(pal),
      CompactBottomBarInner(std::move(controller)),
  };
}

[[huxerui::composable]]
View BuildCompactImeAccessoryBarView(OfficeController controller,
                                     std::optional<ViewHandle> editor_focus_anchor,
                                     std::function<Rect(float)> editor_bar_anchor_rect) {
  return CompactImeAccessoryBarInner(std::move(controller), std::move(editor_focus_anchor),
                                     std::move(editor_bar_anchor_rect));
}

[[huxerui::composable]]
View BuildCompactSearchBarView(OfficeController controller, std::function<void()> on_close) {
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  auto query_val = UseState(TextEditingValue::FromText(controller.SearchQuery()));
  auto replace_val = UseState(TextEditingValue::FromText(""));
  auto show_replace = UseState(false);
  auto replaced_count = UseState<std::optional<std::size_t>>(std::nullopt);
  auto query_handle = UseViewHandle();
  auto win = UseWindow();

  Lifecycle([query_handle] { query_handle.RequestFocus(); });

  const SearchOptions cur_opts = controller.ActiveSearchOptions();
  auto toggle_opt = [controller, query_val, replaced_count](bool SearchOptions::*field) {
    auto options = controller.ActiveSearchOptions();
    options.*field = !(options.*field);
    if (field == &SearchOptions::use_regex && options.use_regex) options.use_wildcards = false;
    if (field == &SearchOptions::use_wildcards && options.use_wildcards) options.use_regex = false;
    replaced_count = std::nullopt;
    controller.SetSearchQuery(query_val->text, options);
  };

  auto close_search = [controller, query_val, replace_val, replaced_count, win, on_close] {
    query_val = TextEditingValue::FromText("");
    replace_val = TextEditingValue::FromText("");
    replaced_count = std::nullopt;
    controller.SetSearchQuery("", controller.ActiveSearchOptions());
    win.HideKeyboard();
    if (on_close) on_close();
  };

  const auto matches = controller.SearchMatches();
  const std::size_t active = controller.ActiveSearchMatchIndex();
  std::string badge = query_val->text.empty() ? std::string{} : Tr(strings::no_results);
  if (!matches.empty()) {
    badge = std::to_string(active + 1) + "/" + std::to_string(matches.size());
  }
  if (const std::optional<std::size_t> rc = replaced_count; rc.has_value()) {
    badge = UseString(StringVariant::Format(strings::replaced_fmt, *rc));
  }

  const bool expanded = show_replace;
  auto input_theme = CompactInputTheme(pal.accent, false, 12.5F, FontWeight::Regular, pal.ink, 32.0F);

  Views rows;
  Views top_items;
  top_items.Add(
      Row {
        OfficeIcon(IconKind::ChevronLeft, pal.ink, 16.0F),
      }.Key("office.mobile.search.back")
          .With(
              Frame{.width = 32.0F, .height = 32.0F},
              MainAlign(MainAxisAlignment::Center),
              CrossAlign(CrossAxisAlignment::Center),
              CornerRadius(8.0F),
              TouchRipple(pal),
              PointerCursor(PointerCursorKind::Hand))
          .OnClick(close_search));
  top_items.Add(
      Theme(input_theme,
            TextField(query_val)
                .Placeholder(Tr(strings::search_placeholder))
                .OnChanged([controller, query_val, replaced_count](const TextEditingValue& v) {
                  query_val = v;
                  replaced_count = std::nullopt;
                  controller.SetSearchQuery(v.text, controller.ActiveSearchOptions());
                })
                .OnSubmitted([controller] { controller.NextSearchMatch(); })
                .With(query_handle, Grow())));
  if (!badge.empty()) {
    top_items.Add(Text(badge).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Medium),
                                              matches.empty() ? pal.ink_muted : pal.accent_ink}));
  }
  top_items.Add(MiniIconToggle(IconKind::ChevronLeft, pal, false, !matches.empty(),
                               [controller] { controller.PrevSearchMatch(); }, 28.0F));
  top_items.Add(MiniIconToggle(IconKind::ChevronRight, pal, false, !matches.empty(),
                               [controller] { controller.NextSearchMatch(); }, 28.0F));
  top_items.Add(MiniIconToggle(expanded ? IconKind::ChevronUp : IconKind::ChevronDown, pal, expanded, true,
                               [show_replace, expanded] { show_replace = !expanded; }, 28.0F));

  rows.Add(Row { std::move(top_items) }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)));

  if (expanded) {
    rows.Add(
        Column {
          Row {
            Theme(input_theme,
                  TextField(replace_val)
                      .Placeholder(Tr(strings::replace_placeholder))
                      .OnChanged([replace_val](const TextEditingValue& v) { replace_val = v; })
                      .With(Grow())),
            MiniToggle(Tr(strings::replace_one), pal, false, !query_val->text.empty() && !matches.empty(),
                       FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [controller, query_val, replace_val, replaced_count] {
                         if (!query_val->text.empty() && controller.ReplaceCurrentSearchMatch(replace_val->text)) {
                           replaced_count = std::size_t{1};
                         }
                       }, 58.0F),
            MiniToggle(Tr(strings::replace_all), pal, false, !query_val->text.empty(),
                       FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [controller, query_val, replace_val, replaced_count] {
                         if (!query_val->text.empty()) {
                           replaced_count = controller.ReplaceAll(
                               query_val->text, replace_val->text, controller.ActiveSearchOptions());
                         }
                       }, 74.0F),
          }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
          Row {
            MiniToggle("Aa", pal, cur_opts.case_sensitive, true, FontWeight::SemiBold, FontSlant::Normal,
                       TextDecoration::None, [toggle_opt] { toggle_opt(&SearchOptions::case_sensitive); }, 30.0F),
            MiniToggle("W", pal, cur_opts.whole_word, true, FontWeight::SemiBold, FontSlant::Normal,
                       TextDecoration::None, [toggle_opt] { toggle_opt(&SearchOptions::whole_word); }, 28.0F),
            MiniToggle(".*", pal, cur_opts.use_regex, true, FontWeight::SemiBold, FontSlant::Normal,
                       TextDecoration::None, [toggle_opt] { toggle_opt(&SearchOptions::use_regex); }, 30.0F),
            MiniToggle(Tr(strings::grp_comments), pal, cur_opts.search_comments, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [toggle_opt] { toggle_opt(&SearchOptions::search_comments); }, 82.0F),
          }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.Key("office.mobile.search.replace_pane")
            .With(
                Spacing(6.0F),
                CrossAlign(CrossAxisAlignment::Stretch),
                Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
                    .Opacity(0.0F, 1.0F)
                    .Offset({0.0F, -6.0F}, {})));
  }

  return Column { std::move(rows) }
      .Key("office.search.compact")
      .With(
          Spacing(6.0F),
          Padding(EdgeInsets::Symmetric(8.0F, 6.0F)),
          Background(pal.surface),
          Border(pal.hairline, 1.0F),
          CrossAlign(CrossAxisAlignment::Stretch),
          Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.2, .easing = Easing::EaseOut})}
              .Opacity(0.0F, 1.0F)
              .Offset({0.0F, -10.0F}, {}))
      .On<ViewEvents::BackRequested>(close_search)
      .On<ViewEvents::KeyIntercept>([close_search](const KeyEvent& ev) {
        if (ev.type == KeyEventType::Down && ev.key == Key::Escape) {
          close_search();
          return true;
        }
        return false;
      });
}

[[huxerui::composable]]
View BuildCompactFormulaBarView(OfficeController controller) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Xlsx, controller.ThemeMode());
  const CellSelection sel = controller.Spreadsheet().ActiveCellSelection();
  const std::string addr = sel.Address();
  const bool pick_active = controller.Spreadsheet().IsFormulaReferencePickActive();
  const std::string live_text = pick_active
                                    ? controller.Spreadsheet().ActiveFormulaDraft()
                                    : controller.Spreadsheet().ActiveFormulaBarText();
  auto synced_key = UseState<std::string>("");
  auto draft_val = UseState(TextEditingValue::FromText(live_text));
  auto fx_focused = UseState(false);
  auto fx_input_handle = UseViewHandle();
  auto win = UseWindow();

  const std::string sync_sig = addr + "|" + live_text;
  const std::string prev_sync = synced_key;
  if (prev_sync != sync_sig) {
    synced_key = sync_sig;
    draft_val = TextEditingValue::FromText(live_text);
  }

  const bool show_chips = static_cast<bool>(fx_focused) || pick_active;

  static constexpr std::array<const char*, 8> kQuickChips = {
      "=", "SUM(", "AVERAGE(", "IF(", "XLOOKUP(", "$", ":", ",",
  };

  auto commit = [controller, draft_val, fx_focused, win] {
    controller.Spreadsheet().CommitFormulaBar(draft_val->text);
    controller.Spreadsheet().SetFormulaEditingDraft(false, {});
    fx_focused = false;
    win.HideKeyboard();
  };
  auto cancel_fx = [controller, fx_focused, win] {
    controller.Spreadsheet().SetFormulaEditingDraft(false, {});
    fx_focused = false;
    win.HideKeyboard();
  };
  auto input_theme = CompactInputTheme(pal.accent, false, 12.5F, FontWeight::Regular, pal.ink, 30.0F);

  Views bar_rows;
  if (show_chips) {
    Views chip_row;
    for (const char* tok : kQuickChips) {
      std::string token(tok);
      chip_row.Add(
          Row {
            Text(token).Style(TextStyle{Font::Monospace(11.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
          }.Key("office.mobile.fx.chip." + token)
              .With(
                  Frame{.height = 28.0F},
                  Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                  CrossAlign(CrossAxisAlignment::Center),
                  Background(pal.accent_soft),
                  Border(pal.accent_border, 1.0F),
                  CornerRadius(14.0F),
                  TouchRipple(pal),
                  PointerCursor(PointerCursorKind::Hand))
              .OnClick([controller, draft_val, synced_key, addr, token, fx_input_handle] {
                std::string cur = draft_val->text;
                if (token == "=" && cur.empty()) {
                  cur = "=";
                } else if (cur.empty() && token != "=" && token != "$" && token != ":" && token != ",") {
                  cur = "=" + token;
                } else {
                  cur += token;
                }
                draft_val = TextEditingValue::FromText(cur);
                synced_key = addr + "|" + cur;
                if (!cur.empty() && cur.front() == '=') {
                  controller.Spreadsheet().SetFormulaEditingDraft(true, cur);
                }
                fx_input_handle.RequestFocus();
              }));
    }
    bar_rows.Add(
        ScrollView(Row { std::move(chip_row) }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(8.0F, 4.0F)),
                                                    CrossAlign(CrossAxisAlignment::Center)))
            .ScrollAxis(Axis::Horizontal)
            .Key("office.mobile.fx.chips")
            .With(
                Frame{.height = 36.0F},
                Background(pal.chrome_bg),
                Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
                    .Opacity(0.0F, 1.0F)
                    .Offset({0.0F, 10.0F}, {})));
  }

  bar_rows.Add(
      Row {
        Row {
          Text(addr)
              .LineLimit(1)
              .Overflow(TextOverflow::Ellipsis)
              .Style(TextStyle{Font::Monospace(11.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
        }.With(
            Frame{.width = 56.0F, .height = 30.0F},
            Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(pal.accent_soft),
            CornerRadius(8.0F)),
        Theme(input_theme,
              TextField(draft_val)
                  .Key("office.mobile.fx.input")
                  .Placeholder("fx")
                  .OnChanged([controller, draft_val, synced_key, addr](const TextEditingValue& v) {
                    draft_val = v;
                    synced_key = addr + "|" + v.text;
                    if (!v.text.empty() && v.text.front() == '=') {
                      controller.Spreadsheet().SetFormulaEditingDraft(true, v.text);
                    } else {
                      controller.Spreadsheet().SetFormulaEditingDraft(false, {});
                    }
                  })
                  .OnSubmitted(commit)
                  .With(fx_input_handle, Grow())
                  .On<ViewEvents::FocusChanged>([fx_focused](bool focused) {
                    if (focused) fx_focused = true;
                  })),
        Row {
          OfficeIcon(IconKind::Check, Color::White(), 14.0F),
        }.Key("office.mobile.fx.commit")
            .With(
                Frame{.width = 32.0F, .height = 30.0F},
                MainAlign(MainAxisAlignment::Center),
                CrossAlign(CrossAxisAlignment::Center),
                Background(pal.accent),
                CornerRadius(8.0F),
                TouchRipple(pal, true),
                PointerCursor(PointerCursorKind::Hand))
            .OnClick(commit),
      }.With(
          Spacing(6.0F),
          Padding(EdgeInsets::Symmetric(8.0F, 4.0F)),
          Background(pal.surface),
          Border(pal.hairline, 1.0F),
          CrossAlign(CrossAxisAlignment::Center)));

  View bar = Column { std::move(bar_rows) }
                 .Key("office.mobile.formula_bar")
                 .With(CrossAlign(CrossAxisAlignment::Stretch));
  if (show_chips) {
    bar = std::move(bar)
              .On<ViewEvents::BackRequested>(cancel_fx)
              .On<ViewEvents::KeyIntercept>([cancel_fx](const KeyEvent& ev) {
                if (ev.type == KeyEventType::Down && ev.key == Key::Escape) {
                  cancel_fx();
                  return true;
                }
                return false;
              });
  }
  return bar;
}

[[huxerui::composable]]
View BuildCompactSlideFilmstripView(OfficeController controller, bool editable) {
  const OfficePalette pal = PaletteFor(DocumentFormat::Pptx, controller.ThemeMode());
  const auto* pres = controller.Document() ? controller.Document()->AsPresentation() : nullptr;
  const std::size_t active_idx = controller.Presentation().ActiveSlideIndex();
  const std::size_t total_slides = pres ? pres->slides.size() : 0;

  Views strip;
  if (pres) {
    for (std::size_t i = 0; i < pres->slides.size(); ++i) {
      const bool active = (i == active_idx);
      const std::string title = pres->slides[i].title.empty()
                                    ? ("Slide " + std::to_string(i + 1))
                                    : pres->slides[i].title;
      strip.Add(
          Column {
            Text(std::to_string(i + 1))
                .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::Bold),
                                 active ? pal.accent_ink : pal.ink_muted}),
            Text(title)
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{Font::System(10.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                                 pal.ink}),
          }.Key("office.slide.filmstrip." + std::to_string(i))
              .With(
                  Frame{.width = 88.0F, .height = 50.0F},
                  Spacing(2.0F),
                  Padding(EdgeInsets::Symmetric(7.0F, 5.0F)),
                  Background(active ? pal.accent_soft : pal.surface),
                  Border(active ? pal.accent : pal.hairline, active ? 1.5F : 1.0F),
                  CornerRadius(9.0F),
                  MainAlign(MainAxisAlignment::SpaceBetween),
                  Scale(AnimateTo(active ? 1.0F : 0.94F, SpringSpec{.stiffness = 360.0F, .damping_ratio = 0.82F})),
                  TouchRipple(pal),
                  PointerCursor(PointerCursorKind::Hand))
              .OnClick([controller, i] { controller.Presentation().SetActiveSlide(i); }));
    }
  }
  if (editable) {
    strip.Add(
        Row {
          Text("+").Style(TextStyle{Font::System(16.0F).WithWeight(FontWeight::Bold), pal.accent}),
        }.Key("office.slide.filmstrip.add")
            .With(
                Frame{.width = 44.0F, .height = 50.0F},
                MainAlign(MainAxisAlignment::Center),
                CrossAlign(CrossAxisAlignment::Center),
                Background(pal.surface_alt),
                Border(pal.hairline, 1.0F),
                CornerRadius(9.0F),
                TouchRipple(pal),
                PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller] { AddDefaultSlide(controller); }));
  }

  return Row {
    MiniIconToggle(IconKind::ChevronLeft, pal, false, active_idx > 0,
                   [controller] { controller.Presentation().PrevSlide(); }, 28.0F),
    ScrollView(
        Row { std::move(strip) }.With(
            Spacing(6.0F),
            Padding(EdgeInsets::Symmetric(4.0F, 6.0F)),
            CrossAlign(CrossAxisAlignment::Center)))
        .ScrollAxis(Axis::Horizontal)
        .With(Grow(), Frame{.height = 64.0F}),
    MiniIconToggle(IconKind::ChevronRight, pal, false, total_slides > 0 && active_idx + 1 < total_slides,
                   [controller] { controller.Presentation().NextSlide(); }, 28.0F),
  }.Key("office.slide.filmstrip")
      .With(
          Frame{.height = 64.0F},
          Spacing(4.0F),
          Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
          Background(pal.chrome_bg),
          Border(pal.hairline, 1.0F),
          CrossAlign(CrossAxisAlignment::Center));
}

#undef Tr
} // namespace huxerui::office::internal
