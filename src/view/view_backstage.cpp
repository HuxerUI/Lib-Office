#include "view/view_chrome.h"
#include "core/temporary_file.h"
#include "view/view_surfaces.h"
#include "render/paint.h"

#include <huxerui/huxerui.h>
#include <huxerui_office_resources.h>
#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <sstream>
#include <unordered_set>

namespace huxerui::office::internal {

namespace strings = huxerui_office::strings;
#define Tr(k) UseString(k)

[[huxerui::composable]]
View OfficeBackstageView(OfficeController controller, OfficePalette pal) {
  auto nav_tab = UseState<int>(0);
  auto pw_input = UseState(TextEditingValue::FromText(""));
  const int cur_nav = nav_tab;
  const OfficeThemeMode cur_theme = controller.ThemeMode();
  const bool is_protected = controller.IsPasswordProtected();
  const DocumentStats st = controller.Stats();
  const OfficeDocument* doc = controller.Document();
  const auto recents = controller.RecentDocuments();

  auto nav_item = [&](int idx, std::string lbl) -> View {
    const bool active = (cur_nav == idx);
    return Row {
      Text(std::move(lbl)).Style(TextStyle{
          Font::System(12.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
          Color::White()}),
    }.With(
        Padding(EdgeInsets::Symmetric(14.0F, 9.0F)),
        Background(active ? Color::Rgb(255, 255, 255, 0.22F) : Color::Transparent()),
        CornerRadius(6.0F),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([nav_tab, idx] { nav_tab = idx; });
  };

  View sidebar = Column {
    Row {
      OfficeIcon(IconKind::ChevronLeft, Color::White(), 14.0F),
      Text(Tr(strings::bs_close)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
    }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(12.0F, 9.0F)),
           Background(Color::Rgb(255, 255, 255, 0.14F)), CornerRadius(6.0F),
           CrossAlign(CrossAxisAlignment::Center), PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller] { controller.SetBackstageOpen(false); }),
    Column {}.With(Frame{.height = 10.0F}),
    nav_item(0, Tr(strings::bs_new)),
    nav_item(1, Tr(strings::bs_recent)),
    nav_item(2, Tr(strings::bs_info)),
    Row {
      OfficeIcon(IconKind::Printer, Color::White(), 13.0F),
      Text(Tr(strings::menu_print_preview))
          .Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Regular), Color::White()}),
    }.With(
        Spacing(8.0F),
        Padding(EdgeInsets::Symmetric(14.0F, 9.0F)),
        CrossAlign(CrossAxisAlignment::Center),
        CornerRadius(6.0F),
        PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller] { controller.SetPrintPreviewOpen(true); }),
    Spacer(),
    Text(Tr(strings::bs_theme)).Style(TextStyle{Font::System(10.5F), Color::Rgb(255, 255, 255, 0.72F)}),
    [&]() -> View {
      auto theme_pill = [&](std::string lbl, OfficeThemeMode tm) -> View {
        const bool active = (cur_theme == tm);
        return Row {
          Text(std::move(lbl)).Style(TextStyle{
              Font::System(11.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Medium),
              Color::White()}),
        }.With(
            Padding(EdgeInsets::Symmetric(8.0F, 5.0F)),
            Background(active ? Color::Rgb(255, 255, 255, 0.28F) : Color::Rgb(255, 255, 255, 0.10F)),
            Border(active ? Color::Rgb(255, 255, 255, 0.75F) : Color::Rgb(255, 255, 255, 0.22F), 1.0F),
            CornerRadius(5.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller, tm] { controller.SetThemeMode(tm); });
      };
      return Row {
        theme_pill(Tr(strings::theme_light), OfficeThemeMode::Light),
        theme_pill(Tr(strings::theme_dark), OfficeThemeMode::Dark),
        theme_pill(Tr(strings::theme_eyecare), OfficeThemeMode::EyeCare),
      }.With(Spacing(4.0F));
    }(),
  }.With(Frame{.width = 210.0F}, Spacing(6.0F), Padding(16.0F), Background(pal.accent),
         CrossAlign(CrossAxisAlignment::Stretch));

  Views content;
  if (cur_nav == 0) {
    content.Add(Text(Tr(strings::bs_new))
                    .Style(TextStyle{Font::System(18.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
    auto tpl_card = [&](DocumentTemplate tid, std::string key, std::string title, std::string sub, Color badge_col, std::string glyph) -> View {
      return Column {
        Row {
          Text(std::move(glyph)).Style(TextStyle{Font::System(14.0F).WithWeight(FontWeight::Bold), Color::White()}),
        }.With(Frame{.width = 36.0F, .height = 36.0F}, MainAlign(MainAxisAlignment::Center),
               CrossAlign(CrossAxisAlignment::Center), Background(badge_col), CornerRadius(8.0F)),
        Text(std::move(title)).Style(TextStyle{Font::System(13.0F).WithWeight(FontWeight::SemiBold), pal.ink}),
        Text(std::move(sub)).Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
      }.With(Frame{.width = 178.0F, .height = 112.0F}, Spacing(6.0F), Padding(14.0F),
             Background(pal.surface), Border(pal.border_strong, 1.0F), CornerRadius(8.0F),
             PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller, tid, key = std::move(key)] {
            OfficeDocument next = OfficeController::CreateDocumentFromTemplate(tid);
            const std::string title = next.Metadata().title;
            const DocumentFormat f = next.Format();
            controller.Load(std::move(next), title);
            controller.RecordRecentDocument(title, "template:" + key, f);
            controller.SetBackstageOpen(false);
          });
    };
    content.Add(Flow {
      tpl_card(DocumentTemplate::BlankWord, "blank_word", Tr(strings::tpl_blank_word), ".docx", Color::Rgb(43, 87, 154), "W"),
      tpl_card(DocumentTemplate::BusinessReport, "business_report", Tr(strings::tpl_report), ".docx", Color::Rgb(37, 99, 235), "W"),
      tpl_card(DocumentTemplate::BudgetSheet, "budget_sheet", Tr(strings::tpl_budget), ".xlsx", Color::Rgb(33, 115, 70), "X"),
      tpl_card(DocumentTemplate::PitchDeck, "pitch_deck", Tr(strings::tpl_pitch), ".pptx", Color::Rgb(210, 71, 38), "P"),
    }.Key("office.backstage.templates").With(Spacing(12.0F)));
  } else if (cur_nav == 1) {
    content.Add(Row {
      Text(Tr(strings::bs_recent))
          .Style(TextStyle{Font::System(18.0F).WithWeight(FontWeight::SemiBold), pal.ink}).With(Grow()),
      MiniToggle(Tr(strings::bs_clear_recent), pal, false, !recents.empty(), FontWeight::Medium,
                 FontSlant::Normal, TextDecoration::None, [controller] { controller.ClearRecentDocuments(); }, 82.0F),
    }.With(CrossAlign(CrossAxisAlignment::Center)));
    if (recents.empty()) {
      content.Add(Text(Tr(strings::bs_no_recent)).Style(TextStyle{Font::System(12.5F), pal.ink_muted}));
    } else {
      for (const auto& entry : recents) {
        const Color bc = (entry.format == DocumentFormat::Xlsx)
                             ? Color::Rgb(33, 115, 70)
                             : (entry.format == DocumentFormat::Pptx ? Color::Rgb(210, 71, 38) : Color::Rgb(43, 87, 154));
        const char* g = (entry.format == DocumentFormat::Xlsx) ? "X" : (entry.format == DocumentFormat::Pptx ? "P" : "W");
        content.Add(Row {
          Row { Text(g).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Bold), Color::White()}) }
              .With(Frame{.width = 24.0F, .height = 24.0F}, MainAlign(MainAxisAlignment::Center),
                    CrossAlign(CrossAxisAlignment::Center), Background(bc), CornerRadius(5.0F)),
          Column {
            Text(entry.title).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::Medium), pal.ink}),
            Text(entry.path.empty() ? FormatExtName(entry.format) : entry.path)
                .Style(TextStyle{Font::System(10.5F), pal.ink_muted}),
          }.With(Grow(), Spacing(2.0F)),
        }.With(Spacing(10.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
               CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Center)));
      }
    }
  } else {
    content.Add(Text(Tr(strings::bs_info))
                    .Style(TextStyle{Font::System(18.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
    auto info_row = [&](std::string k, std::string v) -> View {
      return Row {
        Text(std::move(k)).Style(TextStyle{Font::System(12.0F), pal.ink_muted}).With(Frame{.width = 120.0F}),
        Text(std::move(v))
            .LineLimit(1)
            .Overflow(TextOverflow::Ellipsis)
            .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Medium), pal.ink})
            .With(Grow()),
      }.With(Padding(EdgeInsets::Symmetric(10.0F, 6.0F)), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(5.0F));
    };
    content.Add(info_row(Tr(strings::insp_title), controller.DisplayName()));
    content.Add(info_row(Tr(strings::insp_format), FormatExtName(controller.Format())));
    if (doc) {
      content.Add(info_row(Tr(strings::insp_author), doc->Metadata().creator.empty() ? "-" : doc->Metadata().creator));
    }
    content.Add(info_row(Tr(strings::word_count_words), std::to_string(st.word_count)));
    content.Add(info_row(Tr(strings::word_count_paragraphs), std::to_string(st.paragraph_count)));

    auto pw_theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 28.0F, {}, pal.surface);
    Views protect_row;
    protect_row.Add(Theme(pw_theme,
                          TextField(pw_input)
                              .Placeholder(Tr(strings::bs_protect_placeholder))
                              .OnChanged([pw_input](const TextEditingValue& v) { pw_input = v; })
                              .OnSubmitted([controller, pw_input] {
                                if (!pw_input->text.empty()) {
                                  controller.SetDocumentPassword(pw_input->text);
                                  pw_input = TextEditingValue::FromText("");
                                }
                              })
                              .With(Grow())));
    protect_row.Add(Row {
      Text(Tr(strings::bs_protect_set))
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
    }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.accent), CornerRadius(4.0F),
           PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller, pw_input] {
          if (!pw_input->text.empty()) {
            controller.SetDocumentPassword(pw_input->text);
            pw_input = TextEditingValue::FromText("");
          }
        }));
    if (is_protected) {
      protect_row.Add(MiniToggle(Tr(strings::bs_protect_remove), pal, false, true, FontWeight::Medium,
                                 FontSlant::Normal, TextDecoration::None,
                                 [controller, pw_input] {
                                   controller.SetDocumentPassword({});
                                   pw_input = TextEditingValue::FromText("");
                                 }, 72.0F));
    }
    content.Add(
        Column {
          Row {
            Text(Tr(strings::bs_protect_title))
                .Style(TextStyle{Font::System(13.5F).WithWeight(FontWeight::SemiBold), pal.ink})
                .With(Grow()),
            Text(is_protected ? Tr(strings::bs_protect_active) : Tr(strings::bs_protect_none))
                .Style(TextStyle{
                    Font::System(11.0F).WithWeight(FontWeight::SemiBold),
                    is_protected ? pal.accent_ink : pal.ink_muted})
                .With(Padding(EdgeInsets::Symmetric(8.0F, 3.0F)),
                      Background(is_protected ? pal.accent_soft : pal.chrome_bg),
                      Border(is_protected ? pal.accent_border : pal.hairline, 1.0F),
                      CornerRadius(4.0F)),
          }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
          Text(Tr(strings::bs_protect_hint))
              .Style(TextStyle{Font::System(11.0F), pal.ink_muted}),
          Row { std::move(protect_row) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)),
        }.With(Spacing(8.0F), Padding(14.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
               CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Stretch)));
  }

  return Row {
    std::move(sidebar),
    ScrollView(Column { std::move(content) }.With(Spacing(12.0F), Padding(24.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), Background(pal.chrome_bg), ScrollBar()),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

[[huxerui::composable]]
View OfficePrintPreviewView(OfficeController controller, OfficePalette pal) {
  auto paper_idx = UseState<int>(0);    // 0: A4, 1: Letter, 2: A3
  auto landscape = UseState<bool>(controller.Format() == DocumentFormat::Pptx);
  auto margin_idx = UseState<int>(0);   // 0: Normal (72), 1: Narrow (36), 2: Wide (96)
  auto page_idx = UseState<std::size_t>(0);
  auto preview_zoom = UseState<float>(0.85F);
  auto tasks = UseTaskScope();
  auto app_handle = UseApplication();
  auto owner_win = UseWindow();
  auto file_picker = UseService<FilePicker>();
  std::shared_ptr<print::PrintService> print_service;
  try {
    print_service = UseService<print::PrintService>();
  } catch (...) {
  }

  const int cur_paper = paper_idx;
  const bool cur_land = landscape;
  const int cur_margin = margin_idx;
  const float cur_zoom = preview_zoom;

  Size portrait_sz{595.3F, 841.9F};
  if (cur_paper == 1) portrait_sz = {612.0F, 792.0F};
  else if (cur_paper == 2) portrait_sz = {841.9F, 1190.6F};
  const Size oriented_sz = cur_land ? Size{portrait_sz.height, portrait_sz.width} : portrait_sz;
  const float m_pt = (cur_margin == 1) ? 36.0F : ((cur_margin == 2) ? 96.0F : 72.0F);
  const float eff_m = (controller.Format() == DocumentFormat::Pptx) ? 24.0F : m_pt;
  const print::PageGeometry geom{
      .paper_size = oriented_sz,
      .printable_area = Rect{eff_m, eff_m, std::max(40.0F, oriented_sz.width - 2.0F * eff_m),
                             std::max(40.0F, oriented_sz.height - 2.0F * eff_m)},
      .orientation = cur_land ? print::Orientation::Landscape : print::Orientation::Portrait,
  };

  auto printable = controller.BuildPrintableDocument();
  std::vector<print::PagePainter> painters;
  if (printable.paginate) {
    auto res = printable.paginate(geom);
    if (res.Succeeded()) painters = std::move(res.Value());
  }
  const std::size_t total_pages = std::max<std::size_t>(1, painters.size());
  const std::size_t cur_page = std::min<std::size_t>(page_idx, total_pages - 1);
  if (page_idx != cur_page) page_idx = cur_page;

  const auto page_of_label = UseString(StringVariant::Format(strings::pp_page_of, cur_page + 1, total_pages));
  const float canvas_w = std::max(120.0F, oriented_sz.width * cur_zoom);
  const float canvas_h = std::max(120.0F, oriented_sz.height * cur_zoom);

  print::PagePainter active_painter = cur_page < painters.size() ? painters[cur_page] : print::PagePainter{};

  View controls = ScrollView(
      Column {
        Row {
          OfficeIcon(IconKind::ChevronLeft, pal.ink, 14.0F),
          Text(Tr(strings::pp_close)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
        }.With(Spacing(6.0F), Padding(EdgeInsets::Symmetric(10.0F, 8.0F)), Background(pal.surface),
               Border(pal.hairline, 1.0F), CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Center),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick([controller] { controller.SetPrintPreviewOpen(false); }),
    Row {
      OfficeIcon(IconKind::Printer, Color::White(), 14.0F),
      Text(Tr(strings::pp_print_now)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
    }.With(Spacing(8.0F), Padding(EdgeInsets::Symmetric(12.0F, 9.0F)), Background(pal.accent), CornerRadius(6.0F),
           MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center),
           PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller, print_service, tasks, owner_win, portrait_sz, cur_land, eff_m] {
          if (!print_service) return;
          print::PrintOptions opts = controller.DefaultPrintOptions();
          opts.settings.paper_size = portrait_sz;
          opts.settings.orientation = cur_land ? print::Orientation::Landscape : print::Orientation::Portrait;
          opts.settings.margins = print::Margins{eff_m, eff_m, eff_m, eff_m};
          tasks.Launch([print_service, owner_win, controller, opts]() -> Task<void> {
            try {
              (void)co_await print_service->ShowDialogAsync(owner_win, controller.BuildPrintableDocument(), opts);
            } catch (...) {
            }
          });
        }),
    Row {
      OfficeIcon(IconKind::FileMenu, pal.accent_ink, 14.0F),
      Text(Tr(strings::btn_export_pdf)).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink}),
    }.With(Spacing(8.0F), Padding(EdgeInsets::Symmetric(12.0F, 8.0F)), Background(pal.accent_soft),
           Border(pal.accent_border, 1.0F), CornerRadius(6.0F),
           MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center),
           PointerCursor(PointerCursorKind::Hand))
        .OnClick([controller, file_picker, tasks, portrait_sz, cur_land, eff_m, app_handle] {
          if (!file_picker->CanSaveFiles()) return;
          PdfExportOptions pdf_opts{
              .landscape = cur_land,
              .page_width_pt = static_cast<double>(portrait_sz.width),
              .page_height_pt = static_cast<double>(portrait_sz.height),
              .margin_pt = static_cast<double>(eff_m),
          };
          tasks.Launch([file_picker, controller, pdf_opts, app_handle]() -> Task<void> {
            std::string base = controller.DisplayName().empty() ? std::string("document") : controller.DisplayName();
            if (const std::size_t dot = base.find_last_of('.'); dot != std::string::npos) base = base.substr(0, dot);
            const std::string pdf_name = base + ".pdf";
            TemporaryFile temporary(app_handle.Directories().temporary_directory, "pdf");
            const auto& tmp_file = temporary.file;
            if (!controller.ExportPdf(tmp_file, pdf_opts).Succeeded()) co_return;
            SaveFileOptions opts{
                .suggested_name = pdf_name,
                .filter = FilePickerFilter{.name = "PDF", .extensions = {"pdf"}},
            };
            (void)co_await file_picker->SaveFileAsync(tmp_file, opts);
          });
        }),
    Text(Tr(strings::pp_paper)).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
    Row {
      MiniToggle("A4", pal, cur_paper == 0, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [paper_idx] { paper_idx = 0; }, 62.0F),
      MiniToggle("Letter", pal, cur_paper == 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [paper_idx] { paper_idx = 1; }, 64.0F),
      MiniToggle("A3", pal, cur_paper == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [paper_idx] { paper_idx = 2; }, 62.0F),
    }.With(Spacing(4.0F)),
    Text(Tr(strings::pp_orient)).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::menu_portrait), pal, !cur_land, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [landscape] { landscape = false; }, 96.0F),
      MiniToggle(Tr(strings::menu_landscape), pal, cur_land, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [landscape] { landscape = true; }, 96.0F),
    }.With(Spacing(4.0F)),
    Text(Tr(strings::pp_margins)).Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
    Row {
      MiniToggle(Tr(strings::pp_margin_normal), pal, cur_margin == 0, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [margin_idx] { margin_idx = 0; }, 62.0F),
      MiniToggle(Tr(strings::pp_margin_narrow), pal, cur_margin == 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [margin_idx] { margin_idx = 1; }, 64.0F),
      MiniToggle(Tr(strings::pp_margin_wide), pal, cur_margin == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [margin_idx] { margin_idx = 2; }, 62.0F),
    }.With(Spacing(4.0F)),
    Row {
      MiniToggle("<", pal, false, cur_page > 0, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [page_idx, cur_page] { if (cur_page > 0) page_idx = cur_page - 1; }, 32.0F),
      Text(page_of_label).Align(TextAlign::Center)
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::Medium), pal.ink}).With(Grow()),
      MiniToggle(">", pal, false, cur_page + 1 < total_pages, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                 [page_idx, cur_page, total_pages] { if (cur_page + 1 < total_pages) page_idx = cur_page + 1; }, 32.0F),
    }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      MiniToggle("60%", pal, std::fabs(cur_zoom - 0.60F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 0.60F; }, 46.0F),
      MiniToggle("85%", pal, std::fabs(cur_zoom - 0.85F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 0.85F; }, 46.0F),
      MiniToggle("100%", pal, std::fabs(cur_zoom - 1.00F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 1.00F; }, 48.0F),
      MiniToggle("125%", pal, std::fabs(cur_zoom - 1.25F) < 0.02F, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [preview_zoom] { preview_zoom = 1.25F; }, 48.0F),
    }.With(Spacing(4.0F)),
  }.With(Spacing(10.0F), Padding(16.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .ScrollAxis(Axis::Vertical)
      .With(Frame{.width = 232.0F}, Background(pal.chrome_bg), Border(pal.hairline, 1.0F), ClipChildren(), ScrollBar());

  View page_stage = ScrollView(
      Column {
        Canvas([active_painter = std::move(active_painter), cur_zoom, geom](PaintContext& paint, Size sz) {
          const Rect b{0.0F, 0.0F, sz.width, sz.height};
          paint.DrawRect(b, Color::White());
          if (active_painter) {
            paint.PushClip(b);
            paint.PushTransform(Transform2D{.m11 = cur_zoom, .m22 = cur_zoom});
            paint.PushClip(geom.printable_area);
            active_painter(paint);
            paint.PopClip();
            paint.PopTransform();
            paint.PopClip();
          }
          paint.DrawBorder(b, Color::Rgb(186, 194, 206), StrokeStyle{.width = 1.0F});
        }).With(
            Frame{.width = canvas_w, .height = canvas_h},
            Shadow{.color = Color::Rgb(15, 23, 42, 0.16F), .blur_radius = 16.0F}),
      }.With(Padding(28.0F), MainAlign(MainAxisAlignment::Center), CrossAlign(CrossAxisAlignment::Center)))
      .ScrollBothAxes()
      .FillViewport()
      .Key("office.print_preview.stage")
      .With(Grow(), Background(pal.desk_bg), ScrollBar());

  return Row {
    std::move(controls),
    std::move(page_stage),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

#undef Tr

} // namespace huxerui::office::internal
