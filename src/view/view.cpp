#include <huxerui/office/view.h>

#include "controller/controller_access.h"
#include "core/document_text.h"
#include "render/paint.h"
#include "core/text_util.h"
#include "view/view_chrome.h"
#include "view/view_mobile.h"
#include "view/view_surfaces.h"

#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/color.h>
#include <huxerui/event.h>
#include <huxerui/file.h>
#include <huxerui/huxerui.h>
#include <huxerui/markdown.h>
#include <huxerui/paint.h>
#include <huxerui/presentation.h>
#include <huxerui/resource.h>
#include <huxerui/scroll.h>
#include <huxerui/text.h>
#include <huxerui/text_input.h>
#include <huxerui/theme.h>
#include <huxerui/transfer.h>
#include <huxerui/virtual_layout.h>

#include <algorithm>
#include <array>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <functional>
#include <memory>
#include <optional>
#include <sstream>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

namespace huxerui::office {

using namespace huxerui;
using namespace huxerui::office::internal;
namespace strings = huxerui_office::strings;
#define Tr(k) UseString(k)

namespace {

[[huxerui::composable]]
View BuildExpandedSearchBarView(OfficeController controller, std::function<void()> on_close) {
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  auto query_val = UseState(TextEditingValue::FromText(controller.SearchQuery()));
  auto replace_val = UseState(TextEditingValue::FromText(""));
  auto replaced_count = UseState<std::optional<std::size_t>>(std::nullopt);
  const SearchOptions cur_opts = controller.ActiveSearchOptions();
  auto toggle = [controller, query_val, replaced_count](bool SearchOptions::*field) {
    auto options = controller.ActiveSearchOptions();
    options.*field = !(options.*field);
    if (field == &SearchOptions::use_regex && options.use_regex) options.use_wildcards = false;
    if (field == &SearchOptions::use_wildcards && options.use_wildcards) options.use_regex = false;
    replaced_count = std::nullopt;
    controller.SetSearchQuery(query_val->text, options);
  };
  auto close_search = [controller, query_val, replace_val, replaced_count, on_close] {
    query_val = TextEditingValue::FromText("");
    replace_val = TextEditingValue::FromText("");
    replaced_count = std::nullopt;
    controller.SetSearchQuery("", controller.ActiveSearchOptions());
    if (on_close) on_close();
  };
  const auto matches = controller.SearchMatches();
  const std::size_t active = controller.ActiveSearchMatchIndex();
  const bool comment_hit = active < matches.size() && matches[active].kind != SearchMatchKind::Content;

  std::string badge = Tr(strings::no_results);
  if (!matches.empty()) {
    badge = std::to_string(active + 1) + " / " + std::to_string(matches.size());
  }
  const std::optional<std::size_t> rc = replaced_count;
  if (rc.has_value()) {
    badge = UseString(StringVariant::Format(strings::replaced_fmt, *rc));
  }

  auto theme = CompactInputTheme(pal.accent, false, 12.0F, FontWeight::Regular, pal.ink, 24.0F);
  return Row {
    OfficeIcon(IconKind::Search, pal.ink_secondary, 14.0F),
    Theme(theme,
          TextField(query_val)
              .Placeholder(Tr(strings::search_placeholder))
              .OnChanged([controller, query_val, replaced_count](const TextEditingValue& v) {
                query_val = v;
                replaced_count = std::nullopt;
                controller.SetSearchQuery(v.text, controller.ActiveSearchOptions());
              })
              .OnSubmitted([controller] { controller.NextSearchMatch(); })
              .With(Frame{.width = 148.0F})),
    MiniToggle("Aa", pal, cur_opts.case_sensitive, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::case_sensitive); }, 26.0F),
    MiniToggle("W", pal, cur_opts.whole_word, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::whole_word); }, 24.0F),
    MiniToggle(".*", pal, cur_opts.use_regex, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::use_regex); }, 26.0F),
    MiniToggle("*?", pal, cur_opts.use_wildcards, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::use_wildcards); }, 26.0F),
    MiniToggle(Tr(strings::grp_comments), pal, cur_opts.search_comments, true, FontWeight::Medium, FontSlant::Normal,
               TextDecoration::None, [toggle] { toggle(&SearchOptions::search_comments); }, 64.0F),
    Text(badge)
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(11.0F), matches.empty() ? pal.ink_muted : pal.accent_ink})
        .With(Frame{.max_width = 76.0F}),
    MiniIconToggle(IconKind::ChevronLeft, pal, false, !matches.empty(), [controller] { controller.PrevSearchMatch(); }, 22.0F),
    MiniIconToggle(IconKind::ChevronRight, pal, false, !matches.empty(), [controller] { controller.NextSearchMatch(); }, 22.0F),
    Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)),
    Theme(theme,
          TextField(replace_val)
              .Placeholder(Tr(strings::replace_placeholder))
              .OnChanged([replace_val](const TextEditingValue& v) { replace_val = v; })
              .With(Frame{.width = 128.0F})),
    MiniToggle(Tr(strings::replace_one), pal, false, !query_val->text.empty() && !matches.empty(), FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [controller, query_val, replace_val, replaced_count] {
                 if (!query_val->text.empty()) {
                   if (controller.ReplaceCurrentSearchMatch(replace_val->text)) {
                     replaced_count = std::size_t{1};
                   }
                 }
               }, 52.0F),
    MiniToggle(Tr(strings::replace_all), pal, false, !query_val->text.empty(), FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [controller, query_val, replace_val, replaced_count] {
                 if (!query_val->text.empty()) {
                   replaced_count = controller.ReplaceAll(
                       query_val->text, replace_val->text, controller.ActiveSearchOptions());
                 }
               }, 72.0F),
    Text(comment_hit ? matches[active].snippet : std::string{})
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
        .With(Grow()),
    MiniIconToggle(IconKind::Close, pal, false, true, close_search, 22.0F).Key("office.search.close"),
  }.Key("office.search.bar").With(
      Frame{.height = 36.0F},
      Spacing(5.0F),
      Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
      ClipChildren(),
      CrossAlign(CrossAxisAlignment::Center))
      .On<ViewEvents::BackRequested>(close_search)
      .On<ViewEvents::KeyIntercept>([close_search](const KeyEvent& ev) {
        if (ev.type == KeyEventType::Down && ev.key == Key::Escape) {
          close_search();
          return true;
        }
        return false;
      });
}

} // namespace

[[huxerui::composable]]
View OfficeSearchBar(OfficeController controller, std::function<void()> on_close) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const ViewportClass vp = ResolveOfficeViewport(controller);
  if (vp != ViewportClass::Expanded) {
    return BuildCompactSearchBarView(std::move(controller), std::move(on_close));
  }
  return BuildExpandedSearchBarView(std::move(controller), std::move(on_close));
}

namespace {

struct ZoomSliderModifier;

class ZoomSliderExtension final : public NodeExtension {
public:
  ZoomSliderExtension(ViewNode&, const ZoomSliderModifier& mod);

  void Update(ViewNode&, const ZoomSliderModifier& mod);

  bool HitTest(ViewNode& node, Point pt) const override {
    return node.IsEnabled() && node.ContentBounds().Contains(pt);
  }

  PointerResult OnPointer(ViewNode& node, const PointerEvent& ev) override {
    const Rect b = node.ContentBounds();
    auto apply_x = [&](float px) {
      const float usable = std::max(8.0F, b.width - 8.0F);
      const float norm = std::clamp((px - 4.0F) / usable, 0.0F, 1.0F);
      const float next_zoom = std::round((0.5F + norm * 2.5F) * 20.0F) / 20.0F;
      controller_.SetZoom(next_zoom);
      InvalidatePaint();
    };
    if (ev.type == PointerEventType::Down &&
        (ev.changed_button == PointerButton::Primary || ev.changed_button == PointerButton::None)) {
      dragging_ = true;
      apply_x(ev.position.x);
      return PointerResult::Handled;
    }
    if (ev.type == PointerEventType::Move && dragging_) {
      apply_x(ev.position.x);
      return PointerResult::Handled;
    }
    if ((ev.type == PointerEventType::Up || ev.type == PointerEventType::Cancel) && dragging_) {
      dragging_ = false;
      return PointerResult::Handled;
    }
    return PointerResult::Ignored;
  }

  void PaintAboveContent(const ViewNode& node, PaintContext& p) const override {
    const Rect b = node.ContentBounds();
    const float norm = std::clamp((zoom_ - 0.5F) / 2.5F, 0.0F, 1.0F);
    const float y = b.y + b.height * 0.5F;
    const float x0 = b.x + 4.0F;
    const float x1 = b.x + b.width - 4.0F;
    const float x = x0 + norm * std::max(0.0F, x1 - x0);
    const float x_100 = x0 + ((1.0F - 0.5F) / 2.5F) * std::max(0.0F, x1 - x0);
    p.DrawLine({x0, y}, {x1, y}, track_color_, StrokeStyle{.width = 2.0F, .cap = StrokeCap::Round});
    p.DrawLine({x_100, y - 4.0F}, {x_100, y + 4.0F}, track_color_, StrokeStyle{.width = 1.1F});
    p.DrawLine({x0, y}, {x, y}, accent_color_, StrokeStyle{.width = 2.0F, .cap = StrokeCap::Round});
    p.DrawCircle({x, y}, 4.5F, accent_color_);
  }

private:
  OfficeController controller_;
  float zoom_ = 1.0F;
  Color accent_color_;
  Color track_color_;
  bool dragging_ = false;
};

struct ZoomSliderModifier {
  using Extension = ZoomSliderExtension;
  OfficeController controller;
  float zoom = 1.0F;
  Color accent_color;
  Color track_color;
  bool operator==(const ZoomSliderModifier&) const = default;
};

ZoomSliderExtension::ZoomSliderExtension(ViewNode&, const ZoomSliderModifier& mod)
    : controller_(mod.controller), zoom_(mod.zoom), accent_color_(mod.accent_color), track_color_(mod.track_color) {}

void ZoomSliderExtension::Update(ViewNode&, const ZoomSliderModifier& mod) {
  controller_ = mod.controller;
  if (std::fabs(zoom_ - mod.zoom) > 0.001F || accent_color_ != mod.accent_color || track_color_ != mod.track_color) {
    zoom_ = mod.zoom;
    accent_color_ = mod.accent_color;
    track_color_ = mod.track_color;
    InvalidatePaint();
  }
}

[[huxerui::composable]]
View BuildExpandedStatusBarView(OfficeController controller) {
  const DocumentFormat fmt = controller.Format();
  const OfficeThemeMode theme_mode = controller.ThemeMode();
  const OfficePalette pal = PaletteFor(fmt, theme_mode);
  const DocumentStats st = controller.Stats();
  const float zoom = controller.Zoom();
  auto popup = UsePopup();
  auto wc_anchor = UseViewHandle();

  std::string left_summary;
  if (fmt == DocumentFormat::Docx) {
    left_summary = UseString(StringVariant::Format(
        strings::status_word_fmt,
        controller.Word().ActivePage(),
        controller.Word().PageCount(),
        st.word_count,
        st.paragraph_count));
  } else if (fmt == DocumentFormat::Xlsx) {
    left_summary = Tr(strings::status_ready) + "  |  " +
                   UseString(StringVariant::Format(strings::status_sheet_fmt, st.sheet_count, st.cell_count));
    const SelectionMetrics m = controller.Spreadsheet().ActiveSelectionMetrics();
    if (m.numeric_count > 0) {
      left_summary += "  |  " + UseString(StringVariant::Format(
                                    strings::status_metrics_fmt,
                                    FormatMetricNum(m.sum), FormatMetricNum(m.average), m.non_empty_count));
    }
  } else if (fmt == DocumentFormat::Pptx) {
    const SlideVisualTheme t = ResolveSlideTheme(controller.Presentation().Theme());
    left_summary = UseString(StringVariant::Format(
        strings::status_slide_fmt,
        controller.Presentation().ActiveSlideIndex() + 1,
        std::max<std::size_t>(1, st.slide_count),
        Tr(t.name)));
  } else {
    left_summary = Tr(strings::status_ready);
  }

  const bool dirty = controller.IsDirty();
  const int pct = static_cast<int>(std::round(zoom * 100.0F));

  Views right_items;
  if (fmt == DocumentFormat::Docx) {
    const bool is_page = (controller.Word().LayoutMode() == WordLayoutMode::PageLayout);
    const WordPageViewMode pvm = controller.Word().PageView();
    right_items.Add(MiniIconToggle(IconKind::PageLayout, pal, is_page && pvm == WordPageViewMode::SinglePage, true,
                                   [controller] {
                                     controller.Word().SetLayoutMode(WordLayoutMode::PageLayout);
                                     controller.Word().SetPageView(WordPageViewMode::SinglePage);
                                   }, 24.0F));
    right_items.Add(MiniToggle(Tr(strings::status_dual), pal, is_page && pvm == WordPageViewMode::DualPage, true, FontWeight::SemiBold,
                               FontSlant::Normal, TextDecoration::None,
                               [controller] {
                                 controller.Word().SetLayoutMode(WordLayoutMode::PageLayout);
                                 controller.Word().SetPageView(WordPageViewMode::DualPage);
                               }, 32.0F));
    right_items.Add(MiniToggle(Tr(strings::status_fit), pal, is_page && pvm == WordPageViewMode::FitWidth, true, FontWeight::Medium,
                               FontSlant::Normal, TextDecoration::None,
                               [controller] {
                                 controller.Word().SetLayoutMode(WordLayoutMode::PageLayout);
                                 controller.Word().SetPageView(WordPageViewMode::FitWidth);
                               }, 36.0F));
    right_items.Add(MiniIconToggle(IconKind::WebLayout, pal, !is_page, true,
                                   [controller] { controller.Word().SetLayoutMode(WordLayoutMode::WebFlow); }, 24.0F));
  } else if (fmt == DocumentFormat::Pptx) {
    right_items.Add(MiniIconToggle(IconKind::Notes, pal, controller.Presentation().ShowSpeakerNotes(), true,
                                   [controller] { controller.Presentation().SetShowSpeakerNotes(!controller.Presentation().ShowSpeakerNotes()); }, 24.0F));
    right_items.Add(MiniIconToggle(IconKind::Sorter, pal, controller.Presentation().SlideSorterMode(), true,
                                   [controller] { controller.Presentation().SetSlideSorterMode(!controller.Presentation().SlideSorterMode()); }, 24.0F));
    right_items.Add(MiniIconToggle(IconKind::Play, pal, controller.Presentation().IsPresenting(), true,
                                   [controller] { controller.Presentation().SetPresenting(!controller.Presentation().IsPresenting()); }, 24.0F));
  }
  const std::string theme_lbl = (theme_mode == OfficeThemeMode::Dark)
                                    ? Tr(strings::theme_dark)
                                    : (theme_mode == OfficeThemeMode::EyeCare ? Tr(strings::theme_eyecare)
                                                                              : Tr(strings::theme_light));
  right_items.Add(MiniToggle(theme_lbl, pal, theme_mode != OfficeThemeMode::Light, true, FontWeight::Regular,
                             FontSlant::Normal, TextDecoration::None,
                             [controller, theme_mode] {
                               const auto next = static_cast<OfficeThemeMode>((static_cast<int>(theme_mode) + 1) % 3);
                               controller.SetThemeMode(next);
                             }, 56.0F));
  right_items.Add(MiniIconToggle(IconKind::ZoomMinus, pal, false, true, [controller] { controller.ZoomOut(); }, 22.0F));
  right_items.Add(
      Column {}.With(Frame{.width = 96.0F, .height = 18.0F},
                     PointerCursor(PointerCursorKind::Hand),
                     ZoomSliderModifier{controller, zoom, pal.accent, pal.border_strong}));
  right_items.Add(MiniIconToggle(IconKind::ZoomPlus, pal, false, true, [controller] { controller.ZoomIn(); }, 22.0F));
  right_items.Add(
      Text(std::to_string(pct) + "%")
          .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
          .With(Frame{.width = 38.0F}, PointerCursor(PointerCursorKind::Hand))
          .OnClick([controller] { controller.ResetZoom(); }));

  const OfficeDocument* doc = controller.Document();
  const std::size_t n_pages = controller.Word().PageCount();
  const std::size_t n_comments = (doc && doc->AsWord()) ? doc->AsWord()->comments.size() : 0;
  const std::size_t n_revs = (doc && doc->AsWord()) ? doc->AsWord()->tracked_changes.size() : 0;

  return Row {
    Row {
      Column {}.With(
          Frame{.width = 6.0F, .height = 6.0F},
          Background(dirty ? Color::Rgb(217, 119, 6) : pal.accent),
          CornerRadius(3.0F)),
      Text(dirty ? Tr(strings::status_modified) : Tr(strings::status_saved))
          .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Medium),
                           dirty ? (theme_mode == OfficeThemeMode::Dark ? Color::Rgb(251, 191, 36) : Color::Rgb(180, 83, 9))
                                 : pal.accent_ink}),
    }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(left_summary)
          .LineLimit(1)
          .Overflow(TextOverflow::Ellipsis)
          .Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    }.With(wc_anchor,
           Grow(),
           Padding(EdgeInsets::Symmetric(6.0F, 2.0F)),
           CornerRadius(3.0F),
           ClipChildren(),
           PointerCursor(fmt == DocumentFormat::Docx ? PointerCursorKind::Hand : PointerCursorKind::Default))
        .OnClick([fmt, popup, wc_anchor, pal, st, n_pages, n_comments, n_revs,
                  t_wc = Tr(strings::word_count_title), l_pg = Tr(strings::word_count_pages),
                  l_wd = Tr(strings::word_count_words), l_pa = Tr(strings::word_count_paragraphs),
                  l_tb = Tr(strings::word_count_tables), l_cm = Tr(strings::word_count_comments),
                  l_rv = Tr(strings::word_count_revisions)] {
          if (fmt != DocumentFormat::Docx) return;
          popup.Show(wc_anchor, [pal, st, n_pages, n_comments, n_revs, t_wc, l_pg, l_wd, l_pa, l_tb, l_cm, l_rv](PopupContext) -> View {
            auto stat_row = [&](const std::string& k, std::size_t v) {
              return Row {
                Text(k).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}).With(Grow()),
                Text(std::to_string(v)).Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
              }.With(Padding(EdgeInsets::Symmetric(8.0F, 3.0F)));
            };
            return OfficePopoverShell(
                Column {
                  Text(t_wc).Style(TextStyle{Font::System(12.5F).WithWeight(FontWeight::SemiBold), pal.accent_ink})
                      .With(Padding(EdgeInsets::Symmetric(8.0F, 4.0F))),
                  Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)),
                  stat_row(l_pg, n_pages),
                  stat_row(l_wd, st.word_count),
                  stat_row(l_pa, st.paragraph_count),
                  stat_row(l_tb, st.table_count),
                  stat_row(l_cm, n_comments),
                  stat_row(l_rv, n_revs),
                }.With(Spacing(2.0F), CrossAlign(CrossAxisAlignment::Stretch)),
                210.0F, pal);
          }, PopupOptions{.placement = {AnchorSide::Above, AnchorAlignment::Start}, .gap = 6.0F});
        }),
    Row { std::move(right_items) }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.Key("office.status.bar").With(
      Frame{.height = 26.0F},
      Spacing(12.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      ClipChildren(),
      CrossAlign(CrossAxisAlignment::Center));
}

} // namespace

[[huxerui::composable]]
View OfficeStatusBar(OfficeController controller) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const ViewportClass vp = ResolveOfficeViewport(controller);
  if (vp == ViewportClass::Compact) {
    return BuildCompactBottomBarView(std::move(controller));
  }
  if (vp == ViewportClass::Medium) {
    return BuildMediumStatusBarView(std::move(controller));
  }
  return BuildExpandedStatusBarView(std::move(controller));
}

[[huxerui::composable]]
View OfficeView(OfficeController controller, OfficeViewOptions options) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const DocumentFormat fmt = controller.Format();
  auto win = UseWindow();
  auto compact_reflow_initialized = UseState(false);

  const ViewportClass vp = ResolveOfficeViewport(controller, options.layout_mode);
  const bool compact = (vp == ViewportClass::Compact);

  Lifecycle([controller, compact_reflow_initialized, fmt, compact] {
    if (compact && fmt == DocumentFormat::Docx && !static_cast<bool>(compact_reflow_initialized)) {
      compact_reflow_initialized = true;
      if (controller.Word().LayoutMode() == WordLayoutMode::PageLayout) {
        controller.Word().SetLayoutMode(WordLayoutMode::WebFlow);
      }
    }
  }, compact, fmt);

  if (controller.PrintPreviewOpen()) {
    return OfficePrintPreviewView(controller, PaletteFor(fmt, controller.ThemeMode()))
        .On<ViewEvents::BackRequested>([controller] { controller.SetPrintPreviewOpen(false); });
  }
  if (controller.BackstageOpen()) {
    return OfficeBackstageView(controller, PaletteFor(fmt, controller.ThemeMode()))
        .On<ViewEvents::BackRequested>([controller] { controller.SetBackstageOpen(false); });
  }
  if (fmt == DocumentFormat::Docx) {
    if (compact) {
      WordViewOptions word_opts = options.word;
      word_opts.show_ruler = false;
      word_opts.editable = options.word.editable && controller.CompactEditMode();
      return BuildCompactDocumentViewport(controller, WordCanvasView(controller, word_opts), Views{},
                                          "office.view.word.compact");
    }
    return WordCanvasView(controller, options.word);
  }
  if (fmt == DocumentFormat::Xlsx) {
    if (compact) {
      SpreadsheetViewOptions sheet_opts = options.spreadsheet;
      sheet_opts.row_height = std::max(options.spreadsheet.row_height, 38.0F);
      sheet_opts.editable = options.spreadsheet.editable && controller.CompactEditMode();
      Views bottom;
      if (sheet_opts.editable && controller.Spreadsheet().ShowFormulaBar()) {
        bottom.Add(BuildCompactFormulaBarView(controller));
      }
      bottom.Add(SpreadsheetTabBar(controller, sheet_opts.editable));
      View v = BuildCompactDocumentViewport(controller, SpreadsheetGridView(controller, sheet_opts),
                                            std::move(bottom), "office.view.sheet.compact");
      if (const auto* edit = ControllerAccess::CellEdit(controller); edit && !edit->value.composition) {
        v = std::move(v).On<ViewEvents::BackRequested>([controller, win] {
          ControllerAccess::CancelCellEdit(controller);
          win.HideKeyboard();
        });
      }
      return v;
    }
    Views col;
    if (controller.Spreadsheet().ShowFormulaBar()) {
      col.Add(SpreadsheetFormulaBar(controller, options.spreadsheet.editable));
    }
    col.Add(SpreadsheetGridView(controller, options.spreadsheet));
    col.Add(SpreadsheetTabBar(controller, options.spreadsheet.editable));
    return Column { std::move(col) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }
  if (fmt == DocumentFormat::Pptx) {
    if (controller.Presentation().IsPresenting()) {
      return internal::SlideshowPlayerSurface(controller)
          .On<ViewEvents::BackRequested>([controller] { controller.Presentation().SetPresenting(false); });
    }
    if (compact) {
      const bool ppt_editable = options.presentation.editable && controller.CompactEditMode();
      Views bottom;
      if (options.presentation.show_thumbnails && !controller.Presentation().SlideSorterMode()) {
        bottom.Add(BuildCompactSlideFilmstripView(controller, ppt_editable));
      }
      return BuildCompactDocumentViewport(controller, SlideStageView(controller, ppt_editable),
                                          std::move(bottom), "office.view.slide.compact");
    }

    Views stage_col;
    stage_col.Add(SlideStageView(controller, options.presentation.editable));
    if (options.presentation.show_notes && controller.Presentation().ShowSpeakerNotes() && !controller.Presentation().SlideSorterMode()) {
      stage_col.Add(SlideNotesView(controller, options.presentation.editable));
    }
    Views row;
    if (options.presentation.show_thumbnails && !controller.Presentation().SlideSorterMode()) {
      row.Add(SlideThumbnailListView(controller, options.presentation.editable));
    }
    row.Add(Column { std::move(stage_col) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
    return Row { std::move(row) }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }

  const OfficePalette empty_pal = PaletteFor(DocumentFormat::Unknown, controller.ThemeMode());
  return Column {
    Text(strings::empty_office)
        .Style(TextStyle{Font::System(13.5F), empty_pal.ink_muted}),
  }.With(
      Padding(40.0F),
      Grow(),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(empty_pal.desk_bg));
}


#undef Tr
} // namespace huxerui::office
