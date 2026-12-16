#include <huxerui/office/view.h>

#include "internal/controller_access.h"
#include "internal/document_text.h"
#include "internal/paint.h"
#include "internal/text_util.h"
#include "internal/view_chrome.h"
#include "internal/view_mobile.h"
#include "internal/view_surfaces.h"

#include <huxerui/app.h>
#include <huxerui/bitmap.h>
#include <huxerui/clipboard.h>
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
              .With(Frame{.width = 180.0F})),
    MiniToggle("Aa", pal, cur_opts.case_sensitive, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::case_sensitive); }, 26.0F),
    MiniToggle("W", pal, cur_opts.whole_word, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::whole_word); }, 24.0F),
    MiniToggle(".*", pal, cur_opts.use_regex, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::use_regex); }, 26.0F),
    MiniToggle("*?", pal, cur_opts.use_wildcards, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
               [toggle] { toggle(&SearchOptions::use_wildcards); }, 26.0F),
    MiniToggle(Tr(strings::grp_comments), pal, cur_opts.search_comments, true, FontWeight::Medium, FontSlant::Normal,
               TextDecoration::None, [toggle] { toggle(&SearchOptions::search_comments); }, 76.0F),
    Text(badge).Style(TextStyle{Font::System(11.0F), matches.empty() ? pal.ink_muted : pal.accent_ink}),
    MiniIconToggle(IconKind::ChevronLeft, pal, false, !matches.empty(), [controller] { controller.PrevSearchMatch(); }, 22.0F),
    MiniIconToggle(IconKind::ChevronRight, pal, false, !matches.empty(), [controller] { controller.NextSearchMatch(); }, 22.0F),
    Column {}.With(Frame{.width = 1.0F, .height = 18.0F}, Background(pal.hairline)),
    Theme(theme,
          TextField(replace_val)
              .Placeholder(Tr(strings::replace_placeholder))
              .OnChanged([replace_val](const TextEditingValue& v) { replace_val = v; })
              .With(Frame{.width = 155.0F})),
    MiniToggle(Tr(strings::replace_one), pal, false, !query_val->text.empty() && !matches.empty(), FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [controller, query_val, replace_val, replaced_count] {
                 if (!query_val->text.empty()) {
                   if (controller.ReplaceCurrentSearchMatch(replace_val->text)) {
                     replaced_count = std::size_t{1};
                   }
                 }
               }, 54.0F),
    MiniToggle(Tr(strings::replace_all), pal, false, !query_val->text.empty(), FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [controller, query_val, replace_val, replaced_count] {
                 if (!query_val->text.empty()) {
                   replaced_count = controller.ReplaceAll(
                       query_val->text, replace_val->text, controller.ActiveSearchOptions());
                 }
               }, 78.0F),
    MiniIconToggle(IconKind::Close, pal, false, true, close_search, 22.0F),
    Text(comment_hit ? matches[active].snippet : std::string{})
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(11.0F), pal.ink_secondary})
        .With(Grow()),
  }.With(
      Frame{.height = 36.0F},
      Spacing(6.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      Background(pal.surface),
      Border(pal.hairline, 1.0F),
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

struct ExpandedStatusSnapshot {
  bool valid = false;
  DocumentFormat fmt = DocumentFormat::Unknown;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  bool dirty = false;
  int zoom_pct = 100;
  float zoom = 1.0F;
  std::string locale_probe;
  std::size_t word_active_page = 1;
  std::size_t word_page_count = 1;
  std::size_t word_count = 0;
  std::size_t paragraph_count = 0;
  bool word_is_page = true;
  WordPageViewMode word_pvm = WordPageViewMode::SinglePage;
  std::size_t sheet_count = 0;
  std::size_t cell_count = 0;
  std::size_t metrics_numeric = 0;
  std::size_t metrics_non_empty = 0;
  double metrics_sum = 0.0;
  double metrics_avg = 0.0;
  std::size_t slide_idx = 0;
  std::size_t slide_count = 1;
  SlideTheme slide_theme = SlideTheme::WpsCoral;
  bool ppt_notes = true;
  bool ppt_sorter = false;
  bool ppt_presenting = false;

  bool operator==(const ExpandedStatusSnapshot& o) const {
    return valid == o.valid && fmt == o.fmt && theme_mode == o.theme_mode && dirty == o.dirty &&
           zoom_pct == o.zoom_pct && std::fabs(zoom - o.zoom) <= 0.001F &&
           locale_probe == o.locale_probe &&
           word_active_page == o.word_active_page && word_page_count == o.word_page_count &&
           word_count == o.word_count && paragraph_count == o.paragraph_count &&
           word_is_page == o.word_is_page && word_pvm == o.word_pvm &&
           sheet_count == o.sheet_count && cell_count == o.cell_count &&
           metrics_numeric == o.metrics_numeric && metrics_non_empty == o.metrics_non_empty &&
           std::fabs(metrics_sum - o.metrics_sum) <= 1e-9 && std::fabs(metrics_avg - o.metrics_avg) <= 1e-9 &&
           slide_idx == o.slide_idx && slide_count == o.slide_count && slide_theme == o.slide_theme &&
           ppt_notes == o.ppt_notes && ppt_sorter == o.ppt_sorter && ppt_presenting == o.ppt_presenting;
  }
};

ExpandedStatusSnapshot ComputeExpandedStatusSnapshot(const OfficeController& controller,
                                                     const std::string& locale_probe) {
  ControllerAccess::SuppressObserveScope no_obs(controller);
  ExpandedStatusSnapshot next;
  next.valid = true;
  next.fmt = controller.Format();
  next.theme_mode = controller.ThemeMode();
  next.dirty = controller.IsDirty();
  next.zoom = controller.Zoom();
  next.zoom_pct = static_cast<int>(std::round(next.zoom * 100.0F));
  next.locale_probe = locale_probe;
  const DocumentStats st = controller.Stats();
  if (next.fmt == DocumentFormat::Docx) {
    next.word_active_page = controller.Word().ActivePage();
    next.word_page_count = controller.Word().PageCount();
    next.word_count = st.word_count;
    next.paragraph_count = st.paragraph_count;
    next.word_is_page = (controller.Word().LayoutMode() == WordLayoutMode::PageLayout);
    next.word_pvm = controller.Word().PageView();
  } else if (next.fmt == DocumentFormat::Xlsx) {
    next.sheet_count = st.sheet_count;
    next.cell_count = st.cell_count;
    const SelectionMetrics m = controller.Spreadsheet().ActiveSelectionMetrics();
    next.metrics_numeric = m.numeric_count;
    next.metrics_non_empty = m.non_empty_count;
    if (m.numeric_count > 0) {
      next.metrics_sum = m.sum;
      next.metrics_avg = m.average;
    }
  } else if (next.fmt == DocumentFormat::Pptx) {
    next.slide_idx = controller.Presentation().ActiveSlideIndex();
    next.slide_count = std::max<std::size_t>(1, st.slide_count);
    next.slide_theme = controller.Presentation().Theme();
    next.ppt_notes = controller.Presentation().ShowSpeakerNotes();
    next.ppt_sorter = controller.Presentation().SlideSorterMode();
    next.ppt_presenting = controller.Presentation().IsPresenting();
  }
  return next;
}

[[huxerui::composable]]
View ExpandedStatusBarBody(OfficeController controller, State<ExpandedStatusSnapshot> snap_state) {
  const ExpandedStatusSnapshot snap = snap_state;
  const DocumentFormat fmt = snap.fmt;
  const OfficeThemeMode theme_mode = snap.theme_mode;
  const OfficePalette pal = PaletteFor(fmt, theme_mode);
  auto popup = UsePopup();
  auto wc_anchor = UseViewHandle();

  const bool dirty = snap.dirty;
  const float zoom = snap.zoom;
  const int pct = snap.zoom_pct;

  std::string left_summary;
  if (fmt == DocumentFormat::Docx) {
    left_summary = UseString(StringVariant::Format(
        strings::status_word_fmt,
        snap.word_active_page,
        snap.word_page_count,
        snap.word_count,
        snap.paragraph_count));
  } else if (fmt == DocumentFormat::Xlsx) {
    left_summary = Tr(strings::status_ready) + "  |  " +
                   UseString(StringVariant::Format(strings::status_sheet_fmt, snap.sheet_count, snap.cell_count));
    if (snap.metrics_numeric > 0) {
      left_summary += "  |  " + UseString(StringVariant::Format(
                                    strings::status_metrics_fmt,
                                    FormatMetricNum(snap.metrics_sum), FormatMetricNum(snap.metrics_avg),
                                    snap.metrics_non_empty));
    }
  } else if (fmt == DocumentFormat::Pptx) {
    const SlideVisualTheme t = ResolveSlideTheme(snap.slide_theme);
    left_summary = UseString(StringVariant::Format(
        strings::status_slide_fmt,
        snap.slide_idx + 1,
        snap.slide_count,
        Tr(t.name)));
  } else {
    left_summary = Tr(strings::status_ready);
  }
  const std::string dirty_label = dirty ? Tr(strings::status_modified) : Tr(strings::status_saved);
  const std::string theme_lbl = (theme_mode == OfficeThemeMode::Dark)
                                    ? Tr(strings::theme_dark)
                                    : (theme_mode == OfficeThemeMode::EyeCare ? Tr(strings::theme_eyecare)
                                                                              : Tr(strings::theme_light));

  Views right_items;
  if (fmt == DocumentFormat::Docx) {
    const bool is_page = snap.word_is_page;
    const WordPageViewMode pvm = snap.word_pvm;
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
    right_items.Add(MiniIconToggle(IconKind::Notes, pal, snap.ppt_notes, true,
                                   [controller] { controller.Presentation().SetShowSpeakerNotes(!controller.Presentation().ShowSpeakerNotes()); }, 24.0F));
    right_items.Add(MiniIconToggle(IconKind::Sorter, pal, snap.ppt_sorter, true,
                                   [controller] { controller.Presentation().SetSlideSorterMode(!controller.Presentation().SlideSorterMode()); }, 24.0F));
    right_items.Add(MiniIconToggle(IconKind::Play, pal, snap.ppt_presenting, true,
                                   [controller] { controller.Presentation().SetPresenting(!controller.Presentation().IsPresenting()); }, 24.0F));
  }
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

  return Row {
    Row {
      Column {}.With(
          Frame{.width = 6.0F, .height = 6.0F},
          Background(dirty ? Color::Rgb(217, 119, 6) : pal.accent),
          CornerRadius(3.0F)),
      Text(dirty_label)
          .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Medium),
                           dirty ? (theme_mode == OfficeThemeMode::Dark ? Color::Rgb(251, 191, 36) : Color::Rgb(180, 83, 9))
                                 : pal.accent_ink}),
    }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(left_summary).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    }.With(wc_anchor,
           Padding(EdgeInsets::Symmetric(6.0F, 2.0F)),
           CornerRadius(3.0F),
           PointerCursor(fmt == DocumentFormat::Docx ? PointerCursorKind::Hand : PointerCursorKind::Default))
        .OnClick([fmt, popup, wc_anchor, pal, controller,
                  t_wc = Tr(strings::word_count_title), l_pg = Tr(strings::word_count_pages),
                  l_wd = Tr(strings::word_count_words), l_pa = Tr(strings::word_count_paragraphs),
                  l_tb = Tr(strings::word_count_tables), l_cm = Tr(strings::word_count_comments),
                  l_rv = Tr(strings::word_count_revisions)] {
          if (fmt != DocumentFormat::Docx) return;
          const DocumentStats st = controller.Stats();
          const OfficeDocument* doc = controller.Document();
          const std::size_t n_pages = controller.Word().PageCount();
          const std::size_t n_comments = (doc && doc->AsWord()) ? doc->AsWord()->comments.size() : 0;
          const std::size_t n_revs = (doc && doc->AsWord()) ? doc->AsWord()->tracked_changes.size() : 0;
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
    Spacer(),
    Row { std::move(right_items) }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)),
  }.With(
      Frame{.height = 26.0F},
      Spacing(12.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Center));
}

[[huxerui::composable]]
View BuildExpandedStatusBarView(OfficeController controller) {
  auto snap_state = UseState<ExpandedStatusSnapshot>({});
  const std::string locale_probe = Tr(strings::status_ready);
  snap_state = ComputeExpandedStatusSnapshot(controller, locale_probe);

  Lifecycle([controller, snap_state, locale_probe] {
    auto sync = [controller, snap_state, locale_probe]() mutable {
      snap_state = ComputeExpandedStatusSnapshot(controller, locale_probe);
    };
    sync();
    return ControllerAccess::SubscribeChanges(controller, std::move(sync));
  }, controller, locale_probe);

  return ExpandedStatusBarBody(controller, snap_state);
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

namespace {

struct WordInspectorFormatSnapshot {
  bool valid = false;
  OfficeThemeMode theme_mode = OfficeThemeMode::Light;
  std::string locale_probe;
  std::uint32_t cur_h = 0;
  std::string cur_sid;
  ParagraphAlign cur_al = ParagraphAlign::Default;
  double cur_ls = 1.15;
  bool bold = false;
  bool italic = false;
  bool underline = false;
  bool strike = false;
  std::uint32_t columns = 1;
  bool is_image = false;
  std::size_t img_blk = 0;
  std::vector<std::pair<std::string, std::size_t>> footnotes;
  std::vector<std::pair<std::string, std::size_t>> endnotes;

  bool operator==(const WordInspectorFormatSnapshot&) const = default;
};

WordInspectorFormatSnapshot ComputeWordInspectorFormatSnapshot(
    const OfficeController& controller, const std::string& locale_probe) {
  ControllerAccess::SuppressObserveScope no_obs(controller);
  WordInspectorFormatSnapshot s;
  s.valid = true;
  s.theme_mode = controller.ThemeMode();
  s.locale_probe = locale_probe;
  const OfficeDocument* doc = controller.Document();
  if (const WordDocument* word = doc ? doc->AsWord() : nullptr) {
    const auto wctrl = controller.Word();
    const auto blk_idx = wctrl.SelectedBlockIndex();
    const auto run = wctrl.ActiveRunStyle();
    const OfficeParagraph* cur_p = (blk_idx < word->blocks.size() && word->blocks[blk_idx].kind == BlockKind::Paragraph)
                                       ? &word->blocks[blk_idx].paragraph
                                       : nullptr;
    s.cur_h = cur_p ? cur_p->heading_level : 0U;
    s.cur_sid = cur_p ? cur_p->style_id : std::string{};
    s.cur_al = cur_p ? cur_p->align : ParagraphAlign::Default;
    s.cur_ls = cur_p ? cur_p->line_spacing : 1.15;
    s.bold = run.bold;
    s.italic = run.italic;
    s.underline = run.underline;
    s.strike = run.strikethrough;
    s.columns = word->columns;
    s.is_image = (blk_idx < word->blocks.size() && word->blocks[blk_idx].kind == BlockKind::Image);
    if (s.is_image) s.img_blk = blk_idx;
    s.footnotes.reserve(word->footnotes.size());
    for (std::size_t fi = 0; fi < word->footnotes.size(); ++fi) {
      const auto& fn = word->footnotes[fi];
      std::string lbl = "[" + (fn.id.empty() ? std::to_string(fi + 1) : fn.id) + "] " + fn.PlainText();
      SafeTruncateUtf8(lbl, 28);
      s.footnotes.emplace_back(std::move(lbl), fn.anchor_block);
    }
    s.endnotes.reserve(word->endnotes.size());
    for (std::size_t ei = 0; ei < word->endnotes.size(); ++ei) {
      const auto& en = word->endnotes[ei];
      std::string lbl = "E[" + (en.id.empty() ? std::to_string(ei + 1) : en.id) + "] " + en.PlainText();
      SafeTruncateUtf8(lbl, 28);
      s.endnotes.emplace_back(std::move(lbl), en.anchor_block);
    }
  }
  return s;
}

[[huxerui::composable]]
View WordInspectorFormatBody(OfficeController controller, State<WordInspectorFormatSnapshot> snap_state) {
  const WordInspectorFormatSnapshot s = snap_state;
  const OfficePalette pal = PaletteFor(DocumentFormat::Docx, s.theme_mode);
  const auto wctrl = controller.Word();
  auto section_card = [&](std::string heading, Views rows) -> View {
    return Column {
      Text(std::move(heading))
          .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
      Column { std::move(rows) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Stretch)),
    }.With(Spacing(6.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
           CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Stretch));
  };
  auto swatch_row = [&](std::function<void(std::string)> on_pick) -> View {
    static constexpr const char* kSwatches[7] = {"1F2328", "2B579A", "217346", "D24726", "D97706", "7C3AED", "F3F4F6"};
    Views dots;
    for (const char* hex : kSwatches) {
      std::string h(hex);
      dots.Add(Column {}.With(
          Frame{.width = 22.0F, .height = 22.0F}, Background(internal::ParseHexColor(h, pal.accent)),
          Border(pal.hairline, 1.0F), CornerRadius(4.0F), PointerCursor(PointerCursorKind::Hand))
          .OnClick([on_pick, h] { on_pick(h); }));
    }
    dots.Add(MiniToggle("\xC3\x97", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                        [on_pick] { on_pick(""); }, 24.0F));
    return Row { std::move(dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
  };

  Views body;
  Views style_rows;
  style_rows.Add(Row {
    MiniToggle("H1", pal, s.cur_h == 1, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(1); }, 36.0F),
    MiniToggle("H2", pal, s.cur_h == 2, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(2); }, 36.0F),
    MiniToggle("H3", pal, s.cur_h == 3, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(3); }, 36.0F),
    MiniToggle("P", pal, s.cur_h == 0 && s.cur_sid != "Quote" && s.cur_sid != "Code", true, FontWeight::Medium,
               FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetHeading(0); }, 34.0F),
    MiniToggle("Q", pal, s.cur_sid == "Quote", true, FontWeight::Medium, FontSlant::Italic, TextDecoration::None,
               [wctrl] { wctrl.SetQuoteStyle(); }, 34.0F),
    MiniToggle("</>", pal, s.cur_sid == "Code", true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetCodeStyle(); }, 40.0F),
  }.With(Spacing(4.0F)));
  style_rows.Add(Row {
    MiniToggle("B", pal, s.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.ToggleBold(); }, 32.0F),
    MiniToggle("I", pal, s.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
               [wctrl] { wctrl.ToggleItalic(); }, 32.0F),
    MiniToggle("U", pal, s.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
               [wctrl] { wctrl.ToggleUnderline(); }, 32.0F),
    MiniToggle("S", pal, s.strike, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
               [wctrl] { wctrl.ToggleStrike(); }, 32.0F),
    MiniToggle("A-", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.AdjustFontSize(-1.0); }, 34.0F),
    MiniToggle("A+", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.AdjustFontSize(1.0); }, 34.0F),
  }.With(Spacing(4.0F)));
  style_rows.Add(swatch_row([wctrl](std::string rgb) { wctrl.SetColor(std::move(rgb)); }));
  style_rows.Add(Row {
    MiniIconToggle(IconKind::AlignLeft, pal, s.cur_al == ParagraphAlign::Left || s.cur_al == ParagraphAlign::Default, true,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Left); }, 34.0F),
    MiniIconToggle(IconKind::AlignCenter, pal, s.cur_al == ParagraphAlign::Center, true,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Center); }, 34.0F),
    MiniIconToggle(IconKind::AlignRight, pal, s.cur_al == ParagraphAlign::Right, true,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Right); }, 34.0F),
    MiniIconToggle(IconKind::AlignJustify, pal, s.cur_al == ParagraphAlign::Justify, true,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Justify); }, 34.0F),
    MiniToggle("1.0", pal, std::fabs(s.cur_ls - 1.0) < 0.05, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetLineSpacing(1.0); }, 34.0F),
    MiniToggle("1.5", pal, std::fabs(s.cur_ls - 1.5) < 0.05, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetLineSpacing(1.5); }, 34.0F),
  }.With(Spacing(4.0F)));
  body.Add(section_card(Tr(strings::pane_word_style), std::move(style_rows)));

  Views page_rows;
  page_rows.Add(Row {
    MiniToggle("1C", pal, s.columns <= 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetColumns(1); }, 36.0F),
    MiniToggle("2C", pal, s.columns == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetColumns(2); }, 36.0F),
    MiniToggle("3C", pal, s.columns == 3, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.SetColumns(3); }, 36.0F),
    MiniToggle(Tr(strings::btn_orientation), pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
               [wctrl] { wctrl.TogglePageOrientation(); }, 96.0F),
  }.With(Spacing(4.0F)));
  body.Add(section_card(Tr(strings::tab_layout), std::move(page_rows)));

  if (s.is_image) {
    const std::size_t blk_idx = s.img_blk;
    Views img_rows;
    img_rows.Add(Row {
      MiniToggle("40%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 40.0); }, 50.0F),
      MiniToggle("65%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 65.0); }, 50.0F),
      MiniToggle("85%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 85.0); }, 50.0F),
      MiniToggle("100%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                 [wctrl, blk_idx] { wctrl.ResizeImageBlock(blk_idx, 100.0); }, 52.0F),
    }.With(Spacing(4.0F)));
    body.Add(section_card(Tr(strings::tab_picture_tools), std::move(img_rows)));
  }
  if (!s.footnotes.empty() || !s.endnotes.empty()) {
    Views note_rows;
    for (std::size_t fi = 0; fi < s.footnotes.size(); ++fi) {
      note_rows.Add(Row {
        Text(s.footnotes[fi].first).LineLimit(1)
            .Style(TextStyle{Font::System(11.0F), pal.ink}).With(Grow(), PointerCursor(PointerCursorKind::Hand))
            .OnClick([wctrl, ab = s.footnotes[fi].second] { wctrl.SelectBlock(ab); }),
        MiniToggle("\xC3\x97", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl, fi] { wctrl.DeleteFootnote(fi); }, 22.0F),
      }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
    }
    for (std::size_t ei = 0; ei < s.endnotes.size(); ++ei) {
      note_rows.Add(Row {
        Text(s.endnotes[ei].first).LineLimit(1)
            .Style(TextStyle{Font::System(11.0F), pal.accent_ink})
            .With(Grow(), PointerCursor(PointerCursorKind::Hand))
            .OnClick([wctrl, ab = s.endnotes[ei].second] { wctrl.SelectBlock(ab); }),
        MiniToggle("\xC3\x97", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl, ei] { wctrl.DeleteEndnote(ei); }, 22.0F),
      }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
    }
    body.Add(section_card(Tr(strings::pane_notes), std::move(note_rows)));
  }
  return ScrollView(Column { std::move(body) }.With(
      Spacing(8.0F), Padding(12.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .With(Grow(), ScrollBar());
}

[[huxerui::composable]]
View WordInspectorFormatPane(OfficeController controller) {
  auto snap_state = UseState<WordInspectorFormatSnapshot>({});
  const std::string locale_probe = Tr(strings::pane_word_style);
  snap_state = ComputeWordInspectorFormatSnapshot(controller, locale_probe);

  Lifecycle([controller, snap_state, locale_probe] {
    auto sync = [controller, snap_state, locale_probe]() mutable {
      snap_state = ComputeWordInspectorFormatSnapshot(controller, locale_probe);
    };
    sync();
    return ControllerAccess::SubscribeChanges(controller, std::move(sync));
  }, controller, locale_probe);

  return WordInspectorFormatBody(controller, snap_state);
}

[[huxerui::composable]]
View OfficeInspectorDynamicBody(OfficeController controller, std::size_t cur_tab) {
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  auto cached_meta_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));
  auto cached_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));
  auto cached_tab = UseState<std::size_t>(static_cast<std::size_t>(-1));
  auto cached_truncation = UseState<std::string>("");
  const auto truncation = Tr(strings::insp_truncated);
  auto cached_text = UseState<std::string>("");
  auto new_comment_val = UseState(TextEditingValue::FromText(""));
  auto pivot_idx_st = UseState<std::size_t>(0);
  auto pivot_slicer_field_st = UseState<std::string>("");
  auto smartart_edit_idx = UseState<std::optional<std::size_t>>(std::nullopt);
  auto smartart_edit_val = UseState(TextEditingValue::FromText(""));
  auto reply_open_idx = UseState<std::optional<std::size_t>>(std::nullopt);
  auto reply_val = UseState(TextEditingValue::FromText(""));
  auto reply_meta_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));

  const OfficeDocument* doc = controller.Document();
  const std::uint64_t meta_rev = internal::ControllerAccess::MetaRevision(controller);
  const std::uint64_t doc_rev = internal::ControllerAccess::DocRevision(controller);
  if (reply_meta_rev != meta_rev) {
    reply_meta_rev = meta_rev;
    reply_open_idx = std::nullopt;
    reply_val = TextEditingValue::FromText("");
  } else if (const std::optional<std::size_t> open_r = reply_open_idx;
             open_r.has_value() && (!doc || !doc->AsWord() || *open_r >= doc->AsWord()->comments.size())) {
    reply_open_idx = std::nullopt;
    reply_val = TextEditingValue::FromText("");
  }

  if (doc && cur_tab >= 2 && (cached_meta_rev != meta_rev || cached_rev != doc_rev || cached_tab != cur_tab ||
                              cached_truncation->compare(truncation) != 0)) {
    std::string rendered;
    if (cur_tab == 2) {
      rendered = controller.ExportMarkdown({.include_frontmatter = true, .max_rows_per_sheet = 60});
    } else if (cur_tab == 3) {
      std::vector<DocumentChunk> chunks;
      if (const Workbook* wb = doc->AsWorkbook()) {
        OfficeDocument preview_doc = OfficeDocument::CreateWorkbook(doc->Metadata().title);
        preview_doc.Metadata() = doc->Metadata();
        auto& pwb = *preview_doc.AsWorkbook();
        pwb.sheets.clear();
        for (const auto& sh : wb->sheets) {
          Worksheet ps = sh;
          if (ps.rows.size() > 40) ps.rows.resize(40);
          pwb.sheets.push_back(std::move(ps));
        }
        DocumentChunker chunker({.max_chars = 1200});
        chunks = chunker.Chunk(preview_doc);
      } else {
        chunks = controller.BuildLlmChunks({.max_chars = 1200});
      }
      if (chunks.size() > 8) chunks.resize(8);
      rendered = DocumentChunker::ToJson(chunks, true);
    } else {
      rendered = controller.ExportJson({.pretty = true, .max_rows_per_sheet = 60});
    }
    constexpr std::size_t kMaxPreviewBytes = 8000;
    if (rendered.size() > kMaxPreviewBytes) {
      SafeTruncateUtf8(rendered, kMaxPreviewBytes);
      rendered += "\n" + truncation;
    }
    cached_text = std::move(rendered);
    cached_meta_rev = meta_rev;
    cached_rev = doc_rev;
    cached_tab = cur_tab;
    cached_truncation = truncation;
  }

  Views body;
  if (!doc) {
    body.Add(Text(strings::insp_empty).Style(TextStyle{Font::System(12.0F), pal.ink_muted}));
  } else if (cur_tab == 0) {
    // Live WPS-style Format & Selection/Layer Task Pane
    auto section_card = [&](std::string heading, Views rows) -> View {
      return Column {
        Text(std::move(heading))
            .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}),
        Column { std::move(rows) }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Stretch)),
      }.With(Spacing(6.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F),
             CornerRadius(6.0F), CrossAlign(CrossAxisAlignment::Stretch));
    };
    auto swatch_row = [&](std::function<void(std::string)> on_pick) -> View {
      static constexpr const char* kSwatches[7] = {"1F2328", "2B579A", "217346", "D24726", "D97706", "7C3AED", "F3F4F6"};
      Views dots;
      for (const char* hex : kSwatches) {
        std::string h(hex);
        dots.Add(Column {}.With(
            Frame{.width = 22.0F, .height = 22.0F}, Background(internal::ParseHexColor(h, pal.accent)),
            Border(pal.hairline, 1.0F), CornerRadius(4.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([on_pick, h] { on_pick(h); }));
      }
      dots.Add(MiniToggle("\xC3\x97", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                          [on_pick] { on_pick(""); }, 24.0F));
      return Row { std::move(dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
    };

    if (doc->AsWorkbook()) {
      const auto sctrl = controller.Spreadsheet();
      const auto sel = sctrl.ActiveCellSelection();
      Views cell_rows;
      cell_rows.Add(Text(sel.Address()).Style(TextStyle{Font::Monospace(12.0F).WithWeight(FontWeight::SemiBold), pal.accent_ink}));
      cell_rows.Add(Row {
        MiniToggle("B", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.ToggleActiveCellBold(); }, 34.0F),
        MiniToggle("I", pal, false, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [sctrl] { sctrl.ToggleActiveCellItalic(); }, 34.0F),
        MiniToggle("U", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [sctrl] { sctrl.ToggleActiveCellUnderline(); }, 34.0F),
        MiniToggle("Wrap", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.ToggleActiveCellWrapText(); }, 52.0F),
        MiniToggle("Merge", pal, sctrl.IsActiveSelectionMerged(), true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.ToggleMergeAndCenterSelection(); }, 56.0F),
      }.With(Spacing(4.0F)));
      cell_rows.Add(Row {
        MiniToggle("Gen", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.FormatNumber(NumberFormatPreset::General); }, 42.0F),
        MiniToggle("$", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.FormatNumber(NumberFormatPreset::Currency); }, 34.0F),
        MiniToggle("¥", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.FormatNumber(NumberFormatPreset::Cny); }, 34.0F),
        MiniToggle("%", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.FormatNumber(NumberFormatPreset::Percent); }, 34.0F),
        MiniToggle(".0+", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.AdjustActiveCellDecimals(1); }, 34.0F),
        MiniToggle(".0-", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.AdjustActiveCellDecimals(-1); }, 34.0F),
      }.With(Spacing(4.0F)));
      cell_rows.Add(swatch_row([sctrl](std::string rgb) { sctrl.SetActiveCellFillColor(std::move(rgb)); }));
      cell_rows.Add(Row {
        MiniToggle("All", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.SetBorders(CellBorderPreset::All); }, 48.0F),
        MiniToggle("Outer", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.SetBorders(CellBorderPreset::Outer); }, 54.0F),
        MiniToggle("None", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.SetBorders(CellBorderPreset::None); }, 54.0F),
        MiniToggle("CF", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [sctrl] { sctrl.AddConditionalFormatRule(ConditionalRuleKind::DataBar); }, 48.0F),
      }.With(Spacing(4.0F)));
      const auto* wb = doc->AsWorkbook();
      const std::size_t active_si = sctrl.ActiveSheetIndex();
      const bool has_pivots = (wb && active_si < wb->sheets.size() && !wb->sheets[active_si].pivot_tables.empty());
      if (!has_pivots) {
        body.Add(section_card(Tr(strings::pane_sheet_cell), std::move(cell_rows)));
      }
      if (wb && active_si < wb->sheets.size()) {
        const auto& ws = wb->sheets[active_si];

        // Chart Series & Secondary Axis Quick Controls
        if (!ws.charts.empty()) {
          Views chart_rows;
          for (std::size_t ci = 0; ci < ws.charts.size(); ++ci) {
            const auto& ch = ws.charts[ci];
            std::string ctitle = ch.title.empty() ? ("Chart " + std::to_string(ci + 1)) : ch.title;
            SafeTruncateUtf8(ctitle, 22);
            chart_rows.Add(Row {
              Text(std::move(ctitle)).LineLimit(1)
                  .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink}).With(Grow()),
              MiniToggle(Tr(strings::btn_combo_chart), pal, ch.kind == ChartKind::Combo, true, FontWeight::Medium,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, ci, cur = ch.kind] {
                           sctrl.SetSheetChartKind(ci, cur == ChartKind::Combo ? ChartKind::Bar : ChartKind::Combo);
                         }, 54.0F),
            }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
            chart_rows.Add(Row {
              MiniToggle(Tr(strings::btn_data_labels), pal, ch.show_data_labels, true, FontWeight::Regular,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, ci, cur = ch.show_data_labels, leg = ch.show_legend] {
                           sctrl.SetSheetChartDisplayOptions(ci, !cur, leg);
                         }, 56.0F),
              MiniToggle(Tr(strings::btn_trendline), pal, ch.show_trendline, true, FontWeight::Regular,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, ci, cur = ch.show_trendline] {
                           sctrl.SetSheetChartTrendline(ci, !cur);
                         }, 64.0F),
              MiniToggle(Tr(strings::btn_doughnut_chart), pal, ch.kind == ChartKind::Doughnut, true, FontWeight::Regular,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, ci] { sctrl.SetSheetChartKind(ci, ChartKind::Doughnut); }, 64.0F),
              MiniToggle(Tr(strings::btn_radar_chart), pal, ch.kind == ChartKind::Radar, true, FontWeight::Regular,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, ci] { sctrl.SetSheetChartKind(ci, ChartKind::Radar); }, 48.0F),
            }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
            for (std::size_t ei = 0; ei < ch.extra_series.size(); ++ei) {
              const auto& ser = ch.extra_series[ei];
              const ChartKind eff_k = ch.EffectiveExtraSeriesKind(ei);
              std::string sname = ser.name.empty() ? ("Series " + std::to_string(ei + 2)) : ser.name;
              SafeTruncateUtf8(sname, 12);
              chart_rows.Add(Row {
                Text(std::move(sname)).LineLimit(1).Style(TextStyle{Font::System(10.5F), pal.ink_secondary}).With(Grow()),
                MiniToggle(eff_k == ChartKind::Line ? "Line" : (eff_k == ChartKind::Area ? "Area" : "Bar"),
                           pal, eff_k == ChartKind::Line, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                           [sctrl, ci, ei, eff_k, sec = ser.secondary_axis] {
                             const ChartKind nxt = (eff_k == ChartKind::Bar) ? ChartKind::Line
                                                 : (eff_k == ChartKind::Line) ? ChartKind::Area : ChartKind::Bar;
                             sctrl.SetSheetChartSeriesConfig(ci, ei, nxt, sec);
                           }, 40.0F),
                MiniToggle(Tr(strings::btn_secondary_axis), pal, ser.secondary_axis, true, FontWeight::Medium,
                           FontSlant::Normal, TextDecoration::None,
                           [sctrl, ci, ei, ov = ser.kind_override, sec = ser.secondary_axis] {
                             sctrl.SetSheetChartSeriesConfig(ci, ei, ov, !sec);
                           }, 58.0F),
              }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
            }
          }
          body.Add(section_card(Tr(strings::pane_chart_series), std::move(chart_rows)));
        }

        // Structured Excel Tables Controls (Totals Row & Convert to Range)
        if (!ws.tables.empty()) {
          Views tbl_rows;
          for (std::size_t ti = 0; ti < ws.tables.size(); ++ti) {
            const auto& tbl = ws.tables[ti];
            std::string tname = tbl.name.empty() ? ("Table" + std::to_string(ti + 1)) : tbl.name;
            SafeTruncateUtf8(tname, 14);
            tbl_rows.Add(Row {
              Text(std::move(tname)).LineLimit(1)
                  .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.ink}).With(Grow()),
              MiniToggle(Tr(strings::btn_totals_row), pal, tbl.totals, true, FontWeight::Regular,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, ti, next = !tbl.totals] { sctrl.ToggleTableTotalsRow(ti, next); }, 52.0F),
              MiniToggle(Tr(strings::btn_convert_range), pal, false, true, FontWeight::Regular,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, ti] { sctrl.RemoveTable(ti); }, 64.0F),
            }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
          }
          body.Add(section_card(Tr(strings::pane_tables), std::move(tbl_rows)));
        }

        // Defined Names / Name Manager quick jump & delete
        if (!wb->defined_names.empty()) {
          Views dn_rows;
          for (const auto& dn : wb->defined_names) {
            std::string label = dn.name + " (" + dn.formula + ")";
            SafeTruncateUtf8(label, 24);
            dn_rows.Add(Row {
              Text(std::move(label)).LineLimit(1)
                  .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::Medium), pal.accent_ink})
                  .With(Grow(), PointerCursor(PointerCursorKind::Hand))
                  .OnClick([sctrl, nm = dn.name] { (void)sctrl.SelectCellByAddress(nm); }),
              MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [sctrl, nm = dn.name] { (void)sctrl.RemoveNamedRange(nm); }, 22.0F),
            }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
          }
          body.Add(section_card(Tr(strings::pane_defined_names), std::move(dn_rows)));
        }

        // Interactive PivotTable Fields & Slicer Panel
        Views pivot_rows;
        if (ws.pivot_tables.empty()) {
          pivot_rows.Add(Text(Tr(strings::pane_pivot_empty))
                             .Style(TextStyle{Font::System(11.0F), pal.ink_muted}));
          pivot_rows.Add(Row {
            MiniToggle(Tr(strings::pane_pivot_create), pal, true, true, FontWeight::SemiBold,
                       FontSlant::Normal, TextDecoration::None,
                       [sctrl] { sctrl.CreatePivotTableFromSelection(true); }, 148.0F),
          });
        } else {
          const std::size_t raw_pidx = pivot_idx_st;
          const std::size_t pidx = std::min(raw_pidx, ws.pivot_tables.size() - 1);
          const auto& pt = ws.pivot_tables[pidx];

          if (ws.pivot_tables.size() > 1) {
            Views pt_tabs;
            for (std::size_t i = 0; i < ws.pivot_tables.size(); ++i) {
              std::string pname = ws.pivot_tables[i].name.empty() ? ("PT" + std::to_string(i + 1)) : ws.pivot_tables[i].name;
              SafeTruncateUtf8(pname, 12);
              pt_tabs.Add(MiniToggle(std::move(pname), pal, i == pidx, true, FontWeight::Medium,
                                     FontSlant::Normal, TextDecoration::None,
                                     [pivot_idx_st, i] { pivot_idx_st = i; }, 68.0F));
            }
            pivot_rows.Add(Row(std::move(pt_tabs)).With(Spacing(4.0F)));
          }

          // Top toolbar: name + Refresh + Totals + Delete
          std::string pt_title = pt.name.empty() ? "PivotTable" : pt.name;
          SafeTruncateUtf8(pt_title, 14);
          pivot_rows.Add(Row {
            Text(std::move(pt_title)).LineLimit(1)
                .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold), pal.accent_ink}).With(Grow()),
            MiniToggle(Tr(strings::btn_pivot_refresh), pal, false, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [sctrl] { sctrl.RefreshAllPivotTables(); }, 46.0F),
            MiniToggle(Tr(strings::btn_pivot_totals), pal, pt.show_grand_totals, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [sctrl, pidx, cur = pt.show_grand_totals] { sctrl.SetPivotShowGrandTotals(pidx, !cur); }, 44.0F),
            MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [sctrl, pidx] { sctrl.DeletePivotTable(pidx); }, 22.0F),
          }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));

          // Source Fields checklist with one-click R / C / Σ assignment toggles
          const auto avail_fields = sctrl.PivotTableAvailableFields(pidx);
          pivot_rows.Add(Text(Tr(strings::pane_pivot_source_fields))
                             .Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::SemiBold), pal.ink_secondary}));
          for (const auto& fname : avail_fields) {
            const bool in_row = std::find(pt.row_fields.begin(), pt.row_fields.end(), fname) != pt.row_fields.end();
            const bool in_col = std::find(pt.col_fields.begin(), pt.col_fields.end(), fname) != pt.col_fields.end();
            const bool in_val = std::any_of(pt.value_fields.begin(), pt.value_fields.end(),
                                            [&](const PivotValueField& vf) { return vf.field_name == fname; });
            std::string flbl = fname;
            SafeTruncateUtf8(flbl, 14);
            pivot_rows.Add(Row {
              Text(std::move(flbl)).LineLimit(1)
                  .Style(TextStyle{Font::System(11.0F).WithWeight((in_row || in_col || in_val) ? FontWeight::SemiBold : FontWeight::Regular),
                                   (in_row || in_col || in_val) ? pal.ink : pal.ink_secondary})
                  .With(Grow()),
              MiniToggle("R", pal, in_row, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [sctrl, pidx, fname] { sctrl.TogglePivotField(pidx, fname, PivotFieldArea::Rows); }, 22.0F),
              MiniToggle("C", pal, in_col, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                         [sctrl, pidx, fname] { sctrl.TogglePivotField(pidx, fname, PivotFieldArea::Columns); }, 22.0F),
              MiniToggle("Σ", pal, in_val, !in_val || pt.value_fields.size() > 1, FontWeight::SemiBold,
                         FontSlant::Normal, TextDecoration::None,
                         [sctrl, pidx, fname] { sctrl.TogglePivotField(pidx, fname, PivotFieldArea::Values); }, 22.0F),
            }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
          }

          // Active Zones: Rows, Columns, Values (with aggregation cycler)
          pivot_rows.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
          auto zone_chips = [&](std::string label, const std::vector<std::string>& fields, PivotFieldArea area) {
            Views rows;
            rows.Add(Text(std::move(label))
                         .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted}));
            if (fields.empty()) {
              rows.Add(Text("-").Style(TextStyle{Font::System(10.5F), pal.ink_muted}));
            } else {
              for (const auto& f : fields) {
                std::string fclip = f;
                SafeTruncateUtf8(fclip, 18);
                rows.Add(Row {
                  Text(std::move(fclip)).LineLimit(1).Style(TextStyle{Font::System(10.5F), pal.ink}).With(Grow()),
                  MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                             [sctrl, pidx, f, area] { sctrl.TogglePivotField(pidx, f, area); }, 20.0F),
                }.With(Spacing(4.0F), Padding(EdgeInsets::Symmetric(6.0F, 2.0F)), Background(pal.accent_soft),
                       Border(pal.accent_border, 1.0F), CornerRadius(4.0F), CrossAlign(CrossAxisAlignment::Center)));
              }
            }
            return Column(std::move(rows)).With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Stretch));
          };
          pivot_rows.Add(zone_chips(Tr(strings::pane_pivot_rows), pt.row_fields, PivotFieldArea::Rows));
          pivot_rows.Add(zone_chips(Tr(strings::pane_pivot_cols), pt.col_fields, PivotFieldArea::Columns));

          // Values zone with interactive aggregation cycler (SUM / CNT / AVG / MIN / MAX)
          Views val_zone_rows;
          val_zone_rows.Add(Text(Tr(strings::pane_pivot_values))
                                .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted}));
          auto agg_short = [](PivotAggregation a) -> const char* {
            switch (a) {
              case PivotAggregation::Sum: return "SUM";
              case PivotAggregation::Count: return "CNT";
              case PivotAggregation::Average: return "AVG";
              case PivotAggregation::Min: return "MIN";
              case PivotAggregation::Max: return "MAX";
            }
            return "SUM";
          };
          for (std::size_t vi = 0; vi < pt.value_fields.size(); ++vi) {
            const auto& vf = pt.value_fields[vi];
            std::string vclip = vf.field_name;
            SafeTruncateUtf8(vclip, 13);
            val_zone_rows.Add(Row {
              MiniToggle(agg_short(vf.aggregation), pal, true, true, FontWeight::Bold, FontSlant::Normal,
                         TextDecoration::None,
                         [sctrl, pidx, vi] { sctrl.CyclePivotValueAggregation(pidx, vi); }, 36.0F),
              Text(std::move(vclip)).LineLimit(1).Style(TextStyle{Font::System(10.5F), pal.ink}).With(Grow()),
              MiniToggle("×", pal, false, pt.value_fields.size() > 1, FontWeight::Bold, FontSlant::Normal,
                         TextDecoration::None,
                         [sctrl, pidx, fn = vf.field_name] { sctrl.TogglePivotField(pidx, fn, PivotFieldArea::Values); }, 20.0F),
            }.With(Spacing(4.0F), Padding(EdgeInsets::Symmetric(5.0F, 2.0F)), Background(pal.surface),
                   Border(pal.hairline, 1.0F), CornerRadius(4.0F), CrossAlign(CrossAxisAlignment::Center)));
          }
          pivot_rows.Add(Column(std::move(val_zone_rows)).With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Stretch)));

          // Interactive Slicer Filter zone
          if (!avail_fields.empty()) {
            pivot_rows.Add(Column {}.With(Frame{.height = 1.0F}, Background(pal.hairline)));
            std::string active_sf = pivot_slicer_field_st;
            if (active_sf.empty() ||
                std::find(avail_fields.begin(), avail_fields.end(), active_sf) == avail_fields.end()) {
              active_sf = avail_fields.front();
            }
            pivot_rows.Add(Row {
              Text(Tr(strings::pane_pivot_slicer))
                  .Style(TextStyle{Font::System(10.0F).WithWeight(FontWeight::SemiBold), pal.ink_muted}).With(Grow()),
              MiniToggle(Tr(strings::btn_pivot_all), pal, !pt.filter_selections.contains(active_sf), true,
                         FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [sctrl, pidx, active_sf] { sctrl.SetPivotSlicerFilter(pidx, active_sf, {}); }, 36.0F),
            }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));

            Views sf_pills;
            for (std::size_t fi = 0; fi < avail_fields.size() && fi < 4; ++fi) {
              std::string sl = avail_fields[fi];
              SafeTruncateUtf8(sl, 8);
              sf_pills.Add(MiniToggle(std::move(sl), pal, avail_fields[fi] == active_sf, true, FontWeight::Medium,
                                      FontSlant::Normal, TextDecoration::None,
                                      [pivot_slicer_field_st, f = avail_fields[fi]] { pivot_slicer_field_st = f; }, 52.0F));
            }
            pivot_rows.Add(Row(std::move(sf_pills)).With(Spacing(3.0F)));

            const auto vals = sctrl.PivotTableFieldValues(pidx, active_sf);
            const auto fit = pt.filter_selections.find(active_sf);
            const bool filtered = (fit != pt.filter_selections.end() && !fit->second.empty());
            Views val_pills;
            for (std::size_t i = 0; i < vals.size() && i < 8; ++i) {
              const std::string& v = vals[i];
              const bool on = !filtered || std::find(fit->second.begin(), fit->second.end(), v) != fit->second.end();
              std::string vl = v;
              SafeTruncateUtf8(vl, 14);
              val_pills.Add(MiniToggle(
                  std::move(vl), pal, on, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                  [sctrl, pidx, active_sf, vals, v, filtered, cur = filtered ? fit->second : std::vector<std::string>{}] {
                    std::vector<std::string> next = filtered ? cur : vals;
                    const auto it = std::find(next.begin(), next.end(), v);
                    if (it != next.end()) next.erase(it);
                    else next.push_back(v);
                    if (next.empty() || next.size() >= vals.size()) next.clear();
                    sctrl.SetPivotSlicerFilter(pidx, active_sf, std::move(next));
                  }, 102.0F));
            }
            if (!vals.empty()) {
              pivot_rows.Add(Column(std::move(val_pills)).With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Stretch)));
            }
          }
        }
        body.Add(section_card(Tr(strings::pane_pivot_fields), std::move(pivot_rows)));
        if (has_pivots) {
          body.Add(section_card(Tr(strings::pane_sheet_cell), std::move(cell_rows)));
        }
      }
    } else if (const Presentation* pres = doc->AsPresentation()) {
      const auto pctrl = controller.Presentation();
      const std::size_t sidx = pctrl.ActiveSlideIndex();
      if (sidx < pres->slides.size()) {
        const auto& slide = pres->slides[sidx];
        const auto sel_el = pctrl.SelectedElementIndex();
        Views prop_rows;
        if (sel_el && *sel_el < slide.elements.size()) {
          const auto& el = slide.elements[*sel_el];
          const std::size_t ei = *sel_el;
          prop_rows.Add(Row {
            MiniToggle("B", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.ToggleSelectedElementBold(); }, 32.0F),
            MiniToggle("I", pal, false, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                       [pctrl] { pctrl.ToggleSelectedElementItalic(); }, 32.0F),
            MiniToggle("U", pal, false, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                       [pctrl] { pctrl.ToggleSelectedElementUnderline(); }, 32.0F),
            MiniToggle("-15°", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.RotateSelectedElementsBy(-15.0); }, 42.0F),
            MiniToggle("+15°", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.RotateSelectedElementsBy(15.0); }, 42.0F),
            MiniToggle("0°", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.RotateElement(ei, 0.0); }, 32.0F),
          }.With(Spacing(4.0F)));
          prop_rows.Add(swatch_row([pctrl, ei](std::string rgb) {
            pctrl.StyleElement(ei, SlideElementStyle{.fill_rgb = std::move(rgb)});
          }));
          prop_rows.Add(Row {
            MiniToggle("100%", pal, el.opacity > 0.9, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAppearance({.opacity = 1.0}); }, 46.0F),
            MiniToggle("70%", pal, el.opacity <= 0.9 && el.opacity > 0.55, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAppearance({.opacity = 0.7}); }, 44.0F),
            MiniToggle("Shdw", pal, el.has_shadow, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl, sh = !el.has_shadow] { pctrl.SetSelectedElementAppearance({.has_shadow = sh}); }, 48.0F),
            MiniToggle("Dash", pal, el.dashed_stroke, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ds = !el.dashed_stroke] { pctrl.SetSelectedElementAppearance({.dashed_stroke = ds}); }, 48.0F),
          }.With(Spacing(4.0F)));
          prop_rows.Add(Row {
            MiniToggle("None", pal, el.entrance_animation == EntranceAnimation::None, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::None); }, 56.0F),
            MiniToggle("Appear", pal, el.entrance_animation == EntranceAnimation::Appear, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::Appear); }, 58.0F),
            MiniToggle("Fade", pal, el.entrance_animation == EntranceAnimation::Fade, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::Fade); }, 56.0F),
          }.With(Spacing(4.0F)));
          prop_rows.Add(Row {
            MiniToggle("FlyIn", pal, el.entrance_animation == EntranceAnimation::FlyIn, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::FlyIn); }, 42.0F),
            MiniToggle("Pulse", pal, el.entrance_animation == EntranceAnimation::Pulse, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::Pulse); }, 42.0F),
            MiniToggle(Tr(strings::btn_motion_path), pal, el.entrance_animation == EntranceAnimation::MotionPath, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { (void)pctrl.SetSelectedElementMotionPath(120.0, 0.0); }, 42.0F),
            MiniToggle("Exit", pal, el.entrance_animation == EntranceAnimation::FadeOut, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::FadeOut); }, 38.0F),
            MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.RemoveElement(ei); }, 26.0F),
          }.With(Spacing(3.0F)));
          if (el.entrance_animation != EntranceAnimation::None) {
            prop_rows.Add(Row {
              MiniToggle(Tr(strings::anim_trig_click), pal, el.animation_trigger == AnimationTrigger::OnClick, true,
                         FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [pctrl, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                           pctrl.SetSelectedElementAnimationTiming(AnimationTrigger::OnClick, d, dl);
                         }, 56.0F),
              MiniToggle(Tr(strings::anim_trig_with), pal, el.animation_trigger == AnimationTrigger::WithPrevious, true,
                         FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [pctrl, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                           pctrl.SetSelectedElementAnimationTiming(AnimationTrigger::WithPrevious, d, dl);
                         }, 64.0F),
              MiniToggle(Tr(strings::anim_trig_after), pal, el.animation_trigger == AnimationTrigger::AfterPrevious, true,
                         FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                         [pctrl, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                           pctrl.SetSelectedElementAnimationTiming(AnimationTrigger::AfterPrevious, d, dl);
                         }, 64.0F),
            }.With(Spacing(4.0F)));
            prop_rows.Add(Row {
              MiniToggle("0.25s", pal, el.animation_duration_ms <= 300, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, tr = el.animation_trigger, dl = el.animation_delay_ms] {
                           pctrl.SetSelectedElementAnimationTiming(tr, 250, dl);
                         }, 44.0F),
              MiniToggle("0.5s", pal, el.animation_duration_ms > 300 && el.animation_duration_ms <= 750, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, tr = el.animation_trigger, dl = el.animation_delay_ms] {
                           pctrl.SetSelectedElementAnimationTiming(tr, 500, dl);
                         }, 42.0F),
              MiniToggle("1.0s", pal, el.animation_duration_ms > 750, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, tr = el.animation_trigger, dl = el.animation_delay_ms] {
                           pctrl.SetSelectedElementAnimationTiming(tr, 1000, dl);
                         }, 42.0F),
              MiniToggle("+0.25s", pal, el.animation_delay_ms > 0, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, tr = el.animation_trigger, d = el.animation_duration_ms, dl = el.animation_delay_ms] {
                           pctrl.SetSelectedElementAnimationTiming(tr, d, dl > 0 ? 0 : 250);
                         }, 54.0F),
            }.With(Spacing(4.0F)));
          }
          prop_rows.Add(Row {
            Text(Tr(strings::btn_gradient)).Style(TextStyle{Font::System(10.5F), pal.ink_secondary}).With(Grow()),
            MiniToggle("0\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg) < 22.0, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei = *sel_el, f = el.fill_rgb] {
                         pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 0.0);
                       }, 30.0F),
            MiniToggle("45\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg - 45.0) < 22.0, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei = *sel_el, f = el.fill_rgb] {
                         pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 45.0);
                       }, 34.0F),
            MiniToggle("90\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg - 90.0) < 22.0, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei = *sel_el, f = el.fill_rgb] {
                         pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 90.0);
                       }, 34.0F),
            MiniToggle("135\xC2\xB0", pal, !el.gradient_end_rgb.empty() && std::fabs(el.gradient_angle_deg - 135.0) < 22.0, true,
                       FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei = *sel_el, f = el.fill_rgb] {
                         pctrl.SetElementGradient(ei, f.empty() ? "2563EB" : f, "7C3AED", 135.0);
                       }, 38.0F),
          }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
          if (el.kind == SlideElementKind::Picture) {
            const bool cropped = (el.crop.left > 0.001 || el.crop.right > 0.001 || el.crop.top > 0.001 || el.crop.bottom > 0.001);
            prop_rows.Add(Row {
              Text(Tr(strings::pane_crop)).Style(TextStyle{Font::System(10.5F), pal.ink_secondary}).With(Grow()),
              MiniToggle("10%", pal, std::fabs(el.crop.left - 0.10) < 0.01 && std::fabs(el.crop.top - 0.10) < 0.01, true,
                         FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, ei = *sel_el] {
                           pctrl.SetElementCrop(ei, {.left = 0.10, .right = 0.10, .top = 0.10, .bottom = 0.10});
                         }, 36.0F),
              MiniToggle("20%", pal, std::fabs(el.crop.left - 0.20) < 0.01 && std::fabs(el.crop.top - 0.20) < 0.01, true,
                         FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, ei = *sel_el] {
                           pctrl.SetElementCrop(ei, {.left = 0.20, .right = 0.20, .top = 0.20, .bottom = 0.20});
                         }, 36.0F),
              MiniToggle("16:9", pal, std::fabs(el.crop.top - 0.12) < 0.01 && el.crop.left < 0.01, true,
                         FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, ei = *sel_el] {
                           pctrl.SetElementCrop(ei, {.left = 0.0, .right = 0.0, .top = 0.12, .bottom = 0.12});
                         }, 36.0F),
              MiniToggle(Tr(strings::btn_crop_reset), pal, false, cropped,
                         FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [pctrl, ei = *sel_el] { pctrl.SetElementCrop(ei, {}); }, 44.0F),
            }.With(Spacing(3.0F), CrossAlign(CrossAxisAlignment::Center)));
          }
        } else {
          prop_rows.Add(Text(Tr(strings::pane_no_selection)).Style(TextStyle{Font::System(11.5F), pal.ink_muted}));
        }
        body.Add(section_card(Tr(strings::pane_element_props), std::move(prop_rows)));

        // Interactive SmartArt Node Editor when a SmartArt diagram is selected
        if (sel_el && *sel_el < slide.elements.size() && slide.elements[*sel_el].smart_art.has_value()) {
          const std::size_t ei = *sel_el;
          const auto& sa = *slide.elements[ei].smart_art;
          Views sa_rows;
          sa_rows.Add(Row {
            MiniToggle(Tr(strings::smartart_process), pal, sa.layout == SmartArtLayout::Process, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Process); }, 56.0F),
            MiniToggle(Tr(strings::smartart_list), pal, sa.layout == SmartArtLayout::List, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::List); }, 44.0F),
            MiniToggle(Tr(strings::smartart_cycle), pal, sa.layout == SmartArtLayout::Cycle, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Cycle); }, 48.0F),
          }.With(Spacing(4.0F)));
          sa_rows.Add(Row {
            MiniToggle(Tr(strings::smartart_hierarchy), pal, sa.layout == SmartArtLayout::Hierarchy, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Hierarchy); }, 72.0F),
            MiniToggle(Tr(strings::smartart_pyramid), pal, sa.layout == SmartArtLayout::Pyramid, true, FontWeight::Medium,
                       FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.SetSmartArtLayout(ei, SmartArtLayout::Pyramid); }, 64.0F),
            MiniToggle(Tr(strings::btn_smartart_add_node), pal, true, true, FontWeight::SemiBold,
                       FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei, n = sa.nodes.size()] { pctrl.AddSmartArtNode(ei, "Step " + std::to_string(n + 1)); }, 72.0F),
          }.With(Spacing(4.0F)));

          const std::optional<std::size_t> cur_edit_ni = smartart_edit_idx;
          auto sa_theme = CompactInputTheme(pal.accent, false, 11.0F, FontWeight::Regular, pal.ink, 22.0F, {}, pal.surface);
          for (std::size_t ni = 0; ni < sa.nodes.size(); ++ni) {
            const auto& node = sa.nodes[ni];
            const bool editing_this = (cur_edit_ni.has_value() && *cur_edit_ni == ni);
            if (editing_this) {
              sa_rows.Add(Row {
                Theme(sa_theme,
                      TextField(smartart_edit_val)
                          .OnChanged([smartart_edit_val](const TextEditingValue& v) { smartart_edit_val = v; })
                          .OnSubmitted([pctrl, ei, ni, smartart_edit_val, smartart_edit_idx] {
                            pctrl.EditSmartArtNode(ei, ni, smartart_edit_val->text);
                            smartart_edit_idx = std::nullopt;
                          })
                          .With(Grow())),
                MiniToggle("OK", pal, true, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                           [pctrl, ei, ni, smartart_edit_val, smartart_edit_idx] {
                             pctrl.EditSmartArtNode(ei, ni, smartart_edit_val->text);
                             smartart_edit_idx = std::nullopt;
                           }, 30.0F),
              }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
            } else {
              std::string nlbl = node.text;
              SafeTruncateUtf8(nlbl, 16);
              sa_rows.Add(Row {
                Text(std::move(nlbl)).LineLimit(1)
                    .Style(TextStyle{Font::System(11.0F), pal.ink})
                    .With(Grow(), PointerCursor(PointerCursorKind::Hand))
                    .OnClick([smartart_edit_idx, smartart_edit_val, ni, txt = node.text] {
                      smartart_edit_idx = ni;
                      smartart_edit_val = TextEditingValue::FromText(txt);
                    }),
                MiniToggle("↑", pal, false, ni > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                           [pctrl, ei, ni] { pctrl.MoveSmartArtNode(ei, ni, -1); }, 18.0F),
                MiniToggle("↓", pal, false, ni + 1 < sa.nodes.size(), FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                           [pctrl, ei, ni] { pctrl.MoveSmartArtNode(ei, ni, +1); }, 18.0F),
                MiniToggle("×", pal, false, sa.nodes.size() > 1, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                           [pctrl, ei, ni] { pctrl.RemoveSmartArtNode(ei, ni); }, 18.0F),
              }.With(Spacing(3.0F), Padding(EdgeInsets::Symmetric(6.0F, 3.0F)), Background(pal.surface),
                     Border(pal.hairline, 1.0F), CornerRadius(4.0F), CrossAlign(CrossAxisAlignment::Center)));
            }
          }
          body.Add(section_card(Tr(strings::pane_smartart), std::move(sa_rows)));
        }

        // Multi-Layout Slide Master Manager
        {
          Views layout_rows;
          layout_rows.Add(Row {
            MiniToggle(Tr(strings::btn_add_layout), pal, true, true, FontWeight::SemiBold,
                       FontSlant::Normal, TextDecoration::None,
                       [pctrl, cnt = pres->master.layouts.size()] {
                         SlideLayoutTemplate tpl;
                         tpl.name = "Layout " + std::to_string(cnt + 1);
                         tpl.kind = (cnt % 2 == 0) ? SlideLayout::TwoColumn : SlideLayout::TitleSlide;
                         tpl.background_rgb = (cnt % 2 == 0) ? "F8FAFC" : "0F172A";
                         (void)pctrl.UpsertMasterLayout(std::move(tpl));
                       }, 84.0F),
          }.With(Spacing(4.0F)));
          for (std::size_t li = 0; li < pres->master.layouts.size(); ++li) {
            const auto& lt = pres->master.layouts[li];
            std::string lname = lt.name.empty() ? ("Layout " + std::to_string(li + 1)) : lt.name;
            SafeTruncateUtf8(lname, 18);
            const bool is_cur = (slide.layout_name == lt.name && !lt.name.empty());
            layout_rows.Add(Row {
              Text(std::move(lname)).LineLimit(1)
                  .Style(TextStyle{Font::System(11.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                                   is_cur ? pal.accent : pal.ink})
                  .With(Grow()),
              MiniToggle(Tr(strings::btn_apply_layout), pal, is_cur, true, FontWeight::Medium,
                         FontSlant::Normal, TextDecoration::None,
                         [pctrl, li] { pctrl.ApplyMasterLayoutToActiveSlide(li); }, 52.0F),
            }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));
          }
          body.Add(section_card(Tr(strings::pane_master_layouts), std::move(layout_rows)));
        }

        // Dedicated Animation Timeline Pane (PowerPoint/WPS category color-coding + proportional timeline bars + live playback preview)
        Views anim_rows;
        const bool preview_playing = pctrl.IsAnimationPreviewPlaying();
        const float preview_elapsed_ms = static_cast<float>(pctrl.AnimationPreviewElapsedMs());
        const float preview_total_ms = static_cast<float>(pctrl.AnimationTimelineTotalMs());
        std::vector<std::size_t> anim_order;
        for (std::size_t ei = 0; ei < slide.elements.size(); ++ei) {
          if (slide.elements[ei].entrance_animation != EntranceAnimation::None) anim_order.push_back(ei);
        }
        std::stable_sort(anim_order.begin(), anim_order.end(), [&](std::size_t a, std::size_t b) {
          const std::uint32_t oa = slide.elements[a].animation_order ? slide.elements[a].animation_order : 1000000u + static_cast<std::uint32_t>(a);
          const std::uint32_t ob = slide.elements[b].animation_order ? slide.elements[b].animation_order : 1000000u + static_cast<std::uint32_t>(b);
          return oa < ob;
        });
        if (!anim_order.empty()) {
          char tbuf[48];
          std::snprintf(tbuf, sizeof(tbuf), "%.1fs / %.1fs",
                        (preview_playing ? preview_elapsed_ms : 0.0F) / 1000.0F,
                        std::max(0.1F, preview_total_ms) / 1000.0F);
          anim_rows.Add(Row {
            MiniToggle(preview_playing ? Tr(strings::btn_anim_stop) : Tr(strings::btn_anim_preview), pal,
                       preview_playing, true, FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, preview_playing] {
                         if (preview_playing) pctrl.StopAnimationPreview();
                         else pctrl.StartAnimationPreview();
                       }, 86.0F),
            Text(std::string(tbuf)).Style(TextStyle{Font::Monospace(10.0F), pal.ink_muted}).With(Grow()),
          }.With(Spacing(6.0F), CrossAlign(CrossAxisAlignment::Center)));
        }
        struct AnimTrackInfo {
          std::size_t ei = 0;
          std::size_t step_num = 1;
          float global_start_ms = 0.0F;
          float dur_ms = 400.0F;
        };
        std::vector<AnimTrackInfo> tracks;
        tracks.reserve(anim_order.size());
        constexpr float kStepGapMs = 250.0F;
        std::size_t click_step_num = 0;
        float step_base_ms = 0.0F;
        float step_max_end_ms = 0.0F;
        float prev_start_ms = 0.0F;
        float prev_end_ms = 0.0F;
        float max_track_end = 1000.0F;
        for (std::size_t pos = 0; pos < anim_order.size(); ++pos) {
          const std::size_t ei = anim_order[pos];
          const auto& el = slide.elements[ei];
          const float delay = static_cast<float>(el.animation_delay_ms);
          const float dur = static_cast<float>(std::max<std::uint32_t>(100u, el.animation_duration_ms));
          float st_ms = delay;
          if (click_step_num == 0 || el.animation_trigger == AnimationTrigger::OnClick) {
            if (click_step_num > 0) step_base_ms += step_max_end_ms + kStepGapMs;
            ++click_step_num;
            st_ms = delay;
            step_max_end_ms = st_ms + dur;
          } else if (el.animation_trigger == AnimationTrigger::WithPrevious) {
            st_ms = prev_start_ms + delay;
            step_max_end_ms = std::max(step_max_end_ms, st_ms + dur);
          } else {
            st_ms = prev_end_ms + delay;
            step_max_end_ms = std::max(step_max_end_ms, st_ms + dur);
          }
          prev_start_ms = st_ms;
          prev_end_ms = st_ms + dur;
          const float global_start = step_base_ms + st_ms;
          max_track_end = std::max(max_track_end, global_start + dur);
          tracks.push_back({ei, click_step_num, global_start, dur});
        }
        const float playhead_ratio = (preview_playing && max_track_end > 0.0F)
                                         ? std::clamp(preview_elapsed_ms / max_track_end, 0.0F, 1.0F)
                                         : -1.0F;
        auto anim_cat_color = [](EntranceAnimation a) -> Color {
          if (a == EntranceAnimation::Pulse) return Color::Rgb(217, 119, 6);
          if (a == EntranceAnimation::FadeOut) return Color::Rgb(220, 38, 38);
          if (a == EntranceAnimation::MotionPath) return Color::Rgb(37, 99, 235);
          return Color::Rgb(22, 138, 72);
        };
        for (std::size_t pos = 0; pos < tracks.size(); ++pos) {
          const auto& trk = tracks[pos];
          const std::size_t ei = trk.ei;
          const auto& el = slide.elements[ei];
          const bool selected = sel_el.has_value() && *sel_el == ei;
          const Color cat_col = anim_cat_color(el.entrance_animation);
          std::string ename = el.name.empty() ? ("Element " + std::to_string(ei + 1)) : el.name;
          SafeTruncateUtf8(ename, 14);
          const char* eff_lbl = (el.entrance_animation == EntranceAnimation::Appear) ? "Appear"
                              : (el.entrance_animation == EntranceAnimation::Fade) ? "Fade"
                              : (el.entrance_animation == EntranceAnimation::FlyIn) ? "FlyIn"
                              : (el.entrance_animation == EntranceAnimation::Pulse) ? "Pulse"
                              : (el.entrance_animation == EntranceAnimation::MotionPath) ? "Path" : "FadeOut";
          const std::string trig_lbl = (el.animation_trigger == AnimationTrigger::WithPrevious) ? Tr(strings::anim_trig_with)
                                     : (el.animation_trigger == AnimationTrigger::AfterPrevious) ? Tr(strings::anim_trig_after)
                                     : Tr(strings::anim_trig_click);
          std::string meta_sub = std::string(eff_lbl) + " · " + trig_lbl + " · " +
                                 std::to_string(el.animation_duration_ms) + "ms";
          if (el.animation_delay_ms > 0) meta_sub += " +" + std::to_string(el.animation_delay_ms) + "ms";

          const float bar_start_ratio = std::clamp(trk.global_start_ms / max_track_end, 0.0F, 0.92F);
          const float bar_len_ratio = std::clamp(trk.dur_ms / max_track_end, 0.08F, std::max(0.08F, 1.0F - bar_start_ratio));
          View timeline_bar = Canvas([bar_start_ratio, bar_len_ratio, playhead_ratio, cat_col, track_bg = pal.hairline](PaintContext& p, Size sz) {
            p.DrawRect({0.0F, 1.0F, sz.width, std::max(3.0F, sz.height - 2.0F)}, track_bg, CornerRadii{2.0F});
            const float bx = sz.width * bar_start_ratio;
            const float bw = std::max(8.0F, sz.width * bar_len_ratio);
            p.DrawRect({bx, 0.5F, std::min(bw, sz.width - bx), std::max(4.0F, sz.height - 1.0F)}, cat_col, CornerRadii{2.5F});
            if (playhead_ratio >= 0.0F) {
              const float px = sz.width * playhead_ratio;
              p.DrawLine({px, 0.0F}, {px, sz.height}, Color::Rgb(220, 38, 38), StrokeStyle{.width = 1.6F});
            }
          }).With(Frame{.height = 8.0F}, CrossAlign(CrossAxisAlignment::Stretch));

          anim_rows.Add(Column {
            Row {
              Text(std::to_string(trk.step_num))
                  .Style(TextStyle{Font::System(9.5F).WithWeight(FontWeight::Bold), Color::White()})
                  .With(Padding(EdgeInsets::Symmetric(5.0F, 1.5F)), Background(cat_col), CornerRadius(8.0F)),
              Column {
                Text(std::move(ename)).LineLimit(1)
                    .Style(TextStyle{Font::System(11.0F).WithWeight(selected ? FontWeight::SemiBold : FontWeight::Medium),
                                     selected ? pal.accent_ink : pal.ink}),
                Text(std::move(meta_sub)).LineLimit(1)
                    .Style(TextStyle{Font::System(9.5F), pal.ink_muted}),
              }.With(Spacing(1.0F), Grow()),
              MiniToggle("↑", pal, false, pos > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [pctrl, ei] { pctrl.MoveElementAnimationOrder(ei, -1); }, 18.0F),
              MiniToggle("↓", pal, false, pos + 1 < tracks.size(), FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [pctrl, ei] { pctrl.MoveElementAnimationOrder(ei, +1); }, 18.0F),
              MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                         [pctrl, ei] {
                           pctrl.SelectElement(ei);
                           pctrl.SetSelectedElementAnimation(EntranceAnimation::None);
                         }, 18.0F),
            }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)),
            std::move(timeline_bar),
          }.With(
              Spacing(4.0F),
              Padding(EdgeInsets::Symmetric(6.0F, 5.0F)),
              Background(selected ? pal.accent_soft : Color::Transparent()),
              Border(selected ? pal.accent_border : pal.hairline, 1.0F),
              CornerRadius(4.0F),
              CrossAlign(CrossAxisAlignment::Stretch),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([pctrl, ei] { pctrl.SelectElement(ei); }));
        }
        if (anim_order.empty()) {
          anim_rows.Add(Text(Tr(strings::pane_anim_empty)).Style(TextStyle{Font::System(11.0F), pal.ink_muted}));
        }
        body.Add(section_card(Tr(strings::pane_anim_timeline), std::move(anim_rows)));

        // Selection & Layer Pane (topmost element first)
        Views layer_rows;
        for (std::size_t rev = slide.elements.size(); rev > 0; --rev) {
          const std::size_t ei = rev - 1;
          const auto& el = slide.elements[ei];
          const bool selected = sel_el.has_value() && *sel_el == ei;
          std::string lbl = el.name.empty() ? ("Element " + std::to_string(ei + 1)) : el.name;
          if (const std::string txt = el.PlainText(); !txt.empty()) {
            std::string clip = txt;
            SafeTruncateUtf8(clip, 18);
            lbl += ": " + clip;
          }
          layer_rows.Add(Row {
            Text(std::move(lbl)).LineLimit(1)
                .Style(TextStyle{Font::System(11.5F).WithWeight(selected ? FontWeight::SemiBold : FontWeight::Regular),
                                 selected ? pal.accent_ink : pal.ink})
                .With(Grow()),
            MiniToggle("↑", pal, false, ei + 1 < slide.elements.size(), FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.StepElementZ(ei, true); }, 22.0F),
            MiniToggle("↓", pal, false, ei > 0, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.StepElementZ(ei, false); }, 22.0F),
          }.With(
              Spacing(4.0F),
              Padding(EdgeInsets::Symmetric(6.0F, 4.0F)),
              Background(selected ? pal.accent_soft : Color::Transparent()),
              Border(selected ? pal.accent_border : Color::Transparent(), 1.0F),
              CornerRadius(4.0F),
              CrossAlign(CrossAxisAlignment::Center),
              PointerCursor(PointerCursorKind::Hand))
              .OnClick([pctrl, ei] { pctrl.SelectElement(ei); }));
        }
        if (slide.elements.empty()) {
          layer_rows.Add(Text("-").Style(TextStyle{Font::System(11.5F), pal.ink_muted}));
        }
        body.Add(section_card(Tr(strings::pane_layers), std::move(layer_rows)));
      }
    }
  } else if (cur_tab == 1) {
    const auto& meta = doc->Metadata();
    auto prop_row = [&](std::string k, const std::string& v) {
      return Row {
        Text(std::move(k)).Style(TextStyle{Font::System(11.5F), pal.ink_muted}).With(Frame{.width = 68.0F}),
        Text(v.empty() ? "-" : v).Style(TextStyle{Font::System(11.5F), pal.ink}).With(Grow()),
      }.With(Spacing(6.0F));
    };

    body.Add(Text(Tr(strings::insp_props))
                 .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink}));
    body.Add(Column {
      prop_row(Tr(strings::insp_title), meta.title),
      prop_row(Tr(strings::insp_author), meta.creator),
      prop_row(Tr(strings::insp_format), FormatExtName(doc->Format())),
      prop_row(Tr(strings::insp_producer), meta.application.empty() ? "HuxerUI Lib-Office" : meta.application),
    }.With(Spacing(6.0F), Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F),
           CrossAlign(CrossAxisAlignment::Stretch)));

    if (const WordDocument* w = doc->AsWord()) {
      if (!w->tracked_changes.empty()) {
        body.Add(Text(Tr(strings::insp_tracked) + " (" + std::to_string(w->tracked_changes.size()) + ")")
                     .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
                     .With(Padding(EdgeInsets{.top = 6.0F})));
        body.Add(
            Row {
              MiniToggle(Tr(strings::btn_accept_all), pal, true, true, FontWeight::SemiBold, FontSlant::Normal,
                         TextDecoration::None, [controller] { controller.Word().AcceptAllTrackedChanges(); }, 86.0F),
              MiniToggle(Tr(strings::btn_reject_all), pal, false, true, FontWeight::Medium, FontSlant::Normal,
                         TextDecoration::None, [controller] { controller.Word().RejectAllTrackedChanges(); }, 86.0F),
            }.With(Spacing(6.0F)));
        for (std::size_t ti = 0; ti < w->tracked_changes.size(); ++ti) {
          const auto& tc = w->tracked_changes[ti];
          const bool is_del = (tc.kind == TrackedChange::Kind::Deletion);
          const std::string author = tc.author.empty() ? Tr(strings::insp_author) : tc.author;
          const std::string action_hdr = UseString(StringVariant::Format(
              is_del ? strings::insp_deleted_by : strings::insp_inserted_by, author));
          body.Add(
              Row {
                Column {}.With(Frame{.width = 3.0F}, Background(is_del ? pal.danger : pal.accent)),
                Column {
                  Text(action_hdr)
                      .Style(TextStyle{Font::System(11.0F).WithWeight(FontWeight::SemiBold),
                                       is_del ? pal.danger : pal.accent_ink}),
                  Text(tc.text).Style(TextStyle{
                      Font::System(11.5F), pal.ink,
                      is_del ? TextDecoration::StrikeThrough : TextDecoration::Underline}),
                  Row {
                    MiniToggle(Tr(strings::btn_accept_one), pal, false, true, FontWeight::Medium,
                               FontSlant::Normal, TextDecoration::None,
                               [controller, ti] { controller.Word().AcceptTrackedChange(ti); }, 46.0F),
                    MiniToggle(Tr(strings::btn_reject_one), pal, false, true, FontWeight::Regular,
                               FontSlant::Normal, TextDecoration::None,
                               [controller, ti] { controller.Word().RejectTrackedChange(ti); }, 46.0F),
                  }.With(Spacing(4.0F), Padding(EdgeInsets{.top = 3.0F})),
                }.With(Grow(), Spacing(2.0F), Padding(EdgeInsets::Symmetric(8.0F, 6.0F))),
              }.With(Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(5.0F),
                     CrossAlign(CrossAxisAlignment::Stretch)));
        }
      }

      body.Add(Text(Tr(strings::insp_comments) + " (" + std::to_string(w->comments.size()) + ")")
                   .Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), pal.ink})
                   .With(Padding(EdgeInsets{.top = 6.0F})));

      auto c_theme = CompactInputTheme(pal.accent, false, 11.5F, FontWeight::Regular, pal.ink, 24.0F, {}, pal.surface);
      body.Add(
          Row {
            Theme(c_theme,
                  TextField(new_comment_val)
                      .Placeholder(Tr(strings::insp_comment_hint))
                      .OnChanged([new_comment_val](const TextEditingValue& v) { new_comment_val = v; })
                      .OnSubmitted([controller, new_comment_val] {
                        if (!new_comment_val->text.empty()) {
                          controller.Word().AddComment(ActionText(strings::author_you), new_comment_val->text);
                          new_comment_val = TextEditingValue::FromText("");
                        }
                      })
                      .With(Grow())),
            MiniToggle(Tr(strings::insp_add), pal, !new_comment_val->text.empty(), !new_comment_val->text.empty(),
                       FontWeight::SemiBold, FontSlant::Normal, TextDecoration::None,
                       [controller, new_comment_val] {
                         if (!new_comment_val->text.empty()) {
                           controller.Word().AddComment(ActionText(strings::author_you), new_comment_val->text);
                           new_comment_val = TextEditingValue::FromText("");
                         }
                       }, 44.0F),
          }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center)));

      for (std::size_t ci = 0; ci < w->comments.size(); ++ci) {
        const auto& c = w->comments[ci];
        const std::string author = c.author.empty() ? Tr(strings::reviewer) : c.author;
        const std::string initial = SafeFirstUtf8CodePoint(author, "?");
        Views c_items;
        c_items.Add(
            Row {
              Row {
                Text(initial).Style(TextStyle{Font::System(10.5F).WithWeight(FontWeight::Bold), Color::White()}),
              }.With(
                  Frame{.width = 20.0F, .height = 20.0F},
                  MainAlign(MainAxisAlignment::Center),
                  CrossAlign(CrossAxisAlignment::Center),
                  Background(c.resolved ? pal.ink_muted : pal.accent),
                  CornerRadius(10.0F)),
              Text(author)
                  .Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), pal.ink})
                  .With(Grow()),
              MiniToggle(c.resolved ? Tr(strings::btn_resolved) : Tr(strings::btn_resolve), pal, c.resolved, true,
                         FontWeight::Regular, FontSlant::Normal, TextDecoration::None,
                         [controller, ci] { controller.Word().ToggleCommentResolved(ci); }, 48.0F),
              MiniIconToggle(IconKind::Close, pal, false, true,
                             [controller, ci, reply_open_idx, reply_val] {
                               reply_open_idx = std::nullopt;
                               reply_val = TextEditingValue::FromText("");
                               controller.Word().DeleteComment(ci);
                             }, 20.0F),
            }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)));
        c_items.Add(Text(c.text).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}));
        for (const auto& rep : c.replies) {
          c_items.Add(Text(rep)
                          .Style(TextStyle{Font::System(10.5F), pal.ink_muted})
                          .With(Padding(EdgeInsets{.left = 10.0F})));
        }
        const std::optional<std::size_t> cur_reply_idx = reply_open_idx;
        if (cur_reply_idx.has_value() && *cur_reply_idx == ci) {
          c_items.Add(
              Row {
                Theme(c_theme,
                      TextField(reply_val)
                          .Placeholder(Tr(strings::insp_reply_placeholder))
                          .OnChanged([reply_val](const TextEditingValue& v) { reply_val = v; })
                          .OnSubmitted([controller, ci, reply_val, reply_open_idx] {
                            if (!reply_val->text.empty()) {
                              controller.Word().ReplyToComment(ci, ActionText(strings::author_you), reply_val->text);
                              reply_val = TextEditingValue::FromText("");
                              reply_open_idx = std::nullopt;
                            }
                          })
                          .With(Grow())),
                MiniToggle(Tr(strings::btn_reply), pal, true, !reply_val->text.empty(), FontWeight::SemiBold,
                           FontSlant::Normal, TextDecoration::None,
                           [controller, ci, reply_val, reply_open_idx] {
                             if (!reply_val->text.empty()) {
                               controller.Word().ReplyToComment(ci, ActionText(strings::author_you), reply_val->text);
                               reply_val = TextEditingValue::FromText("");
                               reply_open_idx = std::nullopt;
                             }
                           }, 44.0F),
              }.With(Spacing(4.0F), Padding(EdgeInsets{.top = 2.0F}), CrossAlign(CrossAxisAlignment::Center)));
        } else {
          c_items.Add(
              Row {
                Spacer(),
                MiniToggle(Tr(strings::btn_reply), pal, false, true, FontWeight::Regular, FontSlant::Normal,
                           TextDecoration::None,
                           [reply_open_idx, reply_val, ci] {
                             reply_open_idx = ci;
                             reply_val = TextEditingValue::FromText("");
                           }, 48.0F),
              }.With(CrossAlign(CrossAxisAlignment::Center)));
        }
        const bool dark_theme = (controller.ThemeMode() == OfficeThemeMode::Dark);
        const Color open_bg = dark_theme ? Color::Rgb(54, 46, 28) : Color::Rgb(255, 252, 240);
        const Color open_br = dark_theme ? Color::Rgb(132, 102, 42) : Color::Rgb(235, 218, 168);
        body.Add(
            Column { std::move(c_items) }.With(
                Spacing(5.0F),
                Padding(10.0F),
                Background(c.resolved ? pal.surface_alt : open_bg),
                Border(c.resolved ? pal.hairline : open_br, 1.0F),
                CornerRadius(6.0F),
                CrossAlign(CrossAxisAlignment::Stretch)));
      }
    }
  } else if (cur_tab == 2) {
    const std::string& text = cached_text;
    markdown::MarkdownStyle md_style;
    md_style.body = TextStyle{Font::System(12.0F), pal.ink};
    md_style.code = TextStyle{Font::Monospace(11.0F), pal.ink};
    md_style.link = pal.accent;
    md_style.muted = pal.ink_muted;
    md_style.code_background = pal.surface_alt;
    md_style.quote_background = pal.surface_alt;
    md_style.table_header_background = pal.accent_soft;
    md_style.border = pal.hairline;
    md_style.heading_sizes = {18.0F, 15.5F, 14.0F, 13.0F, 12.0F, 11.5F};
    md_style.block_spacing = 8.0F;
    md_style.list_spacing = 3.0F;
    md_style.indent = 16.0F;
    md_style.code_padding = 8.0F;
    md_style.table_cell_width = 110.0F;
    try {
      body.Add(Column {
        markdown::Markdown(text, markdown::MarkdownOptions{.style = md_style, .selectable = true}),
      }.With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F),
             CrossAlign(CrossAxisAlignment::Stretch)));
    } catch (...) {
      body.Add(
          Text(text)
              .Style(TextStyle{Font::Monospace(11.0F), pal.ink})
              .With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F)));
    }
  } else {
    const std::string& text = cached_text;
    body.Add(
        Text(text)
            .Style(TextStyle{Font::Monospace(11.0F), pal.ink})
            .With(Padding(10.0F), Background(pal.surface), Border(pal.hairline, 1.0F), CornerRadius(6.0F)));
  }

  return ScrollView(Column { std::move(body) }.With(
      Spacing(8.0F), Padding(12.0F), CrossAlign(CrossAxisAlignment::Stretch)))
      .With(Grow(), ScrollBar());
}

} // namespace

[[huxerui::composable]]
View OfficeInspectorView(OfficeController controller) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const DocumentFormat fmt = controller.Format();
  const OfficePalette pal = PaletteFor(fmt, controller.ThemeMode());
  auto tab = UseState<std::size_t>(0);
  const std::size_t cur_tab = tab;

  const std::array<std::string, 5> tab_labels = {
      Tr(strings::tab_format_pane), Tr(strings::insp_info), Tr(strings::insp_markdown),
      Tr(strings::insp_llm), Tr(strings::insp_json),
  };
  Views tab_bar;
  for (std::size_t i = 0; i < 5; ++i) {
    const bool active = (cur_tab == i);
    tab_bar.Add(
        Column {
          Text(tab_labels[i])
              .Align(TextAlign::Center)
              .Style(TextStyle{
                  Font::System(11.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                  active ? pal.accent_ink : pal.ink_secondary})
              .With(Padding(EdgeInsets::Symmetric(6.0F, 8.0F))),
          Column {}.With(Frame{.height = 2.0F}, Background(active ? pal.accent : Color::Transparent())),
        }.With(CrossAlign(CrossAxisAlignment::Stretch), PointerCursor(PointerCursorKind::Hand))
            .OnClick([tab, i] { tab = i; }));
  }
  tab_bar.Add(Spacer());

  View pane = (cur_tab == 0 && fmt == DocumentFormat::Docx)
                  ? WordInspectorFormatPane(controller)
                  : OfficeInspectorDynamicBody(controller, cur_tab);

  return Column {
    Row { std::move(tab_bar) }.With(
        Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
        Background(pal.surface),
        Border(pal.hairline, 1.0F)),
    std::move(pane),
  }.With(
      Frame{.width = 284.0F},
      Background(pal.chrome_bg),
      Border(pal.hairline, 1.0F),
      CrossAlign(CrossAxisAlignment::Stretch));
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
      if (controller.Spreadsheet().IsFormulaReferencePickActive()) {
        v = std::move(v).On<ViewEvents::BackRequested>([controller, win] {
          controller.Spreadsheet().SetFormulaEditingDraft(false, {});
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
