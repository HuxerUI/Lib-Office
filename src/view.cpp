#include <huxerui/office/view.h>

#include "internal/controller_access.h"
#include "internal/document_text.h"
#include "internal/paint.h"
#include "internal/text_util.h"
#include "internal/view_chrome.h"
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

[[huxerui::composable]]
View OfficeSearchBar(OfficeController controller) {
  ControllerAccess::BindEvents(controller, UseEvents());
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
    MiniIconToggle(IconKind::Close, pal, false, true, [controller, query_val, replace_val, replaced_count] {
      query_val = TextEditingValue::FromText("");
      replace_val = TextEditingValue::FromText("");
      replaced_count = std::nullopt;
      controller.SetSearchQuery("", controller.ActiveSearchOptions());
    }, 22.0F),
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
      CrossAlign(CrossAxisAlignment::Center));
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
    p.DrawLine({x0, y}, {x1, y}, track_color_, StrokeStyle{.width = 2.0F, .cap = StrokeCap::Round});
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

} // namespace

[[huxerui::composable]]
View OfficeStatusBar(OfficeController controller) {
  ControllerAccess::BindEvents(controller, UseEvents());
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
                           dirty ? Color::Rgb(180, 83, 9) : pal.accent_ink}),
    }.With(Spacing(5.0F), CrossAlign(CrossAxisAlignment::Center)),
    Row {
      Text(left_summary).Style(TextStyle{Font::System(11.0F), pal.ink_secondary}),
    }.With(wc_anchor,
           Padding(EdgeInsets::Symmetric(6.0F, 2.0F)),
           CornerRadius(3.0F),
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
View OfficeInspectorView(OfficeController controller) {
  ControllerAccess::BindEvents(controller, UseEvents());
  const OfficePalette pal = PaletteFor(controller.Format(), controller.ThemeMode());
  auto tab = UseState<std::size_t>(0);
  auto cached_doc_ptr = UseState<std::uintptr_t>(0);
  auto cached_rev = UseState<std::uint64_t>(static_cast<std::uint64_t>(-1));
  auto cached_tab = UseState<std::size_t>(static_cast<std::size_t>(-1));
  auto cached_truncation = UseState<std::string>("");
  const auto truncation = Tr(strings::insp_truncated);
  auto cached_text = UseState<std::string>("");
  auto new_comment_val = UseState(TextEditingValue::FromText(""));
  auto reply_open_idx = UseState<std::optional<std::size_t>>(std::nullopt);
  auto reply_val = UseState(TextEditingValue::FromText(""));
  auto reply_doc_ptr = UseState<std::uintptr_t>(0);

  const OfficeDocument* doc = controller.Document();
  const std::uint64_t doc_rev = internal::ControllerAccess::DocRevision(controller);
  const std::uintptr_t doc_key = reinterpret_cast<std::uintptr_t>(doc);
  const std::size_t cur_tab = tab;
  if (reply_doc_ptr != doc_key) {
    reply_doc_ptr = doc_key;
    reply_open_idx = std::nullopt;
    reply_val = TextEditingValue::FromText("");
  } else if (const std::optional<std::size_t> open_r = reply_open_idx;
             open_r.has_value() && (!doc || !doc->AsWord() || *open_r >= doc->AsWord()->comments.size())) {
    reply_open_idx = std::nullopt;
    reply_val = TextEditingValue::FromText("");
  }

  if (doc && cur_tab >= 2 && (cached_doc_ptr != doc_key || cached_rev != doc_rev || cached_tab != cur_tab ||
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
    cached_doc_ptr = doc_key;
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
      dots.Add(MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                          [on_pick] { on_pick(""); }, 24.0F));
      return Row { std::move(dots) }.With(Spacing(4.0F), CrossAlign(CrossAxisAlignment::Center));
    };

    if (const WordDocument* word = doc->AsWord()) {
      const auto wctrl = controller.Word();
      const auto blk_idx = wctrl.SelectedBlockIndex();
      const auto run = wctrl.ActiveRunStyle();
      Views style_rows;
      style_rows.Add(Row {
        MiniToggle("H1", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetHeading(1); }, 36.0F),
        MiniToggle("H2", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetHeading(2); }, 36.0F),
        MiniToggle("H3", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetHeading(3); }, 36.0F),
        MiniToggle("P", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetHeading(0); }, 34.0F),
        MiniToggle("Q", pal, false, true, FontWeight::Medium, FontSlant::Italic, TextDecoration::None,
                   [wctrl] { wctrl.SetQuoteStyle(); }, 34.0F),
        MiniToggle("</>", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetCodeStyle(); }, 40.0F),
      }.With(Spacing(4.0F)));
      style_rows.Add(Row {
        MiniToggle("B", pal, run.bold, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.ToggleBold(); }, 32.0F),
        MiniToggle("I", pal, run.italic, true, FontWeight::Regular, FontSlant::Italic, TextDecoration::None,
                   [wctrl] { wctrl.ToggleItalic(); }, 32.0F),
        MiniToggle("U", pal, run.underline, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::Underline,
                   [wctrl] { wctrl.ToggleUnderline(); }, 32.0F),
        MiniToggle("S", pal, run.strikethrough, true, FontWeight::Regular, FontSlant::Normal, TextDecoration::StrikeThrough,
                   [wctrl] { wctrl.ToggleStrike(); }, 32.0F),
        MiniToggle("A-", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.AdjustFontSize(-1.0); }, 34.0F),
        MiniToggle("A+", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.AdjustFontSize(1.0); }, 34.0F),
      }.With(Spacing(4.0F)));
      style_rows.Add(swatch_row([wctrl](std::string rgb) { wctrl.SetColor(std::move(rgb)); }));
      style_rows.Add(Row {
        MiniToggle("L", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Left); }, 34.0F),
        MiniToggle("C", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Center); }, 34.0F),
        MiniToggle("R", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Right); }, 34.0F),
        MiniToggle("J", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetAlign(ParagraphAlign::Justify); }, 34.0F),
        MiniToggle("1.0", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetLineSpacing(1.0); }, 34.0F),
        MiniToggle("1.5", pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetLineSpacing(1.5); }, 34.0F),
      }.With(Spacing(4.0F)));
      body.Add(section_card(Tr(strings::pane_word_style), std::move(style_rows)));

      Views page_rows;
      page_rows.Add(Row {
        MiniToggle("1C", pal, word->columns <= 1, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetColumns(1); }, 36.0F),
        MiniToggle("2C", pal, word->columns == 2, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetColumns(2); }, 36.0F),
        MiniToggle("3C", pal, word->columns == 3, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.SetColumns(3); }, 36.0F),
        MiniToggle(Tr(strings::btn_orientation), pal, false, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                   [wctrl] { wctrl.TogglePageOrientation(); }, 96.0F),
      }.With(Spacing(4.0F)));
      body.Add(section_card(Tr(strings::tab_layout), std::move(page_rows)));

      if (blk_idx < word->blocks.size() && word->blocks[blk_idx].kind == BlockKind::Image) {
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
    } else if (doc->AsWorkbook()) {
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
      body.Add(section_card(Tr(strings::pane_sheet_cell), std::move(cell_rows)));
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
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::None); }, 50.0F),
            MiniToggle("Fade", pal, el.entrance_animation == EntranceAnimation::Fade, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::Fade); }, 48.0F),
            MiniToggle("FlyIn", pal, el.entrance_animation == EntranceAnimation::FlyIn, true, FontWeight::Medium, FontSlant::Normal, TextDecoration::None,
                       [pctrl] { pctrl.SetSelectedElementAnimation(EntranceAnimation::FlyIn); }, 50.0F),
            MiniToggle("×", pal, false, true, FontWeight::Bold, FontSlant::Normal, TextDecoration::None,
                       [pctrl, ei] { pctrl.RemoveElement(ei); }, 34.0F),
          }.With(Spacing(4.0F)));
        } else {
          prop_rows.Add(Text(Tr(strings::pane_no_selection)).Style(TextStyle{Font::System(11.5F), pal.ink_muted}));
        }
        body.Add(section_card(Tr(strings::pane_element_props), std::move(prop_rows)));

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
        body.Add(
            Column { std::move(c_items) }.With(
                Spacing(5.0F),
                Padding(10.0F),
                Background(c.resolved ? pal.surface_alt : Color::Rgb(255, 252, 240)),
                Border(c.resolved ? pal.hairline : Color::Rgb(235, 218, 168), 1.0F),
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

  return Column {
    Row { std::move(tab_bar) }.With(
        Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
        Background(pal.surface),
        Border(pal.hairline, 1.0F)),
    ScrollView(Column { std::move(body) }.With(
        Spacing(8.0F), Padding(12.0F), CrossAlign(CrossAxisAlignment::Stretch)))
        .With(Grow(), ScrollBar()),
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
  if (controller.PrintPreviewOpen()) {
    return OfficePrintPreviewView(controller, PaletteFor(fmt, controller.ThemeMode()));
  }
  if (controller.BackstageOpen()) {
    return OfficeBackstageView(controller, PaletteFor(fmt, controller.ThemeMode()));
  }
  if (fmt == DocumentFormat::Docx) {
    return WordCanvasView(controller, options.word);
  }
  if (fmt == DocumentFormat::Xlsx) {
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
      return internal::SlideshowPlayerSurface(controller);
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

  return Column {
    Text(strings::empty_office)
        .Style(TextStyle{Font::System(13.5F), Color::Rgb(108, 117, 128)}),
  }.With(
      Padding(40.0F),
      Grow(),
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      Background(Color::Rgb(234, 237, 242)));
}


#undef Tr
} // namespace huxerui::office
