#pragma once

#include <huxerui/office/view.h>

#include <huxerui/bitmap.h>
#include <huxerui/color.h>
#include <huxerui/geometry.h>
#include <huxerui/presentation.h>
#include <huxerui/text.h>
#include <huxerui/theme.h>
#include <huxerui/view.h>

#include <array>
#include <cstddef>
#include <functional>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

namespace huxerui::office::internal {

struct OfficePalette {
  huxerui::Color accent;
  huxerui::Color accent_soft;
  huxerui::Color accent_border;
  huxerui::Color accent_ink;
  huxerui::Color ribbon_tray = huxerui::Color::Rgb(240, 243, 248);
  huxerui::Color tab_strip = huxerui::Color::Rgb(240, 243, 248);
  huxerui::Color desk_bg = huxerui::Color::Rgb(234, 237, 242);
  huxerui::Color chrome_bg = huxerui::Color::Rgb(246, 248, 251);
  huxerui::Color surface = huxerui::Color::White();
  huxerui::Color surface_alt = huxerui::Color::Rgb(248, 250, 252);
  huxerui::Color hairline = huxerui::Color::Rgb(224, 229, 236);
  huxerui::Color border_strong = huxerui::Color::Rgb(203, 210, 220);
  huxerui::Color ink = huxerui::Color::Rgb(31, 35, 40);
  huxerui::Color ink_secondary = huxerui::Color::Rgb(82, 91, 102);
  huxerui::Color ink_muted = huxerui::Color::Rgb(130, 140, 152);
  huxerui::Color danger = huxerui::Color::Rgb(196, 43, 28);
};

enum class IconKind {
  Undo, Redo, Cut, Copy, Paste, Brush, Printer,
  Highlighter, FillBucket, LineSpacing, TextCase, WrapText, Borders, CellStyles,
  AlignLeft, AlignCenter, AlignRight,
  BulletList, NumberList, CheckList, IndentInc, IndentDec,
  ParaPlus, Table, Picture, Video, Chart, Link, PageBreak, TextBox, Divider, HeaderFooter,
  Trash, Check, Close, Comment, TrackEdit,
  PageLayout, WebLayout, Ruler, Margins, Orient, Watermark, Palette,
  AutoSum, RowPlus, ColPlus, Grid, Freeze, FormulaFx,
  SortAsc, SortDesc, SheetPlus, Dedup,
  SlidePlus, Duplicate, ArrowUp, ArrowDown, Notes, Play, Sorter, Sparkle,
  Search, ChevronLeft, ChevronRight, ChevronDown, ZoomMinus, ZoomPlus, FileMenu,
};

struct OfficeMenuOption {
  std::string label;
  std::string subtitle;
  std::string shortcut;
  std::optional<IconKind> icon;
  bool checked = false;
  bool is_divider = false;
  std::function<void()> on_select;
};

struct SlideVisualTheme {
  std::string id;
  std::string name_en;
  std::string name_zh;
  huxerui::Color slide_bg;
  huxerui::Color stripe;
  huxerui::Color divider;
  huxerui::Color title_ink;
  huxerui::Color body_ink;
  huxerui::Color footer_ink;
};

std::string FormatExtName(DocumentFormat fmt);
std::string SafeFirstUtf8CodePoint(std::string_view s, std::string_view fallback = "R");
void SafeTruncateUtf8(std::string& s, std::size_t max_bytes);
OfficePalette PaletteFor(DocumentFormat fmt);
huxerui::Color ParseHexColor(std::string_view hex, huxerui::Color fallback);
huxerui::Font MakeRunFont(std::string_view family, float size_px, huxerui::FontWeight weight,
                          huxerui::FontSlant slant);
huxerui::ThemeDefinition CompactInputTheme(huxerui::Color accent, bool borderless, float font_size,
                                           huxerui::FontWeight weight, huxerui::Color text_color,
                                           float min_height = 24.0F, std::string_view family = {},
                                           huxerui::Color bg = huxerui::Color::Transparent());
std::string FormatMetricNum(double v);
std::string FontDisplayName(std::string_view family, bool is_zh);
std::string FormatFontSizeLabel(double pt, bool is_zh);
huxerui::Bitmap BuildSampleInfographicBitmap();
SlideVisualTheme ResolveSlideTheme(std::string_view id);

huxerui::View OfficeIcon(IconKind kind, huxerui::Color color, float size = 16.0F);
huxerui::View OfficePopoverShell(huxerui::View content, float width, const OfficePalette& pal);
huxerui::View BuildOfficeMenuRows(const huxerui::PopupContext& ctx, const OfficePalette& pal,
                                  const std::vector<OfficeMenuOption>& options);

void ShowOfficeMenuPopup(const huxerui::PopupHandle& popup, const huxerui::ViewHandle& anchor,
                         const OfficePalette& pal, std::vector<OfficeMenuOption> options,
                         float width = 200.0F, huxerui::AnchorSide side = huxerui::AnchorSide::Below);
void ShowOfficeContextMenuAt(const huxerui::PopupHandle& popup, huxerui::Point window_pos,
                             const OfficePalette& pal,
                             std::function<huxerui::View(const huxerui::PopupContext&)> mini_bar,
                             std::vector<OfficeMenuOption> options, float width = 224.0F);
void ShowFontFamilyPopup(const huxerui::PopupHandle& popup, const huxerui::ViewHandle& anchor,
                         const OfficePalette& pal, std::string current_family, bool is_zh,
                         std::string grp_sys, std::string grp_cjk, std::string grp_latin,
                         std::function<void(std::string)> on_pick);
void ShowFontSizePopup(const huxerui::PopupHandle& popup, const huxerui::ViewHandle& anchor,
                       const OfficePalette& pal, double current_pt, std::string hdr_cn, std::string hdr_pt,
                       std::function<void(double)> on_pick);
void ShowOfficeColorPopup(const huxerui::PopupHandle& popup, const huxerui::ViewHandle& anchor,
                          const OfficePalette& pal, std::string current_hex, std::string clear_label,
                          std::string theme_hdr, std::string std_hdr,
                          std::function<void(std::string)> on_pick);
void ShowSlideLayoutPopup(const huxerui::PopupHandle& popup, const huxerui::ViewHandle& anchor,
                          const OfficePalette& pal, std::string current_layout,
                          std::array<std::string, 6> labels, std::function<void(std::string)> on_pick);
void ShowCellStylePopup(const huxerui::PopupHandle& popup, const huxerui::ViewHandle& anchor,
                        const OfficePalette& pal, std::array<std::string, 7> labels,
                        std::function<void(std::string)> on_pick);

huxerui::View RibbonGroup(huxerui::View content, std::string title, const OfficePalette& pal, bool divider = true);
huxerui::View FlatToolBtn(huxerui::View icon, std::string label, const OfficePalette& pal, bool active, bool enabled,
                          std::function<void()> on_click, bool show_caret = false);
huxerui::View MiniToggle(std::string label, const OfficePalette& pal, bool active, bool enabled,
                         huxerui::FontWeight weight, huxerui::FontSlant slant, huxerui::TextDecoration deco,
                         std::function<void()> on_click, float width = 26.0F);
huxerui::View MiniIconToggle(IconKind icon, const OfficePalette& pal, bool active, bool enabled,
                             std::function<void()> on_click, float width = 26.0F);
huxerui::View ComboBoxTrigger(std::string value, float width, const OfficePalette& pal, huxerui::ViewHandle anchor,
                              std::function<void()> on_click);
huxerui::View FontColorSplitBtn(huxerui::Color bar_color, const OfficePalette& pal, huxerui::ViewHandle anchor,
                                std::function<void()> on_click);
huxerui::View IconColorSplitBtn(IconKind icon, huxerui::Color bar_color, const OfficePalette& pal,
                                huxerui::ViewHandle anchor, std::function<void()> on_click);
huxerui::View StyleCard(std::string sample, std::string caption, float sample_sz, huxerui::FontWeight sample_w,
                        huxerui::FontSlant slant, huxerui::Color sample_col, bool active, const OfficePalette& pal,
                        std::function<void()> on_click);

[[huxerui::composable]]
huxerui::View TableGridPickerBody(huxerui::PopupContext ctx, OfficePalette pal,
                                  std::function<void(std::size_t, std::size_t)> on_select);

[[huxerui::composable]]
huxerui::View OfficeChartCard(const OfficeChart& chart, const OfficePalette& pal, float width, float zoom,
                              std::function<void(ChartKind)> on_switch_kind, std::function<void()> on_remove);

[[huxerui::composable]]
huxerui::View HyperlinkPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx,
                                   std::string init_url, std::string init_label);

[[huxerui::composable]]
huxerui::View WordHorizontalRuler(OfficeController controller, float base_page_w, float margin_l_pt, float margin_r_pt,
                                  float zoom, const OfficePalette& pal, bool editable);

[[huxerui::composable]]
huxerui::View ParagraphSettingsPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx);

[[huxerui::composable]]
huxerui::View ChartDataPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx,
                                   std::size_t block_index);

[[huxerui::composable]]
huxerui::View ImagePropsPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx,
                                    std::size_t block_index);

[[huxerui::composable]]
huxerui::View CellFormatPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx);

[[huxerui::composable]]
huxerui::View MultiSortPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx);

[[huxerui::composable]]
huxerui::View RowColSizePopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx,
                                    bool is_row, std::uint32_t index);

[[huxerui::composable]]
huxerui::View CellCommentPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx);

[[huxerui::composable]]
huxerui::View TocSettingsPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx,
                                     std::size_t block_index);

[[huxerui::composable]]
huxerui::View FootnotePopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx);

[[huxerui::composable]]
huxerui::View CustomMarginsPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx);

[[huxerui::composable]]
huxerui::View CustomWatermarkPopoverBody(OfficeController controller, OfficePalette pal, huxerui::PopupContext ctx);

[[huxerui::composable]]
huxerui::View WordVerticalRuler(OfficeController controller, float margin_top_pt, float zoom,
                                const OfficePalette& pal, bool editable);

} // namespace huxerui::office::internal
