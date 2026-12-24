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
  Color accent;
  Color accent_soft;
  Color accent_border;
  Color accent_ink;
  Color ribbon_tray = Color::Rgb(240, 243, 248);
  Color tab_strip = Color::Rgb(240, 243, 248);
  Color desk_bg = Color::Rgb(234, 237, 242);
  Color chrome_bg = Color::Rgb(246, 248, 251);
  Color surface = Color::White();
  Color surface_alt = Color::Rgb(248, 250, 252);
  Color hairline = Color::Rgb(224, 229, 236);
  Color border_strong = Color::Rgb(203, 210, 220);
  Color ink = Color::Rgb(31, 35, 40);
  Color ink_secondary = Color::Rgb(82, 91, 102);
  Color ink_muted = Color::Rgb(130, 140, 152);
  Color ink_disabled = Color::Rgb(178, 185, 194);
  Color danger = Color::Rgb(196, 43, 28);
};

enum class IconKind {
  Undo, Redo, Cut, Copy, Paste, Brush, Printer,
  Highlighter, FillBucket, LineSpacing, TextCase, WrapText, Borders, CellStyles,
  AlignLeft, AlignCenter, AlignRight, AlignJustify,
  BulletList, NumberList, CheckList, IndentInc, IndentDec,
  ParaPlus, Table, Picture, Video, Chart, Link, PageBreak, TextBox, Divider, HeaderFooter,
  Trash, Check, Close, Comment, TrackEdit,
  PageLayout, WebLayout, Ruler, Margins, Orient, Watermark, Palette,
  AutoSum, RowPlus, ColPlus, Grid, Freeze, FormulaFx,
  SortAsc, SortDesc, SheetPlus, Dedup,
  SlidePlus, Duplicate, ArrowUp, ArrowDown, Notes, Play, Sorter, Sparkle,
  Search, ChevronLeft, ChevronRight, ChevronDown, ChevronUp, ZoomMinus, ZoomPlus, FileMenu,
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
  SlideTheme id;
  StringResource name;
  Color slide_bg;
  Color stripe;
  Color divider;
  Color title_ink;
  Color body_ink;
  Color footer_ink;
};

void AddDefaultSlide(const OfficeController& controller);

std::string FormatExtName(DocumentFormat fmt);

OfficePalette PaletteFor(DocumentFormat fmt, OfficeThemeMode mode = OfficeThemeMode::Light);

Font MakeRunFont(std::string_view family, float size_px, FontWeight weight,
                          FontSlant slant);

ThemeDefinition CompactInputTheme(Color accent, bool borderless, float font_size,
                                           FontWeight weight, Color text_color,
                                           float min_height = 24.0F, std::string_view family = {},
                                           Color bg = Color::Transparent());

std::string FormatMetricNum(double v);

std::string FontDisplayName(std::string_view family);

std::string FormatFontSizeLabel(double pt, bool use_cn_sizes);

Bitmap BuildSampleInfographicBitmap();

SlideVisualTheme ResolveSlideTheme(SlideTheme id);

View OfficeIcon(IconKind kind, Color color, float size = 16.0F);

View OfficePopoverShell(View content, float width, const OfficePalette& pal);

View OfficeAdaptivePopoverShell(View content, float min_width, const OfficePalette& pal,
                                float max_width = 420.0F);

void ShowOfficeMenuPopup(const PopupHandle& popup, const ViewHandle& anchor,
                         const OfficePalette& pal, std::vector<OfficeMenuOption> options,
                         float width = 200.0F, AnchorSide side = AnchorSide::Below);

void ShowOfficeContextMenuAt(const PopupHandle& popup, Point window_pos,
                             const OfficePalette& pal,
                             std::function<View(const PopupContext&)> mini_bar,
                             std::vector<OfficeMenuOption> options, float width = 224.0F);

void ShowFontFamilyPopup(const PopupHandle& popup, const ViewHandle& anchor,
                         const OfficePalette& pal, std::string current_family,
                         std::string grp_sys, std::string grp_cjk, std::string grp_latin,
                         std::function<void(std::string)> on_pick);

void ShowFontSizePopup(const PopupHandle& popup, const ViewHandle& anchor,
                       const OfficePalette& pal, double current_pt, std::string hdr_cn, std::string hdr_pt,
                       std::function<void(double)> on_pick);

void ShowOfficeColorPopup(const PopupHandle& popup, const ViewHandle& anchor,
                          const OfficePalette& pal, std::string current_hex, std::string clear_label,
                          std::string theme_hdr, std::string std_hdr,
                          std::function<void(std::string)> on_pick);

void ShowSlideLayoutPopup(const PopupHandle& popup, const ViewHandle& anchor,
                          const OfficePalette& pal, std::string current_layout,
                          std::array<std::string, 6> labels, std::function<void(SlideLayout)> on_pick);

void ShowCellStylePopup(const PopupHandle& popup, const ViewHandle& anchor,
                        const OfficePalette& pal, std::array<std::string, 7> labels,
                        std::function<void(CellStylePreset)> on_pick);

View RibbonGroup(View content, std::string title, const OfficePalette& pal, bool divider = true);

View FlatToolBtn(View icon, std::string label, const OfficePalette& pal, bool active, bool enabled,
                          std::function<void()> on_click, bool show_caret = false);

View MiniToggle(std::string label, const OfficePalette& pal, bool active, bool enabled,
                         FontWeight weight, FontSlant slant, TextDecoration deco,
                         std::function<void()> on_click, float width = 26.0F);

View MiniIconToggle(IconKind icon, const OfficePalette& pal, bool active, bool enabled,
                             std::function<void()> on_click, float width = 26.0F);

View ComboBoxTrigger(std::string value, float width, const OfficePalette& pal, ViewHandle anchor,
                              std::function<void()> on_click);

View FontColorSplitBtn(Color bar_color, const OfficePalette& pal, ViewHandle anchor,
                                std::function<void()> on_click);

View IconColorSplitBtn(IconKind icon, Color bar_color, const OfficePalette& pal,
                                ViewHandle anchor, std::function<void()> on_click);

View StyleCard(std::string sample, std::string caption, float sample_sz, FontWeight sample_w,
                        FontSlant slant, Color sample_col, bool active, const OfficePalette& pal,
                        std::function<void()> on_click, bool monospace = false);

View TableGridPickerBody(PopupContext ctx, OfficePalette pal,
                                  std::function<void(std::size_t, std::size_t)> on_select);

View HyperlinkPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                   std::string init_url, std::string init_label);

struct WordRulerPage;

View WordRuler(OfficeController controller, State<WordRulerPage> page, Axis axis,
               const OfficePalette& pal, bool editable);

View ParagraphSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View ChartDataPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                   std::size_t block_index);

View SheetChartPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                    std::size_t chart_index);

View ImagePropsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                    std::size_t block_index);

View CellFormatPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View MultiSortPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View RowColSizePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                    bool is_row, std::uint32_t index);

View CellCommentPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View TocSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                     std::size_t block_index);

View FootnotePopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx, bool is_endnote = false);

View ColumnFilterPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx, std::uint32_t col);

View EquationPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                         std::optional<std::pair<std::size_t, std::size_t>> edit_target = std::nullopt,
                         std::string initial_expr = {});

View CustomMarginsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View CustomWatermarkPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View TablePropertiesPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx,
                                std::size_t block_index);

View FontSettingsPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View SlideMasterPopoverBody(OfficeController controller, OfficePalette pal, PopupContext ctx);

View OfficeBackstageView(OfficeController controller, OfficePalette pal);

View OfficePrintPreviewView(OfficeController controller, OfficePalette pal);

View OfficeVideoPlayerPopoverBody(std::shared_ptr<const OfficeDocument> doc, OfficeVideo video,
                                 OfficePalette pal, PopupContext ctx);

} // namespace huxerui::office::internal
