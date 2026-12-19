#include <app_resources.h>
#include "document_files.h"
#include "demo/documents.h"
#include <huxerui/file_drop.h>
#include <huxerui/huxerui.h>
#include <huxerui/office.h>
#include <huxerui/print.h>

#include <algorithm>
#include <cctype>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <deque>
#include <filesystem>
#include <memory>
#include <optional>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace {

const std::vector<std::string> kOfficeExtensions{"docx", "docm", "xlsx", "xlsm", "pptx", "pptm", "csv", "tsv", "md", "markdown"};

struct ShellPalette {
  Color accent;
  Color chrome_bg;
  Color active_tab_bg;
  Color inactive_tab_bg;
  Color shell_bg;
  Color surface;
  Color border;
  Color ink;
  Color ink_secondary;
  Color ink_muted;
  Color chip_active_bg;
  Color chip_active_border;
};

ShellPalette ResolveShellPalette(OfficeThemeMode mode, DocumentFormat fmt) {
  const Color accent = (fmt == DocumentFormat::Xlsx)
                           ? Color::Rgb(33, 115, 70)
                           : (fmt == DocumentFormat::Pptx ? Color::Rgb(210, 71, 38)
                                                          : Color::Rgb(43, 87, 154));
  if (mode == OfficeThemeMode::Dark) {
    return ShellPalette{
        .accent = (fmt == DocumentFormat::Xlsx)
                      ? Color::Rgb(52, 211, 153)
                      : (fmt == DocumentFormat::Pptx ? Color::Rgb(251, 146, 60) : Color::Rgb(96, 165, 250)),
        .chrome_bg = Color::Rgb(26, 32, 44),
        .active_tab_bg = Color::Rgb(42, 51, 68),
        .inactive_tab_bg = Color::Rgb(20, 25, 34),
        .shell_bg = Color::Rgb(17, 22, 31),
        .surface = Color::Rgb(34, 41, 55),
        .border = Color::Rgb(54, 64, 84),
        .ink = Color::Rgb(236, 241, 248),
        .ink_secondary = Color::Rgb(176, 188, 206),
        .ink_muted = Color::Rgb(132, 145, 166),
        .chip_active_bg = Color::Rgb(45, 55, 72),
        .chip_active_border = Color::Rgb(74, 89, 114),
    };
  }
  if (mode == OfficeThemeMode::EyeCare) {
    return ShellPalette{
        .accent = accent,
        .chrome_bg = Color::Rgb(216, 232, 218),
        .active_tab_bg = Color::Rgb(243, 249, 242),
        .inactive_tab_bg = Color::Rgb(201, 221, 204),
        .shell_bg = Color::Rgb(224, 236, 225),
        .surface = Color::Rgb(243, 249, 242),
        .border = Color::Rgb(178, 200, 181),
        .ink = Color::Rgb(28, 44, 32),
        .ink_secondary = Color::Rgb(62, 84, 68),
        .ink_muted = Color::Rgb(102, 124, 108),
        .chip_active_bg = Color::Rgb(243, 249, 242),
        .chip_active_border = Color::Rgb(166, 192, 170),
    };
  }
  return ShellPalette{
      .accent = accent,
      .chrome_bg = (fmt == DocumentFormat::Xlsx)
                       ? Color::Rgb(238, 244, 240)
                       : (fmt == DocumentFormat::Pptx ? Color::Rgb(247, 240, 238) : Color::Rgb(239, 243, 249)),
      .active_tab_bg = Color::White(),
      .inactive_tab_bg = (fmt == DocumentFormat::Xlsx)
                             ? Color::Rgb(224, 234, 228)
                             : (fmt == DocumentFormat::Pptx ? Color::Rgb(237, 226, 223) : Color::Rgb(225, 232, 241)),
      .shell_bg = Color::Rgb(234, 237, 242),
      .surface = Color::White(),
      .border = Color::Rgb(203, 210, 219),
      .ink = Color::Rgb(28, 33, 41),
      .ink_secondary = Color::Rgb(74, 83, 94),
      .ink_muted = Color::Rgb(124, 134, 148),
      .chip_active_bg = Color::White(),
      .chip_active_border = Color::Rgb(203, 210, 219),
  };
}

using clear_office::DocumentTab;

using DocumentTabs = std::vector<DocumentTab>;

enum class CloseTarget { None, Tab, Window };

struct PendingClose {
  std::size_t index = 0;
  CloseTarget target = CloseTarget::None;
  bool operator==(const PendingClose&) const = default;
};

struct OpenQueue {
  std::deque<FileReference> files;
  State<bool> pending{false};
  bool opening = false;
  std::optional<WindowHandle> window;

  void Add(FileReference file) {
    files.push_back(std::move(file));
    pending = true;
  }
};

std::string ExtensionFromMimeType(std::string_view mime) {
  const auto semi = mime.find(';');
  if (semi != std::string_view::npos) mime = mime.substr(0, semi);
  while (!mime.empty() && std::isspace(static_cast<unsigned char>(mime.front()))) mime.remove_prefix(1);
  while (!mime.empty() && std::isspace(static_cast<unsigned char>(mime.back()))) mime.remove_suffix(1);
  std::string lower(mime);
  std::ranges::transform(lower, lower.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  if (lower == "application/vnd.openxmlformats-officedocument.wordprocessingml.document") return "docx";
  if (lower == "application/vnd.ms-word.document.macroenabled.12") return "docm";
  if (lower == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") return "xlsx";
  if (lower == "application/vnd.ms-excel.sheet.macroenabled.12") return "xlsm";
  if (lower == "application/vnd.openxmlformats-officedocument.presentationml.presentation") return "pptx";
  if (lower == "application/vnd.ms-powerpoint.presentation.macroenabled.12") return "pptm";
  if (lower == "text/csv" || lower == "text/comma-separated-values" || lower == "application/csv") return "csv";
  if (lower == "text/tab-separated-values") return "tsv";
  if (lower == "text/markdown" || lower == "text/x-markdown") return "md";
  return {};
}

std::string ResolveOfficeExtension(const FileReference& file) {
  const auto ext = clear_office::LowerExtension(file.Name());
  if (std::ranges::find(kOfficeExtensions, ext) != kOfficeExtensions.end()) return ext;
  if (const auto mime = file.ContentType(); mime && !mime->empty()) {
    return ExtensionFromMimeType(*mime);
  }
  return {};
}

bool IsOfficeFile(const FileReference& file) {
  if (file.Type() != FileType::File) return false;
  return !ResolveOfficeExtension(file).empty();
}

void InstallFileActivation(ApplicationContext& context) {
  auto queue = std::make_shared<OpenQueue>();
  context.Provide(queue);
  auto activate = [queue](const ApplicationActivation& activation) {
    const auto* opened = std::get_if<FileActivation>(&activation);
    if (!opened) return;
    const auto previous_size = queue->files.size();
    for (const auto& file : opened->files) {
      if (IsOfficeFile(file)) queue->Add(file);
    }
    if (queue->files.size() != previous_size && queue->window) queue->window->Activate();
  };
  const auto& startup = UseApplication().StartupActivation();
  if (startup) activate(*startup);
  context.OnActivation(activate);
}

StringResource OfficeErrorText(OfficeErrorCode code) {
  switch (code) {
    case OfficeErrorCode::InvalidArgument: return app::strings::error_argument;
    case OfficeErrorCode::FileNotFound: return app::strings::error_missing;
    case OfficeErrorCode::IoError: return app::strings::error_io;
    case OfficeErrorCode::InvalidArchive: return app::strings::error_archive;
    case OfficeErrorCode::UnsupportedCompression: return app::strings::error_compression;
    case OfficeErrorCode::EncryptedDocument: return app::strings::error_encrypted;
    case OfficeErrorCode::LegacyBinaryFormat: return app::strings::error_legacy;
    case OfficeErrorCode::UnsupportedFormat: return app::strings::error_format;
    case OfficeErrorCode::InvalidXml: return app::strings::error_xml;
    case OfficeErrorCode::MissingRequiredPart: return app::strings::error_part;
    case OfficeErrorCode::LimitExceeded: return app::strings::error_limit;
    case OfficeErrorCode::SerializationError: return app::strings::error_serialize;
  }
  return app::strings::error_io;
}

struct StatusToast {
  StringResource label;
  std::optional<StringVariant> first, second;
  bool operator==(const StatusToast&) const = default;
};

std::string UseStatusText(const std::optional<StatusToast>& toast) {
  if (!toast) return {};
  if (!toast->first) return UseString(toast->label);
  const auto first = UseString(*toast->first);
  if (!toast->second) return UseString(toast->label, first);
  return UseString(toast->label, first, UseString(*toast->second));
}

StatusToast PrintFailure(print::PrintErrorCode code) {
  using print::PrintErrorCode;
  const auto failed = app::strings::toast_print_failed;
  switch (code) {
    case PrintErrorCode::Unsupported: return {failed, app::strings::error_print_unsupported};
    case PrintErrorCode::Unavailable: return {app::strings::toast_print_unavailable};
    case PrintErrorCode::Busy: return {failed, app::strings::error_print_busy};
    case PrintErrorCode::InvalidSettings: return {failed, app::strings::error_print_settings};
    case PrintErrorCode::InvalidPageRange: return {failed, app::strings::error_print_range};
    case PrintErrorCode::ReadFailed: return {failed, app::strings::error_print_read};
    case PrintErrorCode::UnsupportedFormat: return {failed, app::strings::error_format};
    case PrintErrorCode::InvalidDocument: return {failed, app::strings::error_print_document};
    case PrintErrorCode::RenderFailed: return {failed, app::strings::error_print_render};
    case PrintErrorCode::Cancelled: return {app::strings::toast_print_cancelled};
    case PrintErrorCode::PlatformFailure: return {failed, app::strings::error_print_system};
  }
  return {failed, app::strings::error_print_system};
}

struct PendingUnlock {
  std::shared_ptr<const FileReference> file;
  std::string name;
  bool wrong_password = false;
  std::optional<File> draft;

  bool operator==(const PendingUnlock&) const = default;
};

Task<void> OpenPendingFiles(std::shared_ptr<OpenQueue> queue, OfficeController session_anchor,
                            State<DocumentTabs> tabs,
                            State<std::size_t> active_tab, State<std::optional<StatusToast>> status,
                            State<std::optional<PendingUnlock>> pending_unlock) {
  if (queue->opening) co_return;
  queue->opening = true;
  std::optional<StatusToast> first_error;
  while (!queue->files.empty()) {
    FileReference file = std::move(queue->files.front());
    queue->files.pop_front();
    const auto source = file.AsFile();
    const std::string name = file.Name();
    if (source) {
      const DocumentTabs& list = tabs;
      const auto existing = std::ranges::find(list, source, &DocumentTab::LocalSource);
      if (existing != list.end()) {
        active_tab = static_cast<std::size_t>(existing - list.begin());
        status = StatusToast{app::strings::toast_opened, name};
        continue;
      }
    }

    status = StatusToast{app::strings::toast_opening, name};
    const std::string lower_ext = ResolveOfficeExtension(file);
    OfficeResult<OfficeDocument> loaded = OfficeResult<OfficeDocument>::Failure(
        {OfficeErrorCode::UnsupportedFormat, "Unsupported format", {}, std::nullopt});
    if (lower_ext == "csv" || lower_ext == "tsv") {
      loaded = co_await OfficeDocument::OpenCsvAsync(file);
    } else if (lower_ext == "md" || lower_ext == "markdown") {
      auto raw = co_await file.ReadBytesAsync();
      if (!raw.Succeeded()) {
        loaded = OfficeResult<OfficeDocument>::Failure(
            {OfficeErrorCode::IoError, raw.Error().message, {}, raw.Error()});
      } else {
        std::string stem = name;
        if (const auto dot = stem.find_last_of('.'); dot != std::string::npos) stem = stem.substr(0, dot);
        const std::string_view sv(reinterpret_cast<const char*>(raw->data()), raw->size());
        loaded = OfficeDocument::CreateWordFromMarkdown(sv, MarkdownImportOptions{.title = std::move(stem)});
      }
    } else {
      loaded = co_await OfficeDocument::OpenAsync(file);
    }
    if (!loaded.Succeeded()) {
      if (loaded.Error().code == OfficeErrorCode::EncryptedDocument) {
        pending_unlock = PendingUnlock{std::make_shared<FileReference>(std::move(file)), name};
        status = std::optional<StatusToast>{};
        break;
      }
      if (!first_error) {
        first_error = StatusToast{app::strings::toast_open_failed, name, OfficeErrorText(loaded.Error().code)};
      }
      continue;
    }

    OfficeController controller = session_anchor.CreateSession();
    controller.Load(std::move(loaded.Value()), name);
    const std::string rec_path = source ? source->Path() : name;
    controller.RecordRecentDocument(name, rec_path, controller.Format());
    tabs.Update([&](DocumentTabs& list) {
      for (const auto& t : list) t.controller.RecordRecentDocument(name, rec_path, controller.Format());
      list.push_back({std::move(controller), std::make_shared<FileReference>(std::move(file))});
    });
    active_tab = tabs->size() - 1;
    status = StatusToast{app::strings::toast_opened, name};
  }
  if (first_error) status = std::move(first_error);
  queue->opening = false;
  queue->pending = !queue->files.empty() && !pending_unlock->has_value();
}

ImageResource BadgeForFormat(DocumentFormat fmt) {
  if (fmt == DocumentFormat::Xlsx) return app::images::doc_sheet;
  if (fmt == DocumentFormat::Pptx) return app::images::doc_slide;
  return app::images::doc_word;
}

View TitleActionChip(ImageResource icon, StringVariant label, bool active, const ShellPalette& pal,
                     std::function<void()> on_click) {
  const Color fg = active ? pal.accent : pal.ink_secondary;
  return Row {
    Image(std::move(icon))
        .Fit(ImageFit::Contain)
        .Tint(fg)
        .With(Frame{.width = 13.5F, .height = 13.5F}),
    Text(std::move(label)).Style(TextStyle{
        Font::System(11.5F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
        fg}),
  }.With(
      Frame{.height = 24.0F},
      Spacing(5.0F),
      Padding(EdgeInsets::Symmetric(7.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.chip_active_bg : Color::Transparent()),
      Border(active ? pal.chip_active_border : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

constexpr float kTitleTabHeight = 31.0F;
constexpr float kTitleTabGap = 4.0F;
constexpr float kDocumentTabWidth = 192.0F;
constexpr float kOpenButtonWidth = 28.0F;

View TitleTab(ImageResource icon, StringVariant title, bool active, bool dirty, const ShellPalette& pal,
              std::function<void()> on_click = {}, std::function<void()> on_close = {}) {
  Views items;
  items.Add(Image(std::move(icon))
                .Fit(ImageFit::Contain)
                .With(Frame{.width = 16.0F, .height = 16.0F}));
  items.Add(Text(std::move(title))
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{
                    Font::System(12.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                    active ? pal.ink : pal.ink_secondary})
                .With(Grow(on_click ? 1.0F : 0.0F)));
  if (dirty) {
    items.Add(Row {}.With(
        Frame{.width = 6.0F, .height = 6.0F},
        Background(pal.accent),
        CornerRadius(3.0F)));
  }
  if (on_close) {
    items.Add(
        Row {
          Text("×").Style(TextStyle{Font::System(12.0F), pal.ink_muted}),
        }.With(
            Frame{.width = 18.0F, .height = 18.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            CornerRadius(4.0F),
            PointerCursor(PointerCursorKind::Hand))
            .OnClick(std::move(on_close)));
  }

  View tab = Row { std::move(items) }.With(
      Frame{.height = kTitleTabHeight},
      Spacing(6.0F),
      Padding(EdgeInsets::Symmetric(12.0F, 0.0F)),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? pal.active_tab_bg : pal.inactive_tab_bg),
      CornerRadius(6.0F));
  if (!on_click) return tab;
  return std::move(tab)
      .With(Frame{.width = kDocumentTabWidth}, PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

ThemeDefinition MakeAppPopupTheme() {
  PopupStyle style = PopupStyle::Default();
  style.motion = PresentationMotion{
      .initial_scale = 0.94F,
      .slide_distance = 6.0F,
      .enter = TweenSpec{.duration = 0.17, .easing = Easing::EaseOut},
      .exit = TweenSpec{.duration = 0.13, .easing = Easing::EaseIn},
  };
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

ThemeDefinition MakeAppDrawerTheme(const ShellPalette& pal) {
  DrawerStyle style = DrawerStyle::Default();
  style.background = pal.surface;
  style.scrim = Color::Rgb(15, 23, 42, 0.40F);
  style.preferred_width = 292.0F;
  style.minimum_width = 248.0F;
  style.minimum_content_width = 10000.0F;
  style.modal_content_reveal = 48.0F;
  style.corner_radius = 16.0F;
  style.motion = DrawerMotion{
      .open = TweenSpec{.duration = 0.28, .easing = Easing::EaseOut},
      .close = TweenSpec{.duration = 0.20, .easing = Easing::EaseIn},
  };
  ThemeDefinition def;
  def.Set(std::move(style));
  return def;
}

Indication AppTouchRipple(const ShellPalette& pal) {
  return Indication{
      .hover = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.05F}},
      .press = IndicationLayer{.fill = Color{pal.ink.red, pal.ink.green, pal.ink.blue, 0.10F}},
      .ripple = RippleEffect{.color = Color{pal.accent.red, pal.accent.green, pal.accent.blue, 0.14F}},
  };
}

[[huxerui::composable]]
View CompactTopActionsBar(OfficeController current, std::string cur_doc_name, ShellPalette pal,
                          DocumentTabs tabs_snap, std::size_t safe_idx, State<std::size_t> active_tab,
                          State<bool> show_search, State<bool> show_word_outline, State<bool> show_inspector,
                          std::function<void(std::size_t)> request_close_tab,
                          std::function<void(DocumentFormat)> create_blank_tab,
                          std::function<void()> open_file_in_new_tab,
                          std::function<void()> save_as_current,
                          std::function<void()> export_pdf_current,
                          std::function<void()> print_current,
                          std::string lbl_new_word, std::string lbl_new_sheet,
                          std::string lbl_new_slide, std::string lbl_open_file,
                          std::string lbl_save_as, std::string lbl_print,
                          std::string lbl_outline, std::string lbl_inspector) {
  auto popup = UsePopup();
  auto doc_switcher_anchor = UseViewHandle();
  auto more_anchor = UseViewHandle();
  auto scene = UseSceneTransition();
  const DocumentFormat fmt = current.Format();
  const bool can_undo = internal::ControllerAccess::CanStepHistory(current, false);
  const bool can_redo = internal::ControllerAccess::CanStepHistory(current, true);

  auto icon_btn = [&](std::string key, ImageResource icon, bool active, bool enabled, std::function<void()> on_tap,
                      std::optional<ViewHandle> anchor = std::nullopt) {
    const Color fg = !enabled ? Color{pal.ink_secondary.red, pal.ink_secondary.green, pal.ink_secondary.blue, 0.30F}
                              : (active ? pal.accent : pal.ink_secondary);
    View btn = Row {
      Image(std::move(icon)).Fit(ImageFit::Contain).Tint(fg).With(Frame{.width = 18.0F, .height = 18.0F}),
    }.Key(std::move(key))
        .With(
            Frame{.width = 36.0F, .height = 36.0F},
            MainAlign(MainAxisAlignment::Center),
            CrossAlign(CrossAxisAlignment::Center),
            Background(active ? pal.chip_active_bg : Color::Transparent()),
            CornerRadius(10.0F),
            AppTouchRipple(pal),
            PointerCursor(enabled ? PointerCursorKind::Hand : PointerCursorKind::Default));
    if (anchor.has_value()) {
      btn = std::move(btn).With(*anchor);
    }
    if (enabled && on_tap) {
      btn = std::move(btn).OnClick(std::move(on_tap));
    }
    return btn;
  };

  const auto present = UseString(app::strings::action_present);
  const auto pdf = UseString(app::strings::action_export_pdf);
  auto show_file_and_more_menu = [present, pdf, popup, more_anchor, scene, pal, current, fmt, show_word_outline, show_inspector,
                                  create_blank_tab, open_file_in_new_tab, save_as_current, export_pdf_current,
                                  print_current, lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file,
                                  lbl_save_as, lbl_print, lbl_outline, lbl_inspector] {
    popup.Show(
        more_anchor,
        [present, pdf, scene, pal, current, fmt, show_word_outline, show_inspector, create_blank_tab, open_file_in_new_tab,
         save_as_current, export_pdf_current, print_current, lbl_new_word, lbl_new_sheet, lbl_new_slide,
         lbl_open_file, lbl_save_as, lbl_print, lbl_outline, lbl_inspector](PopupContext ctx) -> View {
          auto row_item = [&](ImageResource icon, std::string text, std::function<void()> act, bool tint_icon = true) {
            Image img = Image(std::move(icon)).Fit(ImageFit::Contain);
            if (tint_icon) {
              img = std::move(img).Tint(pal.ink_secondary);
            }
            return Row {
              std::move(img).With(Frame{.width = tint_icon ? 17.0F : 19.0F, .height = tint_icon ? 17.0F : 19.0F}),
              Text(std::move(text)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
                  .Style(TextStyle{Font::System(13.0F), pal.ink}).With(Grow()),
            }.With(
                Frame{.height = 40.0F},
                Spacing(10.0F),
                Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                CrossAlign(CrossAxisAlignment::Center),
                CornerRadius(8.0F),
                AppTouchRipple(pal),
                PointerCursor(PointerCursorKind::Hand))
                .OnClick([ctx, fn = std::move(act)] {
                  ctx.Dismiss();
                  fn();
                });
          };
          Views items;
          items.Add(row_item(app::images::file_open, lbl_open_file, open_file_in_new_tab, true));
          items.Add(row_item(app::images::file_save, lbl_save_as, save_as_current, true));
          items.Add(row_item(app::images::file_save, pdf, export_pdf_current, true));
          items.Add(row_item(app::images::print, lbl_print, print_current, true));
          items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
          if (fmt == DocumentFormat::Docx) {
            items.Add(row_item(app::images::outline, lbl_outline, [show_word_outline] { show_word_outline = true; }, true));
          }
          items.Add(row_item(app::images::inspector, lbl_inspector, [show_inspector] { show_inspector = true; }, true));
          if (fmt == DocumentFormat::Pptx) {
            items.Add(row_item(app::images::doc_slide, present, [current, scene] {
              scene.Run(TransitionSpec{ScaleFadeTransition{.incoming_scale = 0.96F}, TweenSpec{.duration = 0.22}},
                        [current] { current.Presentation().SetPresenting(true); });
            }, false));
          }
          items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
          items.Add(row_item(app::images::doc_word, lbl_new_word, [create_blank_tab] { create_blank_tab(DocumentFormat::Docx); }, false));
          items.Add(row_item(app::images::doc_sheet, lbl_new_sheet, [create_blank_tab] { create_blank_tab(DocumentFormat::Xlsx); }, false));
          items.Add(row_item(app::images::doc_slide, lbl_new_slide, [create_blank_tab] { create_blank_tab(DocumentFormat::Pptx); }, false));
          return ScrollView(Column { std::move(items) }.With(
                                Spacing(2.0F),
                                Padding(6.0F),
                                CrossAlign(CrossAxisAlignment::Stretch)))
              .Key("clear.mobile.more_popup")
              .With(
                  PreventFocusChange{},
                  Frame{.width = 236.0F, .max_height = 380.0F},
                  Background(pal.surface),
                  Border(pal.border, 1.0F),
                  CornerRadius(12.0F),
                  Shadow{.color = Color::Rgb(15, 23, 42, 0.20F), .blur_radius = 20.0F},
                  ScrollBar());
        },
        PopupOptions{
            .placement = {AnchorSide::Below, AnchorAlignment::End},
            .gap = 6.0F,
            .viewport_margin = 8.0F,
            .dismiss_on_outside_press = true,
            .dismiss_on_cancel = true,
        });
  };

  return Row {
    Row {
      Image(BadgeForFormat(fmt)).Fit(ImageFit::Contain).With(Frame{.width = 20.0F, .height = 20.0F}),
      Text(std::move(cur_doc_name))
          .LineLimit(1)
          .Overflow(TextOverflow::Ellipsis)
          .Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink})
          .With(Grow()),
      Text("▾").Style(TextStyle{Font::System(12.0F), pal.ink_muted}),
    }.Key("clear.mobile.doc_switcher")
        .With(
            doc_switcher_anchor,
            Grow(),
            Frame{.height = 38.0F},
            Spacing(7.0F),
            Padding(EdgeInsets::Symmetric(6.0F, 0.0F)),
            CornerRadius(10.0F),
            CrossAlign(CrossAxisAlignment::Center),
            AppTouchRipple(pal),
            PointerCursor(PointerCursorKind::Hand))
        .OnClick([popup, doc_switcher_anchor, scene, pal, tabs_snap = std::move(tabs_snap), safe_idx, active_tab,
                  request_close_tab = std::move(request_close_tab),
                  create_blank_tab = std::move(create_blank_tab),
                  open_file_in_new_tab = std::move(open_file_in_new_tab),
                  lbl_new_word = std::move(lbl_new_word), lbl_new_sheet = std::move(lbl_new_sheet),
                  lbl_new_slide = std::move(lbl_new_slide), lbl_open_file = std::move(lbl_open_file)] {
          popup.Show(
              doc_switcher_anchor,
              [scene, pal, tabs_snap, safe_idx, active_tab, request_close_tab, create_blank_tab,
               open_file_in_new_tab, lbl_new_word, lbl_new_sheet, lbl_new_slide,
               lbl_open_file](PopupContext ctx) -> View {
                Views items;
                for (std::size_t ti = 0; ti < tabs_snap.size(); ++ti) {
                  const OfficeController& tc = tabs_snap[ti].controller;
                  const bool is_cur = (ti == safe_idx);
                  Views row_items;
                  row_items.Add(Image(BadgeForFormat(tc.Format())).Fit(ImageFit::Contain).With(Frame{.width = 18.0F, .height = 18.0F}));
                  row_items.Add(Text(tc.DisplayName())
                                    .LineLimit(1)
                                    .Overflow(TextOverflow::Ellipsis)
                                    .Style(TextStyle{Font::System(13.0F).WithWeight(is_cur ? FontWeight::SemiBold : FontWeight::Regular),
                                                     is_cur ? pal.accent : pal.ink})
                                    .With(Grow()));
                  if (tabs_snap.size() > 1) {
                    row_items.Add(
                        Row {
                          Text("×").Style(TextStyle{Font::System(14.0F), pal.ink_secondary}),
                        }.With(Frame{.width = 28.0F, .height = 28.0F},
                               MainAlign(MainAxisAlignment::Center),
                               CrossAlign(CrossAxisAlignment::Center),
                               CornerRadius(7.0F),
                               AppTouchRipple(pal),
                               PointerCursor(PointerCursorKind::Hand))
                            .OnClick([ctx, request_close_tab, ti] {
                              ctx.Dismiss();
                              request_close_tab(ti);
                            }));
                  }
                  items.Add(
                      Row { std::move(row_items) }.With(
                          Frame{.height = 40.0F},
                          Spacing(10.0F),
                          Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                          Background(is_cur ? pal.chrome_bg : Color::Transparent()),
                          CornerRadius(8.0F),
                          CrossAlign(CrossAxisAlignment::Center),
                          AppTouchRipple(pal),
                          PointerCursor(PointerCursorKind::Hand))
                          .OnClick([ctx, scene, active_tab, ti] {
                            ctx.Dismiss();
                            scene.Run(TransitionSpec{FadeTransition{}, TweenSpec{.duration = 0.18}},
                                      [active_tab, ti] { active_tab = ti; });
                          }));
                }
                items.Add(Row {}.With(Frame{.height = 1.0F}, Background(pal.border)));
                auto action_row = [&](ImageResource icon, std::string text, std::function<void()> act, bool tint_icon = false) {
                  Image img = Image(std::move(icon)).Fit(ImageFit::Contain);
                  if (tint_icon) {
                    img = std::move(img).Tint(pal.ink_secondary);
                  }
                  return Row {
                    std::move(img).With(Frame{.width = tint_icon ? 17.0F : 19.0F, .height = tint_icon ? 17.0F : 19.0F}),
                    Text(std::move(text)).LineLimit(1).Overflow(TextOverflow::Ellipsis)
                        .Style(TextStyle{Font::System(13.0F), pal.ink}).With(Grow()),
                  }.With(
                      Frame{.height = 40.0F},
                      Spacing(10.0F),
                      Padding(EdgeInsets::Symmetric(10.0F, 0.0F)),
                      CrossAlign(CrossAxisAlignment::Center),
                      CornerRadius(8.0F),
                      AppTouchRipple(pal),
                      PointerCursor(PointerCursorKind::Hand))
                      .OnClick([ctx, fn = std::move(act)] {
                        ctx.Dismiss();
                        fn();
                      });
                };
                items.Add(action_row(app::images::doc_word, lbl_new_word, [create_blank_tab] { create_blank_tab(DocumentFormat::Docx); }, false));
                items.Add(action_row(app::images::doc_sheet, lbl_new_sheet, [create_blank_tab] { create_blank_tab(DocumentFormat::Xlsx); }, false));
                items.Add(action_row(app::images::doc_slide, lbl_new_slide, [create_blank_tab] { create_blank_tab(DocumentFormat::Pptx); }, false));
                items.Add(action_row(app::images::add, lbl_open_file, open_file_in_new_tab, true));
                return ScrollView(Column { std::move(items) }.With(
                                      Spacing(2.0F),
                                      Padding(6.0F),
                                      CrossAlign(CrossAxisAlignment::Stretch)))
                    .Key("clear.mobile.doc_switcher_popup")
                    .With(
                        PreventFocusChange{},
                        Frame{.width = 256.0F, .max_height = 360.0F},
                        Background(pal.surface),
                        Border(pal.border, 1.0F),
                        CornerRadius(12.0F),
                        Shadow{.color = Color::Rgb(15, 23, 42, 0.20F), .blur_radius = 20.0F},
                        ScrollBar());
              },
              PopupOptions{
                  .placement = {AnchorSide::Below, AnchorAlignment::Start},
                  .gap = 6.0F,
                  .viewport_margin = 8.0F,
                  .dismiss_on_outside_press = true,
                  .dismiss_on_cancel = true,
              });
        }),
    icon_btn("clear.mobile.undo", app::images::undo, false, can_undo, [current] { internal::ControllerAccess::StepHistory(current, false); }),
    icon_btn("clear.mobile.redo", app::images::redo, false, can_redo, [current] { internal::ControllerAccess::StepHistory(current, true); }),
    icon_btn("clear.mobile.search", app::images::search, show_search, true, [show_search] { show_search = !show_search; }),
    icon_btn("clear.mobile.more", app::images::more, show_inspector, true, show_file_and_more_menu, more_anchor),
  }.With(PreventFocusChange{}, Grow(), Spacing(2.0F), Padding(EdgeInsets{.right = 2.0F}), CrossAlign(CrossAxisAlignment::Center));
}

} // namespace

View App() {
  auto session_anchor = UseOfficeController();
  auto doc_tabs = UseState<DocumentTabs>({});
  auto open_queue = UseService<OpenQueue>();
  auto resources = UseService<Resources>();
  auto file_picker = UseService<FilePicker>();
  auto tasks = UseTaskScope();
  auto owner_win = UseWindow();
  const std::string localized_app_name = UseString(app::strings::app_name);
  Lifecycle([owner_win, localized_app_name] {
    if (!localized_app_name.empty()) owner_win.SetTitle(localized_app_name);
  }, owner_win, localized_app_name);
  std::shared_ptr<print::PrintService> print_service;
  try {
    print_service = UseService<print::PrintService>();
  } catch (...) {
  }

  if (doc_tabs->empty() && !open_queue->pending) {
    OfficeController w_ctrl = session_anchor.CreateSession();
    w_ctrl.Load(clear_office::BuildDemoWordDoc(*resources), resources->GetString(app::strings::tab_word_file));
    OfficeController x_ctrl = session_anchor.CreateSession();
    x_ctrl.Load(clear_office::BuildDemoWorkbook(*resources), resources->GetString(app::strings::tab_sheet_file));
    OfficeController p_ctrl = session_anchor.CreateSession();
    p_ctrl.Load(clear_office::BuildDemoDeck(*resources), resources->GetString(app::strings::tab_slide_file));
    doc_tabs = DocumentTabs{{std::move(w_ctrl)}, {std::move(x_ctrl)}, {std::move(p_ctrl)}};
  }

  auto active_tab = UseState<std::size_t>(0);
  auto show_word_outline = UseState(false);
  auto show_inspector = UseState(false);
  auto show_search = UseState(false);
  auto status_toast = UseState(std::optional<StatusToast>{});
  auto pending_unlock = UseState(std::optional<PendingUnlock>{});
  auto unlock_pw = UseState(TextEditingValue::FromText(""));
  auto pending_close = UseState(PendingClose{});
  auto closing_last_tab = UseState(false);
  owner_win.OnCloseRequest([doc_tabs, active_tab, pending_close, closing_last_tab] {
    if (closing_last_tab) {
      closing_last_tab = false;
      return false;
    }
    const DocumentTabs& list = doc_tabs;
    if (pending_close->target != CloseTarget::None ||
        std::ranges::any_of(list, [](const DocumentTab& tab) { return tab.files->saving; })) return true;
    for (std::size_t offset = 0; offset < list.size(); ++offset) {
      const auto index = (static_cast<std::size_t>(active_tab) + offset) % list.size();
      if (!list[index].controller.IsDirty()) continue;
      active_tab = index;
      pending_close = PendingClose{index, CloseTarget::Window};
      return true;
    }
    return false;
  });
  auto unlocking = UseState(false);
  auto recovery_checked = UseState(false);
  auto recovery_drafts = UseState(clear_office::RecoveryQueue{});
  const auto application = UseApplication();
  std::optional<File> recovery_directory;
  try {
    recovery_directory = application.Directories().data_directory.Child("recovery");
  } catch (const std::logic_error&) {
    // Hosts without application storage can still offer legacy drafts.
  }
  auto tab_menu_popup = UsePopup();
  auto add_tab_anchor = UseViewHandle();
  auto toast_handle = UseToast();
  const ViewportClass viewport = UseViewportClass();
  const std::string toast = UseStatusText(status_toast);

  Lifecycle([toast_handle, toast, compact_toast = (viewport != ViewportClass::Expanded)] {
    if (compact_toast && !toast.empty()) {
      toast_handle.Show(toast, ToastOptions{.duration = 2.2});
    }
  }, toast, viewport != ViewportClass::Expanded);

  if (!recovery_checked) {
    recovery_checked = true;
    std::error_code ec;
    const auto temporary = std::filesystem::temp_directory_path(ec);
    std::optional<File> legacy;
    if (!ec) legacy.emplace(temporary.u8string());
    recovery_drafts = clear_office::FindDrafts(recovery_directory, legacy);
  }

  Lifecycle([open_queue, owner_win] {
    open_queue->window = owner_win;
    return [open_queue] { open_queue->window.reset(); };
  }, owner_win);

  const bool waiting = unlocking || pending_unlock->has_value();
  Lifecycle([open_queue, tasks, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock, waiting] {
    if (!waiting && !open_queue->files.empty()) {
      tasks.Launch(OpenPendingFiles(open_queue, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock));
    }
  }, static_cast<bool>(open_queue->pending), waiting);

  const DocumentTabs& tabs_snap = doc_tabs;
  if (tabs_snap.empty()) {
    return Column {
      WindowTitleBar { Text(toast) },
    }.With(Grow(), Background(Color::White()));
  }
  const std::size_t safe_idx = std::min<std::size_t>(active_tab, tabs_snap.size() - 1);
  OfficeController current = tabs_snap[safe_idx].controller;
  const DocumentFormat fmt = current.Format();
  const bool presenting = current.Presentation().IsPresenting();
  const OfficeThemeMode theme_mode = current.ThemeMode();
  const ShellPalette pal = ResolveShellPalette(theme_mode, fmt);

  auto schedule_recovery_draft = [tasks, recovery_directory, status_toast](const DocumentTab& tab) {
    if (!tab.controller.IsDirty()) {
      tab.files->DiscardDraft();
      return;
    }
    tab.files->pending.Cancel();
    tab.files->pending = tasks.Launch([tab, recovery_directory, status_toast]() -> Task<void> {
      co_await Delay(std::chrono::milliseconds(2000));
      const auto& ctrl = tab.controller;
      if (!ctrl.IsDirty()) co_return;
      const auto snapshot = internal::ControllerAccess::SnapshotWithCellEdit(ctrl);
      if (!snapshot) co_return;
      if (!tab.files->draft && recovery_directory && recovery_directory->CreateDirectories()) {
        tab.files->draft = clear_office::NewDraft(*recovery_directory, ctrl);
      }
      if (tab.files->draft) {
        WriteOptions options{.password = ctrl.DocumentPassword()};
        auto result = co_await snapshot->SaveAsync(*tab.files->draft, options);
        if (result.Succeeded()) co_return;
      }
      status_toast = StatusToast{app::strings::toast_recovery_failed, ctrl.DisplayName()};
    });
  };

  auto schedule_current_draft = [schedule_recovery_draft, tab = tabs_snap[safe_idx]] { schedule_recovery_draft(tab); };
  const auto edit_revision = internal::ControllerAccess::CellEditRevision(current);
  Lifecycle([schedule_current_draft, edit_revision] {
    if (edit_revision != 0) schedule_current_draft();
  }, current, edit_revision);

  auto open_file_in_new_tab = [file_picker, tasks, resources, open_queue, status_toast] {
    if (!file_picker->CanOpenFiles()) {
      status_toast = StatusToast{app::strings::toast_picker_unavailable};
      return;
    }
    tasks.Launch([file_picker, resources, open_queue]() -> Task<void> {
      FilePickerFilter filter{
          .name = resources->GetString(app::strings::filter_office_documents),
          .extensions = kOfficeExtensions,
      };
      auto picked = co_await file_picker->OpenFileAsync(filter);
      if (picked) open_queue->Add(std::move(*picked));
    });
  };

  auto create_blank_tab = [session_anchor, resources, doc_tabs, active_tab, theme_mode](DocumentFormat target_fmt) {
    OfficeController next_ctrl = session_anchor.CreateSession();
    if (target_fmt == DocumentFormat::Xlsx) {
      next_ctrl.Load(OfficeDocument::CreateWorkbook(resources->GetString(app::strings::untitled_sheet_title)),
                     resources->GetString(app::strings::untitled_sheet_file));
    } else if (target_fmt == DocumentFormat::Pptx) {
      next_ctrl.Load(OfficeDocument::CreatePresentation(resources->GetString(app::strings::untitled_slide_title)),
                     resources->GetString(app::strings::untitled_slide_file));
    } else {
      next_ctrl.Load(OfficeDocument::CreateWord(resources->GetString(app::strings::untitled_word_title)),
                     resources->GetString(app::strings::untitled_word_file));
    }
    next_ctrl.SetThemeMode(theme_mode);
    doc_tabs.Update([&](DocumentTabs& list) { list.push_back({std::move(next_ctrl)}); });
    active_tab = doc_tabs->size() - 1;
  };

  auto close_tab_immediately = [doc_tabs, active_tab](std::size_t idx) {
    DocumentTabs list = doc_tabs;
    if (list.size() <= 1 || idx >= list.size() || list[idx].files->saving) return;
    list[idx].files->DiscardDraft();
    list.erase(list.begin() + static_cast<std::ptrdiff_t>(idx));
    const std::size_t cur = active_tab;
    doc_tabs = std::move(list);
    if (cur >= idx && cur > 0) active_tab = cur - 1;
  };

  auto request_close_tab = [doc_tabs, pending_close, close_tab_immediately, owner_win](std::size_t idx) {
    const DocumentTabs& list = doc_tabs;
    if (idx >= list.size() || list[idx].files->saving || pending_close->target != CloseTarget::None) return;
    if (list.size() == 1) {
      owner_win.Close();
      return;
    }
    if (list[idx].controller.IsDirty()) {
      pending_close = PendingClose{idx, CloseTarget::Tab};
      return;
    }
    close_tab_immediately(idx);
  };

  auto save_tab = [tasks, file_picker, application, resources, doc_tabs, status_toast, close_tab_immediately,
                   owner_win, schedule_recovery_draft](DocumentTab tab, bool save_as, CloseTarget close_after) {
    if (tab.files->saving) return;
    const auto format = tab.controller.Format();
    const bool in_place = !save_as && tab.source && clear_office::CanSaveInPlace(
        ResolveOfficeExtension(*tab.source), format, tab.source->CanWrite(), tab.LocalSource(), tab.saved_as_format);
    if (!in_place && !file_picker->CanSaveFiles()) {
      status_toast = StatusToast{app::strings::toast_picker_unavailable};
      return;
    }
    tasks.Launch([tab, in_place, format, close_after, file_picker, application, resources, doc_tabs,
                  status_toast, close_tab_immediately, owner_win, schedule_recovery_draft]() -> Task<void> {
      using internal::ControllerAccess;
      const auto& ctrl = tab.controller;
      if (tab.files->saving) co_return;
      if (!ControllerAccess::CommitCellEdit(ctrl)) {
        status_toast = StatusToast{app::strings::toast_cell_edit_invalid};
        co_return;
      }
      std::string name = ctrl.DisplayName();
      try {
        clear_office::SaveGuard guard(*tab.files);
        if (in_place) {
          const auto saved = co_await ctrl.SaveAsync(*tab.source);
          if (!saved.Succeeded()) {
            status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
            co_return;
          }
        } else {
          const auto snapshot = ControllerAccess::BeginSave(ctrl);
          if (!snapshot.document) co_return;
          if (name.empty()) {
            name = resources->GetString(format == DocumentFormat::Xlsx ? app::strings::untitled_sheet_file
                                        : format == DocumentFormat::Pptx ? app::strings::untitled_slide_file
                                                                         : app::strings::untitled_word_file);
          }
          name = clear_office::SaveName(name, format);
          const auto ext = clear_office::NativeExtension(format, name);
          const auto directory = application.Directories().temporary_directory;
          if (!directory.CreateDirectories()) {
            status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(OfficeErrorCode::IoError)};
            co_return;
          }
          internal::TemporaryFile tmp(directory, ext);
          const auto saved = co_await snapshot.document->SaveAsync(tmp.file, WriteOptions{.password = snapshot.password});
          if (!saved.Succeeded()) {
            status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
            co_return;
          }
          SaveFileOptions opts{
              .suggested_name = name,
              .filter = FilePickerFilter{.name = resources->GetString(app::strings::filter_office_document),
                                         .extensions = {ext}},
          };
          const auto result = co_await file_picker->SaveFileAsync(tmp.file, opts);
          if (!result.saved) {
            status_toast = StatusToast{app::strings::toast_save_incomplete};
            co_return;
          }
          bool applied = false;
          doc_tabs.Update([&](DocumentTabs& list) {
            const auto found = std::ranges::find(list, ctrl, &DocumentTab::controller);
            if (found != list.end()) applied = found->FinishSaveAs(result, name, snapshot);
          });
          if (!applied) co_return;
        }
      } catch (const std::exception&) {
        status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(OfficeErrorCode::IoError)};
        co_return;
      }
      const DocumentTabs& list = doc_tabs;
      const auto found = std::ranges::find(list, ctrl, &DocumentTab::controller);
      if (found == list.end()) co_return;
      name = ctrl.DisplayName();
      if (found->source) {
        const auto local = found->LocalSource();
        const auto path = local ? local->Path() : name;
        for (const auto& item : list) item.controller.RecordRecentDocument(name, path, format);
      }
      status_toast = StatusToast{app::strings::toast_saved, name};
      // Undo may have returned to the previous save point while the new version was being written.
      schedule_recovery_draft(*found);
      if (ctrl.IsDirty()) co_return;
      if (close_after == CloseTarget::Tab) close_tab_immediately(static_cast<std::size_t>(found - list.begin()));
      if (close_after == CloseTarget::Window) owner_win.Close();
    });
  };

  auto save_current = [save_tab, tab = tabs_snap[safe_idx]] { save_tab(tab, false, CloseTarget::None); };
  auto save_as_current = [save_tab, tab = tabs_snap[safe_idx]] { save_tab(tab, true, CloseTarget::None); };

  auto print_current = [print_service, tasks, owner_win, current, status_toast] {
    if (!print_service) {
      status_toast = StatusToast{app::strings::toast_print_unavailable};
      return;
    }
    status_toast = StatusToast{app::strings::toast_printing};
    tasks.Launch([print_service, owner_win, current, status_toast]() -> Task<void> {
      try {
        auto result = co_await print_service->ShowDialogAsync(
            owner_win, current.BuildPrintableDocument(), current.DefaultPrintOptions());
        if (!result.Succeeded()) {
          status_toast = PrintFailure(result.Error().code);
        } else if (result->outcome == print::SubmissionOutcome::Cancelled) {
          status_toast = StatusToast{app::strings::toast_print_cancelled};
        } else {
          status_toast = StatusToast{app::strings::toast_printed};
        }
      } catch (const std::exception&) {
        status_toast = PrintFailure(print::PrintErrorCode::PlatformFailure);
      }
    });
  };

  auto export_pdf_current = [file_picker, tasks, current, status_toast, application, resources] {
    std::string base = current.DisplayName().empty() ? std::string("document") : current.DisplayName();
    if (const std::size_t dot = base.find_last_of('.'); dot != std::string::npos) base = base.substr(0, dot);
    const std::string pdf_name = base + ".pdf";
    if (file_picker->CanSaveFiles()) {
      tasks.Launch([file_picker, current, status_toast, pdf_name, application, resources]() -> Task<void> {
        internal::TemporaryFile temporary(application.Directories().temporary_directory, "pdf");
        const auto& tmp_file = temporary.file;
        auto res = current.ExportPdf(tmp_file);
        if (!res.Succeeded()) {
          status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(res.Error().code)};
          co_return;
        }
        SaveFileOptions opts{
            .suggested_name = pdf_name,
            .filter = FilePickerFilter{.name = resources->GetString(app::strings::filter_pdf_document), .extensions = {"pdf"}},
        };
        const auto result = co_await file_picker->SaveFileAsync(tmp_file, opts);
        status_toast = result.saved ? StatusToast{app::strings::toast_saved, clear_office::SavedFileName(result, pdf_name)}
                                    : StatusToast{app::strings::toast_save_incomplete};
      });
    } else {
      auto bytes = current.ExportPdfToBytes();
      if (bytes.Succeeded()) {
        status_toast = StatusToast{app::strings::toast_exported, pdf_name, std::to_string(bytes->size())};
      } else {
        status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(bytes.Error().code)};
      }
    }
  };

  auto tab_scroll = UseScrollController();
  // Keep manual scrolling independent of selection and layout changes.
  Lifecycle([tab_scroll, safe_idx] {
    const auto metrics = tab_scroll.Metrics();
    if (metrics.viewport_extent <= 0.0F) return;
    const float left = static_cast<float>(safe_idx) * (kDocumentTabWidth + kTitleTabGap);
    const float right = left + kDocumentTabWidth;
    if (left < metrics.offset || metrics.viewport_extent < kDocumentTabWidth) {
      tab_scroll.ScrollTo(left);
    } else if (right > metrics.offset + metrics.viewport_extent) {
      tab_scroll.ScrollTo(right - metrics.viewport_extent);
    }
  }, safe_idx, tab_scroll.ViewportExtent(), tab_scroll.ContentExtent());

  Views tab_strip_items;
  for (std::size_t i = 0; i < tabs_snap.size(); ++i) {
    const OfficeController& tab_ctrl = tabs_snap[i].controller;
    std::function<void()> close;
    if (tabs_snap.size() > 1) {
      close = [request_close_tab, i] { request_close_tab(i); };
    }
    tab_strip_items.Add(
        TitleTab(BadgeForFormat(tab_ctrl.Format()), tab_ctrl.DisplayName(), i == safe_idx, tab_ctrl.IsDirty(), pal,
                 [active_tab, i] { active_tab = i; }, std::move(close))
            .Key(i));
  }

  const std::string lbl_new_word = UseString(app::strings::menu_tab_new_word);
  const std::string lbl_new_sheet = UseString(app::strings::menu_tab_new_sheet);
  const std::string lbl_new_slide = UseString(app::strings::menu_tab_new_slide);
  const std::string lbl_open_file = UseString(app::strings::menu_tab_open_file);

  View open_button = Row {
    Image(app::images::add)
        .Fit(ImageFit::Contain)
        .Tint(pal.ink_secondary)
        .With(Frame{.width = 14.0F, .height = 14.0F}),
  }.With(
      Frame{.width = kOpenButtonWidth, .height = kTitleTabHeight},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      CornerRadius(6.0F),
      PointerCursor(PointerCursorKind::Hand),
      add_tab_anchor)
      .OnClick([tab_menu_popup, add_tab_anchor, pal, create_blank_tab, open_file_in_new_tab,
                lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file] {
        tab_menu_popup.Show(
            add_tab_anchor,
            [pal, create_blank_tab, open_file_in_new_tab,
             lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file](PopupContext ctx) -> View {
              auto menu_item = [&](ImageResource icon, std::string text, std::function<void()> action, bool tint_icon = false) {
                Image img = Image(std::move(icon)).Fit(ImageFit::Contain);
                if (tint_icon) {
                  img = std::move(img).Tint(pal.ink_secondary);
                }
                return Row {
                  std::move(img).With(Frame{.width = 15.0F, .height = 15.0F}),
                  Text(std::move(text)).Style(TextStyle{Font::System(12.0F), pal.ink}).With(Grow()),
                }.With(
                    Spacing(8.0F),
                    Padding(EdgeInsets::Symmetric(10.0F, 7.0F)),
                    CrossAlign(CrossAxisAlignment::Center),
                    CornerRadius(5.0F),
                    PointerCursor(PointerCursorKind::Hand))
                    .OnClick([ctx, act = std::move(action)] {
                      ctx.Dismiss();
                      act();
                    });
              };
              return Column {
                menu_item(app::images::doc_word, lbl_new_word, [create_blank_tab] { create_blank_tab(DocumentFormat::Docx); }, false),
                menu_item(app::images::doc_sheet, lbl_new_sheet, [create_blank_tab] { create_blank_tab(DocumentFormat::Xlsx); }, false),
                menu_item(app::images::doc_slide, lbl_new_slide, [create_blank_tab] { create_blank_tab(DocumentFormat::Pptx); }, false),
                Row {}.With(Frame{.height = 1.0F}, Background(pal.border)),
                menu_item(app::images::add, lbl_open_file, open_file_in_new_tab, true),
              }.With(
                  Frame{.width = 216.0F},
                  Spacing(2.0F),
                  Padding(6.0F),
                  Background(pal.surface),
                  Border(pal.border, 1.0F),
                  CornerRadius(8.0F),
                  Shadow{.color = Color::Rgb(15, 23, 42, 0.18F), .blur_radius = 16.0F},
                  CrossAlign(CrossAxisAlignment::Stretch));
            },
            PopupOptions{.placement = {AnchorSide::Below, AnchorAlignment::Start}, .gap = 4.0F});
      });

  const float strip_width = static_cast<float>(tabs_snap.size()) * (kDocumentTabWidth + kTitleTabGap) + kOpenButtonWidth;
  Views title_items;
  if (viewport == ViewportClass::Compact) {
    const std::string cur_doc_name = current.DisplayName().empty()
                                         ? UseString(app::strings::app_name)
                                         : current.DisplayName();
    title_items.Add(
        CompactTopActionsBar(current, cur_doc_name, pal, tabs_snap, safe_idx, active_tab, show_search,
                             show_word_outline, show_inspector, request_close_tab, create_blank_tab,
                             open_file_in_new_tab, save_as_current, export_pdf_current, print_current,
                             lbl_new_word, lbl_new_sheet, lbl_new_slide, lbl_open_file,
                             UseString(app::strings::action_save_as), UseString(app::strings::action_print),
                             UseString(app::strings::action_outline), UseString(app::strings::action_inspector)));
  } else {
    title_items.Add(TitleTab(app::images::office_brand, app::strings::app_name, false, false, pal));
    title_items.Add(
        Column {
          Row {
            ScrollView(Row { std::move(tab_strip_items) }.With(Spacing(kTitleTabGap)))
                .ScrollAxis(Axis::Horizontal)
                .Controller(tab_scroll)
                .With(Grow(), Frame{.height = kTitleTabHeight}),
            std::move(open_button),
          }.With(Frame{.max_width = strip_width}, Spacing(kTitleTabGap)),
        }.With(Grow(), CrossAlign(CrossAxisAlignment::Start)));

    if (!toast.empty() && viewport == ViewportClass::Expanded) {
      title_items.Add(
          Text(toast)
              .Style(TextStyle{Font::System(11.0F), pal.accent})
              .With(Padding(EdgeInsets::Symmetric(8.0F, 2.0F)),
                    Background(pal.surface),
                    Border(pal.border, 1.0F),
                    CornerRadius(4.0F)));
    }

    Views action_chips;
    if (viewport == ViewportClass::Expanded) {
      action_chips.Add(TitleActionChip(app::images::print, app::strings::action_print, false, pal, print_current));
      action_chips.Add(TitleActionChip(app::images::file_save, app::strings::action_save_as, false, pal, save_as_current));
    }
    action_chips.Add(TitleActionChip(app::images::search, app::strings::action_find_replace, show_search, pal,
                                     [show_search] { show_search = !show_search; }));
    if (fmt == DocumentFormat::Docx) {
      action_chips.Add(TitleActionChip(app::images::outline, app::strings::action_outline, show_word_outline, pal,
                                       [show_word_outline] { show_word_outline = !show_word_outline; }));
    }
    action_chips.Add(TitleActionChip(app::images::inspector, app::strings::action_inspector, show_inspector, pal,
                                     [show_inspector] { show_inspector = !show_inspector; }));
    title_items.Add(Row { std::move(action_chips) }.With(Spacing(3.0F), Padding(EdgeInsets{.right = 8.0F})));
  }

  View title_bar = (viewport == ViewportClass::Compact)
      ? View(Column {
          WindowTitleBar { std::move(title_items) }.With(
              Frame{.min_height = 49.0F},
              Padding(EdgeInsets{.right = 6.0F, .left = 8.0F}),
              Spacing(2.0F),
              Background(pal.surface)),
          Column {}.With(Frame{.height = 1.0F}, Background(pal.border)),
        }.With(CrossAlign(CrossAxisAlignment::Stretch)))
      : View(WindowTitleBar { std::move(title_items) }.With(
            Padding(EdgeInsets{.left = 12.0F}),
            Spacing(kTitleTabGap),
            Background(pal.chrome_bg)));

  if (presenting) {
    return Column {
      std::move(title_bar),
      OfficeView(current),
    }.With(
        Grow(),
        Background(Color::Rgb(16, 18, 22)),
        CrossAlign(CrossAxisAlignment::Stretch))
        .On<ViewEvents::BackRequested>([current] { current.Presentation().SetPresenting(false); });
  }

  OfficeRibbonCallbacks ribbon_cbs{
      .on_open = open_file_in_new_tab,
      .on_save_as = save_as_current,
      .on_new_document = create_blank_tab,
      .on_print = print_current,
      .on_export_pdf = export_pdf_current,
  };

  OfficeViewOptions view_opts;
  view_opts.presentation.show_thumbnails = true;
  auto build_doc_view = [&]() -> View {
    return OfficeView(current, view_opts)
        .On<OfficeEvents::DocumentChanged>(schedule_current_draft);
  };
  View workspace_view = [&]() -> View {
    if (viewport == ViewportClass::Expanded) {
      Views workspace_cols;
      if (show_word_outline && fmt == DocumentFormat::Docx) {
        workspace_cols.Add(WordOutlineView(current));
      }
      workspace_cols.Add(build_doc_view());
      if (show_inspector) {
        workspace_cols.Add(OfficeInspectorView(current));
      }
      return Row { std::move(workspace_cols) }
          .Key("workspace")
          .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
    }
    const bool outline_open = static_cast<bool>(show_word_outline) && fmt == DocumentFormat::Docx;
    const bool inspector_open = show_inspector;
    View start_content = (fmt == DocumentFormat::Docx)
        ? (outline_open
               ? WordOutlineView(current)
               : View(Column {}.Key("drawer.start.idle").With(Frame{.width = 248.0F}, Background(pal.surface))))
        : View{};
    View end_content = inspector_open
        ? OfficeInspectorView(current)
        : View(Column {}.Key("drawer.end.idle").With(Frame{.width = 284.0F}, Background(pal.surface)));
    return Theme {
        MakeAppDrawerTheme(pal),
        DrawerLayout(
            build_doc_view(),
            StartDrawer(std::move(start_content))
                .Open(outline_open)
                .OnOpenChanged([show_word_outline](bool open) { show_word_outline = open; }),
            EndDrawer(std::move(end_content))
                .Open(inspector_open)
                .OnOpenChanged([show_inspector](bool open) { show_inspector = open; }))
            .Key("workspace.drawer")
            .With(Grow()),
    };
  }();

  Views app_rows;
  app_rows.Add(std::move(title_bar).Key("title"));
  if (viewport != ViewportClass::Compact) {
    app_rows.Add(OfficeRibbonView(current, std::move(ribbon_cbs)).Key("ribbon"));
  }

  auto open_protected_or_draft = [tasks, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock,
                                  unlock_pw, unlocking, theme_mode](PendingUnlock req, std::string password) {
    if (unlocking) return;
    unlocking = true;
    tasks.Launch([session_anchor, doc_tabs, active_tab, status_toast, pending_unlock, unlock_pw, unlocking,
                  theme_mode, req, password]() -> Task<void> {
      status_toast = StatusToast{app::strings::toast_opening, req.name};
      ParseOptions opts;
      opts.open.password = password;
      auto loaded = co_await (req.draft ? OfficeDocument::OpenAsync(*req.draft, opts)
                                        : OfficeDocument::OpenAsync(*req.file, opts));
      unlocking = false;
      if (!password.empty() && !pending_unlock->has_value()) co_return;
      if (!loaded.Succeeded() && loaded.Error().code == OfficeErrorCode::EncryptedDocument) {
        auto retry = req;
        retry.wrong_password = !password.empty();
        pending_unlock = std::move(retry);
        status_toast = std::optional<StatusToast>{};
        co_return;
      }
      pending_unlock = std::optional<PendingUnlock>{};
      unlock_pw = TextEditingValue::FromText("");
      if (!loaded.Succeeded()) {
        status_toast = StatusToast{app::strings::toast_open_failed, req.name, OfficeErrorText(loaded.Error().code)};
        co_return;
      }
      DocumentTab tab{session_anchor.CreateSession(), req.file};
      internal::ControllerAccess::LoadDocument(tab.controller, std::move(loaded.Value()), req.name,
                                               password, req.draft.has_value());
      tab.controller.SetThemeMode(theme_mode);
      tab.files->draft = req.draft;
      doc_tabs.Update([&](DocumentTabs& list) {
        if (!req.draft) {
          const auto local = tab.LocalSource();
          const auto path = local ? local->Path() : req.name;
          const auto format = tab.controller.Format();
          tab.controller.RecordRecentDocument(req.name, path, format);
          for (const auto& item : list) item.controller.RecordRecentDocument(req.name, path, format);
        }
        list.push_back(std::move(tab));
      });
      active_tab = doc_tabs->size() - 1;
      status_toast = StatusToast{req.draft ? app::strings::toast_recovered : app::strings::toast_opened, req.name};
    });
  };

  if (!recovery_drafts->empty()) {
    const auto draft = recovery_drafts->front();
    const std::string rec_prompt = UseString(app::strings::banner_recovery_prompt, draft.name);
    const std::string rec_restore = UseString(app::strings::banner_recovery_restore);
    const std::string rec_dismiss = UseString(app::strings::banner_recovery_dismiss);
    app_rows.Add(
        Row {
          Text(rec_prompt).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::Medium), pal.ink}).With(Grow()),
          Row {
            Text(rec_restore).Style(TextStyle{Font::System(11.5F).WithWeight(FontWeight::SemiBold), Color::White()}),
          }.With(Padding(EdgeInsets::Symmetric(10.0F, 4.0F)), Background(pal.accent), CornerRadius(4.0F),
                 PointerCursor(PointerCursorKind::Hand))
              .OnClick([open_protected_or_draft, recovery_drafts, draft, unlocking, open_queue] {
                if (unlocking || open_queue->opening || open_queue->pending) return;
                recovery_drafts.Update([](auto& drafts) { drafts.pop_front(); });
                open_protected_or_draft(PendingUnlock{.name = draft.name, .draft = draft.file}, {});
              }),
          Row {
            Text(rec_dismiss).Style(TextStyle{Font::System(11.5F), pal.ink_secondary}),
          }.With(Padding(EdgeInsets::Symmetric(8.0F, 4.0F)), Background(pal.surface), Border(pal.border, 1.0F),
                 CornerRadius(4.0F), PointerCursor(PointerCursorKind::Hand))
              .OnClick([recovery_drafts, draft, status_toast] {
                if (!OfficeController::ClearRecoveryDraft(draft.file) && draft.file.Exists()) {
                  status_toast = StatusToast{app::strings::toast_discard_failed, draft.name};
                  return;
                }
                recovery_drafts.Update([](auto& drafts) { drafts.pop_front(); });
              }),
        }.Key("recovery")
            .With(Spacing(8.0F),
                  Padding(EdgeInsets::Symmetric(14.0F, 6.0F)),
                  CrossAlign(CrossAxisAlignment::Center),
                  Background(pal.chrome_bg),
                  Border(pal.border, 1.0F)));
  }

  if (show_search) {
    app_rows.Add(OfficeSearchBar(current, [show_search] { show_search = false; }).Key("search"));
  }
  app_rows.Add(std::move(workspace_view));
  app_rows.Add(OfficeStatusBar(current).Key("status"));

  const bool search_open_now = show_search;
  const bool outline_open_now = static_cast<bool>(show_word_outline) && fmt == DocumentFormat::Docx;
  const bool inspector_open_now = show_inspector;
  const auto* cell_edit = internal::ControllerAccess::CellEdit(current);
  const bool any_back_state = search_open_now || outline_open_now || inspector_open_now ||
                              current.PrintPreviewOpen() || current.BackstageOpen() ||
                              (cell_edit && !cell_edit->value.composition);

  auto handle_shell_back = [current, fmt, owner_win, show_search, show_word_outline, show_inspector]() -> bool {
    if (current.PrintPreviewOpen()) {
      current.SetPrintPreviewOpen(false);
      return true;
    }
    if (current.BackstageOpen()) {
      current.SetBackstageOpen(false);
      return true;
    }
    if (show_search) {
      current.SetSearchQuery("", current.ActiveSearchOptions());
      owner_win.HideKeyboard();
      show_search = false;
      return true;
    }
    if (show_inspector) {
      show_inspector = false;
      return true;
    }
    if (show_word_outline && fmt == DocumentFormat::Docx) {
      show_word_outline = false;
      return true;
    }
    if (const auto* edit = internal::ControllerAccess::CellEdit(current); edit && !edit->value.composition) {
      internal::ControllerAccess::CancelCellEdit(current);
      owner_win.HideKeyboard();
      return true;
    }
    return false;
  };

  View content = Column { std::move(app_rows) }.With(
      Grow(),
      Background(pal.shell_bg),
      CrossAlign(CrossAxisAlignment::Stretch),
      FileDropTarget::Accepts(FileDropOptions{.extensions = kOfficeExtensions, .allows_multiple = true}))
      .On<FileDropEvents::Dropped>([open_queue](const std::vector<FileReference>& files, const FileDropEvent&) {
        if (!open_queue || files.empty()) return;
        for (const auto& f : files) {
          if (IsOfficeFile(f)) open_queue->Add(f);
        }
      });
  // Without a focused editor the window dispatches shortcuts only to its root view.
  View shell = Stack { Theme { MakeAppPopupTheme(), std::move(content) } }.With(Grow())
      .On<ViewEvents::KeyIntercept>([open_file_in_new_tab, save_current, save_as_current, print_current,
                                     create_blank_tab, request_close_tab, show_search, handle_shell_back,
                                     current, fmt, safe_idx](const KeyEvent& ev) {
        if (ev.type != KeyEventType::Down) return false;
        if (ev.key == Key::Escape &&
            !ev.modifiers.control && !ev.modifiers.meta && !ev.modifiers.alt) {
          if (handle_shell_back()) return true;
        }
        if (ev.key == Key::F5 && !ev.modifiers.control && !ev.modifiers.meta && !ev.modifiers.alt &&
            fmt == DocumentFormat::Pptx) {
          current.Presentation().SetPresenting(true);
          return true;
        }
        if (!(ev.modifiers.control || ev.modifiers.meta) || ev.modifiers.alt) return false;
        if (ev.key == Key::O) { open_file_in_new_tab(); return true; }
        if (ev.key == Key::S) {
          if (ev.modifiers.shift) save_as_current();
          else save_current();
          return true;
        }
        if (ev.key == Key::P) { print_current(); return true; }
        if (ev.key == Key::F || ev.key == Key::H) { show_search = !show_search; return true; }
        if (ev.key == Key::N) { create_blank_tab(fmt); return true; }
        if (ev.key == Key::W) { request_close_tab(safe_idx); return true; }
        return false;
      });
  if (any_back_state) {
    shell = std::move(shell).On<ViewEvents::BackRequested>([handle_shell_back] { (void)handle_shell_back(); });
  }

  // Unsaved-changes close confirmation dialog
  const PendingClose request = pending_close;
  if (request.target != CloseTarget::None && request.index < tabs_snap.size()) {
    const std::size_t target_i = request.index;
    const std::string target_name = tabs_snap[target_i].controller.DisplayName();
    const std::string unsaved_title = UseString(app::strings::dlg_unsaved_title);
    const std::string unsaved_desc = UseString(app::strings::dlg_unsaved_desc, target_name);
    const std::string unsaved_save = UseString(app::strings::dlg_unsaved_save);
    const std::string unsaved_discard = UseString(app::strings::dlg_unsaved_discard);
    const std::string unsaved_cancel = UseString(app::strings::dlg_unlock_cancel);

    View confirm_card = Column {
      Text(unsaved_title).Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
      Text(unsaved_desc).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
      Row {
        Spacer(),
        Row {
          Text(unsaved_cancel).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.chrome_bg), Border(pal.border, 1.0F),
               CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_close] { pending_close = PendingClose{}; }),
        Row {
          Text(unsaved_discard).Style(TextStyle{Font::System(12.0F), Color::Rgb(196, 43, 28)}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.surface), Border(pal.border, 1.0F),
               CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_close, close_tab_immediately, request, doc_tabs, closing_last_tab, owner_win] {
              pending_close = PendingClose{};
              if (request.target == CloseTarget::Window && doc_tabs->size() == 1) {
                doc_tabs->front().files->DiscardDraft();
                closing_last_tab = true;
              } else {
                close_tab_immediately(request.index);
              }
              if (request.target == CloseTarget::Window) owner_win.Close();
            }),
        Row {
          Text(unsaved_save).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(Padding(EdgeInsets::Symmetric(16.0F, 6.0F)), Background(pal.accent), CornerRadius(5.0F),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_close, save_tab, tab = tabs_snap[target_i], request] {
              pending_close = PendingClose{};
              save_tab(tab, false, request.target);
            }),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
    }.With(
        Frame{.width = 410.0F},
        Spacing(12.0F),
        Padding(20.0F),
        Background(pal.surface),
        Border(pal.border, 1.0F),
        CornerRadius(10.0F),
        Shadow{.color = Color::Rgb(15, 23, 42, 0.28F), .blur_radius = 24.0F},
        CrossAlign(CrossAxisAlignment::Stretch),
        Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
            .Opacity(0.0F, 1.0F)
            .Scale(0.94F, 1.0F));

    return Stack {
      std::move(shell),
      Column { std::move(confirm_card) }.With(
          Grow(),
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Background(Color::Rgb(15, 23, 42, 0.45F))),
    }.With(Grow())
        .On<ViewEvents::BackRequested>([pending_close] { pending_close = PendingClose{}; });
  }

  const std::optional<PendingUnlock> unlock_snap = pending_unlock;
  if (!unlock_snap.has_value()) return shell;

  const std::string unlock_desc = UseString(app::strings::dlg_unlock_desc, unlock_snap->name);
  const std::string unlock_placeholder = UseString(app::strings::dlg_unlock_placeholder);
  const std::string unlock_title = UseString(app::strings::dlg_unlock_title);
  const std::string unlock_btn = UseString(app::strings::dlg_unlock_btn);
  const std::string unlock_cancel = UseString(app::strings::dlg_unlock_cancel);
  const std::string unlock_wrong = UseString(app::strings::dlg_unlock_wrong);

  auto submit_unlock = [open_protected_or_draft, unlock_pw, unlock_snap] {
    if (!unlock_pw->text.empty()) open_protected_or_draft(*unlock_snap, unlock_pw->text);
  };

  auto cancel_unlock = [pending_unlock, unlock_pw, status_toast] {
    pending_unlock = std::optional<PendingUnlock>{};
    unlock_pw = TextEditingValue::FromText("");
    status_toast = std::optional<StatusToast>{};
  };

  Views modal_items;
  modal_items.Add(Text(unlock_title)
                      .Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink}));
  modal_items.Add(Text(unlock_desc).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}));
  modal_items.Add(TextField(unlock_pw)
                      .Secure(true)
                      .Placeholder(unlock_placeholder)
                      .OnChanged([unlock_pw](const TextEditingValue& v) { unlock_pw = v; })
                      .OnSubmitted(submit_unlock));
  if (unlock_snap->wrong_password) {
    modal_items.Add(Text(unlock_wrong).Style(TextStyle{Font::System(11.5F), Color::Rgb(196, 43, 28)}));
  }
  modal_items.Add(
      Row {
        Spacer(),
        Row {
          Text(unlock_cancel).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(pal.chrome_bg),
               Border(pal.border, 1.0F), CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick(cancel_unlock),
        Row {
          Text(unlock_btn).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(Padding(EdgeInsets::Symmetric(16.0F, 6.0F)), Background(pal.accent), CornerRadius(5.0F),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick(submit_unlock),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)));

  View modal_card = Column { std::move(modal_items) }.With(
      Frame{.width = 400.0F},
      Spacing(10.0F),
      Padding(20.0F),
      Background(pal.surface),
      Border(pal.border, 1.0F),
      CornerRadius(10.0F),
      Shadow{.color = Color::Rgb(15, 23, 42, 0.28F), .blur_radius = 24.0F},
      CrossAlign(CrossAxisAlignment::Stretch),
      Transition{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
          .Opacity(0.0F, 1.0F)
          .Scale(0.94F, 1.0F));

  return Stack {
    std::move(shell),
    Column { std::move(modal_card) }.With(
        Grow(),
        MainAlign(MainAxisAlignment::Center),
        CrossAlign(CrossAxisAlignment::Center),
        Background(Color::Rgb(15, 23, 42, 0.45F))),
  }.With(Grow())
      .On<ViewEvents::BackRequested>(cancel_unlock);
}

const Application application{
    App,
    {
        .window = {
            .title = "ClearOffice",
            .initial_size = {1440.0F, 880.0F},
            .minimum_size = Size{360.0F, 520.0F},
            .chrome_mode = WindowChromeMode::Custom,
            .title_bar_height = 40.0F,
        },
        .show_debug_overlay = false,
        .single_instance = true,
        .application_hooks = {office::Install, InstallFileActivation},
    }
};
