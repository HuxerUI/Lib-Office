#include <app_resources.h>
#include <huxerui/file_drop.h>
#include <huxerui/huxerui.h>
#include <huxerui/office.h>
#include <huxerui/print.h>

#include <algorithm>
#include <cctype>
#include <deque>
#include <filesystem>
#include <optional>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace {

OfficeDocument BuildDemoWordDoc(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreateWord(res.GetString(app::strings::demo_word_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_word_creator);
  doc.Metadata().company = res.GetString(app::strings::demo_word_company);

  auto& w = *doc.AsWord();
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_1)},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_2), .bold = true, .color_rgb = "2B579A"},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_3)},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_4), .italic = true},
              OfficeRun{.text = res.GetString(app::strings::demo_word_intro_5)},
          }}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h1), .bold = true}},
          .heading_level = 2}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_1_lead), .bold = true},
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_1_body)},
          },
          .list = ListInfo{.is_ordered = false, .level = 0, .marker = "-"}}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_2_lead), .bold = true},
              OfficeRun{.text = res.GetString(app::strings::demo_word_bullet_2_body)},
          },
          .list = ListInfo{.is_ordered = false, .level = 0, .marker = "-"}}});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h2), .bold = true}},
          .heading_level = 2}});

  OfficeTable tbl;
  OfficeTableRow hdr{.is_header_row = true};
  hdr.cells.push_back(OfficeTableCell{
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_col_component)}}}},
      .is_header = true});
  hdr.cells.push_back(OfficeTableCell{
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_col_module)}}}},
      .is_header = true});
  hdr.cells.push_back(OfficeTableCell{
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_col_capabilities)}}}},
      .is_header = true});
  tbl.rows.push_back(std::move(hdr));

  auto add_row = [&](std::string a, std::string b, std::string c) {
    OfficeTableRow r;
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(a)}}}}});
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(b)}}}}});
    r.cells.push_back(OfficeTableCell{.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(c)}}}}});
    tbl.rows.push_back(std::move(r));
  };
  add_row("WordCanvasView", res.GetString(app::strings::demo_word_mod_writer),
          res.GetString(app::strings::demo_word_cap_writer));
  add_row("SpreadsheetGridView", res.GetString(app::strings::demo_word_mod_sheet),
          res.GetString(app::strings::demo_word_cap_sheet));
  add_row("SlideStageView", res.GetString(app::strings::demo_word_mod_slide),
          res.GetString(app::strings::demo_word_cap_slide));
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Table, .table = std::move(tbl)});

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {OfficeRun{.text = res.GetString(app::strings::demo_word_h3), .bold = true}},
          .heading_level = 2}});

  const std::string rev_old = res.GetString(app::strings::demo_word_rev_old);
  const std::string rev_new = res.GetString(app::strings::demo_word_rev_new);
  const std::string author_del = res.GetString(app::strings::demo_word_rev_author_del);
  const std::string author_ins = res.GetString(app::strings::demo_word_rev_author_ins);

  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{
          .runs = {
              OfficeRun{.text = res.GetString(app::strings::demo_word_rev_prefix)},
              OfficeRun{.text = rev_old, .is_deletion = true, .revision_author = author_del},
              OfficeRun{.text = " "},
              OfficeRun{.text = rev_new, .is_insertion = true, .revision_author = author_ins},
              OfficeRun{.text = res.GetString(app::strings::demo_word_rev_suffix)},
          }}});
  w.tracked_changes.push_back(
      TrackedChange{TrackedChange::Kind::Deletion, "1", author_del, "2026-12-01", rev_old, "docx:block=8"});
  w.tracked_changes.push_back(
      TrackedChange{TrackedChange::Kind::Insertion, "2", author_ins, "2026-12-02", rev_new, "docx:block=8"});
  w.comments.push_back(OfficeComment{
      .id = "1",
      .author = res.GetString(app::strings::demo_word_comment_author),
      .text = res.GetString(app::strings::demo_word_comment_text)});
  return doc;
}

OfficeDocument BuildDemoWorkbook(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreateWorkbook(res.GetString(app::strings::demo_sheet_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_sheet_creator);
  auto& wb = *doc.AsWorkbook();
  auto& s1 = wb.sheets[0];
  s1.name = res.GetString(app::strings::demo_sheet_tab_revenue);
  s1.frozen_rows = 1;

  s1.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_col_region));
  s1.SetCellInput(1, 2, res.GetString(app::strings::demo_sheet_col_q3));
  s1.SetCellInput(1, 3, res.GetString(app::strings::demo_sheet_col_q4));
  s1.SetCellInput(1, 4, res.GetString(app::strings::demo_sheet_col_delta));
  s1.SetCellInput(1, 5, res.GetString(app::strings::demo_sheet_col_growth));

  s1.SetCellInput(2, 1, res.GetString(app::strings::demo_sheet_row_apac));
  s1.SetCellInput(2, 2, "128000");
  s1.SetCellInput(2, 3, "156000");
  s1.SetCellInput(2, 4, "=C2-B2");
  s1.SetCellInput(2, 5, "=ROUND((C2-B2)/B2*100,1)");

  s1.SetCellInput(3, 1, res.GetString(app::strings::demo_sheet_row_emea));
  s1.SetCellInput(3, 2, "94500");
  s1.SetCellInput(3, 3, "112000");
  s1.SetCellInput(3, 4, "=C3-B3");
  s1.SetCellInput(3, 5, "=ROUND((C3-B3)/B3*100,1)");

  s1.SetCellInput(4, 1, res.GetString(app::strings::demo_sheet_row_americas));
  s1.SetCellInput(4, 2, "210000");
  s1.SetCellInput(4, 3, "248500");
  s1.SetCellInput(4, 4, "=C4-B4");
  s1.SetCellInput(4, 5, "=ROUND((C4-B4)/B4*100,1)");

  s1.SetCellInput(5, 1, res.GetString(app::strings::demo_sheet_row_total));
  s1.SetCellInput(5, 2, "=SUM(B2:B4)");
  s1.SetCellInput(5, 3, "=SUM(C2:C4)");
  s1.SetCellInput(5, 4, "=SUM(D2:D4)");
  s1.SetCellInput(5, 5, "=ROUND((C5-B5)/B5*100,1)");

  s1.SetCellInput(6, 1, res.GetString(app::strings::demo_sheet_row_average));
  s1.SetCellInput(6, 2, "=AVERAGE(B2:B4)");
  s1.SetCellInput(6, 3, "=AVERAGE(C2:C4)");
  s1.SetCellInput(6, 4, "=AVERAGE(D2:D4)");

  for (auto& row : s1.rows) {
    if (row.row_index == 1) {
      for (auto& cell : row.cells) {
        cell.bold = true;
        cell.fill_rgb = "E8F2EC";
        cell.text_rgb = "1B5E20";
        cell.align = (cell.col == 1) ? ParagraphAlign::Left : ParagraphAlign::Right;
      }
    } else if (row.row_index == 5) {
      for (auto& cell : row.cells) {
        cell.bold = true;
        cell.fill_rgb = "F2F7F4";
      }
    } else if (row.row_index == 6) {
      for (auto& cell : row.cells) {
        cell.italic = true;
        cell.text_rgb = "4A5564";
      }
    }
  }

  const std::size_t big_idx = doc.AddWorksheet(res.GetString(app::strings::demo_sheet_tab_ledger)).value();
  auto& big = wb.sheets[big_idx];
  big.max_row = 5001;
  big.max_col = 6;
  big.rows.reserve(5001);
  big.SetCellInput(1, 1, res.GetString(app::strings::demo_sheet_col_order_id));
  big.SetCellInput(1, 2, res.GetString(app::strings::demo_sheet_col_account));
  big.SetCellInput(1, 3, res.GetString(app::strings::demo_sheet_col_dept));
  big.SetCellInput(1, 4, res.GetString(app::strings::demo_sheet_col_amount));
  big.SetCellInput(1, 5, res.GetString(app::strings::demo_sheet_col_quarter));
  big.SetCellInput(1, 6, res.GetString(app::strings::demo_sheet_col_status));

  const std::string depts[5] = {
      res.GetString(app::strings::demo_sheet_dept_0),
      res.GetString(app::strings::demo_sheet_dept_1),
      res.GetString(app::strings::demo_sheet_dept_2),
      res.GetString(app::strings::demo_sheet_dept_3),
      res.GetString(app::strings::demo_sheet_dept_4),
  };
  const std::string statuses[3] = {
      res.GetString(app::strings::demo_sheet_status_0),
      res.GetString(app::strings::demo_sheet_status_1),
      res.GetString(app::strings::demo_sheet_status_2),
  };
  for (std::uint32_t r = 2; r <= 5001; ++r) {
    SheetRow sr;
    sr.row_index = r;
    sr.cells.reserve(6);
    sr.cells.push_back(OfficeCell{.row = r, .col = 1, .ref = CellAddress::Format(r, 1), .type = CellValueType::String,
                                  .raw_value = "INV-" + std::to_string(100000 + r),
                                  .formatted_value = "INV-" + std::to_string(100000 + r)});
    sr.cells.push_back(OfficeCell{.row = r, .col = 2, .ref = CellAddress::Format(r, 2), .type = CellValueType::String,
                                  .raw_value = "ACC-" + std::to_string(1000 + (r % 250)),
                                  .formatted_value = "ACC-" + std::to_string(1000 + (r % 250))});
    const std::string& dept = depts[r % 5];
    sr.cells.push_back(OfficeCell{.row = r, .col = 3, .ref = CellAddress::Format(r, 3), .type = CellValueType::String,
                                  .raw_value = dept, .formatted_value = dept});
    const double amt = 1250.0 + static_cast<double>((r * 37) % 9800);
    const std::string amt_s = std::to_string(static_cast<int>(amt));
    sr.cells.push_back(OfficeCell{.row = r, .col = 4, .ref = CellAddress::Format(r, 4), .type = CellValueType::Number,
                                  .raw_value = amt_s, .formatted_value = amt_s, .numeric_value = amt});
    const std::string q = "Q" + std::to_string(1 + (r % 4));
    sr.cells.push_back(OfficeCell{.row = r, .col = 5, .ref = CellAddress::Format(r, 5), .type = CellValueType::String,
                                  .raw_value = q, .formatted_value = q});
    const std::string& st = statuses[r % 3];
    sr.cells.push_back(OfficeCell{.row = r, .col = 6, .ref = CellAddress::Format(r, 6), .type = CellValueType::String,
                                  .raw_value = st, .formatted_value = st});
    big.rows.push_back(std::move(sr));
  }
  return doc;
}

OfficeDocument BuildDemoDeck(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreatePresentation(res.GetString(app::strings::demo_deck_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_deck_creator);
  doc.SetSlideBodyText(0, res.GetString(app::strings::demo_deck_slide1_body));
  doc.SetSlideNotes(0, res.GetString(app::strings::demo_deck_slide1_notes));
  doc.AddSlide(res.GetString(app::strings::demo_deck_slide2_title),
               res.GetString(app::strings::demo_deck_slide2_body));
  doc.SetSlideNotes(1, res.GetString(app::strings::demo_deck_slide2_notes));
  doc.AddSlide(res.GetString(app::strings::demo_deck_slide3_title),
               res.GetString(app::strings::demo_deck_slide3_body));
  doc.SetSlideNotes(2, res.GetString(app::strings::demo_deck_slide3_notes));
  return doc;
}

const std::vector<std::string> kOfficeExtensions{"docx", "xlsx", "pptx", "csv", "tsv"};

struct DocumentTab {
  OfficeController controller;
  std::optional<File> source;

  bool operator==(const DocumentTab&) const = default;
};

using DocumentTabs = std::vector<DocumentTab>;

struct OpenQueue {
  std::deque<FileReference> files;
  State<bool> pending{false};
  std::optional<WindowHandle> window;

  void Add(FileReference file) {
    files.push_back(std::move(file));
    pending = true;
  }
};

bool IsOfficeFile(const FileReference& file) {
  if (file.Type() != FileType::File) return false;
  const auto name = file.Name();
  const auto dot = name.rfind('.');
  if (dot == std::string::npos) return false;
  std::string ext = name.substr(dot + 1);
  std::ranges::transform(ext, ext.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  return std::ranges::find(kOfficeExtensions, ext) != kOfficeExtensions.end();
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
  FileReference file;
  std::optional<File> source;
  std::string name;
  bool wrong_password = false;

  bool operator==(const PendingUnlock& other) const {
    return name == other.name && wrong_password == other.wrong_password && source == other.source;
  }
};

Task<void> OpenPendingFiles(std::shared_ptr<OpenQueue> queue, OfficeController session_anchor,
                            State<DocumentTabs> tabs,
                            State<std::size_t> active_tab, State<std::optional<StatusToast>> status,
                            State<std::optional<PendingUnlock>> pending_unlock) {
  std::optional<StatusToast> first_error;
  while (!queue->files.empty()) {
    FileReference file = std::move(queue->files.front());
    queue->files.pop_front();
    const auto source = file.AsFile();
    const std::string name = file.Name();
    if (source) {
      const DocumentTabs& list = tabs;
      const auto existing = std::ranges::find(list, source, &DocumentTab::source);
      if (existing != list.end()) {
        active_tab = static_cast<std::size_t>(existing - list.begin());
        status = StatusToast{app::strings::toast_opened, name};
        continue;
      }
    }

    status = StatusToast{app::strings::toast_opening, name};
    std::string lower_ext;
    if (const auto dot = name.rfind('.'); dot != std::string::npos) {
      lower_ext = name.substr(dot + 1);
      std::ranges::transform(lower_ext, lower_ext.begin(),
                             [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    }
    auto loaded = (lower_ext == "csv" || lower_ext == "tsv")
                      ? (co_await OfficeDocument::OpenCsvAsync(file))
                      : (co_await OfficeDocument::OpenAsync(file));
    if (!loaded.Succeeded()) {
      if (loaded.Error().code == OfficeErrorCode::EncryptedDocument) {
        pending_unlock = PendingUnlock{std::move(file), source, name, false};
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
    tabs.Update([&](DocumentTabs& list) { list.push_back({std::move(controller), source}); });
    active_tab = tabs->size() - 1;
    status = StatusToast{app::strings::toast_opened, name};
  }
  if (first_error) status = std::move(first_error);
  queue->pending = !queue->files.empty();
}

ImageResource BadgeForFormat(DocumentFormat fmt) {
  if (fmt == DocumentFormat::Xlsx) return app::images::doc_sheet;
  if (fmt == DocumentFormat::Pptx) return app::images::doc_slide;
  return app::images::doc_word;
}

View TitleActionChip(ImageResource icon, StringVariant label, bool active, Color accent,
                     std::function<void()> on_click) {
  const Color fg = active ? accent : Color::Rgb(74, 83, 94);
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
      Background(active ? Color::White() : Color::Transparent()),
      Border(active ? Color::Rgb(203, 210, 219) : Color::Transparent(), 1.0F),
      CornerRadius(4.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

constexpr float kTitleTabHeight = 31.0F;
constexpr float kTitleTabGap = 4.0F;
constexpr float kDocumentTabWidth = 192.0F;
constexpr float kOpenButtonWidth = 28.0F;

View TitleTab(ImageResource icon, StringVariant title, bool active, Color inactive_bg,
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
                    active ? Color::Rgb(28, 33, 41) : Color::Rgb(84, 93, 104)})
                .With(Grow(on_click ? 1.0F : 0.0F)));
  if (on_close) {
    items.Add(
        Row {
          Text("×").Style(TextStyle{Font::System(12.0F), Color::Rgb(124, 134, 148)}),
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
      Background(active ? Color::White() : inactive_bg),
      CornerRadius(6.0F));
  if (!on_click) return tab;
  return std::move(tab)
      .With(Frame{.width = kDocumentTabWidth}, PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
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
  std::shared_ptr<print::PrintService> print_service;
  try {
    print_service = UseService<print::PrintService>();
  } catch (...) {
  }

  if (doc_tabs->empty() && !open_queue->pending) {
    OfficeController w_ctrl = session_anchor.CreateSession();
    w_ctrl.Load(BuildDemoWordDoc(*resources), resources->GetString(app::strings::tab_word_file));
    OfficeController x_ctrl = session_anchor.CreateSession();
    x_ctrl.Load(BuildDemoWorkbook(*resources), resources->GetString(app::strings::tab_sheet_file));
    OfficeController p_ctrl = session_anchor.CreateSession();
    p_ctrl.Load(BuildDemoDeck(*resources), resources->GetString(app::strings::tab_slide_file));
    doc_tabs = DocumentTabs{{std::move(w_ctrl)}, {std::move(x_ctrl)}, {std::move(p_ctrl)}};
  }

  auto active_tab = UseState<std::size_t>(0);
  auto show_word_outline = UseState(false);
  auto show_inspector = UseState(false);
  auto show_search = UseState(false);
  auto status_toast = UseState(std::optional<StatusToast>{});
  auto pending_unlock = UseState(std::optional<PendingUnlock>{});
  auto unlock_pw = UseState(TextEditingValue::FromText(""));
  const std::string toast = UseStatusText(status_toast);

  Lifecycle([open_queue, owner_win] {
    open_queue->window = owner_win;
    return [open_queue] { open_queue->window.reset(); };
  }, owner_win);

  Lifecycle([open_queue, tasks, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock] {
    if (open_queue->pending) {
      tasks.Launch(OpenPendingFiles(open_queue, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock));
    }
  }, open_queue->pending);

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

  const Color accent = (fmt == DocumentFormat::Xlsx)
                           ? Color::Rgb(33, 115, 70)
                           : (fmt == DocumentFormat::Pptx ? Color::Rgb(210, 71, 38)
                                                          : Color::Rgb(43, 87, 154));
  const Color chrome_bg = (fmt == DocumentFormat::Xlsx)
                              ? Color::Rgb(238, 244, 240)
                              : (fmt == DocumentFormat::Pptx ? Color::Rgb(247, 240, 238)
                                                             : Color::Rgb(239, 243, 249));
  const Color inactive_tab_bg = (fmt == DocumentFormat::Xlsx)
                                    ? Color::Rgb(224, 234, 228)
                                    : (fmt == DocumentFormat::Pptx ? Color::Rgb(237, 226, 223)
                                                                   : Color::Rgb(225, 232, 241));

  auto open_file_in_new_tab = [file_picker, tasks, resources, open_queue, status_toast] {
    if (!file_picker || !file_picker->CanOpenFiles()) {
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

  auto create_blank_tab = [session_anchor, resources, doc_tabs, active_tab](DocumentFormat target_fmt) {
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
    doc_tabs.Update([&](DocumentTabs& list) { list.push_back({std::move(next_ctrl)}); });
    active_tab = doc_tabs->size() - 1;
  };

  auto save_current = [file_picker, tasks, resources, current, status_toast] {
    if (file_picker && file_picker->CanSaveFiles()) {
      tasks.Launch([file_picker, resources, current, status_toast]() -> Task<void> {
        const std::string fallback = resources->GetString(app::strings::untitled_word_file);
        const std::string name = current.DisplayName().empty() ? fallback : current.DisplayName();
        const std::string ext = (current.Format() == DocumentFormat::Xlsx)
                                    ? "xlsx"
                                    : (current.Format() == DocumentFormat::Pptx ? "pptx" : "docx");
        std::error_code ec;
        auto temp_path = std::filesystem::temp_directory_path(ec) / ("huxerui_office_" + name);
        File temp_file(temp_path.string());
        auto saved = co_await current.SaveAsync(temp_file);
        if (!saved.Succeeded()) {
          status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
          co_return;
        }
        SaveFileOptions opts{
            .suggested_name = name,
            .filter = FilePickerFilter{
                .name = resources->GetString(app::strings::filter_office_document),
                .extensions = {ext},
            },
        };
        const bool exported = co_await file_picker->SaveFileAsync(temp_file, opts);
        status_toast = exported
                           ? StatusToast{app::strings::toast_saved, name}
                           : StatusToast{app::strings::toast_save_cancelled};
      });
    } else {
      auto bytes = current.SaveToBytes();
      if (bytes.Succeeded()) {
        status_toast = StatusToast{app::strings::toast_exported, current.DisplayName(), std::to_string(bytes.Value().size())};
      } else {
        status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(bytes.Error().code)};
      }
    }
  };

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
        } else if (result.Value().outcome == print::SubmissionOutcome::Cancelled) {
          status_toast = StatusToast{app::strings::toast_print_cancelled};
        } else {
          status_toast = StatusToast{app::strings::toast_printed};
        }
      } catch (const std::exception&) {
        status_toast = PrintFailure(print::PrintErrorCode::PlatformFailure);
      }
    });
  };

  auto export_pdf_current = [file_picker, tasks, current, status_toast] {
    std::string base = current.DisplayName().empty() ? std::string("document") : current.DisplayName();
    if (const std::size_t dot = base.find_last_of('.'); dot != std::string::npos) base = base.substr(0, dot);
    const std::string pdf_name = base + ".pdf";
    if (file_picker && file_picker->CanSaveFiles()) {
      tasks.Launch([file_picker, current, status_toast, pdf_name]() -> Task<void> {
        std::error_code ec;
        const auto tmp_path = std::filesystem::temp_directory_path(ec) / ("huxerui_office_pdf_" + pdf_name);
        File tmp_file(tmp_path.string());
        auto res = current.ExportPdf(tmp_file);
        if (!res.Succeeded()) {
          status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(res.Error().code)};
          co_return;
        }
        SaveFileOptions opts{
            .suggested_name = pdf_name,
            .filter = FilePickerFilter{.name = "PDF Document", .extensions = {"pdf"}},
        };
        const bool ok = co_await file_picker->SaveFileAsync(tmp_file, opts);
        status_toast = ok ? StatusToast{app::strings::toast_saved, pdf_name}
                          : StatusToast{app::strings::toast_save_cancelled};
      });
    } else {
      auto bytes = current.ExportPdfToBytes();
      if (bytes.Succeeded()) {
        status_toast = StatusToast{app::strings::toast_exported, pdf_name, std::to_string(bytes.Value().size())};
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
      close = [doc_tabs, active_tab, i] {
        DocumentTabs list = doc_tabs;
        if (list.size() <= 1 || i >= list.size()) return;
        list.erase(list.begin() + static_cast<std::ptrdiff_t>(i));
        const std::size_t cur = active_tab;
        doc_tabs = std::move(list);
        if (cur >= i && cur > 0) active_tab = cur - 1;
      };
    }
    tab_strip_items.Add(
        TitleTab(BadgeForFormat(tab_ctrl.Format()), tab_ctrl.DisplayName(), i == safe_idx, inactive_tab_bg,
                 [active_tab, i] { active_tab = i; }, std::move(close))
            .Key(i));
  }
  View open_button = Row {
    Image(app::images::add)
        .Fit(ImageFit::Contain)
        .Tint(Color::Rgb(74, 83, 94))
        .With(Frame{.width = 14.0F, .height = 14.0F}),
  }.With(
      Frame{.width = kOpenButtonWidth, .height = kTitleTabHeight},
      MainAlign(MainAxisAlignment::Center),
      CrossAlign(CrossAxisAlignment::Center),
      CornerRadius(6.0F),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(open_file_in_new_tab);

  const float strip_width = static_cast<float>(tabs_snap.size()) * (kDocumentTabWidth + kTitleTabGap) + kOpenButtonWidth;
  Views title_items;
  title_items.Add(TitleTab(app::images::office_brand, app::strings::app_name, false, inactive_tab_bg));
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

  if (!toast.empty()) {
    title_items.Add(
        Text(toast)
            .Style(TextStyle{Font::System(11.0F), accent})
            .With(Padding(EdgeInsets::Symmetric(8.0F, 2.0F)),
                  Background(Color::White()),
                  Border(Color::Rgb(210, 216, 224), 1.0F),
                  CornerRadius(4.0F)));
  }

  title_items.Add(
      Row {
        TitleActionChip(app::images::print, app::strings::action_print, false, accent, print_current),
        TitleActionChip(app::images::file_save, app::strings::action_save_as, false, accent, save_current),
        TitleActionChip(app::images::search, app::strings::action_find_replace, show_search, accent,
                        [show_search] { show_search = !show_search; }),
        fmt == DocumentFormat::Docx
            ? TitleActionChip(app::images::outline, app::strings::action_outline, show_word_outline, accent,
                              [show_word_outline] { show_word_outline = !show_word_outline; })
            : View(Column {}.With(Frame{.width = 1.0F})),
        TitleActionChip(app::images::inspector, app::strings::action_inspector, show_inspector, accent,
                        [show_inspector] { show_inspector = !show_inspector; }),
      }.With(Spacing(3.0F), Padding(EdgeInsets{.right = 8.0F})));

  View title_bar = WindowTitleBar { std::move(title_items) }.With(
      Padding(EdgeInsets{.left = 12.0F}), Spacing(kTitleTabGap), Background(chrome_bg));

  if (presenting) {
    return Column {
      std::move(title_bar),
      OfficeView(current),
    }.With(
        Grow(),
        Background(Color::Rgb(16, 18, 22)),
        CrossAlign(CrossAxisAlignment::Stretch));
  }

  OfficeRibbonCallbacks ribbon_cbs{
      .on_open = open_file_in_new_tab,
      .on_save_as = save_current,
      .on_new_document = create_blank_tab,
      .on_print = print_current,
      .on_export_pdf = export_pdf_current,
  };

  Views workspace_cols;
  if (show_word_outline && fmt == DocumentFormat::Docx) {
    workspace_cols.Add(WordOutlineView(current));
  }
  OfficeViewOptions view_opts;
  view_opts.presentation.show_thumbnails = true;
  workspace_cols.Add(OfficeView(current, view_opts));
  if (show_inspector) {
    workspace_cols.Add(OfficeInspectorView(current));
  }

  Views app_rows;
  app_rows.Add(std::move(title_bar).Key("title"));
  app_rows.Add(OfficeRibbonView(current, std::move(ribbon_cbs)).Key("ribbon"));
  if (show_search) {
    app_rows.Add(OfficeSearchBar(current).Key("search"));
  }
  app_rows.Add(Row { std::move(workspace_cols) }
                   .Key("workspace")
                   .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)));
  app_rows.Add(OfficeStatusBar(current).Key("status"));

  View shell = Column { std::move(app_rows) }.With(
      Grow(),
      Background(Color::Rgb(234, 237, 242)),
      CrossAlign(CrossAxisAlignment::Stretch),
      FileDropTarget::Accepts(FileDropOptions{.extensions = {"docx", "xlsx", "pptx", "csv", "tsv"}, .allows_multiple = true}))
      .On<FileDropEvents::Dropped>([open_queue](const std::vector<FileReference>& files, const FileDropEvent&) {
        if (!open_queue || files.empty()) return;
        for (const auto& f : files) {
          if (IsOfficeFile(f)) open_queue->Add(f);
        }
      })
      .On<ViewEvents::KeyIntercept>([open_file_in_new_tab, save_current, print_current, show_search, current](const KeyEvent& ev) {
        if (ev.type != KeyEventType::Down || !ev.modifiers.control || ev.modifiers.alt) return false;
        if (ev.key == Key::O) { open_file_in_new_tab(); return true; }
        if (ev.key == Key::S) { save_current(); return true; }
        if (ev.key == Key::P) { print_current(); return true; }
        if (ev.key == Key::F) { show_search = !show_search; return true; }
        return false;
      });

  const std::optional<PendingUnlock> unlock_snap = pending_unlock;
  if (!unlock_snap.has_value()) return shell;

  const std::string unlock_desc = UseString(app::strings::dlg_unlock_desc, unlock_snap->name);
  const std::string unlock_placeholder = UseString(app::strings::dlg_unlock_placeholder);
  const std::string unlock_title = UseString(app::strings::dlg_unlock_title);
  const std::string unlock_btn = UseString(app::strings::dlg_unlock_btn);
  const std::string unlock_cancel = UseString(app::strings::dlg_unlock_cancel);
  const std::string unlock_wrong = UseString(app::strings::dlg_unlock_wrong);

  auto submit_unlock = [tasks, session_anchor, doc_tabs, active_tab, status_toast, pending_unlock, unlock_pw, unlock_snap] {
    const std::string pw = unlock_pw->text;
    if (pw.empty() || !unlock_snap.has_value()) return;
    const PendingUnlock req = *unlock_snap;
    tasks.Launch([session_anchor, doc_tabs, active_tab, status_toast, pending_unlock, unlock_pw, req, pw]() -> Task<void> {
      status_toast = StatusToast{app::strings::toast_opening, req.name};
      ParseOptions opts;
      opts.open.password = pw;
      auto loaded = co_await OfficeDocument::OpenAsync(req.file, opts);
      if (!loaded.Succeeded()) {
        if (loaded.Error().code == OfficeErrorCode::EncryptedDocument) {
          PendingUnlock retry = req;
          retry.wrong_password = true;
          pending_unlock = std::move(retry);
          status_toast = std::optional<StatusToast>{};
        } else {
          pending_unlock = std::optional<PendingUnlock>{};
          unlock_pw = TextEditingValue::FromText("");
          status_toast = StatusToast{app::strings::toast_open_failed, req.name, OfficeErrorText(loaded.Error().code)};
        }
        co_return;
      }
      OfficeController controller = session_anchor.CreateSession();
      controller.Load(std::move(loaded.Value()), req.name);
      controller.SetDocumentPassword(pw);
      doc_tabs.Update([&](DocumentTabs& list) { list.push_back({std::move(controller), req.source}); });
      active_tab = doc_tabs->size() - 1;
      pending_unlock = std::optional<PendingUnlock>{};
      unlock_pw = TextEditingValue::FromText("");
      status_toast = StatusToast{app::strings::toast_opened, req.name};
    });
  };

  Views modal_items;
  modal_items.Add(Text(unlock_title)
                      .Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), Color::Rgb(28, 33, 41)}));
  modal_items.Add(Text(unlock_desc).Style(TextStyle{Font::System(12.0F), Color::Rgb(84, 93, 104)}));
  modal_items.Add(TextField(unlock_pw)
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
          Text(unlock_cancel).Style(TextStyle{Font::System(12.0F), Color::Rgb(68, 76, 86)}),
        }.With(Padding(EdgeInsets::Symmetric(12.0F, 6.0F)), Background(Color::Rgb(240, 243, 247)),
               Border(Color::Rgb(208, 215, 222), 1.0F), CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
            .OnClick([pending_unlock, unlock_pw] {
              pending_unlock = std::optional<PendingUnlock>{};
              unlock_pw = TextEditingValue::FromText("");
            }),
        Row {
          Text(unlock_btn).Style(TextStyle{Font::System(12.0F).WithWeight(FontWeight::SemiBold), Color::White()}),
        }.With(Padding(EdgeInsets::Symmetric(16.0F, 6.0F)), Background(accent), CornerRadius(5.0F),
               PointerCursor(PointerCursorKind::Hand))
            .OnClick(submit_unlock),
      }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)));

  View modal_card = Column { std::move(modal_items) }.With(
      Frame{.width = 400.0F},
      Spacing(10.0F),
      Padding(20.0F),
      Background(Color::White()),
      Border(Color::Rgb(203, 210, 219), 1.0F),
      CornerRadius(10.0F),
      Shadow{.color = Color::Rgb(15, 23, 42, 0.24F), .blur_radius = 24.0F},
      CrossAlign(CrossAxisAlignment::Stretch));

  return Stack {
    std::move(shell),
    Column { std::move(modal_card) }.With(
        Grow(),
        MainAlign(MainAxisAlignment::Center),
        CrossAlign(CrossAxisAlignment::Center),
        Background(Color::Rgb(15, 23, 42, 0.42F))),
  }.With(Grow());
}

const Application application{
    App,
    {
        .window = {
            .title = "HuxerUI Office",
            .initial_size = {1440.0F, 880.0F},
            .minimum_size = Size{960.0F, 620.0F},
            .chrome_mode = WindowChromeMode::Custom,
            .title_bar_height = 40.0F,
        },
        .show_debug_overlay = false,
        .application_hooks = {office::Install, InstallFileActivation},
    }
};
