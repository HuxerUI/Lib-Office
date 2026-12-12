#include <app_resources.h>
#include <huxerui/huxerui.h>
#include <huxerui/office.h>
#include <huxerui/print.h>

#include <algorithm>
#include <filesystem>
#include <string>
#include <vector>

using namespace huxerui;
using namespace huxerui::office;

namespace {

OfficeDocument BuildDemoWordDoc(const Resources& res) {
  OfficeDocument doc = OfficeDocument::CreateWord(res.GetString(app::strings::demo_word_title));
  doc.Metadata().creator = res.GetString(app::strings::demo_word_creator);
  doc.Metadata().company = res.GetString(app::strings::demo_word_company);

  auto& w = *doc.Word();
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
  auto& wb = *doc.WorkbookData();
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

  const std::size_t big_idx = doc.AddWorksheet(res.GetString(app::strings::demo_sheet_tab_ledger));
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

View DocTab(ImageResource badge_icon, const std::string& title, bool active, bool closable, Color inactive_bg,
            std::function<void()> on_click, std::function<void()> on_close) {
  Views items;
  items.Add(Image(std::move(badge_icon))
                .Fit(ImageFit::Contain)
                .With(Frame{.width = 15.0F, .height = 15.0F}));
  items.Add(Text(title)
                .LineLimit(1)
                .Overflow(TextOverflow::Ellipsis)
                .Style(TextStyle{
                    Font::System(12.0F).WithWeight(active ? FontWeight::SemiBold : FontWeight::Regular),
                    active ? Color::Rgb(28, 33, 41) : Color::Rgb(84, 93, 104)})
                .With(Grow()));
  if (closable) {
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

  return Row { std::move(items) }.With(
      Frame{.height = 31.0F, .min_width = 128.0F, .max_width = 192.0F},
      Spacing(6.0F),
      Padding(EdgeInsets{.top = 0.0F, .right = 6.0F, .bottom = 0.0F, .left = 10.0F}),
      CrossAlign(CrossAxisAlignment::Center),
      Background(active ? Color::White() : inactive_bg),
      CornerRadius(CornerRadii::Top(7.0F)),
      PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
}

} // namespace

View App() {
  auto session_anchor = UseOfficeController();
  auto doc_tabs = UseState<std::vector<OfficeController>>({});
  auto initialized = UseState(false);
  auto resources = UseService<Resources>();
  auto file_picker = UseService<FilePicker>();
  auto tasks = UseTaskScope();
  auto owner_win = UseWindow();
  std::shared_ptr<huxerui::print::PrintService> print_service;
  try {
    print_service = UseService<huxerui::print::PrintService>();
  } catch (...) {
  }

  if (!initialized) {
    OfficeController w_ctrl = session_anchor.CreateSession();
    w_ctrl.Load(BuildDemoWordDoc(*resources), resources->GetString(app::strings::tab_word_file));
    OfficeController x_ctrl = session_anchor.CreateSession();
    x_ctrl.Load(BuildDemoWorkbook(*resources), resources->GetString(app::strings::tab_sheet_file));
    OfficeController p_ctrl = session_anchor.CreateSession();
    p_ctrl.Load(BuildDemoDeck(*resources), resources->GetString(app::strings::tab_slide_file));
    doc_tabs = std::vector<OfficeController>{std::move(w_ctrl), std::move(x_ctrl), std::move(p_ctrl)};
    initialized = true;
  }

  auto active_tab = UseState<std::size_t>(0);
  auto show_word_outline = UseState(false);
  auto show_inspector = UseState(false);
  auto show_search = UseState(false);
  auto status_toast = UseState<std::string>("");

  const std::vector<OfficeController> tabs_snap = doc_tabs;
  if (tabs_snap.empty()) {
    return Column {}.With(Grow(), Background(Color::White()));
  }
  const std::size_t safe_idx = std::min<std::size_t>(active_tab, tabs_snap.size() - 1);
  OfficeController current = tabs_snap[safe_idx];
  const DocumentFormat fmt = current.Format();
  const bool presenting = current.IsPresenting();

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

  auto open_file_in_new_tab = [session_anchor, file_picker, tasks, resources, doc_tabs, active_tab, status_toast] {
    if (!file_picker || !file_picker->CanOpenFiles()) {
      status_toast = resources->GetString(app::strings::toast_picker_unavailable);
      return;
    }
    tasks.Launch([session_anchor, file_picker, resources, doc_tabs, active_tab, status_toast]() -> Task<void> {
      FilePickerFilter filter{
          .name = resources->GetString(app::strings::filter_office_documents),
          .extensions = {"docx", "xlsx", "pptx"},
      };
      auto picked = co_await file_picker->OpenFileAsync(filter);
      if (!picked) co_return;
      const std::string name = picked->Name();
      status_toast = resources->GetString(StringVariant::Format(app::strings::toast_opening, name));
      auto loaded = co_await OfficeDocument::OpenAsync(*picked);
      if (!loaded.Succeeded()) {
        status_toast = resources->GetString(
            StringVariant::Format(app::strings::toast_open_failed, loaded.Error().message));
        co_return;
      }
      OfficeController next_ctrl = session_anchor.CreateSession();
      next_ctrl.Load(std::move(loaded.Value()), name);
      std::vector<OfficeController> list = doc_tabs;
      list.push_back(std::move(next_ctrl));
      const std::size_t new_i = list.size() - 1;
      doc_tabs = std::move(list);
      active_tab = new_i;
      status_toast = resources->GetString(StringVariant::Format(app::strings::toast_opened, name));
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
    std::vector<OfficeController> list = doc_tabs;
    list.push_back(std::move(next_ctrl));
    const std::size_t new_i = list.size() - 1;
    doc_tabs = std::move(list);
    active_tab = new_i;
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
          status_toast = resources->GetString(
              StringVariant::Format(app::strings::toast_save_failed, saved.Error().message));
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
                           ? resources->GetString(StringVariant::Format(app::strings::toast_saved, name))
                           : resources->GetString(app::strings::toast_save_cancelled);
      });
    } else {
      auto bytes = current.SaveToBytes();
      if (bytes.Succeeded()) {
        status_toast = resources->GetString(
            StringVariant::Format(app::strings::toast_exported, current.DisplayName(), bytes.Value().size()));
      } else {
        status_toast = resources->GetString(
            StringVariant::Format(app::strings::toast_export_failed, bytes.Error().message));
      }
    }
  };

  auto print_current = [print_service, tasks, owner_win, resources, current, status_toast] {
    if (!print_service) {
      status_toast = resources->GetString(app::strings::toast_print_unavailable);
      return;
    }
    status_toast = resources->GetString(app::strings::toast_printing);
    tasks.Launch([print_service, owner_win, resources, current, status_toast]() -> Task<void> {
      try {
        auto result = co_await print_service->ShowDialogAsync(
            owner_win, current.BuildPrintableDocument(), current.DefaultPrintOptions());
        if (!result.Succeeded()) {
          status_toast = resources->GetString(
              StringVariant::Format(app::strings::toast_print_failed, result.Error().message));
        } else if (result.Value().outcome == huxerui::print::SubmissionOutcome::Cancelled) {
          status_toast = resources->GetString(app::strings::toast_print_cancelled);
        } else {
          status_toast = resources->GetString(app::strings::toast_printed);
        }
      } catch (const std::exception& err) {
        status_toast = resources->GetString(
            StringVariant::Format(app::strings::toast_print_failed, std::string(err.what())));
      }
    });
  };

  // Document tab bar + WPS '+' file-open icon directly after the last tab
  Views tab_strip_items;
  const bool closable = tabs_snap.size() > 1;
  for (std::size_t i = 0; i < tabs_snap.size(); ++i) {
    const OfficeController& tab_ctrl = tabs_snap[i];
    tab_strip_items.Add(
        DocTab(BadgeForFormat(tab_ctrl.Format()), tab_ctrl.DisplayName(), i == safe_idx, closable, inactive_tab_bg,
               [active_tab, i] { active_tab = i; },
               [doc_tabs, active_tab, i] {
                 std::vector<OfficeController> list = doc_tabs;
                 if (list.size() <= 1 || i >= list.size()) return;
                 list.erase(list.begin() + static_cast<std::ptrdiff_t>(i));
                 const std::size_t cur = active_tab;
                 doc_tabs = std::move(list);
                 if (cur >= i && cur > 0) active_tab = cur - 1;
               })
            .Key(i));
  }
  tab_strip_items.Add(
      Row {
        Image(app::images::add)
            .Fit(ImageFit::Contain)
            .Tint(Color::Rgb(74, 83, 94))
            .With(Frame{.width = 14.0F, .height = 14.0F}),
      }.With(
          Frame{.width = 28.0F, .height = 28.0F},
          MainAlign(MainAxisAlignment::Center),
          CrossAlign(CrossAxisAlignment::Center),
          Padding(EdgeInsets{.bottom = 2.0F}),
          CornerRadius(6.0F),
          PointerCursor(PointerCursorKind::Hand))
          .OnClick(open_file_in_new_tab));

  Views title_items;
  title_items.Add(
      Row {
        Image(app::images::wps_brand)
            .Fit(ImageFit::Contain)
            .With(Frame{.width = 22.0F, .height = 22.0F}),
      }.With(Padding(EdgeInsets{.right = 6.0F, .left = 10.0F})));

  title_items.Add(
      Row { std::move(tab_strip_items) }.With(
          Spacing(3.0F),
          Padding(EdgeInsets{.top = 9.0F, .left = 4.0F}),
          CrossAlign(CrossAxisAlignment::End)));

  title_items.Add(Spacer());

  if (!status_toast->empty()) {
    const std::string& toast = status_toast;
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

  View title_bar = WindowTitleBar { std::move(title_items) }.With(Background(chrome_bg));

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

  return Column { std::move(app_rows) }.With(
      Grow(),
      Background(Color::Rgb(234, 237, 242)),
      CrossAlign(CrossAxisAlignment::Stretch))
      .On<ViewEvents::KeyIntercept>([open_file_in_new_tab, save_current, print_current, show_search, current](const KeyEvent& ev) {
        if (ev.type != KeyEventType::Down || !ev.modifiers.control || ev.modifiers.alt) return false;
        if (ev.key == Key::O) { open_file_in_new_tab(); return true; }
        if (ev.key == Key::S) { save_current(); return true; }
        if (ev.key == Key::P) { print_current(); return true; }
        if (ev.key == Key::F) { show_search = !show_search; return true; }
        return false;
      });
}

const Application application{
    App,
    {
        .window = {
            .title = "WPS Office - HuxerUI",
            .initial_size = {1440.0F, 880.0F},
            .minimum_size = Size{960.0F, 620.0F},
            .chrome_mode = WindowChromeMode::Custom,
            .title_bar_height = 40.0F,
        },
        .show_debug_overlay = false,
        .application_hooks = {huxerui::print::Install},
    }
};
