#include "ui_test_support.h"
#include "core/temporary_file.h"
#include "demo/documents.h"
#include "shell.h"

#include <app_resources.h>

#include <algorithm>
#include <filesystem>
#include <thread>

using namespace huxerui;
using namespace huxerui::office;
using namespace huxerui::testing;
using namespace clear_office;

namespace {

using office_test::OfficeResources;

TEST_CASE("ClearOffice demos load localized OOXML raw resources with formulas, media and editable slides", "[clear][demo]") {
  static std::shared_ptr<Resources> resources;
  Application application([]() -> View {
    resources = UseService<Resources>();
    return Text("Demo");
  });
  for (const auto* locale : {"en-US", "zh-CN"}) {
    CAPTURE(locale);
    const bool is_zh = (std::string(locale) == "zh-CN");
    UiTest ui(application, {.viewport = {640, 480},
                            .resources = {.locale = Locale::FromLanguageTag(locale)},
                            .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto word = LoadDemoWordDoc(*resources);
    REQUIRE(word.Media().size() == 1);
    CHECK(word.Media().front().bytes.size() > 8);
    CHECK(word.AsWord()->header_text.find(is_zh ? "清办" : "ClearOffice") != std::string::npos);
    const auto excel = LoadDemoWorkbook(*resources);
    const auto& sheets = excel.AsWorkbook()->sheets;
    REQUIRE(sheets.size() == 5);
    CHECK_FALSE(sheets[0].default_row_height_pt.has_value());
    CHECK_FALSE(sheets[0].default_col_width_px.has_value());
    REQUIRE(sheets[0].tables.size() == 1);
    CHECK(sheets[0].tables[0].accent_rgb == "217346");
    CHECK(sheets[3].name == (is_zh ? "明细台账（5,000 行）" : "Ledger (5,000 Rows)"));
    REQUIRE(sheets[4].pivot_tables.size() == 1);
    CHECK(sheets[4].pivot_tables.front().source_range == sheets[3].auto_filter_ref);
    CHECK(sheets[3].rows.size() == 5001);
    const auto* count = sheets.front().CellAt(21, 2);
    REQUIRE(count);
    CHECK(count->numeric_value == 5.0);
    const auto ppt = LoadDemoDeck(*resources);
    const auto& slides = ppt.AsPresentation()->slides;
    REQUIRE(slides.size() == 10);
    CHECK(ppt.AsPresentation()->master.footer_text.find(is_zh ? "清办" : "ClearOffice") != std::string::npos);
    CHECK(slides[4].transition == SlideTransitionEffect::Morph);
    CHECK(std::ranges::any_of(slides[2].elements, [](const auto& e) { return e.smart_art.has_value(); }));
    CHECK(std::ranges::count(slides[6].elements, SlideShapeKind::Connector, &SlideElement::shape_kind) == 2);
    resources.reset();
  }
}

TEST_CASE("Tab identities survive asynchronous closes and keep window prompts on the right document", "[clear][tabs]") {
  static std::optional<DocumentSession> host;
  Application application([]() -> View {
    host.emplace(UseOfficeController(), UseState(SessionState{}));
    return Text("Session");
  });
  UiTest ui(application, {.viewport = {640, 480}});
  ui.Pump();
  const auto session = *host;
  host.reset();
  const auto first = session.Add({session.NewController()});
  auto word = session.NewController();
  word.Load(OfficeDocument::CreateWord("Draft"));
  word.SetThemeMode(OfficeThemeMode::Dark);
  REQUIRE(word.Word().EditParagraphText(0, "changed"));
  const auto draft = session.Add({word});
  auto other = session.NewController();
  CHECK(other.ThemeMode() == OfficeThemeMode::Dark);
  const auto last = session.Add({other});
  CHECK_FALSE(session.RequestClose(draft));
  CHECK(session.Closing().id == draft);
  session.CloseSaved(first);
  session.Activate(first);
  CHECK(session.Tabs()[session.ActiveIndex()].id == last);
  CHECK(session.Closing().id == draft);
  session.CancelClose();
  REQUIRE(session.InterceptWindowClose());
  CHECK(session.Closing().id == draft);
  CHECK(session.Closing().target == CloseTarget::Window);
  CHECK(session.DiscardChanges());
  CHECK_FALSE(session.InterceptWindowClose());
  REQUIRE(session.Tabs().size() == 1);
  CHECK(session.Tabs().front().id == last);
  CHECK(session.RequestClose(last));
}

TEST_CASE("ClearOffice synchronizes recent files and respects active save guards", "[clear][tabs]") {
  static std::optional<DocumentSession> host;
  Application application([]() -> View {
    host.emplace(UseOfficeController(), UseState(SessionState{}));
    return Text("Session");
  });
  UiTest ui(application, {.viewport = {640, 480}});
  ui.Pump();
  const auto session = *host;
  host.reset();
  auto ctrl = session.NewController();
  ctrl.Load(OfficeDocument::CreateWord("Test"));
  const auto first = session.Add({ctrl});
  ctrl.RecordRecentDocument("Test", "Test.docx", DocumentFormat::Docx);
  const auto next = session.Add({session.NewController()});
  REQUIRE(session.Find(next)->controller.RecentDocuments().size() == 1);
  session.Find(next)->controller.ClearRecentDocuments();
  session.Activate(first);
  CHECK(ctrl.RecentDocuments().empty());
  SaveGuard writing(*session.Find(next)->files);
  CHECK(session.InterceptWindowClose());
  CHECK_FALSE(session.RequestClose(next));
  CHECK(session.Find(next));
}

TEST_CASE("Draft recovery can be retried after failure, cancellation or a wrong password", "[clear][recovery]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    return Text("Recovery");
  }, {.show_debug_overlay = false, .application_hooks = {InstallFileActivation}});
  UiTest ui(application, {.viewport = {640, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto actions = *host;
  const auto file = File((std::filesystem::temp_directory_path() / (internal::UniqueFileId() + ".docx")).u8string());
  const RecoveryDraft draft{file, "Example.docx"};
  actions.recovery_drafts = RecoveryQueue{draft};
  auto wait = [&] {
    ui.PumpUntil([&] {
      if (actions.opening) std::this_thread::sleep_for(std::chrono::milliseconds(1));
      return !actions.opening;
    }, {.timeout = std::chrono::seconds(12), .step = std::chrono::milliseconds(2)});
  };
  actions.Restore(draft);
  wait();
  CHECK(actions.recovery_drafts->size() == 1);
  CHECK(actions.session.Tabs().empty());
  REQUIRE(OfficeDocument::CreateWord("Secret").Save(file, WriteOptions{.password = "correct"}).Succeeded());
  actions.Restore(draft);
  wait();
  REQUIRE(actions.pending_unlock->has_value());
  CHECK(actions.WaitingForFile());
  actions.CancelUnlock();
  CHECK(actions.recovery_drafts->size() == 1);
  actions.Restore(draft);
  wait();
  actions.unlock_pw = TextEditingValue::FromText("wrong");
  actions.Unlock();
  wait();
  REQUIRE(actions.pending_unlock->has_value());
  CHECK(actions.pending_unlock->value().wrong_password);
  CHECK(actions.recovery_drafts->size() == 1);
  actions.unlock_pw = TextEditingValue::FromText("correct");
  actions.Unlock();
  wait();
  REQUIRE(actions.session.Tabs().size() == 1);
  CHECK(actions.session.Tabs().front().controller.IsDirty());
  CHECK(actions.recovery_drafts->empty());
  CHECK_FALSE(actions.WaitingForFile());
  REQUIRE(file.Delete());
  host.reset();
}

TEST_CASE("Print and PDF preparation commit the active spreadsheet draft", "[clear][output][scenario][A09-01][A09-02]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    return Text("Output");
  }, {.show_debug_overlay = false, .application_hooks = {InstallFileActivation}});
  UiTest ui(application, {.viewport = {640, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  auto actions = *host;
  actions.Create(DocumentFormat::Xlsx);
  const auto ctrl = actions.session.Tabs().front().controller;
  int picks = 0;
  actions.save_file = [&](File, SaveFileOptions) -> Task<SaveFileResult> {
    ++picks;
    co_return SaveFileResult{};
  };
  auto draft = TextEditingValue::FromText("31");
  draft.composition = TextRange{0, 2};
  internal::ControllerAccess::UpdateCellEdit(ctrl, draft);
  actions.ExportPdf(ctrl);
  ui.Pump();
  REQUIRE(actions.status_toast->has_value());
  CHECK(actions.status_toast->value().label == app::strings::toast_cell_edit_invalid);
  CHECK(picks == 0);
  REQUIRE(internal::ControllerAccess::CellEdit(ctrl));
  CHECK(internal::ControllerAccess::CellEdit(ctrl)->value.composition == draft.composition);
  internal::ControllerAccess::UpdateCellEdit(ctrl, TextEditingValue::FromText("312"));
  REQUIRE(actions.PrepareOutput(ctrl));
  REQUIRE(ctrl.Document()->AsWorkbook()->sheets.front().CellAt(1, 1));
  CHECK(ctrl.Document()->AsWorkbook()->sheets.front().CellAt(1, 1)->numeric_value == 312.0);
  CHECK_FALSE(internal::ControllerAccess::CellEdit(ctrl));
  CHECK(ctrl.ExportPdfToBytes().Succeeded());
  REQUIRE(actions.PrepareOutput(ctrl));
  REQUIRE(ctrl.Undo());
  CHECK_FALSE(ctrl.CanUndo());
  CHECK_FALSE(ctrl.IsDirty());
  host.reset();
}

TEST_CASE("Desktop and compact title menus create and select the same document kinds", "[clear][title]") {
  static std::optional<DocumentActions> host;
  static bool compact;
  static int opens;
  opens = 0;
  Application application([]() -> View {
    host = UseDocumentActions();
    host->pick_file = [](FilePickerFilter) -> Task<std::optional<FileReference>> {
      ++opens;
      co_return std::nullopt;
    };
    if (host->session.Tabs().empty()) host->Create(DocumentFormat::Docx);
    ShellPanels panels{UseState(false), UseState(false), UseState(false)};
    const auto mode = compact ? OfficeThemeMode::Dark : OfficeThemeMode::Light;
    const auto viewport = compact ? ViewportClass::Compact : ViewportClass::Expanded;
    return Column {
      OfficeTitleBar(*host, panels, ResolveShellPalette(mode, DocumentFormat::Docx), viewport, {}),
      Spacer(),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  }, {.show_debug_overlay = false, .application_hooks = {InstallFileActivation}});
  for (const bool small : {false, true}) {
    compact = small;
    CAPTURE(small);
    UiTest ui(application, {.viewport = {small ? 400.0F : 1280.0F, 640},
                            .resources = {.locale = Locale::FromLanguageTag(small ? "zh-CN" : "en-US")},
                            .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto button = ui.Find(UiSelector::Key(small ? "clear.mobile.doc_switcher" : "clear.tabs.new"));
    REQUIRE(button.Exists());
    button.Tap();
    ui.PumpAndSettle();
    const auto create = ui.Find(UiSelector::Text(small ? "新建电子表格 (.xlsx)" : "New Spreadsheet (.xlsx)"));
    REQUIRE(create.Exists());
    create.Tap();
    ui.PumpAndSettle();
    REQUIRE(host->session.Tabs().size() == 2);
    CHECK(host->session.Tabs()[host->session.ActiveIndex()].controller.Format() == DocumentFormat::Xlsx);
    if (small) {
      ui.Find(UiSelector::Key("clear.mobile.more")).Tap();
      ui.PumpAndSettle();
      CHECK(host->resources->GetString(app::strings::action_export_pdf) == "导出 PDF");
      CHECK(ui.Find(UiSelector::Key("clear.mobile.more_popup")).Exists());
      CHECK(ui.Find(UiSelector::Text("Export PDF")).Count() == 0);
      CHECK(ui.Find(UiSelector::Text("导出 PDF")).Exists());
    }
    host.reset();
  }
}

TEST_CASE("The shell shows a close request over a dirty presentation and resumes it on cancel", "[clear][shell]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    if (host->session.Tabs().empty()) host->Create(DocumentFormat::Pptx);
    return OfficeShell(*host, ShellPanels{UseState(false), UseState(false), UseState(false)});
  }, {.show_debug_overlay = false, .application_hooks = {office::Install, InstallFileActivation}});
  UiTest ui(application, {.viewport = {1260, 720}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto session = host->session;
  const auto controller = session.Tabs().front().controller;
  controller.Presentation().EditActiveSlideNotes("Unsaved notes");
  REQUIRE(controller.IsDirty());
  ui.Pump();
  ui.PressKey(Key::F5);
  ui.Pump();
  REQUIRE(controller.Presentation().IsPresenting());
  REQUIRE(session.InterceptWindowClose());
  ui.Pump();
  ui.Pump(std::chrono::milliseconds(250));
  REQUIRE(ui.Find(UiSelector::Key("clear.dialog.unsaved")).Exists());
  CHECK(ui.Find(UiSelector::Key("clear.presenting")).Exists());
  ui.Find(UiSelector::Text("Cancel")).Tap();
  ui.Pump();
  CHECK(session.Closing().target == CloseTarget::None);
  CHECK(controller.Presentation().IsPresenting());
  CHECK(controller.IsDirty());
  host.reset();
}

TEST_CASE("A protected document can be unlocked before the first tab exists", "[clear][shell]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    return OfficeShell(*host, ShellPanels{UseState(false), UseState(false), UseState(false)});
  }, {.show_debug_overlay = false, .application_hooks = {office::Install, InstallFileActivation}});
  UiTest ui(application, {.viewport = {380, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  auto actions = *host;
  actions.pending_unlock = PendingUnlock{.name = "Protected.docx"};
  ui.Pump();
  ui.Pump(std::chrono::milliseconds(250));
  CHECK(actions.session.Tabs().empty());
  REQUIRE(ui.Find(UiSelector::Key("clear.dialog.unlock")).Exists());
  ui.Find(UiSelector::Text("Cancel")).Tap();
  ui.Pump();
  CHECK_FALSE(actions.WaitingForFile());
  actions.Create(DocumentFormat::Docx);
  ui.Pump();
  CHECK(ui.Find(UiSelector::Key("clear.mobile.doc_switcher")).Exists());
  ui.PressKey(Key::N, {.control = true});
  ui.Pump();
  CHECK(actions.session.Tabs().size() == 2);
  ui.PressKey(Key::W, {.control = true});
  ui.Pump();
  CHECK(actions.session.Tabs().size() == 1);
  host.reset();
}

TEST_CASE("Both locales keep the demo files editable after saving and reopening", "[scenario][clear][A10-01][A10-02][A10-03][A10-04][A10-05][A10-06]") {
  static std::shared_ptr<Resources> resources;
  Application application([]() -> View {
    resources = UseService<Resources>();
    return Text("Demo files");
  });
  const File scratch(std::filesystem::temp_directory_path().u8string());
  for (auto locale : {"en-US", "zh-CN"}) {
    CAPTURE(locale);
    UiTest ui(application, {.viewport = {640, 480}, .resources = {.locale = Locale::FromLanguageTag(locale)},
                            .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    {
      internal::TemporaryFile file(scratch, "docx");
      OfficeController ctrl(LoadDemoWordDoc(*resources));
      auto word = ctrl.Word();
      const auto& loaded_word = *ctrl.Document()->AsWord();
      const auto blocks = loaded_word.blocks;
      CHECK(blocks.front().paragraph.style_id == "Title");
      CHECK(blocks.front().paragraph.heading_level == 0);
      CHECK(loaded_word.sections.size() == 2);
      CHECK(loaded_word.sections.back().columns == 2);
      CHECK(loaded_word.different_first_page);
      bool found_toc = false;
      bool found_hr = false;
      bool found_three_line = false;
      std::size_t math_count = 0;
      for (const auto& b : blocks) {
        if (b.kind == BlockKind::Toc) {
          found_toc = true;
          CHECK(b.toc.entries.size() >= 10);
          for (const auto& entry : b.toc.entries) {
            CHECK(entry.target_block_index > 0);
            CHECK(entry.target_block_index < blocks.size());
          }
        } else if (b.kind == BlockKind::HorizontalRule) {
          found_hr = true;
        } else if (b.kind == BlockKind::Table && b.table.border_preset == TableBorderPreset::ThreeLine) {
          found_three_line = (b.table.col_widths_pt.size() == 5);
        } else if (b.kind == BlockKind::Image) {
          const auto* asset = ctrl.Document()->FindMedia(b.image_id);
          REQUIRE(asset != nullptr);
          REQUIRE(asset->width_pt.has_value());
          REQUIRE(asset->height_pt.has_value());
          CHECK(std::fabs((*asset->width_pt / *asset->height_pt) - 2.5) < 0.05);
        } else if (b.kind == BlockKind::Paragraph) {
          for (const auto& m : b.paragraph.math_expressions) {
            ++math_count;
            CHECK(m.find("mathrm") == std::string::npos);
            CHECK(m.find("mathcal") == std::string::npos);
            CHECK(m.find("quad") == std::string::npos);
            CHECK(m.find("left") == std::string::npos);
            CHECK(m.find("right") == std::string::npos);
          }
        }
      }
      CHECK(found_toc);
      CHECK(found_hr);
      CHECK(found_three_line);
      CHECK(math_count == 3);
      const auto control = std::ranges::find_if(blocks, [](const DocumentBlock& block) {
        return block.kind == BlockKind::ContentControl && block.content_control.kind == ContentControlKind::CheckBox;
      });
      const auto math = std::ranges::find_if(blocks, [](const DocumentBlock& block) {
        return !block.paragraph.math_expressions.empty();
      });
      REQUIRE(control != blocks.end());
      REQUIRE(math != blocks.end());
      REQUIRE(word.ToggleContentControlCheck(control - blocks.begin()));
      REQUIRE(word.EditEquation(math - blocks.begin(), 0, "x+2"));
      REQUIRE(word.ReplyToComment(0, "Review", "Approved"));
      for (int i = 0; i < 3; ++i) REQUIRE(ctrl.Undo());
      CHECK(ctrl.Document()->AsWord()->blocks == blocks);
      REQUIRE(ctrl.Save(file.file).Succeeded());
      auto copy = OfficeDocument::Open(file.file);
      REQUIRE(copy.Succeeded());
      CHECK(copy->Media().size() == 1);
      auto& reopened = copy->AsWord()->blocks;
      const auto body = std::ranges::find_if(reopened, [](const DocumentBlock& block) {
        return block.kind == BlockKind::Paragraph && !block.paragraph.runs.empty() && !block.paragraph.heading_level;
      });
      REQUIRE(body != reopened.end());
      REQUIRE(copy->SetParagraphText(body - reopened.begin(), "Edited"));
      CHECK(body->paragraph.PlainText() == "Edited");
    }
    {
      internal::TemporaryFile file(scratch, "xlsx");
      OfficeController ctrl(LoadDemoWorkbook(*resources));
      auto sheet = ctrl.Spreadsheet();
      const auto total = [](const Workbook& book) {
        const auto& pivot = book.sheets.at(4);
        const auto& report = pivot.pivot_tables.at(0);
        const auto* value = pivot.CellAt(report.target_row + report.last_row_count - 1,
                                         report.target_col + report.last_col_count - 1);
        REQUIRE(value);
        return value->numeric_value.value();
      };
      const auto& initial = *ctrl.Document()->AsWorkbook();
      CHECK(!initial.sheets.at(0).default_row_height_pt.has_value());
      CHECK(!initial.sheets.at(0).default_col_width_px.has_value());
      REQUIRE(!initial.sheets.at(0).tables.empty());
      CHECK(initial.sheets.at(0).tables.front().accent_rgb == "217346");
      bool found_spilled = false;
      for (const auto& r : initial.sheets.at(2).rows) {
        for (const auto& c : r.cells) {
          if (c.is_spilled) found_spilled = true;
          CHECK(c.raw_value != "#SPILL!");
          CHECK(c.formatted_value != "#SPILL!");
        }
      }
      CHECK(found_spilled);
      const auto before = total(initial);
      const auto amount = initial.sheets.at(3).CellAt(5001, 4)->numeric_value.value();
      const auto* exceed_cell = initial.sheets.at(0).CellAt(4, 10);
      REQUIRE(exceed_cell);
      const auto status = exceed_cell->raw_value;
      unsigned row = 4;
      while (row <= 13 && initial.sheets.at(0).CellAt(row, 10)->raw_value == status) ++row;
      REQUIRE(row <= 13);
      sheet.SetActiveSheet(0);
      REQUIRE(sheet.EditCell(row, 10, status));
      CHECK(ctrl.Document()->AsWorkbook()->sheets.at(0).CellAt(21, 2)->numeric_value == 6);
      sheet.SetActiveSheet(3);
      REQUIRE(sheet.EditCell(5001, 4, std::to_string(amount + 100)));
      REQUIRE(sheet.RefreshAllPivotTables() == 1);
      CHECK(total(*ctrl.Document()->AsWorkbook()) == before + 100);
      REQUIRE(ctrl.Save(file.file).Succeeded());
      const auto opened = OfficeDocument::Open(file.file);
      REQUIRE(opened.Succeeded());
      CHECK(total(*opened->AsWorkbook()) == before + 100);
      CHECK(opened->AsWorkbook()->sheets.at(0).CellAt(21, 2)->numeric_value == 6);
    }
    {
      internal::TemporaryFile file(scratch, "pptx");
      OfficeController ctrl(LoadDemoDeck(*resources));
      auto deck = ctrl.Presentation();
      const auto& loaded_pres = *ctrl.Document()->AsPresentation();
      CHECK(loaded_pres.theme == SlideTheme::OfficeBlue);
      CHECK(!loaded_pres.master.title_font_size_pt.has_value());
      CHECK(!loaded_pres.master.body_font_size_pt.has_value());
      CHECK(loaded_pres.slides.at(0).layout_name == "Hero Cover");
      CHECK(loaded_pres.slides.at(1).layout_name != "Hero Cover");
      bool checked_badge_frame = false;
      for (const auto& el : loaded_pres.slides.at(0).elements) {
        if (el.name == "EditionBadge" || el.name == "DecoOrb") {
          CHECK(!el.text_frame.has_value());
          checked_badge_frame = true;
        }
      }
      CHECK(checked_badge_frame);
      bool checked_slide_table = false;
      for (const auto& sl : loaded_pres.slides) {
        for (const auto& el : sl.elements) {
          if (el.kind == SlideElementKind::Table && el.table && !el.table->rows.empty() &&
              !el.table->rows.front().cells.empty()) {
            CHECK(!el.table->rows.front().cells.front().margins.has_value());
            checked_slide_table = true;
          }
        }
      }
      CHECK(checked_slide_table);
      deck.SetActiveSlide(2);
      const auto& elements = ctrl.Document()->AsPresentation()->slides.at(2).elements;
      const auto found = std::ranges::find_if(elements, [](const SlideElement& el) { return el.smart_art.has_value(); });
      REQUIRE(found != elements.end());
      const auto index = found - elements.begin();
      REQUIRE(deck.EditSmartArtNode(index, 0, "Edited node"));
      REQUIRE(deck.EditActiveSlideNotes("New notes"));
      REQUIRE(ctrl.Save(file.file).Succeeded());
      const auto opened = OfficeDocument::Open(file.file);
      REQUIRE(opened.Succeeded());
      const auto& page = opened->AsPresentation()->slides.at(2);
      CHECK(page.NotesText() == "New notes");
      REQUIRE(page.elements.at(index).smart_art);
      CHECK(page.elements.at(index).smart_art->nodes.at(0).text == "Edited node");
      ctrl.Load(opened.Value());
      deck.SetActiveSlide(2);
      REQUIRE(deck.EditSmartArtNode(index, 0, "Edited again"));
      REQUIRE(ctrl.Undo());
      CHECK_FALSE(ctrl.IsDirty());
    }
    resources.reset();
  }
}

TEST_CASE("Shell shortcuts follow the active format and respect modal dialogs",
          "[scenario][clear][A05-07][A07-01][A07-02][A07-04][A10-07]") {
  static std::optional<DocumentActions> host;
  static int opens;
  opens = 0;
  Application application([]() -> View {
    host = UseDocumentActions();
    host->pick_file = [](FilePickerFilter) -> Task<std::optional<FileReference>> {
      ++opens;
      co_return std::nullopt;
    };
    if (host->session.Tabs().empty()) host->Create(DocumentFormat::Docx);
    return OfficeShell(*host, ShellPanels{UseState(false), UseState(false), UseState(false)});
  }, {.show_debug_overlay = false, .application_hooks = {office::Install, InstallFileActivation}});
  UiTest ui(application, {.viewport = {1280, 740}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto actions = *host;
  const auto session = actions.session;
  const auto first = session.Tabs().front();
  REQUIRE(first.controller.Word().AddParagraph("Kept across tabs"));
  ui.PressKey(Key::O, {.control = true});
  ui.Pump();
  CHECK(opens == 1);
  REQUIRE(session.Tabs().size() == 1);
  for (auto format : {DocumentFormat::Docx, DocumentFormat::Xlsx, DocumentFormat::Pptx}) {
    if (format != DocumentFormat::Docx) actions.Create(format);
    ui.Pump();
    const auto count = session.Tabs().size();
    ui.PressKey(Key::N, {.control = true});
    ui.Pump();
    REQUIRE(session.Tabs().size() == count + 1);
    CHECK(session.Tabs().at(session.ActiveIndex()).controller.Format() == format);
    ui.PressKey(Key::W, {.control = true});
    ui.Pump();
    REQUIRE(session.Tabs().size() == count);
  }
  actions.pending_unlock = PendingUnlock{.name = "locked.docx"};
  ui.Pump();
  for (auto key : {Key::N, Key::W, Key::F5}) {
    ui.PressKey(key, {.control = key != Key::F5});
    ui.Pump();
    REQUIRE(session.Tabs().size() == 3);
    CHECK_FALSE(session.Tabs().back().controller.Presentation().IsPresenting());
  }
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(actions.WaitingForFile());
  session.Activate(first.id);
  ui.Pump();
  ui.PressKey(Key::W, {.control = true});
  ui.Pump();
  CHECK(session.Closing().target == CloseTarget::Tab);
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK(session.Closing().target == CloseTarget::None);
  REQUIRE(first.controller.Undo());
  CHECK_FALSE(first.controller.IsDirty());
  host.reset();
}

TEST_CASE("An idle workspace creates its localized tabs once across resize, theme and shortcut changes",
          "[scenario][clear][A01-01][A07-03][A08-02][A08-03][A10-08]") {
  static std::optional<DocumentActions> host;
  static std::optional<ShellPanels> panels;
  static int requests;
  requests = 0;
  Application application([]() -> View {
    host = UseDocumentActions();
    host->OpenDemosIfIdle();
    host->temporary_directory = File(std::filesystem::temp_directory_path().u8string());
    host->save_file = [](File, SaveFileOptions) -> Task<SaveFileResult> {
      ++requests;
      co_return SaveFileResult{};
    };
    panels = ShellPanels{UseState(false), UseState(false), UseState(false)};
    return OfficeShell(*host, *panels);
  }, {.show_debug_overlay = false, .application_hooks = {office::Install, InstallFileActivation}});
  UiTest ui(application, {.viewport = {1300, 800}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto session = host->session;
  REQUIRE(session.Tabs().size() == 3);
  REQUIRE(session.ActiveIndex() == 0);
  const auto before = session.Tabs();
  panels->inspector = true;
  for (float width : {420.F, 1240.F, 390.F, 1380.F}) {
    ui.SetWindowMetrics({.viewport = {width, 800}});
    auto ctrl = before[0].controller;
    ctrl.SetZoom(width < 500 ? 0.75F : 1.25F);
    ctrl.SetThemeMode(width < 500 ? OfficeThemeMode::Dark : OfficeThemeMode::Light);
    ui.Pump(std::chrono::milliseconds(250));
    CHECK(session.Tabs() == before);
    CHECK(session.ActiveIndex() == 0);
    CHECK_FALSE(ctrl.IsDirty());
  }
  ui.SetWindowMetrics({.viewport = {390, 800}});
  ui.Pump();
  session.Activate(before[1].id);
  ui.Pump();
  CHECK(session.ActiveIndex() == 1);
  REQUIRE(before[1].controller.Spreadsheet().EditCell(1, 1, "Only Excel"));
  CHECK_FALSE(before[0].controller.IsDirty());
  ui.SetWindowMetrics({.viewport = {1380, 800}});
  ui.Pump();
  REQUIRE(before[1].controller.Undo());
  session.Activate(before[0].id);
  panels->inspector = false;
  ui.Pump();
  for (bool shift : {false, true}) {
    const auto previous = requests;
    ui.PressKey(Key::S, {.shift = shift, .control = true});
    ui.PumpUntil([&] {
      if (requests == previous) std::this_thread::sleep_for(std::chrono::milliseconds(1));
      return requests > previous;
    }, {.timeout = std::chrono::seconds(12), .step = std::chrono::milliseconds(2)});
    CHECK(requests == previous + 1);
    CHECK(session.Tabs() == before);
  }
  panels.reset();
  host.reset();
}

TEST_CASE("Modal dialogs center over full-viewport scrim, block background clicks, and title bars stay bounded",
          "[clear][dialog][layout][regression]") {
  static std::optional<DocumentActions> host;
  Application application([]() -> View {
    host = UseDocumentActions();
    return OfficeShell(*host, ShellPanels{UseState(false), UseState(false), UseState(false)});
  }, {.show_debug_overlay = false, .application_hooks = {office::Install, InstallFileActivation}});
  auto near_val = [](float actual, float expected, float tol = 2.0F) {
    return std::fabs(actual - expected) <= tol;
  };
  auto tap_at = [](UiTest& ui, Point pt) {
    ui.SendPointer({.type = PointerEventType::Down,
                    .pointer_id = 1,
                    .position = pt,
                    .changed_button = PointerButton::Primary,
                    .pressed_buttons = PointerButton::Primary});
    ui.SendPointer({.type = PointerEventType::Up,
                    .pointer_id = 1,
                    .position = pt,
                    .changed_button = PointerButton::Primary});
    ui.Pump();
  };

  // 1. Empty-tab placeholder + unlock dialog must cover full viewport (not collapse to 40px)
  {
    UiTest ui(application, {.viewport = {380, 640}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto placeholder = ui.Find(UiSelector::Key("clear.empty.placeholder"));
    REQUIRE(placeholder.Exists());
    CHECK(near_val(placeholder.One().bounds.width, 380.0F, 1.0F));
    CHECK(near_val(placeholder.One().bounds.height, 640.0F, 1.0F));

    host->pending_unlock = PendingUnlock{.name = "Locked.docx"};
    ui.PumpAndSettle();
    const auto scrim = ui.Find(UiSelector::Key("clear.dialog.scrim"));
    const auto card = ui.Find(UiSelector::Key("clear.dialog.unlock"));
    REQUIRE(scrim.Exists());
    REQUIRE(card.Exists());
    CHECK(near_val(scrim.One().bounds.width, 380.0F, 1.0F));
    CHECK(near_val(scrim.One().bounds.height, 640.0F, 1.0F));
    const Rect cb = card.One().bounds;
    CHECK(cb.x >= 10.0F);
    CHECK(cb.x + cb.width <= 370.0F);
    CHECK(near_val(cb.x + cb.width * 0.5F, 190.0F));
    CHECK(near_val(cb.y + cb.height * 0.5F, 320.0F));
    host->CancelUnlock();
    ui.Pump();
  }

  // 2. Unsaved-changes dialog at desktop 1440x880 must fill scrim, center card, and block clicks to underlying tabs
  {
    UiTest ui(application, {.viewport = {1440, 880}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    host->OpenDemosIfIdle();
    ui.Pump();
    REQUIRE(host->session.Tabs().size() == 3);
    REQUIRE(host->session.Tabs()[0].controller.Word().AddParagraph("Dirty edit"));
    ui.Pump();

    // Find second tab position before opening modal
    const auto tab2_node = ui.Find(UiSelector::Text(host->session.Tabs()[1].controller.DisplayName()));
    REQUIRE(tab2_node.Exists());
    const Rect tab2_bounds = tab2_node.One().bounds;
    const Point tab2_center{tab2_bounds.x + tab2_bounds.width * 0.5F, tab2_bounds.y + tab2_bounds.height * 0.5F};

    REQUIRE(host->session.InterceptWindowClose());
    ui.Pump(std::chrono::milliseconds(250));

    const auto scrim = ui.Find(UiSelector::Key("clear.dialog.scrim"));
    const auto card = ui.Find(UiSelector::Key("clear.dialog.unsaved"));
    REQUIRE(scrim.Exists());
    REQUIRE(card.Exists());
    const Rect sb = scrim.One().bounds;
    const Rect cb = card.One().bounds;
    CHECK(near_val(sb.x, 0.0F, 1.0F));
    CHECK(near_val(sb.y, 0.0F, 1.0F));
    CHECK(near_val(sb.width, 1440.0F, 1.0F));
    CHECK(near_val(sb.height, 880.0F, 1.0F));
    CHECK(near_val(cb.x + cb.width * 0.5F, 720.0F));
    CHECK(near_val(cb.y + cb.height * 0.5F, 440.0F));

    // Clicking on scrim right over tab 2 must NOT switch active tab!
    tap_at(ui, tab2_center);
    CHECK(host->session.ActiveIndex() == 0);
    CHECK(ui.Find(UiSelector::Key("clear.dialog.unsaved")).Exists());

    // Narrow Compact viewport: dialog card must stay inside 360x520
    ui.SetWindowMetrics({.viewport = {360, 520}});
    ui.Pump(std::chrono::milliseconds(250));
    const Rect ncb = ui.Find(UiSelector::Key("clear.dialog.unsaved")).One().bounds;
    CHECK(ncb.x >= 10.0F);
    CHECK(ncb.x + ncb.width <= 350.0F);
    CHECK(near_val(ncb.x + ncb.width * 0.5F, 180.0F));

    host->session.CancelClose();
    ui.Pump();

    // 3. Title bar responsiveness at Expanded 840, Medium 600, Compact 360
    for (float w : {840.0F, 600.0F}) {
      ui.SetWindowMetrics({.viewport = {w, 700}});
      ui.Pump();
      const auto add_btn = ui.Find(UiSelector::Key("clear.tabs.new"));
      REQUIRE(add_btn.Exists());
      CHECK(add_btn.One().bounds.x + add_btn.One().bounds.width <= w - 10.0F);
    }
    ui.SetWindowMetrics({.viewport = {360, 640}});
    ui.Pump();
    const auto switcher = ui.Find(UiSelector::Key("clear.mobile.doc_switcher"));
    REQUIRE(switcher.Exists());
    CHECK(switcher.One().bounds.width >= 80.0F);
  }
  host.reset();
}

TEST_CASE("Spreadsheet AutoFilter badge targets auto_filter_ref start row rather than merged banner row 1",
          "[clear][spreadsheet][autofilter]") {
  static std::shared_ptr<Resources> resources;
  static OfficeController ctrl;
  Application application([]() -> View {
    resources = UseService<Resources>();
    ctrl = UseOfficeController();
    if (!ctrl.HasDocument()) {
      ctrl.Load(LoadDemoWorkbook(*resources), "Financials.xlsx");
    }
    return SpreadsheetGridView(ctrl).With(Grow());
  });
  UiTest ui(application, {.viewport = {1280, 760},
                          .resources = {.locale = Locale::FromLanguageTag("en-US")},
                          .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto& ws = ctrl.Document()->AsWorkbook()->sheets.front();
  CHECK(ws.auto_filter_ref == "A3:J14");
  CHECK_FALSE(ws.default_row_height_pt.has_value());
  CHECK_FALSE(ws.default_col_width_px.has_value());
  REQUIRE(ws.tables.size() == 1);
  CHECK(ws.tables[0].accent_rgb == "217346");

  // Col header (30px) + row 1 (~37.3px) + row 2 (~26.7px) + row 3 (30px);
  // Row header (52px) + cols A..J (196+116+96+96+112+120+90+90+110+104 = 1130px) = 1182px.
  const Point j1_right{52.0F + 1130.0F - 8.0F, 30.0F + 18.0F};
  ui.TapAt(j1_right, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  CHECK_FALSE(ui.Find(UiSelector::Text("Sort A-Z")).Exists());

  // Click the filter dropdown badge on row 3 column J: MUST open the column filter popover.
  const Point j3_badge{52.0F + 1130.0F - 8.0F, 30.0F + 37.3F + 26.7F + 15.0F};
  ui.TapAt(j3_badge, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  CHECK(ui.Find(UiSelector::Text("Sort A-Z")).Exists());
  resources.reset();
}

} // namespace
