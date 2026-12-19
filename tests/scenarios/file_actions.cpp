#include "../ui_test_support.h"
#include "document_actions.h"
#include <app_resources.h>
#include <catch2/generators/catch_generators.hpp>

#ifdef OFFICE_TEST_FILE_PROVIDER
#include <file_internal.h>
#endif

#include <filesystem>
#include <thread>

using namespace huxerui;
using namespace huxerui::office;
using namespace huxerui::testing;

namespace {

using namespace clear_office;
using namespace std::chrono_literals;

struct FileActions {
  static inline std::optional<DocumentActions> host;
  Application application{[]() -> View {
    host = UseDocumentActions();
    return Text("File actions");
  }, {.show_debug_overlay = false, .application_hooks = {InstallFileActivation}}};
  UiTest ui{application, {.viewport = {640, 480}, .resource_provider = std::make_shared<office_test::OfficeResources>()}};
  File root{(std::filesystem::temp_directory_path() / ("clear-office-" + internal::UniqueFileId())).u8string()};
  DocumentActions actions;

  FileActions() : actions(Start()) {}

  ~FileActions() {
    host.reset();
    (void)root.DeleteRecursively();
  }

  DocumentActions Start() {
    REQUIRE(root.CreateDirectories());
    ui.Pump();
    auto files = host.value();
    files.temporary_directory = root;
    files.recovery_directory = root.Child("recovery");
    files.recovery_drafts = RecoveryQueue{};
    return files;
  }

  template <typename Predicate>
  void Wait(Predicate done) {
    ui.PumpUntil([&] {
      if (done()) return true;
      std::this_thread::sleep_for(1ms);
      return false;
    }, {.timeout = 20s, .step = 2ms});
    REQUIRE(done());
  }

  DocumentTab New(DocumentFormat format = DocumentFormat::Docx) {
    actions.Create(format);
    return actions.session.Tabs().back();
  }

  void Finish(const DocumentTab& tab) {
    ui.Pump();
    Wait([&] { return !tab.files->saving; });
  }

#ifdef OFFICE_TEST_FILE_PROVIDER
  void Open(const File& file, bool writable = true) {
    actions.open_queue->Add(huxerui::detail::MakeLocalFileReference(file, writable));
  }

  void Drain() {
    actions.OpenNext();
    Wait([&] { return !actions.opening && (actions.pending_unlock->has_value() || actions.open_queue->files.empty()); });
  }
#endif
};

#ifdef OFFICE_TEST_FILE_PROVIDER
TEST_CASE_METHOD(FileActions, "File activation skips damaged input and keeps same-named tabs distinct",
                 "[scenario][clear][A01-03][A01-06][A01-07][A01-08][C02-02]") {
  const auto first = root.Child("one").Child("报告.docx");
  const auto other = root.Child("two").Child("报告.docx");
  const auto bad = root.Child("bad.xlsx");
  REQUIRE(OfficeDocument::CreateWord("First").Save(first).Succeeded());
  REQUIRE(OfficeDocument::CreateWord("Second").Save(other).Succeeded());
  REQUIRE(bad.WriteString("damaged"));
  Open(bad);
  Drain();
  CHECK(actions.session.Tabs().empty());
  Open(first);
  Open(bad);
  Open(other);
  Drain();
  REQUIRE(actions.session.Tabs().size() == 2);
  const auto a = actions.session.Tabs().front();
  REQUIRE(a.controller.Word().AddParagraph("Unsaved"));
  Open(bad);
  Open(first);
  Drain();
  CHECK(actions.session.Tabs().size() == 2);
  CHECK(actions.session.ActiveIndex() == 0);
  CHECK(a.controller.IsDirty());
  CHECK(a.controller.CanUndo());
  CHECK(a.controller.Document()->AsWord()->blocks.back().paragraph.PlainText() == "Unsaved");
  CHECK(actions.session.Tabs().at(1).controller.Document()->Metadata().title == "Second");
}

TEST_CASE_METHOD(FileActions, "An encrypted first request pauses activation and resumes queued work once",
                 "[scenario][clear][A01-02][A01-04][A01-05]") {
  const auto locked = root.Child("locked.docx");
  const auto later = root.Child("later.xlsx");
  REQUIRE(OfficeDocument::CreateWord("Protected").Save(locked, {.password = "secret"}).Succeeded());
  REQUIRE(OfficeDocument::CreateWorkbook().Save(later).Succeeded());
  Open(locked);
  Drain();
  REQUIRE(actions.pending_unlock->has_value());
  CHECK(actions.session.Tabs().empty());
  Open(later);
  ui.Pump();
  REQUIRE(actions.open_queue->files.size() == 1);
  SECTION("Unlock") {
    actions.unlock_pw = TextEditingValue::FromText("secret");
    actions.Unlock();
    Drain();
    REQUIRE(actions.session.Tabs().size() == 2);
    CHECK(actions.session.Tabs().front().controller.IsPasswordProtected());
  }
  SECTION("Cancel") {
    actions.CancelUnlock();
    Drain();
    REQUIRE(actions.session.Tabs().size() == 1);
  }
  CHECK(actions.session.Tabs().back().controller.Format() == DocumentFormat::Xlsx);
  CHECK_FALSE(actions.WaitingForFile());
}

TEST_CASE_METHOD(FileActions, "Activation validates file kinds and MIME fallback before reading",
                 "[scenario][clear][A02-01][A02-02][A02-03][A02-04][C02-01]") {
  const auto word = root.Child("中文.docx");
  const auto sheet = root.Child("DATA.XLSX");
  const auto bare = root.Child("no-extension");
  const auto mixed = root.Child("mixed.docx");
  const auto unsupported = root.Child("text.txt");
  REQUIRE(OfficeDocument::CreateWord("Body").Save(word).Succeeded());
  REQUIRE(OfficeDocument::CreateWorkbook().Save(sheet).Succeeded());
  REQUIRE(OfficeDocument::CreatePresentation("Slides").Save(bare).Succeeded());
  REQUIRE(OfficeDocument::CreateWorkbook().Save(mixed).Succeeded());
  REQUIRE(unsupported.WriteString("plain text"));
  CHECK_FALSE(IsOfficeFile(huxerui::detail::MakeLocalFileReference(unsupported, true)));
  CHECK_FALSE(IsOfficeFile(huxerui::detail::MakeLocalFileReference(root, true)));
  for (auto file : {word, sheet}) {
    auto ref = huxerui::detail::MakeLocalFileReference(file, false);
    CHECK(IsOfficeFile(ref));
    actions.open_queue->Add(std::move(ref));
  }
  CHECK(ExtensionFromMimeType("  Application/Vnd.Openxmlformats-officedocument.Presentationml.Presentation ; charset=utf-8") == "pptx");
  auto ref = huxerui::detail::MakeLocalFileReference(bare, true,
      "application/vnd.openxmlformats-officedocument.presentationml.presentation");
  REQUIRE(IsOfficeFile(ref));
  actions.open_queue->Add(std::move(ref));
  Open(mixed);
  Drain();
  REQUIRE(actions.session.Tabs().size() == 4);
  CHECK(actions.session.Tabs().at(2).controller.Format() == DocumentFormat::Pptx);
  int requested = 0;
  actions.save_file = [&](File, SaveFileOptions opts) -> Task<SaveFileResult> {
    ++requested;
    CHECK(opts.suggested_name.ends_with(".xlsx"));
    co_return SaveFileResult{};
  };
  for (auto index : {1, 3}) {
    const auto tab = actions.session.Tabs().at(index);
    REQUIRE(tab.controller.Spreadsheet().EditCell(1, 1, "edit"));
    actions.Save(tab.id);
    Finish(tab);
    CHECK(tab.controller.IsDirty());
    const auto original = OfficeDocument::Open(*tab.LocalSource());
    REQUIRE(original.Succeeded());
    CHECK(original->Stats().cell_count == 0);
  }
  CHECK(requested == 2);
}

TEST_CASE_METHOD(FileActions, "Delimited text and Markdown import as editable documents without overwriting the source",
                 "[scenario][clear][A02-05][A02-06][A02-07]") {
  const auto csv = root.Child("export.csv");
  const auto tsv = root.Child("tab.tsv");
  const auto md = root.Child("note.v2.md");
  REQUIRE(csv.WriteString("code,formula\n0012,=2+2\n"));
  REQUIRE(tsv.WriteString("code\ttext\tother\n1\t\"hi\tthere\"\t\n"));
  REQUIRE(md.WriteString("# Plan\n\n- [ ] Item\n\n$x+1$\n"));
  Open(csv);
  Open(tsv);
  Open(md);
  Drain();
  REQUIRE(actions.session.Tabs().size() == 3);
  const auto& tabs = actions.session.Tabs();
  const auto& grid = tabs.at(0).controller.Document()->AsWorkbook()->sheets.at(0);
  REQUIRE(grid.CellAt(2, 1));
  CHECK(grid.CellAt(2, 1)->raw_value == "0012");
  CHECK(grid.CellAt(2, 2)->formula.empty());
  CHECK(grid.CellAt(2, 2)->raw_value == "=2+2");
  const auto& text = tabs.at(1).controller.Document()->AsWorkbook()->sheets.at(0);
  REQUIRE(text.CellAt(2, 2));
  CHECK(text.CellAt(2, 2)->raw_value == "hi\tthere");
  CHECK(text.CellAt(2, 3));
  CHECK(tabs.at(2).controller.Document()->Metadata().title == "note.v2");
  int picks = 0;
  actions.save_file = [&](File staged, SaveFileOptions opts) -> Task<SaveFileResult> {
    ++picks;
    auto copy = OfficeDocument::Open(staged);
    REQUIRE(copy.Succeeded());
    CHECK(opts.suggested_name.ends_with(copy->AsWord() ? ".docx" : ".xlsx"));
    if (picks == 1) {
      REQUIRE(copy->AsWorkbook());
      const auto* code = copy->AsWorkbook()->sheets.at(0).CellAt(2, 1);
      REQUIRE(code);
      CHECK(code->type == CellValueType::String);
      CHECK(code->raw_value == "0012");
    }
    co_return SaveFileResult{.saved = true};
  };
  for (auto tab : DocumentTabs(tabs)) {
    const auto old = tab.LocalSource();
    REQUIRE(old);
    const auto content = old->ReadString();
    REQUIRE(content.Succeeded());
    if (tab.controller.Document()->AsWord()) REQUIRE(tab.controller.Word().AddParagraph("new"));
    else REQUIRE(tab.controller.Spreadsheet().EditCell(3, 1, "new"));
    actions.Save(tab.id);
    Finish(tab);
    CHECK_FALSE(tab.controller.IsDirty());
    CHECK(old->ReadString().Value() == content.Value());
  }
  CHECK(picks == 3);
}

TEST_CASE_METHOD(FileActions, "Save As retains the returned destination across a tab switch and later direct save",
                 "[scenario][clear][A03-01][A03-05][A03-06][A04-01][A04-02][A04-03][A05-03][A05-04]") {
  const auto source = root.Child("A.docx");
  REQUIRE(OfficeDocument::CreateWord("Original").Save(source).Succeeded());
  const auto previous = New();
  Open(source);
  Drain();
  const auto a = actions.session.Tabs().back();
  const auto b = New(DocumentFormat::Xlsx);
  const auto target = root.Child(GENERATE("B (1).docx", "B"));
  int picked = 0;
  bool release = false;
  actions.save_file = [&](File file, SaveFileOptions opts) -> Task<SaveFileResult> {
    ++picked;
    CHECK(opts.suggested_name == "A.docx");
    while (!release) co_await Delay(1ms);
    REQUIRE(target.WriteBytes(file.ReadBytes().Value()));
    co_return SaveFileResult{true, huxerui::detail::MakeLocalFileReference(target, true)};
  };
  REQUIRE(a.controller.Word().AddParagraph("First edit"));
  actions.Save(a.id, true, CloseTarget::Window);
  Wait([&] { return picked == 1; });
  CHECK_FALSE(actions.session.RequestClose(previous.id));
  REQUIRE_FALSE(actions.session.Find(previous.id));
  actions.session.Activate(b.id);
  CHECK(actions.session.InterceptWindowClose());
  CHECK(actions.session.InterceptWindowClose());
  actions.Save(a.id);
  actions.Save(a.id, true);
  REQUIRE(a.controller.Word().AddParagraph("Second edit"));
  release = true;
  Finish(a);
  REQUIRE(actions.session.Find(a.id));
  CHECK(a.controller.DisplayName() == target.Name());
  CHECK(actions.session.Find(a.id)->LocalSource() == target);
  CHECK(a.controller.IsDirty());
  CHECK(actions.session.Tabs().at(actions.session.ActiveIndex()).id == b.id);
  CHECK_FALSE(b.controller.IsDirty());
  const auto checkpoint = OfficeDocument::Open(target);
  REQUIRE(checkpoint.Succeeded());
  CHECK(checkpoint->AsWord()->blocks.back().paragraph.PlainText() == "First edit");
  actions.Save(a.id);
  Finish(a);
  CHECK_FALSE(a.controller.IsDirty());
  CHECK(picked == 1);
  const auto final = OfficeDocument::Open(target);
  REQUIRE(final.Succeeded());
  CHECK(final->AsWord()->blocks.back().paragraph.PlainText() == "Second edit");
  const auto original = OfficeDocument::Open(source);
  REQUIRE(original.Succeeded());
  CHECK(original->AsWord()->blocks.size() == 1);
}

namespace io = huxerui::detail;

struct Provider final : io::FileReferenceBackend {
  Bytes data;
  bool denied = false;
  int writes = 0;

  std::function<void()> ReadBytes(io::FileReferenceBytesCompletion done) override {
    done(IoResult<Bytes>::Success(data));
    return {};
  }

  std::function<void()> ImportTo(File, bool, io::FileReferenceCompletion<std::uint64_t>) override {
    throw std::logic_error("Unexpected provider import");
  }

  std::function<void()> ReplaceWith(File file, io::FileReferenceBoolCompletion done) override {
    ++writes;
    auto bytes = file.ReadBytes();
    if (!denied && bytes.Succeeded()) data = std::move(bytes.Value());
    done(!denied && bytes.Succeeded());
    return {};
  }
};

TEST_CASE_METHOD(FileActions, "A non-local destination can reject a write and then accept the same retry",
                 "[scenario][clear][A03-02][A04-05][C04-02]") {
  auto provider = std::make_shared<Provider>();
  int picked = 0;
  actions.save_file = [&](File staged, SaveFileOptions) -> Task<SaveFileResult> {
    ++picked;
    provider->data = staged.ReadBytes().Value();
    co_return SaveFileResult{true, io::MakeFileReference({.name = "Remote.docx", .can_write = true}, provider)};
  };
  const auto tab = New();
  REQUIRE(tab.controller.Word().AddParagraph("First"));
  actions.Save(tab.id);
  Finish(tab);
  CHECK_FALSE(tab.controller.IsDirty());
  REQUIRE(actions.session.Find(tab.id)->source);
  CHECK_FALSE(actions.session.Find(tab.id)->LocalSource());
  CHECK(tab.controller.DisplayName() == "Remote.docx");
  REQUIRE(tab.controller.Word().AddParagraph("Next"));
  for (bool deny : {true, false}) {
    provider->denied = deny;
    actions.Save(tab.id);
    Finish(tab);
    CHECK(tab.controller.IsDirty() == deny);
    const auto opened = OfficeDocument::Open(provider->data);
    REQUIRE(opened.Succeeded());
    CHECK(opened->AsWord()->blocks.back().paragraph.PlainText() == (deny ? "First" : "Next"));
    CHECK(picked == 1);
  }
  CHECK(provider->writes == 2);
}

TEST_CASE_METHOD(FileActions, "A cancelled picker retains the source, while a completed export revokes the old target",
                 "[scenario][clear][A02-08][A03-03][A03-04][A03-07][A05-01]") {
  const auto file = root.Child("A.docx");
  const auto other = root.Child("Copy.docx");
  REQUIRE(OfficeDocument::CreateWord("Original").Save(file).Succeeded());
  int calls = 0;
  actions.pick_file = [&](FilePickerFilter) -> Task<std::optional<FileReference>> {
    if (++calls == 1) co_return std::nullopt;
    co_return io::MakeLocalFileReference(file, true);
  };
  actions.OpenPicker();
  Wait([&] { return calls == 1; });
  CHECK(actions.session.Tabs().empty());
  actions.OpenPicker();
  Wait([&] { return actions.session.Tabs().size() == 1; });
  const auto tab = actions.session.Tabs().front();
  const auto sibling = New();
  REQUIRE(tab.controller.Word().AddParagraph("Edited"));
  int picked = 0;
  const bool cancelled = GENERATE(false, true);
  const bool grant = GENERATE(false, true);
  actions.save_file = [&](File staged, SaveFileOptions) -> Task<SaveFileResult> {
    ++picked;
    if (cancelled || picked > 1) co_return SaveFileResult{};
    REQUIRE(staged.CopyTo(other));
    if (grant) co_return SaveFileResult{true, io::MakeLocalFileReference(other, false)};
    co_return SaveFileResult{.saved = true};
  };
  CHECK_FALSE(actions.session.RequestClose(tab.id));
  REQUIRE(actions.session.Closing().id == tab.id);
  actions.session.CancelClose();
  actions.Save(tab.id, true, cancelled ? CloseTarget::Tab : CloseTarget::None);
  Finish(tab);
  REQUIRE(actions.session.Find(tab.id));
  CHECK(tab.controller.IsDirty() == cancelled);
  if (!cancelled) REQUIRE(tab.controller.Word().AddParagraph("Again"));
  actions.Save(tab.id);
  Finish(tab);
  CHECK(picked == (cancelled ? 1 : 2));
  CHECK(actions.session.Tabs().at(actions.session.ActiveIndex()).id == sibling.id);
  const auto opened = OfficeDocument::Open(file);
  REQUIRE(opened.Succeeded());
  CHECK(opened->AsWord()->blocks.size() == (cancelled ? 2 : 1));
  if (!cancelled) {
    const auto exported = OfficeDocument::Open(other);
    REQUIRE(exported.Succeeded());
    CHECK(exported->AsWord()->blocks.size() == 2);
  }
}

TEST_CASE_METHOD(FileActions, "An imported contract, a CSV report and a presentation keep independent save histories",
                 "[scenario][clear][A11-01][A11-02][A11-03][A11-07]") {
  const auto original = root.Child("terms.docx");
  const auto csv = root.Child("table.csv");
  const auto deck = root.Child("slides.pptx");
  const auto contract = root.Child("new.docx");
  const auto report = root.Child("new.xlsx");
  REQUIRE(OfficeDocument::CreateWord("Old contract").Save(original).Succeeded());
  REQUIRE(csv.WriteString("Item,Sales\nA,2\nB,4\n"));
  REQUIRE(OfficeDocument::CreatePresentation("Start").Save(deck).Succeeded());
  Open(original);
  Open(csv);
  Open(deck);
  Drain();
  REQUIRE(actions.session.Tabs().size() == 3);
  const auto a = actions.session.Tabs().at(0);
  const auto b = actions.session.Tabs().at(1);
  const auto c = actions.session.Tabs().at(2);
  int dialogs = 0;
  actions.save_file = [&](File staged, SaveFileOptions opts) -> Task<SaveFileResult> {
    ++dialogs;
    const auto target = opts.suggested_name.ends_with(".docx") ? contract : report;
    REQUIRE(staged.CopyTo(target));
    co_return SaveFileResult{true, io::MakeLocalFileReference(target, true)};
  };

  actions.session.Activate(a.id);
  const auto word = a.controller.Word();
  word.SetSelection(0, 0, 3);
  REQUIRE(word.ReplaceSelection("New"));
  REQUIRE(word.AddComment("Legal", "Approved"));
  actions.Save(a.id, true);
  Finish(a);
  REQUIRE(word.AddParagraph("Signed"));
  actions.Save(a.id);
  Finish(a);

  actions.session.Activate(b.id);
  const auto sheet = b.controller.Spreadsheet();
  sheet.SelectRange({{1, 1}, {3, 2}});
  REQUIRE(sheet.InsertChartFromSelection(ChartKind::Bar));
  actions.Save(b.id);
  Finish(b);
  REQUIRE(sheet.EditCell(3, 2, "37"));
  actions.Save(b.id);
  Finish(b);

  actions.session.Activate(c.id);
  const auto slides = c.controller.Presentation();
  REQUIRE(slides.DuplicateActiveSlide());
  REQUIRE(slides.EditActiveSlideTitle("Final"));
  REQUIRE(slides.EditActiveSlideNotes("Reminder"));
  slides.SetPresenting(true);
  Open(report);
  Drain();
  REQUIRE(actions.session.Tabs().size() == 3);
  CHECK(actions.session.Tabs().at(actions.session.ActiveIndex()).id == b.id);
  actions.session.Activate(c.id);
  CHECK(slides.IsPresenting());
  slides.SetPresenting(false);
  actions.Save(c.id);
  Finish(c);
  CHECK(dialogs == 2);
  for (const auto& tab : actions.session.Tabs()) CHECK_FALSE(tab.controller.IsDirty());

  const auto signed_doc = OfficeDocument::Open(contract);
  REQUIRE(signed_doc.Succeeded());
  CHECK(signed_doc->AsWord()->blocks.front().paragraph.PlainText() == "New contract");
  CHECK(signed_doc->AsWord()->blocks.back().paragraph.PlainText() == "Signed");
  CHECK(signed_doc->AsWord()->comments.at(0).text == "Approved");
  const auto original_doc = OfficeDocument::Open(original);
  REQUIRE(original_doc.Succeeded());
  CHECK(original_doc->AsWord()->blocks.front().paragraph.PlainText() == "Old contract");
  const auto book = OfficeDocument::Open(report);
  REQUIRE(book.Succeeded());
  const auto& result = book->AsWorkbook()->sheets.at(0);
  CHECK(result.CellAt(3, 2)->numeric_value == 37);
  CHECK(result.charts.at(0).values.back() == 37);
  CHECK(csv.ReadString().Value() == "Item,Sales\nA,2\nB,4\n");
  const auto pages = OfficeDocument::Open(deck);
  REQUIRE(pages.Succeeded());
  REQUIRE(pages->AsPresentation()->slides.size() == 2);
  CHECK(pages->AsPresentation()->slides.back().title == "Final");
  CHECK(pages->AsPresentation()->slides.back().NotesText() == "Reminder");
}

TEST_CASE_METHOD(FileActions, "Losing the source directory leaves Save As available without redirecting a sibling",
                 "[scenario][clear][A11-08]") {
  const auto parent = root.Child("source");
  REQUIRE(parent.CreateDirectories());
  const auto source = parent.Child("report.docx");
  const auto sibling = root.Child("report.docx");
  const auto target = root.Child("recovered.docx");
  REQUIRE(OfficeDocument::CreateWord("Source").Save(source).Succeeded());
  REQUIRE(OfficeDocument::CreateWord("Sibling").Save(sibling).Succeeded());
  const auto original = sibling.ReadBytes();
  REQUIRE(original.Succeeded());
  Open(source);
  Open(sibling);
  Drain();
  REQUIRE(actions.session.Tabs().size() == 2);
  const auto tab = actions.session.Tabs().front();
  REQUIRE(tab.controller.Word().AddParagraph("Unsaved"));
  REQUIRE(parent.DeleteRecursively());
  REQUIRE(parent.WriteString("Occupied"));
  actions.Save(tab.id);
  Finish(tab);
  CHECK(tab.controller.IsDirty());
  CHECK(actions.session.Find(tab.id)->LocalSource() == source);
  actions.save_file = [&](File file, SaveFileOptions) -> Task<SaveFileResult> {
    REQUIRE(target.WriteBytes(file.ReadBytes().Value()));
    co_return SaveFileResult{true, io::MakeLocalFileReference(target, true)};
  };
  actions.Save(tab.id, true);
  Finish(tab);
  CHECK_FALSE(tab.controller.IsDirty());
  CHECK(actions.session.Find(tab.id)->LocalSource() == target);
  CHECK(actions.session.Tabs().back().LocalSource() == sibling);
  const auto unchanged = sibling.ReadBytes();
  REQUIRE(unchanged.Succeeded());
  CHECK((unchanged.Value() == original.Value()));
  const auto reopened = OfficeDocument::Open(target);
  REQUIRE(reopened.Succeeded());
  CHECK(reopened->AsWord()->blocks.back().paragraph.PlainText() == "Unsaved");
}

TEST_CASE_METHOD(FileActions, "A password-protected workbook supports unprotecting cells and exporting before direct save",
                 "[scenario][clear][A11-06]") {
  auto file = root.Child("locked.xlsx");
  OfficeController editor(OfficeDocument::CreateWorkbook("Locked"));
  REQUIRE(editor.Spreadsheet().EditCell(1, 1, "10"));
  REQUIRE(editor.Spreadsheet().ProtectActiveSheet("sheet"));
  editor.SetDocumentPassword("file");
  REQUIRE(editor.Save(file).Succeeded());
  Open(file);
  Drain();
  REQUIRE(actions.pending_unlock->has_value());
  actions.unlock_pw = TextEditingValue::FromText("file");
  actions.Unlock();
  Drain();
  REQUIRE(actions.session.Tabs().size() == 1);
  const auto tab = actions.session.Tabs().front();
  auto grid = tab.controller.Spreadsheet();
  CHECK_FALSE(grid.EditCell(1, 1, "25"));
  REQUIRE(grid.UnprotectActiveSheet("sheet"));
  REQUIRE(grid.EditCell(1, 1, "25"));
  REQUIRE(tab.controller.ExportPdfToBytes().Succeeded());
  CHECK(tab.controller.IsDirty());
  actions.Save(tab.id);
  Finish(tab);
  REQUIRE_FALSE(tab.controller.IsDirty());
  CHECK_FALSE(OfficeDocument::Open(file).Succeeded());
  const auto opened = OfficeDocument::Open(file, {.open = {.password = "file"}});
  REQUIRE(opened.Succeeded());
  CHECK(opened->AsWorkbook()->sheets.at(0).CellAt(1, 1)->numeric_value == 25);
}
#endif

TEST_CASE_METHOD(FileActions, "Concurrent Save As completions resolve by tab even when undo intervenes",
                 "[scenario][clear][A04-04][A04-07]") {
  const auto a = New();
  const auto b = New(DocumentFormat::Xlsx);
  REQUIRE(a.controller.Word().AddParagraph("New version"));
  REQUIRE(b.controller.Spreadsheet().EditCell(3, 1, "new"));
  bool release = false;
  int requests = 0;
  actions.save_file = [&](File file, SaveFileOptions opts) -> Task<SaveFileResult> {
    ++requests;
    if (opts.suggested_name.ends_with(".docx")) {
      while (!release) co_await Delay(1ms);
      const auto written = OfficeDocument::Open(file);
      REQUIRE(written.Succeeded());
      CHECK(written->AsWord()->blocks.back().paragraph.PlainText() == "New version");
    }
    co_return SaveFileResult{.saved = true};
  };
  actions.Save(a.id);
  Wait([&] { return requests == 1; });
  actions.Save(b.id);
  Wait([&] { return requests == 2 && !b.files->saving; });
  REQUIRE(a.files->saving);
  CHECK_FALSE(b.controller.IsDirty());
  REQUIRE(a.controller.Undo());
  CHECK_FALSE(a.controller.IsDirty());
  release = true;
  Finish(a);
  CHECK(a.controller.IsDirty());
  REQUIRE(a.controller.Redo());
  CHECK_FALSE(a.controller.IsDirty());
}

TEST_CASE_METHOD(FileActions, "Staging and picker errors release the save guard without closing a dirty tab",
                 "[scenario][clear][A04-06][A04-08][A05-08]") {
  const auto tab = New(DocumentFormat::Pptx);
  REQUIRE(tab.controller.Presentation().AddSlide("Unsaved"));
  REQUIRE(tab.controller.Presentation().EditActiveSlideNotes("Do not lose"));
  tab.controller.Presentation().SetPresenting(true);
  auto bad = root.Child("not-a-directory");
  REQUIRE(bad.WriteString("blocked"));
  int attempts = 0;
  actions.save_file = [&](File, SaveFileOptions) -> Task<SaveFileResult> {
    if (++attempts == 1) throw std::runtime_error("picker failure");
    co_return SaveFileResult{.saved = true};
  };
  actions.temporary_directory = bad;
  actions.Save(tab.id);
  Finish(tab);
  CHECK(tab.controller.IsDirty());
  CHECK(attempts == 0);
  actions.temporary_directory = root;
  actions.Save(tab.id, true, CloseTarget::Window);
  Finish(tab);
  CHECK(tab.controller.IsDirty());
  REQUIRE(actions.session.Find(tab.id));
  tab.controller.Presentation().SetPresenting(false);
  CHECK(tab.controller.Document()->AsPresentation()->slides.back().NotesText() == "Do not lose");
  CHECK(root.ListChildren()->size() == 1);
  actions.Save(tab.id);
  Finish(tab);
  CHECK_FALSE(tab.controller.IsDirty());
  CHECK(attempts == 2);
}

TEST_CASE_METHOD(FileActions, "An unavailable printer leaves the workbook and its save point alone",
                 "[scenario][clear][A09-03]") {
  const auto tab = New(DocumentFormat::Xlsx);
  actions.print_service.reset();
  REQUIRE(tab.controller.Spreadsheet().EditCell(1, 1, "Print me"));
  actions.Print(tab.controller);
  ui.Pump();
  REQUIRE(actions.status_toast->has_value());
  CHECK(actions.status_toast->value().label == app::strings::toast_print_unavailable);
  CHECK(tab.controller.IsDirty());
  REQUIRE(tab.controller.Undo());
  CHECK_FALSE(tab.controller.IsDirty());
}

TEST_CASE_METHOD(FileActions, "PDF export follows its initiating tab without moving its save point",
                 "[scenario][clear][A09-04][A09-05][A09-06][A09-08]") {
  auto ctrl = actions.session.NewController();
  ctrl.Load(OfficeDocument::CreateWord("PDF"), "中文.版本.1.docx");
  const auto source = actions.session.Add({ctrl});
  REQUIRE(ctrl.Word().AddParagraph("Dirty"));
  actions.save_file = {};
  actions.ExportPdf(ctrl);
  REQUIRE(actions.status_toast->has_value());
  CHECK(actions.status_toast->value().label == app::strings::toast_picker_unavailable);
  int calls = 0;
  actions.save_file = [&](File file, SaveFileOptions opts) -> Task<SaveFileResult> {
    ++calls;
    CHECK(opts.suggested_name == "中文.版本.1.pdf");
    const auto bytes = file.ReadBytes();
    REQUIRE(bytes.Succeeded());
    CHECK(std::string_view(reinterpret_cast<const char*>(bytes->data()), bytes->size()).starts_with("%PDF"));
    if (calls == 1) co_return SaveFileResult{};
    if (calls == 2) throw std::runtime_error("provider");
    co_return SaveFileResult{.saved = true};
  };
  auto sibling = New(DocumentFormat::Xlsx);
  for (auto label : {app::strings::toast_save_incomplete, app::strings::toast_export_failed, app::strings::toast_saved}) {
    actions.status_toast = std::optional<StatusToast>{};
    actions.session.Activate(source);
    actions.ExportPdf(ctrl);
    actions.session.Activate(sibling.id);
    Wait([&] { return actions.status_toast->has_value() && actions.status_toast->value().label == label; });
    CHECK(ctrl.DisplayName() == "中文.版本.1.docx");
    CHECK(ctrl.IsDirty());
    CHECK_FALSE(sibling.controller.IsDirty());
    CHECK(root.ListChildren()->empty());
  }
  CHECK(calls == 3);
}

TEST_CASE_METHOD(FileActions, "Recovery coalesces edits and restores only unsaved tabs after restart",
                 "[scenario][clear][A06-01][A06-02][A06-03][A08-07][A11-04]") {
  const auto first = New();
  const auto second = New(DocumentFormat::Xlsx);
  const auto third = New(DocumentFormat::Pptx);
  for (auto text : {"old", "revised", "latest"}) {
    REQUIRE(first.controller.Word().EditParagraphText(0, text));
    actions.ScheduleDraft(first);
    ui.Pump(400ms);
  }
  CHECK_FALSE(first.files->draft);
  internal::ControllerAccess::UpdateCellEdit(second.controller, TextEditingValue::FromText("312"));
  actions.ScheduleDraft(second);
  REQUIRE(third.controller.Presentation().EditActiveSlideNotes("speaker"));
  actions.ScheduleDraft(third);
  ui.Pump();
  ui.Pump(2100ms);
  auto scan = [&] { return FindDrafts(actions.recovery_directory, std::nullopt); };
  Wait([&] { return scan().size() == 3; });
  REQUIRE(first.files->draft);
  REQUIRE(second.files->draft);
  REQUIRE(third.files->draft);
  const auto check = OfficeDocument::Open(*second.files->draft);
  REQUIRE(check.Succeeded());
  const auto* cell = check->AsWorkbook()->sheets.at(0).CellAt(1, 1);
  REQUIRE(cell);
  CHECK(cell->numeric_value == 312);
  const auto slides = OfficeDocument::Open(*third.files->draft);
  REQUIRE(slides.Succeeded());
  CHECK(slides->AsPresentation()->slides.front().NotesText() == "speaker");
  REQUIRE(second.controller.Save(root.Child("saved.xlsx")).Succeeded());
  actions.ScheduleDraft(second);
  CHECK_FALSE(second.files->draft);
  REQUIRE(third.controller.Undo());
  actions.ScheduleDraft(third);
  ui.Pump(2200ms);
  auto available = scan();
  REQUIRE(available.size() == 1);
  CHECK(available.front().file == *first.files->draft);
  actions.recovery_drafts = available;
  third.controller.SetThemeMode(OfficeThemeMode::Dark);
  actions.Restore(available.front());
  Wait([&] { return !actions.WaitingForFile(); });
  REQUIRE(actions.session.Tabs().size() == 4);
  const auto recovered = actions.session.Tabs().back();
  CHECK(recovered.controller.Document()->AsWord()->blocks.front().paragraph.PlainText() == "latest");
  CHECK(recovered.controller.ThemeMode() == OfficeThemeMode::Dark);
  CHECK(recovered.controller.IsDirty());
  CHECK_FALSE(recovered.source);
  CHECK(actions.recovery_drafts->empty());
  CHECK_FALSE(actions.session.RequestClose(recovered.id));
  CHECK_FALSE(actions.session.DiscardChanges());
  CHECK(scan().empty());
}

TEST_CASE_METHOD(FileActions, "An abandoned tab cannot recreate a deleted draft after the timer fires",
                 "[scenario][clear][A06-04][A05-06]") {
  auto first = New();
  New();
  REQUIRE(first.controller.Word().AddParagraph("transient"));
  actions.ScheduleDraft(first);
  ui.Pump();
  REQUIRE(first.controller.Undo());
  actions.ScheduleDraft(first);
  ui.Pump(2200ms);
  CHECK_FALSE(first.files->draft);
  REQUIRE(first.controller.Word().AddParagraph("discard me"));
  actions.ScheduleDraft(first);
  ui.Pump();
  ui.Pump(2100ms);
  CHECK_FALSE(actions.session.RequestClose(first.id));
  REQUIRE(actions.session.Closing().id == first.id);
  CHECK_FALSE(actions.session.DiscardChanges());
  CHECK_FALSE(actions.session.Find(first.id));
  ui.Pump(2200ms);
  CHECK(FindDrafts(actions.recovery_directory, std::nullopt).empty());
  const auto last = actions.session.Tabs().front();
  REQUIRE(last.controller.Word().AddParagraph("dirty"));
  CHECK(actions.session.InterceptWindowClose());
  CHECK(actions.session.DiscardChanges());
  CHECK_FALSE(actions.session.InterceptWindowClose());
  CHECK(actions.session.InterceptWindowClose());
}

TEST_CASE_METHOD(FileActions, "A failed draft can be retried and same-name drafts are dismissed by path",
                 "[scenario][clear][A06-05][A06-07][A06-08]") {
  auto bad = root.Child("blocked");
  REQUIRE(bad.WriteString("not a directory"));
  actions.recovery_directory = bad;
  auto a = New();
  REQUIRE(a.controller.Word().AddParagraph("first"));
  actions.ScheduleDraft(a);
  ui.Pump();
  ui.Pump(2100ms);
  Wait([&] { return actions.status_toast->has_value(); });
  CHECK(actions.status_toast->value().label == app::strings::toast_recovery_failed);
  CHECK_FALSE(a.files->draft);
  actions.recovery_directory = root.Child("drafts");
  auto b = New();
  REQUIRE(a.controller.Word().AddParagraph("second"));
  REQUIRE(b.controller.Word().AddParagraph("another"));
  actions.ScheduleDraft(a);
  actions.ScheduleDraft(b);
  ui.Pump();
  ui.Pump(2100ms);
  Wait([&] { return FindDrafts(actions.recovery_directory, std::nullopt).size() == 2; });
  const auto legacy = root.Child("clear_office_recovery.docx");
  REQUIRE(a.controller.SaveRecoveryDraft(legacy).Succeeded());
  const auto all = FindDrafts(actions.recovery_directory, root);
  REQUIRE(all.size() == 3);
  CHECK(all[0].name == all[1].name);
  CHECK(all[0].file != all[1].file);
  actions.recovery_drafts = all;
  actions.Dismiss(all[1]);
  CHECK_FALSE(all[1].file.Exists());
  CHECK(all[0].file.Exists());
  CHECK(legacy.Exists());
  CHECK(actions.recovery_drafts->size() == 2);
  const auto busy = root.Child("busy.docx");
  REQUIRE(busy.CreateDirectories());
  REQUIRE(busy.Child("held").WriteString("held"));
  const RecoveryDraft invalid{busy, busy.Name()};
  actions.recovery_drafts = RecoveryQueue{invalid};
  actions.Dismiss(invalid);
  CHECK(actions.recovery_drafts->size() == 1);
  REQUIRE(actions.status_toast->has_value());
  CHECK(actions.status_toast->value().label == app::strings::toast_discard_failed);
  REQUIRE(busy.Child("held").Delete());
  REQUIRE(busy.Delete());
  REQUIRE(a.controller.SaveRecoveryDraft(busy).Succeeded());
  actions.Dismiss(invalid);
  CHECK(actions.recovery_drafts->empty());
}

TEST_CASE_METHOD(FileActions, "Window close saves, discards or cancels one named document at a time",
                 "[scenario][clear][A05-02][A05-05][A05-07]") {
  const auto word = New();
  CHECK(actions.session.RequestClose(word.id));
  auto book = New(DocumentFormat::Xlsx);
  auto deck = New(DocumentFormat::Pptx);
  REQUIRE(word.controller.Word().AddParagraph("keep"));
  REQUIRE(book.controller.Spreadsheet().EditCell(1, 1, "discard"));
  REQUIRE(deck.controller.Presentation().AddSlide("save"));
  REQUIRE(actions.session.InterceptWindowClose());
  REQUIRE(actions.session.Closing().id == deck.id);
  actions.session.CancelClose();
  actions.save_file = [](File, SaveFileOptions) -> Task<SaveFileResult> { co_return SaveFileResult{.saved = true}; };
  actions.Save(deck.id);
  Finish(deck);
  CHECK_FALSE(deck.controller.IsDirty());
  actions.session.Activate(book.id);
  REQUIRE(actions.session.InterceptWindowClose());
  CHECK(actions.session.Closing().id == book.id);
  CHECK(actions.session.DiscardChanges());
  REQUIRE_FALSE(actions.session.Find(book.id));
  for (int i = 0; i < 2; ++i) {
    REQUIRE(actions.session.InterceptWindowClose());
    CHECK(actions.session.Closing().id == word.id);
    actions.session.CancelClose();
  }
  CHECK(word.controller.IsDirty());
  CHECK(actions.session.Tabs().size() == 2);
}

TEST_CASE_METHOD(FileActions, "Recovery retains password protection through Save As and removes the draft only after success",
                 "[scenario][clear][A06-06][C04-03]") {
  const auto file = root.Child("draft.docx");
  const auto copy = root.Child("copy.docx");
  REQUIRE(OfficeDocument::CreateWord("Protected").Save(file, {.password = "correct"}).Succeeded());
  RecoveryDraft draft{file, "restored.docx"};
  actions.recovery_drafts = RecoveryQueue{draft};
  actions.Restore(draft);
  Wait([&] { return !actions.opening; });
  REQUIRE(actions.pending_unlock->has_value());
  actions.unlock_pw = TextEditingValue::FromText("correct");
  actions.Unlock();
  Wait([&] { return !actions.opening; });
  REQUIRE(actions.session.Tabs().size() == 1);
  const auto tab = actions.session.Tabs().front();
  REQUIRE(tab.controller.IsDirty());
  int attempts = 0;
  actions.save_file = [&](File source, SaveFileOptions) -> Task<SaveFileResult> {
    if (++attempts == 1) co_return SaveFileResult{};
    co_return SaveFileResult{.saved = source.CopyTo(copy)};
  };
  actions.Save(tab.id);
  Finish(tab);
  CHECK(file.Exists());
  CHECK(tab.controller.IsDirty());
  actions.Save(tab.id);
  Finish(tab);
  CHECK_FALSE(file.Exists());
  CHECK_FALSE(tab.controller.IsDirty());
  CHECK_FALSE(OfficeDocument::Open(copy).Succeeded());
  CHECK(OfficeDocument::Open(copy, {.open = {.password = "correct"}}).Succeeded());
  tab.controller.SetDocumentPassword("changed");
  REQUIRE(tab.controller.Save(copy).Succeeded());
  CHECK_FALSE(OfficeDocument::Open(copy, {.open = {.password = "correct"}}).Succeeded());
  CHECK(OfficeDocument::Open(copy, {.open = {.password = "changed"}}).Succeeded());
  tab.controller.SetDocumentPassword({});
  REQUIRE(tab.controller.Save(copy).Succeeded());
  CHECK(OfficeDocument::Open(copy).Succeeded());
}

TEST_CASE_METHOD(FileActions, "Synchronous and asynchronous materialization respect the same per-read limits",
                 "[scenario][clear][C03-07]") {
  OfficeController editor(OfficeDocument::CreateWorkbook("Limits"));
  REQUIRE(editor.Spreadsheet().EditCell(1, 1, "first"));
  REQUIRE(editor.Spreadsheet().EditCell(2, 1, "second"));
  const auto input = root.Child("data.xlsx");
  REQUIRE(editor.Save(input).Succeeded());
  auto package = OfficePackage::Open(input);
  REQUIRE(package.Succeeded());
  for (std::size_t limit : {1, 2, 0, 2}) {
    const ParseOptions options{.max_cells = limit};
    const auto expected = package->ReadDocument(options);
    REQUIRE(expected.Succeeded());
    std::optional<OfficeResult<OfficeDocument>> result;
    actions.tasks.Launch([&, options]() -> Task<void> {
      result = co_await package->ReadDocumentAsync(options);
    });
    Wait([&] { return result.has_value(); });
    REQUIRE(result->Succeeded());
    CHECK(result.value()->Stats() == expected->Stats());
    CHECK(result.value()->AsWorkbook()->sheets.front().rows == expected->AsWorkbook()->sheets.front().rows);
    CHECK(result.value()->SaveToBytes().Succeeded() == (limit == 2));
  }
}

} // namespace
