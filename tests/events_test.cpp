#include "ui_test_support.h"
#include "controller/controller_access.h"
#include "editor/cell_text_editor.h"
#include "editor/slide_text_editor.h"
#include "core/document_save.h"
#include "core/temporary_file.h"

#include <filesystem>
#include <thread>

using namespace huxerui;
using namespace huxerui::office;
using namespace huxerui::testing;

namespace {

using office_test::OfficeResources;

TEST_CASE("File reference saves retain grants and stage only provider writes", "[save][reference]") {
  struct Reference {
    FileType type = FileType::File;
    bool writable = true;
    std::optional<File> local;
    std::optional<File>& staged;
    bool accept = true;

    FileType Type() const { return type; }

    bool CanWrite() const { return writable; }

    std::optional<File> AsFile() const { return local; }

    Task<bool> ReplaceWithAsync(File source) const {
      staged = source;
      auto result = co_await OfficeDocument::OpenAsync(source);
      co_return accept && result.Succeeded() && result->Format() == DocumentFormat::Docx;
    }
  };

  static TaskScope tasks;
  Application app([]() -> View {
    tasks = UseTaskScope();
    return Text("Save");
  });
  UiTest ui(app, {.viewport = {300, 200}});
  ui.Pump();

  const auto root = std::filesystem::temp_directory_path() / internal::UniqueFileId();
  const File directory(root.u8string());
  REQUIRE(directory.CreateDirectory());
  const auto document = OfficeDocument::CreateWord("Reference");
  std::optional<File> staged;
  Reference reference{.staged = staged};
  auto save = [&] {
    std::optional<OfficeResult<void>> result;
    tasks.Launch([&]() -> Task<void> {
      result = co_await internal::SaveReferenceAsync(document, reference, {}, [&] { return directory; });
    });
    ui.PumpUntil([&] {
      if (!result) std::this_thread::sleep_for(std::chrono::milliseconds(1));
      return result.has_value();
    }, {.timeout = std::chrono::seconds(10), .step = std::chrono::milliseconds(2)});
    return std::move(*result);
  };

  reference.local = directory.Child("local.docx");
  REQUIRE(reference.local->WriteString("original"));
  reference.writable = false;
  CHECK_FALSE(save().Succeeded());
  CHECK(reference.local->ReadString().Value() == "original");
  reference.writable = true;
  REQUIRE(save().Succeeded());
  CHECK(OfficeDocument::Open(*reference.local).Succeeded());
  CHECK(reference.local->Delete());
  reference.local = directory;
  CHECK_FALSE(save().Succeeded());
  CHECK_FALSE(staged);

  reference.local.reset();
  reference.type = FileType::Directory;
  CHECK_FALSE(save().Succeeded());
  reference.type = FileType::File;
  reference.writable = false;
  CHECK_FALSE(save().Succeeded());
  CHECK_FALSE(staged);
  reference.writable = true;
  REQUIRE(save().Succeeded());
  REQUIRE(staged);
  CHECK_FALSE(staged->Exists());
  staged.reset();
  reference.accept = false;
  const auto failed = save();
  REQUIRE_FALSE(failed.Succeeded());
  CHECK(failed.Error().code == OfficeErrorCode::IoError);
  REQUIRE(staged);
  CHECK_FALSE(staged->Exists());
  CHECK(std::filesystem::remove(root));
}

OfficeController session;
std::vector<std::string> events;

View Workspace() {
  return OfficeView(session)
      .On<OfficeEvents::LinkActivated>([](std::string_view url) { events.emplace_back(url); })
      .On<OfficeEvents::SheetChanged>([](std::size_t index) { events.push_back("sheet " + std::to_string(index)); })
      .On<OfficeEvents::SlideChanged>([](std::size_t index) { events.push_back("slide " + std::to_string(index)); })
      .On<OfficeEvents::CellSelected>([](const CellSelection& range) { events.push_back(range.Address()); })
      .On<OfficeEvents::CellEdited>([](std::uint32_t row, std::uint32_t col, std::string_view input) {
        events.push_back(CellAddress::Format(row, col) + " " + std::string(input));
      })
      .On<OfficeEvents::DocumentChanged>([] { events.emplace_back("edited"); });
}

View Outline() {
  return WordOutlineView(session).On<OfficeEvents::OutlineSelected>([](std::size_t block) {
    events.push_back("heading " + std::to_string(block));
  });
}

View Grid() {
  return SpreadsheetGridView(session).On<OfficeEvents::LinkActivated>([](std::string_view url) {
    events.emplace_back(url);
  });
}

View CustomGrid() {
  return SpreadsheetGridView(session, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F});
}

View WordPages() {
  return WordCanvasView(session, {.page_width = 420.0F});
}

OfficeController editor;

View SlideEditor() {
  editor = UseOfficeController();
  if (!editor.Document()) editor.Load(OfficeDocument::CreatePresentation());
  return OfficeView(editor);
}

void TestSlideStageFit() {
  Application app(SlideEditor);
  constexpr float thumbnails = 198;
  constexpr float notes = 72;
  UiTest ui(app, {.viewport = {1600 + thumbnails, 800 + notes}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto stage = ui.Find(UiSelector::Key("office.slide.stage"));
  auto bounds = stage.One().bounds;
  EXPECT(office_test::Near(bounds.height, 744));
  EXPECT(office_test::Near(bounds.width, 744 * 16.0 / 9.0));
  EXPECT(office_test::Near(bounds.x + bounds.width * 0.5, thumbnails + 800));
  EXPECT(office_test::Near(bounds.y, 28));
  editor.Presentation().SetShowSpeakerNotes(false);
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.height, 744 + notes));
  ui.SetWindowMetrics({.viewport = {560 + thumbnails, 640}});
  ui.Pump();
  bounds = stage.One().bounds;
  EXPECT(office_test::Near(bounds.width, 504));
  EXPECT(office_test::Near(bounds.height, 283.5));
  EXPECT(office_test::Near(bounds.y + bounds.height * 0.5, 320));
  editor.SetZoom(1.5F);
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.width, 756));
  const Point consumed = ui.SendScroll({.position = {300, 320}, .delta_x = 120});
  EXPECT(std::fabs(consumed.x) > 0.0F);
  editor.ResetZoom();
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.x, thumbnails + 28));

  auto deck = OfficeDocument::CreatePresentation();
  deck.AsPresentation()->slide_height_pt = 720;
  editor.Load(std::move(deck));
  ui.Pump();
  EXPECT(office_test::Near(stage.One().bounds.height, 378));
}

View RulerEditor() {
  editor = UseOfficeController();
  if (!editor.Document()) {
    auto doc = OfficeDocument::CreateWord();
    auto& sec = doc.AsWord()->sections.front();
    sec.margin_right_pt = 66;
    sec.margin_bottom_pt = 48;
    editor.Load(std::move(doc));
  }
  return Column{WordCanvasView(editor, {.page_width = 420})}
      .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch), Padding(EdgeInsets::Symmetric(32, 48)));
}

TEST_CASE("Saving with a focused Word editor keeps cross-tab revisions increasing", "[save][tabs]") {
  using internal::ControllerAccess;
  Application app(RulerEditor);
  UiTest ui(app, {.viewport = {724, 896}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto other = editor.CreateSession();
  other.Load(OfficeDocument::CreateWorkbook());
  ui.Pump();
  ui.TapAt({252, 150});
  REQUIRE(editor.Word().AddParagraph("edit").has_value());
  ui.Pump();

  const auto doc_rev = ControllerAccess::DocRevision(editor);
  const auto ui_rev = ControllerAccess::UiRevision(editor);
  REQUIRE(ControllerAccess::FinishSave(editor, ControllerAccess::BeginSave(editor)));
  editor.RecordRecentDocument("saved.docx", "saved.docx", DocumentFormat::Docx);
  other.RecordRecentDocument("saved.docx", "saved.docx", DocumentFormat::Docx);
  CHECK(ControllerAccess::DocRevision(editor) > doc_rev);
  CHECK(ControllerAccess::UiRevision(editor) > ui_rev);
  ui.Pump();
  CHECK_FALSE(editor.IsDirty());
}

TEST_CASE("Async save preserves the exact Word snapshot while typing continues", "[ui][save][savepoint]") {
  static TaskScope tasks;
  Application app([]() -> View {
    tasks = UseTaskScope();
    editor = UseOfficeController();
    if (!editor.Document()) editor.Load(OfficeDocument::CreateWord("A"));
    return WordCanvasView(editor, {.page_width = 520});
  });
  UiTest ui(app, {.viewport = {820, 540}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({248, 172}, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  editor.Word().SetSelection(0, 1, 1);
  REQUIRE(editor.Word().ReplaceSelection("x"));
  internal::TemporaryFile file(File(std::filesystem::temp_directory_path().u8string()), "docx");
  std::optional<OfficeResult<void>> result;
  bool edited_during_save = false;
  tasks.Launch([&]() -> Task<void> {
    tasks.Post([&] {
      edited_during_save = !result && editor.Word().ReplaceSelection("y");
    });
    result = co_await editor.SaveAsync(file.file);
  });
  ui.PumpUntil([&] {
    if (!result) std::this_thread::sleep_for(std::chrono::milliseconds(1));
    return result.has_value();
  }, {.timeout = std::chrono::seconds(10), .step = std::chrono::milliseconds(2)});
  REQUIRE(result);
  REQUIRE(result->Succeeded());
  REQUIRE(edited_during_save);
  const auto reopened = OfficeDocument::Open(file.file);
  REQUIRE(reopened.Succeeded());
  CHECK(reopened->AsWord()->blocks.front().paragraph.PlainText() == "Ax");
  CHECK(editor.Document()->AsWord()->blocks.front().paragraph.PlainText() == "Axy");
  REQUIRE(editor.IsDirty());
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(editor.Document()->AsWord()->blocks.front().paragraph.PlainText() == "Ax");
  CHECK_FALSE(editor.IsDirty());
  ui.PressKey(Key::Y, {.control = true});
  ui.Pump();
  CHECK(editor.Document()->AsWord()->blocks.front().paragraph.PlainText() == "Axy");
  CHECK(editor.IsDirty());
}

TEST_CASE("Reading a hyperlink label leaves the copied Word runs intact", "[word][clipboard]") {
  auto doc = OfficeDocument::CreateWord("AB");
  doc.AsWord()->blocks[0].paragraph.runs = {OfficeRun{.text = "A", .bold = true}, OfficeRun{.text = "B"}};
  OfficeController editor(std::move(doc));
  editor.Word().SetSelection(0, 0, 1);
  REQUIRE(editor.CopySelectionText() == "A");
  editor.Word().SetSelection(0, 1, 2);
  CHECK(internal::ControllerAccess::ReadWordSelectionText(editor) == "B");
  editor.Word().SetSelection(0, 2, 2);
  REQUIRE(editor.PasteRichAtSelection("A"));
  const auto& p = editor.Document()->AsWord()->blocks[0].paragraph;
  CHECK(p.PlainText() == "ABA");
  CHECK(p.runs.back().bold);
}

TEST_CASE("Word selection tools preserve focus and let the first wheel event scroll", "[ui][word][scroll]") {
  auto doc = OfficeDocument::CreateWord();
  for (int i = 0; i < 150; ++i) {
    doc.AsWord()->blocks.push_back(DocumentBlock{
        .kind = BlockKind::Paragraph,
        .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "A line of text long enough for a mouse selection."}}}});
  }
  session.Load(std::move(doc));
  session.ResetZoom();
  Application app([]() -> View { return WordCanvasView(session, {.page_width = 520}); });
  UiTest ui(app, {.viewport = {820, 540}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.Drag({248, 172}, {462, 223}, {.segments = 4, .pointer = {.device_kind = PointerDeviceKind::Mouse}});
  ui.Pump(std::chrono::milliseconds(250));
  const auto selected = session.CopySelectionText();
  REQUIRE_FALSE(selected.empty());
  const auto bold = ui.Find(UiSelector::Text("B"));
  REQUIRE(bold.Exists());
  bold.Tap();
  REQUIRE(ui.ActiveTextInput());
  CHECK(session.CopySelectionText() == selected);
  REQUIRE(bold.Exists());

  const auto delta = ui.SendScroll({.position = {532, 390}, .delta_y = 980});
  ui.Pump();
  ui.PumpAndSettle();
  CHECK(delta.y > 0);
  CHECK(session.Word().ActivePage() > 1);
  CHECK_FALSE(bold.Exists());
  CHECK(session.CopySelectionText() == selected);
  CHECK(ui.ActiveTextInput().has_value());
}

void TestWordRuler() {
  Application app(RulerEditor);
  UiTest ui(app, {.viewport = {724, 896}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  auto pointer = [&](PointerEventType type, float x, float y, std::int64_t id = 1) {
    const bool down = type == PointerEventType::Down;
    const bool up = type == PointerEventType::Up;
    ui.SendPointer({.type = type, .pointer_id = id, .position = {x + 32, y + 48},
                    .changed_button = down || up ? PointerButton::Primary : PointerButton::None,
                    .pressed_buttons = down || type == PointerEventType::Move ? PointerButton::Primary : PointerButton::None});
    ui.Pump();
  };
  auto undo = [&] {
    EXPECT(editor.Undo());
    ui.Pump();
    EXPECT(!editor.CanUndo());
  };
  auto paragraph = [] { return editor.Document()->AsWord()->blocks.front().paragraph; };
  auto section = [] { return editor.Document()->AsWord()->sections.front(); };

  constexpr float unit = 420.0F / 595.3F;
  constexpr float left = 131 + 90 * unit;
  constexpr float right = 551 - 66 * unit;
  ui.TapAt({32 + 320, 48 + 12});
  ui.TapAt({32 + 10, 48 + 200});
  ui.TapAt({32 + left + 2, 48 + 5});
  EXPECT(!editor.IsDirty());
  pointer(PointerEventType::Down, left, 5);
  pointer(PointerEventType::Move, left + 21, 5);
  pointer(PointerEventType::Cancel, left + 21, 5);
  EXPECT(!editor.CanUndo());

  pointer(PointerEventType::Down, left + 2, 5);
  pointer(PointerEventType::Down, right, 18, 2);
  pointer(PointerEventType::Up, right - 25, 18, 2);
  pointer(PointerEventType::Move, left + 2 + 12 * unit, 5);
  pointer(PointerEventType::Move, left + 2 + 18 * unit, 70);
  EXPECT(!editor.CanUndo());
  pointer(PointerEventType::Up, left + 2 + 24 * unit, 70);
  EXPECT(paragraph().first_line_indent_pt == 24);
  EXPECT(paragraph().indent_left_pt == 0);
  undo();

  auto drag = [&](float x, float y, float dx, float dy) {
    pointer(PointerEventType::Down, x, y);
    pointer(PointerEventType::Move, x + dx * unit, y + dy * unit);
    pointer(PointerEventType::Up, x + dx * unit, y + dy * unit);
  };
  drag(left, 5, -48, 0);
  EXPECT(!editor.CanUndo());
  drag(left, 18, 30, 0);
  EXPECT(paragraph().indent_left_pt == 30 && paragraph().first_line_indent_pt == 0);
  drag(left + 30 * unit, 5, -48, 0);
  EXPECT(paragraph().first_line_indent_pt == -30);
  EXPECT(editor.Undo());
  ui.Pump();
  EXPECT(paragraph().indent_left_pt == 30 && paragraph().first_line_indent_pt == 0);
  undo();
  drag(left, 11, 16, 0);
  EXPECT(section().margin_left_pt == 106 && section().margin_right_pt == 66);
  undo();
  drag(right, 11, -18, 0);
  EXPECT(paragraph().indent_right_pt == 18 && section().margin_right_pt == 66);
  undo();
  drag(right, 18, -12, 0);
  EXPECT(section().margin_right_pt == 78 && section().margin_left_pt == 90);
  undo();
  drag(10, 44 + 72 * unit, 30, 20);
  EXPECT(section().margin_top_pt == 92 && section().margin_bottom_pt == 48 && section().margin_right_pt == 66);
  undo();
  drag(10, 44 + (841.9F - 48) * unit, 0, -12);
  EXPECT(section().margin_bottom_pt == 60 && section().margin_top_pt == 72);
  undo();

  const Point tab{32 + left + 60 * unit, 48 + 16};
  ui.SendPointer({.type = PointerEventType::Down, .pointer_id = 1, .position = tab,
                  .changed_button = PointerButton::Secondary, .pressed_buttons = PointerButton::Secondary,
                  .modifiers = {.shift = true}});
  ui.SendPointer({.type = PointerEventType::Up, .pointer_id = 1, .position = tab, .changed_button = PointerButton::Secondary});
  ui.Pump();
  const auto stops = paragraph().tab_stops;
  EXPECT(stops.size() == 1 && stops.front().position_pt == 60 && stops.front().align == TabAlign::Right);
  undo();

  editor.Word().SetPageView(WordPageViewMode::FitWidth);
  ui.Pump();
  const float scale = (638.0F - 52.0F) / 420.0F;
  drag(22 + 26 + 90 * scale * unit, 5, 24 * scale, 0);
  EXPECT(paragraph().first_line_indent_pt == 24);
  undo();
  const auto scrolled = ui.SendScroll({.position = {350, 250}, .delta_y = 40});
  ui.Pump();
  EXPECT(office_test::Near(scrolled.y, 40));
  drag(10, 44 + 72 * scale * unit - 40, 0, 16 * scale);
  EXPECT(section().margin_top_pt == 88);
  undo();

  auto doc = OfficeDocument::CreateWord();
  auto& word = *doc.AsWord();
  word.sections.push_back(PageSetup{.margin_left_pt = 60});
  word.blocks.push_back(DocumentBlock{.kind = BlockKind::SectionBreak, .section_index = 1});
  word.blocks.push_back(DocumentBlock{.paragraph = OfficeParagraph{.runs = {{.text = "Second"}}}});
  editor.Load(std::move(doc));
  editor.Word().SetPageView(WordPageViewMode::DualPage);
  editor.Word().SetSelection(2, 1, 1);
  ui.SetWindowMetrics({.viewport = {1100, 896}});
  ui.Pump();
  EXPECT(editor.Word().ActivePage() == 2);
  const float second_page_x = 22 + (1100 - 64 - 22 + 22) * 0.5F;
  drag(second_page_x + 60 * unit, 11, 20, 0);
  EXPECT(section().margin_left_pt == 90 && editor.Document()->AsWord()->sections.back().margin_left_pt == 80);
  undo();
}

void TestWordUndoCaret() {
  auto doc = OfficeDocument::CreateWord();
  auto& paragraph = doc.AsWord()->blocks.front().paragraph;
  paragraph.heading_level = 0;
  paragraph.runs = {{.text = "abcd"}};
  session.Load(std::move(doc));
  session.ResetZoom();
  session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  Application app(WordPages);
  UiTest ui(app, {.viewport = {660, 800}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({252, 150});
  auto input = ui.ActiveTextInput();
  EXPECT(input.has_value());
  if (!input) return;
  auto send = [&](TextInputCommand command) {
    const auto result = ui.SendTextInput({input->session_id, {std::move(command)}});
    EXPECT(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  auto check = [&](std::string_view text, TextOffset offset) {
    EXPECT(session.Document()->AsWord()->blocks.front().paragraph.PlainText() == text);
    auto state = ui.ActiveTextInput();
    EXPECT(state && state->selection.anchor == offset && state->selection.active == offset);
    EXPECT(session.Word().Selection().focus_utf16 == static_cast<std::size_t>(offset));
  };
  send({.kind = TextInputCommandKind::SetSelection, .selection_after = TextSelection{2, 2}});
  send({.kind = TextInputCommandKind::CommitText, .text = "\U0001F600"});
  check("ab\U0001F600cd", 4);
  ui.PressKey(Key::Z, {.control = true});
  check("abcd", 2);
  ui.PressKey(Key::Y, {.control = true});
  check("ab\U0001F600cd", 4);
  ui.PressKey(Key::Z, {.control = true});
  send({.kind = TextInputCommandKind::CommitText, .text = "!"});
  check("ab!cd", 3);
  EXPECT(!session.CanRedo());

  ui.PressKey(Key::Backspace);
  check("abcd", 2);
  ui.PressKey(Key::Z, {.control = true});
  check("ab!cd", 3);
  send({.kind = TextInputCommandKind::SetSelection, .selection_after = TextSelection{4, 1}});
  send({.kind = TextInputCommandKind::CommitText, .text = "x"});
  check("axd", 2);
  ui.PressKey(Key::Z, {.control = true});
  const auto restored = ui.ActiveTextInput();
  EXPECT(restored && restored->selection.anchor == 4 && restored->selection.active == 1);
  EXPECT(session.Word().Selection().anchor_utf16 == 4 && session.Word().Selection().focus_utf16 == 1);
}

TEST_CASE("Word typing style follows the restored caret and selection", "[ui][word][format_edit]") {
  auto doc = OfficeDocument::CreateWord();
  doc.AsWord()->blocks.front().paragraph = OfficeParagraph{
      .runs = {{.text = "abc", .bold = true}, {.text = "DEF", .italic = true}}};
  session.Load(std::move(doc));
  session.ResetZoom();
  session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  Application app(WordPages);
  UiTest ui(app, {.viewport = {660, 800}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({252, 150});
  using Kind = TextInputCommandKind;
  auto send = [&](TextInputCommand command) {
    REQUIRE(ui.ActiveTextInput());
    REQUIRE(ui.SendTextInput({ui.ActiveTextInput()->session_id, {std::move(command)}}).result_code ==
            TextInputResultCode::Ok);
    ui.Pump();
  };
  auto runs = []() -> const auto& { return session.Document()->AsWord()->blocks.front().paragraph.runs; };
  send({.kind = Kind::SetSelection, .selection_after = TextSelection{5, 3}});
  CHECK(session.Word().ActiveRunStyle().italic);
  send({.kind = Kind::CommitText, .text = "x"});
  CHECK(runs().back().text == "xF");
  ui.PressKey(Key::Z, {.control = true});
  send({.kind = Kind::SetSelection, .selection_after = TextSelection{3, 3}});
  CHECK(session.Word().ActiveRunStyle().bold);
  ui.PressKey(Key::U, {.control = true});
  send({.kind = Kind::CommitText, .text = "u"});
  REQUIRE(runs().size() == 3);
  CHECK(runs()[1].underline);
  CHECK(runs()[1].bold);
  send({.kind = Kind::SetSelection, .selection_after = TextSelection{6, 6}});
  CHECK_FALSE(session.Word().PendingTypingStyle());
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 3});
  CHECK(session.Word().ActiveRunStyle().underline);
  send({.kind = Kind::CommitText, .text = "v"});
  REQUIRE(runs().size() == 3);
  CHECK(runs()[1].text == "v");
  CHECK(runs()[1].underline);
}

void SendWordInput(UiTest& ui, std::vector<TextInputCommand> commands, bool accept = true) {
  REQUIRE(ui.ActiveTextInput());
  const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, std::move(commands)});
  REQUIRE(result.result_code == (accept ? TextInputResultCode::Ok : TextInputResultCode::Rejected));
  ui.Pump();
}

TEST_CASE("Word input batches validate resulting offsets and roll back as a unit", "[ui][word][word_input]") {
  auto doc = OfficeDocument::CreateWord();
  auto& p = doc.AsWord()->blocks.front().paragraph;
  p = OfficeParagraph{.runs = {{.text = "A\U0001F600b", .bold = true}, {.text = "cD", .italic = true}}};
  session.Load(std::move(doc));
  session.ResetZoom();
  session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  Application app(WordPages);
  UiTest ui(app, {.viewport = {660, 800}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({252, 150});
  using Kind = TextInputCommandKind;
  auto paragraph = []() -> const auto& { return session.Document()->AsWord()->blocks.front().paragraph; };
  const auto before = paragraph();
  SendWordInput(ui, {{.kind = Kind::SetSelection, .selection_after = TextSelection{5, 3}}});
  SendWordInput(ui, {{.kind = Kind::CommitText, .text = "\xED\xA0\x80"}}, false);
  SendWordInput(ui, {{.kind = Kind::UpdateComposition, .text = "\xF0\x9F"}}, false);
  SendWordInput(ui, {{.kind = Kind::BeginComposition}}, false);
  SendWordInput(ui, {{.kind = Kind::DeleteSurrounding, .delete_after = -1}}, false);
  SendWordInput(ui, {{.kind = Kind::CommitText, .target = TextRange{2, 3}, .text = "z"}}, false);
  SendWordInput(ui, {{.kind = Kind::DeleteSurrounding, .delete_before = 1}}, false);
  SendWordInput(ui, {{.kind = Kind::CommitText, .text = "X"},
        {.kind = Kind::SetSelection, .selection_after = TextSelection{99, 99}}}, false);
  CHECK(paragraph() == before);
  CHECK(ui.ActiveTextInput()->selection == TextSelection{5, 3});
  CHECK_FALSE(session.IsDirty());
  CHECK(session.UndoCount() == 0);

  SendWordInput(ui, {{.kind = Kind::DeleteSurrounding, .delete_before = 1, .delete_after = 1,
         .delete_unit = TextInputUnit::UnicodeCodePoint}});
  CHECK(paragraph().PlainText() == "Abc");
  REQUIRE(paragraph().runs.size() == 2);
  CHECK(paragraph().runs[0].bold);
  CHECK(paragraph().runs[1].italic);
  CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 1});
  REQUIRE(session.UndoCount() == 1);
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(paragraph() == before);
  CHECK(ui.ActiveTextInput()->selection == TextSelection{5, 3});

  SendWordInput(ui, {{.kind = Kind::SetSelection, .selection_after = TextSelection{1, 1}}});
  REQUIRE(session.Word().ToggleUnderline());
  const auto style = session.Word().PendingTypingStyle();
  REQUIRE(style);
  SendWordInput(ui, {{.kind = Kind::CommitText, .text = "x"},
        {.kind = Kind::CommitText, .target = TextRange{3, 4}, .text = "y"}}, false);
  CHECK(session.Word().PendingTypingStyle() == style);
  CHECK(session.CanRedo());
  CHECK(paragraph() == before);

  SendWordInput(ui, {{.kind = Kind::CommitText, .target = TextRange{0, 6}, .text = "ab\nxy"},
        {.kind = Kind::CommitText, .target = TextRange{3, 5}, .selection_after = TextSelection{4, 3}, .text = "Q"}});
  REQUIRE(session.Document()->AsWord()->blocks.size() == 2);
  CHECK(paragraph().PlainText() == "ab");
  CHECK(session.Document()->AsWord()->blocks[1].paragraph.PlainText() == "Q");
  CHECK(ui.ActiveTextInput()->selection == TextSelection{4, 3});
  REQUIRE(session.UndoCount() == 1);
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(paragraph() == before);
  CHECK(session.Word().PendingTypingStyle() == style);
}

TEST_CASE("Word preedit stays local until commit across paragraphs, cells and text boxes", "[ui][word][word_input]") {
  using Kind = TextInputCommandKind;
  for (const auto kind : {BlockKind::Paragraph, BlockKind::Table, BlockKind::TextBox}) {
    CAPTURE(kind);
    auto doc = OfficeDocument::CreateWord();
    auto& block = doc.AsWord()->blocks.front();
    block.kind = kind;
    const OfficeParagraph original{.runs = {{.text = "abc", .bold = true}, {.text = "DEF", .italic = true}}};
    if (kind == BlockKind::Table) block.table.rows.emplace_back().cells.emplace_back().paragraphs = {original};
    else if (kind == BlockKind::TextBox) block.textbox_paragraphs = {original};
    else block.paragraph = original;
    session.Load(std::move(doc));
    session.ResetZoom();
    session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
    Application app([]() -> View { return WordCanvasView(session, {.page_width = 520}); });
    UiTest ui(app, {.viewport = {1020, 620}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    ui.TapAt({335, 175}, {.device_kind = PointerDeviceKind::Mouse});
    ui.Pump();
    auto paragraph = [&]() -> const OfficeParagraph& {
      const auto& b = session.Document()->AsWord()->blocks.front();
      if (kind == BlockKind::Table) return b.table.rows[0].cells[0].paragraphs.front();
      if (kind == BlockKind::TextBox) return b.textbox_paragraphs.front();
      return b.paragraph;
    };
    SendWordInput(ui, {{.kind = Kind::SetSelection, .selection_after = TextSelection{5, 1}}});
    const auto before = session.Word().Selection();
    const auto revision = internal::ControllerAccess::DocRevision(session);
    SendWordInput(ui, {{.kind = Kind::UpdateComposition, .text = "ni"}});
    CHECK(ui.ActiveTextInput()->composition == TextRange{1, 3});
    CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 3});
    CHECK(session.Word().Selection() == before);
    CHECK(paragraph() == original);
    CHECK_FALSE(session.IsDirty());
    CHECK(session.UndoCount() == 0);
    SendWordInput(ui, {{.kind = Kind::CancelComposition}});
    CHECK_FALSE(ui.ActiveTextInput()->composition);
    CHECK(ui.ActiveTextInput()->selection == TextSelection{5, 1});
    CHECK(paragraph() == original);
    CHECK(internal::ControllerAccess::DocRevision(session) == revision);
    CHECK_FALSE(session.IsDirty());
    CHECK(session.UndoCount() == 0);

    SendWordInput(ui, {{.kind = Kind::BeginComposition, .target = TextRange{1, 5}},
                       {.kind = Kind::UpdateComposition, .text = "n"},
                       {.kind = Kind::UpdateComposition, .text = "ni"}});
    CHECK(paragraph() == original);
    SendWordInput(ui, {{.kind = Kind::UpdateComposition, .coordinate_space = TextInputCoordinateSpace::Composition,
                        .target = TextRange{1, 2}, .text = "\U0001F600"}});
    CHECK(ui.ActiveTextInput()->composition == TextRange{1, 4});
    const auto state = *ui.ActiveTextInput();
    SendWordInput(ui, {{.kind = Kind::UpdateComposition, .target = TextRange{1, 2}, .text = "bad"}}, false);
    SendWordInput(ui, {{.kind = Kind::CommitText, .target = TextRange{1, 2}, .text = "bad"}}, false);
    SendWordInput(ui, {{.kind = Kind::UpdateComposition, .coordinate_space = TextInputCoordinateSpace::Composition,
                        .target = TextRange{2, 3}, .text = "bad"}}, false);
    CHECK(ui.ActiveTextInput()->content_revision == state.content_revision);
    SendWordInput(ui, {{.kind = Kind::DeleteSurrounding, .delete_before = 1}}, false);
    SendWordInput(ui, {{.kind = Kind::DeleteSurrounding, .delete_after = 1}}, false);
    SendWordInput(ui, {{.kind = Kind::CommitText, .text = "bad"},
                       {.kind = Kind::SetSelection, .selection_after = TextSelection{99, 99}}}, false);
    CHECK(ui.ActiveTextInput()->composition == TextRange{1, 4});
    CHECK(ui.ActiveTextInput()->selection == TextSelection{4, 4});
    CHECK(session.Word().Selection() == before);
    CHECK_FALSE(session.IsDirty());
    CHECK(session.UndoCount() == 0);
    SendWordInput(ui, {{.kind = Kind::DeleteSurrounding, .delete_before = 1,
                        .delete_unit = TextInputUnit::UnicodeCodePoint}});
    CHECK(ui.ActiveTextInput()->composition == TextRange{1, 2});
    SendWordInput(ui, {{.kind = Kind::FinishComposition}});
    CHECK_FALSE(ui.ActiveTextInput()->composition);
    CHECK(paragraph().PlainText() == "anF");
    CHECK(paragraph().runs.front().bold);
    CHECK(paragraph().runs.back().italic);
    REQUIRE(session.UndoCount() == 1);
    ui.PressKey(Key::Z, {.control = true});
    ui.Pump();
    CHECK(paragraph() == original);
    CHECK(ui.ActiveTextInput()->selection == TextSelection{5, 1});

    SendWordInput(ui, {{.kind = Kind::UpdateComposition, .text = "ni"}});
    SendWordInput(ui, {{.kind = Kind::UpdateComposition, .text = "nin"}});
    SendWordInput(ui, {{.kind = Kind::CommitText, .text = "\u60A8"}});
    CHECK(paragraph().PlainText() == "a\u60A8F");
    CHECK(paragraph().runs.front().text == "a\u60A8");
    CHECK(paragraph().runs.back().italic);
    CHECK(ui.ActiveTextInput()->selection == TextSelection{2, 2});
    CHECK(session.UndoCount() == 1);
    ui.PressKey(Key::Z, {.control = true});
    ui.Pump();
    CHECK(paragraph() == original);
    CHECK(ui.ActiveTextInput()->selection == TextSelection{5, 1});
  }
}

TEST_CASE("A Word IME commit separates ordinary typing and restores the pending style", "[ui][word][word_input]") {
  using Kind = TextInputCommandKind;
  auto doc = OfficeDocument::CreateWord();
  doc.AsWord()->blocks.front().paragraph = OfficeParagraph{.runs = {{.text = "x"}}};
  session.Load(std::move(doc));
  session.ResetZoom();
  Application app(WordPages);
  UiTest ui(app, {.viewport = {660, 800}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({252, 150});
  SendWordInput(ui, {{.kind = Kind::SetSelection, .selection_after = TextSelection{1, 1}}});
  REQUIRE(session.Word().ToggleUnderline());
  SendWordInput(ui, {{.kind = Kind::CommitText, .text = "a"}});
  SendWordInput(ui, {{.kind = Kind::CommitText, .text = "b"}});
  CHECK(session.UndoCount() == 1);
  SendWordInput(ui, {{.kind = Kind::UpdateComposition, .text = "ni"}});
  SendWordInput(ui, {{.kind = Kind::CommitText, .text = "\u4F60"}});
  CHECK(session.UndoCount() == 2);
  const auto& p = session.Document()->AsWord()->blocks[0].paragraph;
  CHECK(p.PlainText() == "xab\u4F60");
  CHECK(p.runs.back().underline);
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(session.Document()->AsWord()->blocks[0].paragraph.PlainText() == "xab");
  CHECK(session.Word().ActiveRunStyle().underline);
  CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 3});
  ui.PressKey(Key::Y, {.control = true});
  ui.Pump();
  CHECK(session.Document()->AsWord()->blocks[0].paragraph.PlainText() == "xab\u4F60");
  CHECK_FALSE(ui.ActiveTextInput()->composition);
}

TEST_CASE("Word preedit is excluded from snapshots and finishes only in its owning tab", "[ui][word][word_input]") {
  using Kind = TextInputCommandKind;
  static std::function<void()> switch_tab;
  Application app([]() -> View {
    auto second = UseState(false);
    auto a = UseOfficeController();
    auto b = UseOfficeController();
    if (!a.Document()) {
      a.Load(OfficeDocument::CreateWord("first"));
      a.SetThemeMode(OfficeThemeMode::Dark);
      b.Load(OfficeDocument::CreateWord("second"));
    }
    switch_tab = [second] { second = !static_cast<bool>(second); };
    editor = second ? b : a;
    return WordCanvasView(editor, {.page_width = 420});
  });
  UiTest ui(app, {.viewport = {420, 680}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({162, 144}, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  const auto first = editor;
  auto preview = [&](std::string text) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, {
        {.kind = Kind::SetSelection, .selection_after = TextSelection{5, 5}},
        {.kind = Kind::UpdateComposition, .text = std::move(text)},
    }});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
    REQUIRE(ui.ActiveTextInput()->composition);
  };
  preview("ni");
  const File directory(std::filesystem::temp_directory_path().u8string());
  internal::TemporaryFile draft(directory, "docx");
  internal::TemporaryFile destination(directory, "docx");
  REQUIRE(first.SaveRecoveryDraft(draft.file).Succeeded());
  REQUIRE(first.Save(destination.file).Succeeded());
  ui.Pump();
  for (const auto& file : {draft.file, destination.file}) {
    const auto loaded = OfficeDocument::Open(file);
    REQUIRE(loaded.Succeeded());
    CHECK(loaded->AsWord()->blocks.front().paragraph.PlainText() == "first");
  }
  CHECK(ui.ActiveTextInput()->composition == TextRange{5, 7});
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput()->composition);
  CHECK_FALSE(first.IsDirty());
  CHECK(first.UndoCount() == 0);
  REQUIRE(ui.SendTextInput({ui.ActiveTextInput()->session_id, {
      {.kind = Kind::SetSelection, .selection_after = TextSelection{5, 0}},
      {.kind = Kind::UpdateComposition, .text = "a"},
  }}).result_code == TextInputResultCode::Ok);
  ui.Pump();
  REQUIRE(first.Save(destination.file).Succeeded());
  ui.Pump();
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput()->composition);
  CHECK(first.UndoCount() == 0);
  CHECK(ui.ActiveTextInput()->selection == TextSelection{5, 0});

  preview("\u4F60");
  switch_tab();
  ui.Pump();
  CHECK(first.Document()->AsWord()->blocks.front().paragraph.PlainText() == "first\u4F60");
  CHECK(first.UndoCount() == 1);
  CHECK(editor.Document()->AsWord()->blocks.front().paragraph.PlainText() == "second");
  CHECK_FALSE(editor.IsDirty());
  CHECK_FALSE(editor.CanUndo());
  if (ui.ActiveTextInput()) CHECK_FALSE(ui.ActiveTextInput()->composition);
  switch_tab = {};
}

OfficeDocument MixedWordDocument() {
  auto doc = OfficeDocument::CreateWord();
  auto& blocks = doc.AsWord()->blocks;
  blocks.resize(3);
  blocks[0].paragraph.runs = {{.text = "abc", .bold = true}};
  blocks[1].kind = BlockKind::Table;
  auto& cells = blocks[1].table.rows.emplace_back().cells;
  cells.resize(2);
  cells[0].paragraphs = {{.runs = {{.text = "DEF", .italic = true}}}};
  cells[1].paragraphs = {{.runs = {{.text = "ghi", .underline = true}}}};
  blocks[2].kind = BlockKind::TextBox;
  blocks[2].textbox_paragraphs = {{.runs = {{.text = "JKL"}}}};
  return doc;
}

TEST_CASE("Word mixed selections retain both endpoints through input, rollback and undo", "[ui][word][word_cross]") {
  using Kind = TextInputCommandKind;
  session.Load(MixedWordDocument());
  session.ResetZoom();
  session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  Application app([]() -> View { return WordCanvasView(session, {.page_width = 520}); });
  UiTest ui(app, {.viewport = {1020, 620}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({335, 175}, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  auto cell = [](std::size_t col) -> const OfficeParagraph& {
    return session.Document()->AsWord()->blocks.at(1).table.rows.at(0).cells.at(col).paragraphs.at(0);
  };
  auto box = []() -> const OfficeParagraph& {
    return session.Document()->AsWord()->blocks.at(2).textbox_paragraphs.at(0);
  };
  for (auto range : {TextRange{5, 10}, TextRange{1, 10}, TextRange{9, 14}, TextRange{1, 14}}) {
    for (bool reverse : {false, true}) {
      CAPTURE(range.start, range.end, reverse);
      const TextSelection directed = reverse ? TextSelection{range.end, range.start, TextAffinity::Upstream}
                                             : TextSelection{range.start, range.end};
      SendWordInput(ui, {{.kind = Kind::SetSelection, .selection_after = directed}});
      const auto before = session.Word().Selection();
      const auto dirty = session.IsDirty();
      const auto revision = internal::ControllerAccess::DocRevision(session);
      const auto original = session.CopySelectionText();
      CHECK(original == std::string("abc\nDEF\tghi\nJKL").substr(range.start, range.end - range.start));
      SendWordInput(ui, {{.kind = Kind::UpdateComposition, .text = "ni"}});
      CHECK(ui.ActiveTextInput()->composition == TextRange{range.start, range.start + 2});
      CHECK(session.Word().Selection() == before);
      CHECK(session.CopySelectionText() == original);
      CHECK(session.IsDirty() == dirty);
      CHECK(internal::ControllerAccess::DocRevision(session) == revision);
      CHECK(session.UndoCount() == 0);
      SendWordInput(ui, {{.kind = Kind::FinishComposition},
                         {.kind = Kind::SetSelection, .selection_after = TextSelection{99, 99}}}, false);
      CHECK(ui.ActiveTextInput()->composition == TextRange{range.start, range.start + 2});
      CHECK(session.CopySelectionText() == original);
      SendWordInput(ui, {{.kind = Kind::CancelComposition}});
      CHECK(ui.ActiveTextInput()->selection == directed);
      CHECK(session.IsDirty() == dirty);
      CHECK(internal::ControllerAccess::DocRevision(session) == revision);
      CHECK(session.UndoCount() == 0);
      SendWordInput(ui, {{.kind = Kind::BeginComposition, .target = range},
                         {.kind = Kind::UpdateComposition, .text = "n"},
                         {.kind = Kind::UpdateComposition, .text = "\u4f60"}});
      if (reverse) SendWordInput(ui, {{.kind = Kind::CommitText, .text = "\u4f60"}});
      else SendWordInput(ui, {{.kind = Kind::FinishComposition}});
      CHECK_FALSE(ui.ActiveTextInput()->composition);
      CHECK(ui.ActiveTextInput()->selection == TextSelection{range.start + 1, range.start + 1});
      CHECK(session.UndoCount() == 1);
      const auto& body = session.Document()->AsWord()->blocks.at(0).paragraph;
      CHECK(body.PlainText() == (range.start == 1 ? "a\u4f60" : "abc"));
      CHECK(body.runs.back().bold);
      CHECK(cell(0).PlainText() == (range.start == 1 ? "" : range.start == 5 ? "D\u4f60" : "DEF"));
      if (range.start == 5) CHECK(cell(0).runs.back().italic);
      CHECK(cell(1).PlainText() == (range.end == 10 ? "i" : range.start == 9 ? "g\u4f60" : ""));
      if (!cell(1).PlainText().empty()) CHECK(cell(1).runs.back().underline);
      CHECK(box().PlainText() == (range.end == 14 ? "L" : "JKL"));
      REQUIRE(session.Undo());
      ui.Pump();
      CHECK(session.Word().Selection() == before);
      CHECK(ui.ActiveTextInput()->selection == directed);
      CHECK(session.CopySelectionText() == original);
    }
  }

  SendWordInput(ui, {{.kind = Kind::SetSelection, .selection_after = TextSelection{10, 1}}});
  ui.PressKey(Key::Enter);
  ui.Pump();
  CHECK(session.UndoCount() == 1);
  REQUIRE(session.Document()->AsWord()->blocks.size() == 4);
  CHECK(session.Document()->AsWord()->blocks.at(0).paragraph.PlainText() == "a");
  CHECK(session.Document()->AsWord()->blocks.at(1).paragraph.PlainText().empty());
  CHECK(session.Document()->AsWord()->blocks.at(2).table.rows.at(0).cells.at(1).PlainText() == "i");
  CHECK(ui.ActiveTextInput()->selection == TextSelection{2, 2});
  REQUIRE(session.Undo());
  ui.Pump();
  CHECK(ui.ActiveTextInput()->selection == TextSelection{10, 1});
  ui.PressKey(Key::Backspace);
  ui.Pump();
  CHECK(cell(0).PlainText().empty());
  CHECK(cell(1).PlainText() == "i");
  CHECK(ui.ActiveTextInput()->selection == TextSelection{1, 1});
  REQUIRE(session.Undo());
  ui.Pump();
  CHECK(ui.ActiveTextInput()->selection == TextSelection{10, 1});
}

TEST_CASE("Word input context and caret geometry follow the displayed preedit", "[ui][word][word_input]") {
  struct Endpoint final : PlatformTextInput {
    TextInputState state;
    TextInputGeometry geometry;

    void Start(TextInputSessionId id, const TextInputConfiguration&, const TextInputState& value,
               const TextInputGeometry& caret) override {
      Update(id, value, caret);
    }

    void Update(TextInputSessionId, const TextInputState& value, const TextInputGeometry& caret) override {
      state = value;
      geometry = caret;
    }

    void Restart(TextInputSessionId id, const TextInputConfiguration&, const TextInputState& value,
                 const TextInputGeometry& caret) override {
      Update(id, value, caret);
    }

    void Stop(TextInputSessionId) override {}
  };

  static std::optional<ApplicationHandle> host;
  Application app([]() -> View {
    host = UseApplication();
    return Column{};
  });
  UiTest ui(app, {.viewport = {820, 540}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  REQUIRE(host);
  auto input = std::make_shared<Endpoint>();
  auto view = host->CreateOffscreenSession([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      auto doc = OfficeDocument::CreateWord();
      doc.AsWord()->blocks.front().paragraph = OfficeParagraph{.runs = {{.text = "a\U0001F600bc"}}};
      editor.Load(std::move(doc));
    }
    return WordCanvasView(editor, {.page_width = 520});
  }, {820, 540});
  host.reset();
  auto frame = [&] { view.WithFrame([](const RenderFrame&) {}); };
  frame();
  view.SetPlatformTextInput(input);
  for (auto type : {PointerEventType::Down, PointerEventType::Up}) {
    view.SendPointerEvent({.type = type, .pointer_id = 1, .position = {248, 172},
                           .changed_button = PointerButton::Primary,
                           .pressed_buttons = type == PointerEventType::Down ? PointerButton::Primary : PointerButton::None});
    frame();
  }
  const auto id = input->state.session_id;
  REQUIRE(id);
  auto send = [&](TextInputCommand command) {
    REQUIRE(view.SendTextInputCommands({id, {std::move(command)}}).result_code == TextInputResultCode::Ok);
    const auto context = view.QueryTextInputContext(id, 0, 100);
    REQUIRE(context.result_code == TextInputResultCode::Ok);
    frame();
    REQUIRE(input->geometry.result_code == TextInputResultCode::Ok);
    return context;
  };
  using Kind = TextInputCommandKind;
  send({.kind = Kind::SetSelection, .selection_after = TextSelection{1, 1}});
  const auto caret = input->geometry.caret;
  CHECK(view.QueryTextInputContext(id, 2, 1).text == "\U0001F600");
  CHECK(view.QueryTextInputContext(id, 1, 1).text == "\U0001F600");
  CHECK(view.QueryTextInputContext(id, 2, 0).text.empty());
  const auto context = send({.kind = Kind::UpdateComposition, .target = TextRange{1, 3}, .text = "abc"});
  CHECK(context.text == "aabcbc");
  CHECK(context.composition == TextRange{1, 4});
  CHECK(input->geometry.caret.x > caret.x);
  CHECK(send({.kind = Kind::UpdateComposition, .text = "abcde"}).text == "aabcdebc");
  CHECK(send({.kind = Kind::CancelComposition}).text == "a\U0001F600bc");
  CHECK(input->geometry.caret == caret);

  editor.Load(MixedWordDocument());
  frame();
  REQUIRE(view.QueryTextInputContext(id, 0, 100).text == "abc\nDEF\tghi\nJKL");
  send({.kind = Kind::SetSelection, .selection_after = TextSelection{10, 1}});
  CHECK(send({.kind = Kind::UpdateComposition, .text = "ni"}).text == "ani\n\ti\nJKL");
  CHECK(send({.kind = Kind::UpdateComposition, .text = "\U0001F600"}).text == "a\U0001F600\n\ti\nJKL");
  CHECK(send({.kind = Kind::CancelComposition}).text == "abc\nDEF\tghi\nJKL");
  send({.kind = Kind::SetSelection, .selection_after = TextSelection{7, 4}});
  const auto around = send({.kind = Kind::DeleteSurrounding, .delete_before = 2, .delete_after = 2});
  CHECK(around.text == "ab\nDEF\thi\nJKL");
  CHECK(around.selection == TextSelection{6, 3});
  CHECK(editor.Word().ActiveRunStyle().italic);
  CHECK(editor.UndoCount() == 1);
  REQUIRE(editor.Undo());
  frame();
  CHECK(input->state.selection == TextSelection{7, 4});
  view.SetPlatformTextInput(nullptr);
}

TEST_CASE("Word focus loss keeps the provisional text exactly once", "[ui][word][word_input]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) editor.Load(OfficeDocument::CreateWord("abc"));
    auto field = UseState(TextEditingValue{});
    return Column{
        TextField(field).Key("other.field").With(Frame{.height = 40.0F}),
        WordCanvasView(editor, {.page_width = 520}).With(Grow()),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  });
  UiTest ui(app, {.viewport = {820, 540}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({248, 180}, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  REQUIRE(ui.SendTextInput({ui.ActiveTextInput()->session_id, {
      {.kind = TextInputCommandKind::UpdateComposition, .target = TextRange{1, 2}, .text = "xyz"},
  }}).result_code == TextInputResultCode::Ok);
  ui.Pump();
  CHECK_FALSE(editor.IsDirty());
  ui.Find(UiSelector::Key("other.field")).Tap();
  ui.Pump();
  CHECK(editor.Document()->AsWord()->blocks[0].paragraph.PlainText() == "axyzc");
  CHECK(editor.UndoCount() == 1);
  REQUIRE(editor.Undo());
  CHECK(editor.Document()->AsWord()->blocks[0].paragraph.PlainText() == "abc");
}

TEST_CASE("Word preedit spans paragraphs and ignores stale targets after reload", "[ui][word][word_input]") {
  using Kind = TextInputCommandKind;
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      auto doc = OfficeDocument::CreateWord("ABC");
      doc.AppendParagraph("def");
      editor.Load(std::move(doc));
    }
    return WordCanvasView(editor, {.page_width = 520});
  });
  UiTest ui(app, {.viewport = {820, 540}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.TapAt({248, 172}, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  SendWordInput(ui, {{.kind = Kind::SetSelection, .selection_after = TextSelection{5, 1}},
        {.kind = Kind::UpdateComposition, .text = "ni"}});
  CHECK(editor.Document()->AsWord()->blocks.size() == 2);
  CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 3});
  SendWordInput(ui, {{.kind = Kind::FinishComposition}});
  REQUIRE(editor.Document()->AsWord()->blocks.size() == 1);
  CHECK(editor.Document()->AsWord()->blocks[0].paragraph.PlainText() == "Anief");
  REQUIRE(editor.Undo());
  ui.Pump();
  CHECK(ui.ActiveTextInput()->selection == TextSelection{5, 1});
  SendWordInput(ui, {{.kind = Kind::UpdateComposition, .text = "abc"}});
  editor.Load(OfficeDocument::CreateWord("fresh"));
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput()->composition);
  CHECK(editor.Document()->AsWord()->blocks.front().paragraph.PlainText() == "fresh");
  CHECK_FALSE(editor.IsDirty());
  CHECK_FALSE(editor.CanUndo());
}

OfficeDocument PartDocument(bool notes) {
  const OfficeParagraph p{.runs = {{.text = "abc", .bold = true}, {.text = "DEF", .italic = true}}};
  if (notes) {
    auto deck = OfficeDocument::CreatePresentation();
    deck.AddSlide("Second");
    for (auto& slide : deck.AsPresentation()->slides) slide.notes = {p};
    return deck;
  }
  auto doc = OfficeDocument::CreateWord();
  auto& w = *doc.AsWord();
  w.different_first_page = w.different_odd_even = true;
  w.header_text = w.footer_text = w.first_page_header_text = w.even_page_header_text = "abcDEF";
  w.headers_footers = {{.paragraphs = {p}}, {.is_footer = true, .paragraphs = {p}},
                       {.kind = HeaderFooterVariant::First, .paragraphs = {p}},
                       {.kind = HeaderFooterVariant::Even, .paragraphs = {p}}};
  return doc;
}

View RunningTextEditor() {
  editor = UseOfficeController();
  if (!editor.Document()) {
    editor.Load(PartDocument(false));
    editor.Word().SetLayoutMode(WordLayoutMode::PageLayout);
    editor.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Header);
  }
  return WordCanvasView(editor, {.page_width = 520});
}

View NotesEditor() {
  editor = UseOfficeController();
  if (!editor.Document()) {
    editor.Load(PartDocument(true));
    editor.SetThemeMode(OfficeThemeMode::Dark);
  }
  return Column { SlideNotesView(editor), TextField(TextEditingValue{}).Key("other").With(Frame{.height = 40.0F}) };
}

void FocusPartField(UiTest& ui, std::size_t index = 0) {
  const auto fields = ui.Find(UiSelector::Type<TextField>()).All();
  REQUIRE(index < fields.size());
  const auto b = fields[index].bounds;
  ui.TapAt({b.x + 10, b.y + b.height / 2});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
}

void SendFieldInput(UiTest& ui, TextInputCommand cmd) {
  REQUIRE(ui.ActiveTextInput());
  REQUIRE(ui.SendTextInput({ui.ActiveTextInput()->session_id, {std::move(cmd)}}).result_code == TextInputResultCode::Ok);
  ui.Pump();
}

TEST_CASE("Headers, footers and notes isolate IME edits, snapshots and history", "[ui][part_input]") {
  using Kind = TextInputCommandKind;
  for (int part = 0; part < 3; ++part) {
    CAPTURE(part);
    const bool notes = part == 2;
    Application app(notes ? NotesEditor : RunningTextEditor);
    UiTest ui(app, {.viewport = {notes ? 410.0F : 1020.0F, 500}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto index = part == 1 ? 1U : 0U;
    FocusPartField(ui, index);
    auto runs = [&](const OfficeDocument& doc) -> const auto& {
      if (notes) return doc.AsPresentation()->slides[0].notes[0].runs;
      return doc.AsWord()->headers_footers.at(index).paragraphs.at(0).runs;
    };
    const auto original = runs(*editor.Document());
    const auto revision = internal::ControllerAccess::DocRevision(editor);
    const TextSelection selection{5, 1};
    SendFieldInput(ui, {.kind = Kind::SetSelection, .selection_after = selection});
    SendFieldInput(ui, {.kind = Kind::BeginComposition, .target = TextRange{1, 5}});
    SendFieldInput(ui, {.kind = Kind::UpdateComposition, .text = "n"});
    SendFieldInput(ui, {.kind = Kind::UpdateComposition, .text = "ni"});
    REQUIRE(ui.ActiveTextInput()->composition == TextRange{1, 3});
    CHECK(ui.Find(UiSelector::Type<TextField>()).All()[index].value == "aniF");
    CHECK_FALSE(editor.IsDirty());
    CHECK_FALSE(editor.CanUndo());
    CHECK(internal::ControllerAccess::DocRevision(editor) == revision);
    CHECK(runs(*editor.Document()) == original);
    const File directory(std::filesystem::temp_directory_path().u8string());
    internal::TemporaryFile draft(directory, notes ? "pptx" : "docx");
    REQUIRE(editor.SaveRecoveryDraft(draft.file).Succeeded());
    auto restored = OfficeDocument::Open(draft.file);
    REQUIRE(restored.Succeeded());
    const auto& saved = runs(restored.Value());
    REQUIRE(saved.size() == 2);
    CHECK(saved[0].text == "abc");
    CHECK(saved[0].bold);
    CHECK(saved[1].text == "DEF");
    CHECK(saved[1].italic);
    SendFieldInput(ui, {.kind = Kind::CancelComposition});
    REQUIRE(ui.ActiveTextInput()->selection == selection);
    CHECK_FALSE(editor.IsDirty());
    CHECK_FALSE(editor.CanUndo());
    SendFieldInput(ui, {.kind = Kind::UpdateComposition, .text = "ni"});
    ui.PressKey(Key::Escape);
    ui.Pump();
    CHECK_FALSE(ui.ActiveTextInput()->composition);
    CHECK(ui.ActiveTextInput()->selection == selection);
    CHECK_FALSE(editor.IsDirty());
    SendFieldInput(ui, {.kind = Kind::UpdateComposition, .text = "\u4F60"});
    SendFieldInput(ui, {.kind = Kind::FinishComposition});
    const auto edited = runs(*editor.Document());
    REQUIRE(edited.size() == 2);
    CHECK(edited[0].text == "a\u4F60");
    CHECK(edited[0].bold);
    CHECK(edited[1].text == "F");
    CHECK(edited[1].italic);
    CHECK(editor.UndoCount() == 1);
    ui.PressKey(Key::Z, {.control = true});
    ui.Pump();
    CHECK(runs(*editor.Document()) == original);
    CHECK(ui.Find(UiSelector::Type<TextField>()).All()[index].value == "abcDEF");
    ui.PressKey(Key::Y, {.control = true});
    ui.Pump();
    CHECK(runs(*editor.Document()) == edited);
    CHECK(ui.Find(UiSelector::Type<TextField>()).All()[index].value == "a\u4F60F");

    SendFieldInput(ui, {.kind = Kind::UpdateComposition, .target = TextRange{1, 2}, .text = "x"});
    FocusPartField(ui, 1 - index);
    CHECK(editor.UndoCount() == 2);
    CHECK(runs(*editor.Document())[0].text == "ax");
    if (!notes) CHECK(editor.Document()->AsWord()->headers_footers[1 - index].PlainText() == "abcDEF");
  }
}

TEST_CASE("Speaker notes bind IME edits to the original slide and discard stale edits after reload", "[ui][part_input]") {
  using Kind = TextInputCommandKind;
  Application app(NotesEditor);
  UiTest ui(app, {.viewport = {450, 560}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  FocusPartField(ui);
  SendFieldInput(ui, {.kind = Kind::UpdateComposition, .target = TextRange{3, 5}, .text = "Z"});
  editor.Presentation().SetActiveSlide(1);
  ui.Pump();
  const auto& slides = editor.Document()->AsPresentation()->slides;
  CHECK(slides[0].NotesText() == "abcZF");
  CHECK(slides[1].NotesText() == "abcDEF");
  CHECK(editor.UndoCount() == 1);
  CHECK(ui.Find(UiSelector::Type<TextField>()).All()[0].value == "abcDEF");
  FocusPartField(ui);
  SendFieldInput(ui, {.kind = Kind::UpdateComposition, .target = TextRange{3, 5}, .text = "X"});
  editor.Load(PartDocument(true));
  ui.Pump();
  CHECK_FALSE(editor.IsDirty());
  CHECK_FALSE(editor.CanUndo());
  CHECK(editor.Document()->AsPresentation()->slides[0].NotesText() == "abcDEF");
  CHECK(editor.Document()->AsPresentation()->slides[1].NotesText() == "abcDEF");
  CHECK(ui.Find(UiSelector::Type<TextField>()).All()[0].value == "abcDEF");
}

TEST_CASE("Word running text switches variants without sharing selection or preedit", "[ui][word][part_input]") {
  using Kind = TextInputCommandKind;
  Application app(RunningTextEditor);
  UiTest ui(app, {.viewport = {1060, 560}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  FocusPartField(ui);
  SendFieldInput(ui, {.kind = Kind::UpdateComposition, .target = TextRange{1, 5}, .text = "x"});
  ui.Find(UiSelector::Text("First Page")).Tap();
  ui.Pump();
  CHECK(editor.Document()->AsWord()->header_text == "axF");
  CHECK(editor.Document()->AsWord()->first_page_header_text == "abcDEF");
  FocusPartField(ui);
  SendFieldInput(ui, {.kind = Kind::SetSelection, .selection_after = TextSelection{3, 4}});
  SendFieldInput(ui, {.kind = Kind::CommitText, .text = "X"});
  CHECK(editor.Document()->AsWord()->first_page_header_text == "abcXEF");
  ui.Find(UiSelector::Text("Even Page")).Tap();
  ui.Pump();
  FocusPartField(ui);
  SendFieldInput(ui, {.kind = Kind::UpdateComposition, .target = TextRange{3, 5}, .text = "q"});
  editor.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::None);
  ui.Pump();
  CHECK(editor.Document()->AsWord()->even_page_header_text == "abcqF");
  CHECK(editor.Document()->AsWord()->header_text == "axF");
  CHECK(editor.UndoCount() == 3);
  editor.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::Header);
  ui.Pump();
  REQUIRE(editor.Word().SetHeaderFooterOptions({}));
  ui.Pump();
  CHECK(ui.Find(UiSelector::Type<TextField>()).All()[0].value == "axF");
}

TEST_CASE("Notes use the original tab and selection even when the text repeats", "[ui][part_input]") {
  using Kind = TextInputCommandKind;
  static std::function<void()> switch_tab;
  Application app([]() -> View {
    auto second = UseState(false);
    auto a = UseOfficeController();
    auto b = UseOfficeController();
    if (!a.Document()) {
      auto deck = PartDocument(true);
      auto& p = deck.AsPresentation()->slides[0].notes[0];
      p.runs[0].text = "\U0001F600a";
      p.runs[1].text = "aa";
      a.Load(deck);
      b.Load(std::move(deck));
    }
    switch_tab = [second] { second = !static_cast<bool>(second); };
    editor = second ? b : a;
    return SlideNotesView(editor);
  });
  UiTest ui(app, {.viewport = {560, 250}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  FocusPartField(ui);
  const auto first = editor;
  const auto runs = [&]() -> const auto& { return first.Document()->AsPresentation()->slides[0].notes[0].runs; };
  SendFieldInput(ui, {.kind = Kind::SetSelection, .selection_after = TextSelection{3, 3}});
  SendFieldInput(ui, {.kind = Kind::CommitText, .text = "a"});
  REQUIRE(runs().size() == 2);
  CHECK(runs()[0].text == "\U0001F600aa");
  CHECK(runs()[1].text == "aa");
  SendFieldInput(ui, {.kind = Kind::DeleteSurrounding, .delete_before = 1});
  REQUIRE(runs().size() == 2);
  CHECK(runs()[0].text == "\U0001F600a");
  CHECK(runs()[1].text == "aa");
  SendFieldInput(ui, {.kind = Kind::UpdateComposition, .target = TextRange{3, 4}, .text = "xx"});
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput()->composition);
  CHECK(first.UndoCount() == 2);
  SendFieldInput(ui, {.kind = Kind::UpdateComposition, .target = TextRange{3, 4}, .text = "x"});
  switch_tab();
  ui.Pump();
  CHECK(first.UndoCount() == 3);
  REQUIRE(runs().size() == 2);
  CHECK(runs()[1].italic);
  CHECK(runs()[1].text == "xa");
  CHECK_FALSE(editor.IsDirty());
  CHECK(ui.Find(UiSelector::Type<TextField>()).All()[0].value == "\U0001F600aaa");
  switch_tab();
  ui.Pump();
  CHECK(ui.Find(UiSelector::Type<TextField>()).All()[0].value == "\U0001F600axa");
  switch_tab = {};
}

TEST_CASE("Surrounding deletion preserves the selected rich text in notes", "[ui][part_input]") {
  using Kind = TextInputCommandKind;
  Application app(NotesEditor);
  UiTest ui(app, {.viewport = {540, 320}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  FocusPartField(ui);
  SendFieldInput(ui, {.kind = Kind::SetSelection, .selection_after = TextSelection{5, 1}});
  SendFieldInput(ui, {.kind = Kind::DeleteSurrounding, .delete_before = 1, .delete_after = 1});
  const auto& runs = editor.Document()->AsPresentation()->slides[0].notes[0].runs;
  CHECK(editor.UndoCount() == 1);
  REQUIRE(runs.size() == 2);
  CHECK(runs[0].text == "bc");
  CHECK(runs[0].bold);
  CHECK(runs[1].text == "DE");
  CHECK(runs[1].italic);
  CHECK(ui.ActiveTextInput()->selection == TextSelection{4, 0});
}

TEST_CASE("Double clicking a page margin focuses the matching Word field and releases the body", "[ui][word][part_input]") {
  using Kind = TextInputCommandKind;
  for (const auto device : {PointerDeviceKind::Mouse, PointerDeviceKind::Touch}) {
    CAPTURE(device);
    Application app([]() -> View {
      editor = UseOfficeController();
      if (!editor.Document()) {
        auto doc = OfficeDocument::CreateWord("Body");
        auto& w = *doc.AsWord();
        w.different_first_page = true;
        w.first_page_header_text = "First";
        w.first_page_footer_text = "Last";
        w.header_text = "Normal";
        editor.Load(std::move(doc));
        editor.Word().SetLayoutMode(WordLayoutMode::PageLayout);
      }
      return WordCanvasView(editor, {.show_ruler = false, .page_width = 520});
    });
    UiTest ui(app, {.viewport = {1000, 1000}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    auto open = [&](float y, HeaderFooterEditTarget target) {
      ui.TapAt({460, y}, {.device_kind = device});
      ui.TapAt({460, y}, {.device_kind = device});
      ui.Pump();
      REQUIRE(editor.Word().HeaderFooterEditMode() == target);
      const auto fields = ui.Find(UiSelector::Type<TextField>()).All();
      REQUIRE(fields.size() == 2);
      REQUIRE(fields[target == HeaderFooterEditTarget::Footer ? 1 : 0].focused);
    };
    open(38, HeaderFooterEditTarget::Header);
    SendFieldInput(ui, {.kind = Kind::UpdateComposition, .text = "X"});
    CHECK_FALSE(editor.IsDirty());
    SendFieldInput(ui, {.kind = Kind::FinishComposition});
    CHECK(editor.Document()->AsWord()->first_page_header_text == "FirstX");
    CHECK(editor.Document()->AsWord()->header_text == "Normal");
    ui.PressKey(Key::Escape);
    ui.Pump();
    CHECK(editor.Word().HeaderFooterEditMode() == HeaderFooterEditTarget::None);
    open(730, HeaderFooterEditTarget::Footer);
    SendFieldInput(ui, {.kind = Kind::CommitText, .text = "Z"});
    CHECK(editor.Document()->AsWord()->first_page_footer_text == "LastZ");
    editor.Word().SetHeaderFooterEditMode(HeaderFooterEditTarget::None);
    ui.Pump();
    ui.TapAt({460, 175}, {.device_kind = PointerDeviceKind::Mouse});
    ui.Pump();
    SendFieldInput(ui, {.kind = Kind::CommitText, .text = "Y"});
    CHECK(editor.Document()->AsWord()->blocks[0].paragraph.PlainText() == "BodyY");
    CHECK(editor.Document()->AsWord()->footer_text.empty());
    CHECK(editor.UndoCount() == 3);
  }
}

void TestWordOverflow() {
  for (bool table : {false, true}) {
    auto doc = OfficeDocument::CreateWord();
    auto& block = doc.AsWord()->blocks.front();
    std::string text;
    for (int i = 0; i < 90; ++i) text.append("A line of text to wrap across pages.\n");
    if (table) {
      block.kind = BlockKind::Table;
      auto& row = block.table.rows.emplace_back();
      row.cant_split = true;
      row.cells.emplace_back().paragraphs.emplace_back().runs.emplace_back().text = text;
    } else {
      block.paragraph.heading_level = 0;
      block.paragraph.keep_lines_together = true;
      block.paragraph.runs.front().text = text;
    }
    session.Load(std::move(doc));
    session.ResetZoom();
    session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
    Application app(WordPages);
    UiTest ui(app, {.viewport = {660, 1180}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    EXPECT(session.Word().PageCount() >= 2);
    ui.TapAt({252, 770});
    ui.Pump();
    EXPECT(session.Word().ActivePage() == 2);
  }
}

void CreateLocalizedDocuments() {
  const auto budget = OfficeController::CreateDocumentFromTemplate(DocumentTemplate::BudgetSheet);
  EXPECT(budget.AsWorkbook()->sheets.front().name == "预算");
  auto workbook = OfficeDocument::CreateWorkbook();
  EXPECT(workbook.AsWorkbook()->sheets.front().name == "工作表1");
  EXPECT(workbook.AddWorksheet({}) == 1);
  EXPECT(workbook.AsWorkbook()->sheets.back().name == "工作表2");
  auto localized = OfficeController::CreateDocumentFromTemplate(DocumentTemplate::BusinessReport);
  EXPECT(localized.Metadata().title == "季度业务报告");
  EXPECT(localized.AsWord()->header_text == localized.Metadata().title);
  OfficeController word(std::move(localized));
  const auto table = word.Word().InsertTable(2, 2).value();
  EXPECT(word.Document()->AsWord()->blocks[table].table.rows[1].cells[1].PlainText() == "单元格 1,2");

  editor.Load(OfficeController::CreateDocumentFromTemplate(DocumentTemplate::PitchDeck));
  auto slides = editor.Presentation();
  EXPECT(slides.AddShape(SlideShapeKind::Rectangle, "User text"));
  EXPECT(slides.AddShape(SlideShapeKind::Rectangle));
  slides.SetTransition(SlideTransitionEffect::Fade);
  slides.SetPresenterViewMode(true);
  slides.SetPresenting(true);
}

View LocalizedEditor() {
  editor = UseOfficeController();
  if (editor.Document()) return OfficeView(editor);
  return Text("Create").With(Frame{.width = 120.0F, .height = 40.0F}).OnClick(CreateLocalizedDocuments);
}

void TestOfficeLocalization() {
  const auto report = OfficeController::CreateDocumentFromTemplate(DocumentTemplate::BusinessReport);
  EXPECT(report.Metadata().title == "Quarterly Business Report");

  Application app(LocalizedEditor);
  UiTest ui(app, {.viewport = {1440, 860}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.UpdateResourceConfiguration({.locale = Locale::FromLanguageTag("zh-CN")});
  ui.Pump();
  ui.Find(UiSelector::Text("Create")).Tap();
  ui.Pump();
  const auto zh = ui.CaptureSnapshot().ToString();
  EXPECT(zh.find("演讲者备注") != std::string::npos);
  EXPECT(zh.find("下一张幻灯片") != std::string::npos);
  EXPECT(zh.find("淡出") != std::string::npos);
  ui.UpdateResourceConfiguration({.locale = Locale::FromLanguageTag("en-US")});
  ui.Pump();
  const auto en = ui.CaptureSnapshot().ToString();
  EXPECT(en.find("SPEAKER NOTES") != std::string::npos);
  EXPECT(en.find("演讲者备注") == std::string::npos);
  EXPECT(editor.Document()->Metadata().title == "产品推介");
  const auto& elements = editor.Document()->AsPresentation()->slides.front().elements;
  EXPECT(elements.front().paragraphs.front().PlainText() == "User text");
  EXPECT(elements.back().paragraphs.front().PlainText() == "流程步骤");
  EXPECT(OfficeDocument::CreateWorkbook().AsWorkbook()->sheets.front().name == "Sheet1");
}

void TestLocalizedCanvasLabels() {
  auto check = [](OfficeDocument doc, std::string_view translated, std::string_view original) {
    session.Load(std::move(doc));
    session.ResetZoom();
    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 800}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    EXPECT(ui.CaptureSnapshot().ToString().find(original) != std::string::npos);
    ui.UpdateResourceConfiguration({.locale = Locale::FromLanguageTag("zh-CN")});
    ui.Pump();
    const auto zh = ui.CaptureSnapshot().ToString();
    EXPECT(zh.find(translated) != std::string::npos);
    EXPECT(zh.find(original) == std::string::npos);
  };

  auto book = OfficeDocument::CreateWorkbook();
  OfficeChart chart{.kind = ChartKind::Line, .categories = {"A", "B"}, .values = {10, 5},
                    .anchor_x_pt = 20, .anchor_y_pt = 30};
  chart.show_legend = true;
  chart.series_name = "Custom";
  chart.extra_series.push_back({"", {20, 12}, "146C94"});
  book.AsWorkbook()->sheets.front().charts.push_back(chart);
  check(std::move(book), "系列 2", "Series 2");

  auto word = OfficeDocument::CreateWord();
  word.AsWord()->blocks.push_back(DocumentBlock{.kind = BlockKind::Toc, .toc = {.title = {}}});
  check(std::move(word), "目录", "Table of Contents");
}

void TestEmbeddedCharts() {
  auto check = [](OfficeDocument doc, std::string_view label) {
    session.Load(std::move(doc));
    session.ResetZoom();
    for (bool compact : {false, true}) {
      Application app(compact ? +[]() -> View { return HuxerDarkTheme(Workspace()); } : Workspace);
      UiTest ui(app, {.viewport = compact ? Size{560, 640} : Size{1200, 800},
                      .resource_provider = std::make_shared<OfficeResources>()});
      ui.Pump();
      EXPECT(ui.CaptureSnapshot().ToString().find(label) != std::string::npos);
    }
  };

  OfficeChart chart{.kind = ChartKind::Bar, .categories = {"East", "West"}, .values = {10, -5},
                    .anchor_x_pt = 20, .anchor_y_pt = 30, .show_data_labels = true};
  auto word = OfficeDocument::CreateWord();
  word.AsWord()->blocks.push_back(DocumentBlock{.kind = BlockKind::Chart, .chart = chart});
  check(std::move(word), "East");

  auto book = OfficeDocument::CreateWorkbook();
  chart.kind = ChartKind::Line;
  chart.series_name = "Actual";
  chart.extra_series.push_back({"Forecast", {20, 12, 10}, "146C94"});
  book.AsWorkbook()->sheets.front().charts.push_back(chart);
  check(std::move(book), "Forecast");

  auto slides = OfficeDocument::CreatePresentation();
  chart.kind = ChartKind::Pie;
  chart.values = {2, 3};
  slides.AsPresentation()->slides.front().elements.push_back(
      SlideElement{.kind = SlideElementKind::Chart, .width_pt = 400, .height_pt = 200, .chart = chart});
  check(std::move(slides), "East 40%");
}

void TestGridDimensions() {
  session.Load(OfficeDocument::CreateWorkbook());
  session.ResetZoom();
  session.Spreadsheet().SelectCell(4, 4);
  Application app(CustomGrid);
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({250, 78});
  EXPECT(session.Spreadsheet().ActiveCellSelection().Address() == "A1");
  ui.TapAt({355, 110});
  EXPECT(session.Spreadsheet().ActiveCellSelection().Address() == "B2");
}

void TestGridScroll() {
  session.Load(OfficeDocument::CreateWorkbook());
  Application app(CustomGrid);
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const Point cell{180, 66};
  auto check = [&](float dx, float dy, bool shift, std::string_view address) {
    ui.SendScroll({.position = cell, .delta_x = dx, .delta_y = dy, .modifiers = {.shift = shift}});
    ui.Pump();
    ui.TapAt(cell);
    EXPECT(session.Spreadsheet().ActiveCellSelection().Address() == address);
  };
  check(0, 88, false, "A3");
  check(180, 0, false, "B3");
  check(0, -44, false, "B2");
  check(0, -180, true, "A2");

  // 2D trackpad gesture + momentum + Cancel (Cancel must discard remaining movement)
  ui.SendScroll({.position = cell, .kind = ScrollInputKind::Gesture, .phase = ScrollPhase::Begin});
  ui.SendScroll({.position = cell, .delta_x = 180, .delta_y = 44,
                 .kind = ScrollInputKind::Gesture, .phase = ScrollPhase::Update});
  ui.SendScroll({.position = cell, .kind = ScrollInputKind::Gesture, .phase = ScrollPhase::End,
                 .platform_momentum = true});
  ui.SendScroll({.position = cell, .delta_y = 44,
                 .kind = ScrollInputKind::Momentum, .phase = ScrollPhase::Begin});
  ui.SendScroll({.position = cell, .delta_y = 440,
                 .kind = ScrollInputKind::Momentum, .phase = ScrollPhase::Cancel});
  ui.Pump();
  ui.TapAt(cell);
  EXPECT(session.Spreadsheet().ActiveCellSelection().Address() == "B4");
}

TEST_CASE("Rich cell layout measures mixed runs and wraps at the displayed width", "[ui][spreadsheet][cell_layout]") {
  auto measurer = TextMeasurer::Create();
  REQUIRE(measurer);
  const TextStyle base{Font::System(12), Color::Black()};
  OfficeRun large{.text = "W\u4E2D\U0001F600"};
  large.font_size_pt = 24;
  const std::vector<OfficeRun> runs{large, {.text = " small words", .italic = true}};
  const auto text = large.text + runs.back().text;
  const auto rich = internal::LayoutCellText(*measurer, text, runs, base, 480, {}, 1);
  const auto plain = internal::LayoutCellText(*measurer, text, {}, base, 480, {}, 1);
  CHECK(rich.CaretRect({4}).x > plain.CaretRect({4}).x);
  CHECK(rich.NextCaretOffset(2) == 4);
  const auto caret = rich.CaretRect({4});
  CHECK(rich.HitTest({caret.x, caret.y + caret.height / 2}).offset == 4);
  const auto wrapped = internal::LayoutCellText(*measurer, text, runs, base, 90, {.wrap = TextWrap::Word}, 1);
  CHECK(wrapped.Lines().size() > 1);
  CHECK(wrapped.Metrics().size.height > rich.Metrics().size.height);
}

TEST_CASE("Rich cell hit testing and atomic input batches", "[ui][spreadsheet][grid_edit]") {
  static float first_width;
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      editor.Load(OfficeDocument::CreateWorkbook());
      OfficeRun large{.text = "W\U0001F600", .bold = true};
      large.font_size_pt = 24;
      editor.Spreadsheet().SetActiveCellRichRuns({large, {.text = " small", .italic = true}});
      editor.SetThemeMode(OfficeThemeMode::Dark);
    }
    const auto& cell = *editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
    auto layout = internal::LayoutCellText(UseTextMeasurer(), cell.raw_value, cell.rich_runs,
                                          {Font::System(14), Color::White()}, 225, {}, 1);
    first_width = layout.CaretRect({1}).x;
    return SpreadsheetGridView(editor, {.row_height = 60, .default_col_width = 230, .row_header_width = 60});
  });
  UiTest ui(app, {.viewport = {480, 360}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({120, 90});
  ui.PressKey(Key::F2);
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  const auto id = ui.ActiveTextInput()->session_id;
  const auto bounds = ui.Find(UiSelector::Key("office.sheet.editor")).One().bounds;
  const Point start{bounds.x + 3, bounds.y + bounds.height / 2};
  ui.TapAt({start.x + first_width, start.y}, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  CHECK(ui.ActiveTextInput()->selection.active == 1);
  ui.Pump(std::chrono::milliseconds(650));
  ui.Drag(start, {start.x + 200, start.y}, {.segments = 4, .pointer = {.device_kind = PointerDeviceKind::Mouse}});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection.anchor == 0);
  CHECK(ui.ActiveTextInput()->selection.active == 9);
  ui.TapAt(start, {.device_kind = PointerDeviceKind::Touch});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput()->selection.Range() == TextRange{0, 0});
  using Kind = TextInputCommandKind;
  auto send = [&](std::vector<TextInputCommand> commands, TextInputResultCode expected = TextInputResultCode::Ok) {
    const auto result = ui.SendTextInput({id, std::move(commands)});
    REQUIRE(result.result_code == expected);
    ui.Pump();
  };
  const auto* edit = internal::ControllerAccess::CellEdit(editor);
  REQUIRE(edit);
  const auto original = edit->rich_runs;
  send({{.kind = Kind::CommitText, .text = "X"},
        {.kind = Kind::SetSelection, .selection_after = TextSelection{3, 3}}}, TextInputResultCode::Rejected);
  CHECK(edit->rich_runs == original);
  CHECK(edit->value.text == "W\U0001F600 small");
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{1, 3}},
        {.kind = Kind::BeginComposition, .target = TextRange{1, 3}},
        {.kind = Kind::UpdateComposition, .text = "ni"}});
  send({{.kind = Kind::UpdateComposition, .coordinate_space = TextInputCoordinateSpace::Composition,
         .target = TextRange{0, 2}, .text = "\u4F60"}});
  CHECK(edit->value.text == "W\u4F60 small");
  send({{.kind = Kind::CancelComposition}});
  CHECK(edit->value.selection == TextSelection{1, 3});
  CHECK(edit->rich_runs == original);
  ui.PressKey(Key::ArrowRight);
  ui.PressKey(Key::Backspace);
  ui.Pump();
  CHECK(edit->value.text == "W small");
  REQUIRE(edit->rich_runs.size() == 2);
  CHECK(edit->rich_runs.front().bold);
  CHECK(edit->rich_runs.back().italic);
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{3, 4}},
        {.kind = Kind::DeleteSurrounding, .delete_before = 1}}, TextInputResultCode::Rejected);
  CHECK(edit->rich_runs == original);
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{3, 4}},
        {.kind = Kind::DeleteSurrounding, .delete_before = 1, .delete_after = 1,
         .delete_unit = TextInputUnit::UnicodeCodePoint}});
  CHECK(edit->value.text == "W mall");
  CHECK(edit->value.selection.Range() == TextRange{1, 2});
  REQUIRE(edit->rich_runs.size() == 2);
  CHECK(edit->rich_runs.front().text == "W");
  CHECK(edit->rich_runs.back().text == " mall");
  CHECK(edit->rich_runs.back().italic);
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(internal::ControllerAccess::CellEdit(editor));
}

TEST_CASE("Cell formatting, typing and undo share a draft without changing document history", "[ui][spreadsheet][cell_style]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      auto doc = OfficeDocument::CreateWorkbook();
      doc.AsWorkbook()->sheets.front().SetCellInput(1, 1, "AlphaBeta");
      editor.Load(std::move(doc));
    }
    return Column {
      SpreadsheetFormulaBar(editor),
      SpreadsheetGridView(editor, {.row_height = 44, .default_col_width = 180, .row_header_width = 90}),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  });
  UiTest ui(app, {.viewport = {820, 510}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({180, 94});
  ui.PressKey(Key::F2);
  ui.Pump();
  using Access = internal::ControllerAccess;
  using Kind = TextInputCommandKind;
  const auto sheet = editor.Spreadsheet();
  const auto* edit = Access::CellEdit(editor);
  REQUIRE(edit);
  auto send = [&](std::vector<TextInputCommand> commands) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, std::move(commands)});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{9, 5}}});
  const auto revision = Access::CellEditRevision(editor);
  ui.PressKey(Key::B, {.control = true});
  ui.Pump();
  REQUIRE(edit->rich_runs.size() == 2);
  CHECK(editor.IsDirty());
  CHECK(Access::CellEditRevision(editor) > revision);
  CHECK(edit->rich_runs[0].text == "Alpha");
  CHECK_FALSE(edit->rich_runs[0].bold);
  CHECK(edit->rich_runs[1].bold);
  CHECK(Access::CanStepHistory(editor, false));
  CHECK_FALSE(editor.CanUndo());
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK_FALSE(editor.IsDirty());
  CHECK(edit->rich_runs.empty());
  CHECK(edit->value.selection == TextSelection{9, 5});
  ui.PressKey(Key::Y, {.control = true});
  ui.PressKey(Key::I, {.control = true});
  ui.PressKey(Key::U, {.control = true});
  REQUIRE(sheet.SetActiveCellFontFamily("Consolas"));
  REQUIRE(sheet.SetActiveCellFontSize(20));
  REQUIRE(sheet.SetActiveCellTextColor("336699"));
  ui.Pump();
  REQUIRE(edit->rich_runs.size() == 2);
  const auto style = edit->ActiveStyle();
  CHECK(style.bold);
  CHECK(style.italic);
  CHECK(style.underline);
  CHECK(style.font_family == "Consolas");
  CHECK(style.font_size_pt == 20);
  CHECK(style.color_rgb == "336699");
  CHECK(edit->rich_runs.front().color_rgb.empty());
  CHECK(editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1)->rich_runs.empty());
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{5, 5}}});
  CHECK_FALSE(edit->ActiveStyle().bold);
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{6, 5}}});
  CHECK(edit->ActiveStyle().bold);
  send({{.kind = Kind::CommitText, .text = "X"}});
  CHECK(edit->rich_runs.back().text == "Xeta");
  CHECK(edit->rich_runs.back().bold);
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(edit->value.selection == TextSelection{6, 5});
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{0, 0}}});
  REQUIRE(sheet.ToggleActiveCellItalic());
  send({{.kind = Kind::UpdateComposition, .text = "ni"}});
  CHECK_FALSE(Access::CanStepHistory(editor, false));
  send({{.kind = Kind::CommitText, .text = "\u4F60"}});
  REQUIRE(edit->rich_runs.size() == 3);
  CHECK(edit->rich_runs.front().text == "\u4F60");
  CHECK(edit->rich_runs.front().italic);
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(edit->value.text == "AlphaBeta");
  CHECK(edit->ActiveStyle().italic);
  CHECK_FALSE(edit->value.composition);
  ui.PressKey(Key::Enter);
  ui.Pump();
  REQUIRE_FALSE(Access::CellEdit(editor));
  CHECK(editor.UndoCount() == 1);
  REQUIRE(editor.Undo());
  CHECK(editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1)->rich_runs.empty());
  REQUIRE(editor.Redo());
  const auto* cell = editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(cell->rich_runs.size() == 2);
  CHECK(cell->rich_runs.back().font_size_pt == 20);
}

TEST_CASE("Cell style-only saves preserve literal strings and ignore numeric and formula drafts", "[ui][spreadsheet][cell_style]") {
  using Access = internal::ControllerAccess;
  OfficeController ctrl;
  ctrl.Load(OfficeDocument::CreateWorkbook());
  auto sheet = ctrl.Spreadsheet();
  REQUIRE(sheet.SetActiveCellRichRuns({{.text = "001", .bold = true}}));
  const auto original = ctrl.SaveToBytes();
  REQUIRE(original.Succeeded());
  auto loaded = OfficeDocument::Open(original.Value());
  REQUIRE(loaded.Succeeded());
  ctrl.Load(std::move(loaded.Value()));
  auto selected = TextEditingValue::FromText("001");
  selected.selection = {0, 2};
  Access::UpdateCellEdit(ctrl, selected, internal::CellEditSource::Grid);
  REQUIRE(sheet.SetActiveCellTextColor("AA1100"));
  REQUIRE(ctrl.IsDirty());
  auto check = [](const OfficeDocument& doc) {
    const auto* cell = doc.AsWorkbook()->sheets.front().CellAt(1, 1);
    REQUIRE(cell);
    CHECK(cell->type == CellValueType::String);
    CHECK(cell->raw_value == "001");
    REQUIRE(cell->rich_runs.size() == 2);
    CHECK(cell->rich_runs.front().text == "00");
    CHECK(cell->rich_runs.front().color_rgb == "AA1100");
    CHECK(cell->rich_runs.back().color_rgb.empty());
  };
  const auto bytes = ctrl.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  check(reopened.Value());
  internal::TemporaryFile recovery(File(std::filesystem::temp_directory_path().u8string()), "xlsx");
  REQUIRE(ctrl.SaveRecoveryDraft(recovery.file).Succeeded());
  const auto recovered = OfficeDocument::Open(recovery.file);
  REQUIRE(recovered.Succeeded());
  check(recovered.Value());
  CHECK_FALSE(ctrl.CanUndo());
  REQUIRE(Access::CommitCellEdit(ctrl));
  check(*ctrl.Document());
  CHECK(ctrl.UndoCount() == 1);
  REQUIRE(ctrl.Undo());
  CHECK(ctrl.Document()->AsWorkbook()->sheets.front().CellAt(1, 1)->rich_runs.size() == 1);
  for (const auto* input : {"=1+2", "123", "TRUE"}) {
    Access::UpdateCellEdit(ctrl, TextEditingValue::FromText(input), internal::CellEditSource::Overwrite);
    CHECK_FALSE(sheet.ToggleActiveCellBold());
    CHECK_FALSE(sheet.SetActiveCellFontSize(14));
    CHECK(Access::StepHistory(ctrl, false));
    CHECK_FALSE(Access::CellEdit(ctrl)->Changed());
    CHECK_FALSE(Access::StepHistory(ctrl, false));
    Access::CancelCellEdit(ctrl);
  }
}

TEST_CASE("Ribbon and formula bar keep the grid draft, character selection and undo history", "[ui][spreadsheet][cell_style]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      auto doc = OfficeDocument::CreateWorkbook();
      doc.AsWorkbook()->sheets.front().SetCellInput(1, 1, "left right");
      editor.Load(std::move(doc));
    }
    return Column {
      OfficeRibbonView(editor),
      SpreadsheetFormulaBar(editor),
      SpreadsheetGridView(editor, {.row_height = 44, .default_col_width = 180, .row_header_width = 90}).Key("grid"),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  });
  UiTest ui(app, {.viewport = {1440, 800}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto bounds = ui.Find(UiSelector::Key("grid")).One().bounds;
  ui.TapAt({bounds.x + 180, bounds.y + 66});
  ui.PressKey(Key::F2);
  ui.Pump();
  using Access = internal::ControllerAccess;
  using Kind = TextInputCommandKind;
  auto select = [&](TextSelection selection) {
    REQUIRE(ui.ActiveTextInput());
    auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, {
        {.kind = Kind::SetSelection, .selection_after = selection}}});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  select({5, 10});
  const auto id = ui.ActiveTextInput()->session_id;
  ui.Find(UiSelector::Text("I")).Tap();
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->session_id == id);
  const auto* edit = Access::CellEdit(editor);
  REQUIRE(edit);
  REQUIRE(edit->rich_runs.size() == 2);
  CHECK(edit->rich_runs.back().italic);
  CHECK(edit->value.selection == TextSelection{5, 10});
  CHECK(editor.CopySelectionText() == "right");
  select({0, 4});
  REQUIRE(editor.PasteRichAtSelection("right"));
  ui.Pump();
  REQUIRE(edit->rich_runs.size() == 3);
  CHECK(edit->rich_runs.front().italic);
  CHECK(edit->value.text == "right right");
  select({0, 5});
  CHECK(editor.CutSelectionText() == "right");
  ui.Pump();
  CHECK(edit->value.text == " right");
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(edit->value.text == "right right");
  ui.Find(UiSelector::Key("office.sheet.formula")).Tap();
  ui.Pump();
  select({0, 5});
  REQUIRE_FALSE(edit->in_grid);
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(edit->value.text == "left right");
  CHECK_FALSE(editor.CanUndo());
  REQUIRE(edit->rich_runs.size() == 2);
  CHECK(edit->rich_runs.back().italic);
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(Access::CellEdit(editor));
  CHECK_FALSE(editor.IsDirty());
}

TEST_CASE("Grid editing follows the cell and preserves selection while scrolling", "[ui][spreadsheet][grid_edit]") {
  session.Load(OfficeDocument::CreateWorkbook());
  session.ResetZoom();
  Application app(CustomGrid);
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  const Point b4{360, 198};
  ui.TapAt(b4);
  ui.TapAt(b4);
  ui.Pump();
  const auto input = ui.ActiveTextInput();
  REQUIRE(input);
  const auto result = ui.SendTextInput({input->session_id, {
      {.kind = TextInputCommandKind::CommitText, .text = "draft"},
      {.kind = TextInputCommandKind::SetSelection, .selection_after = TextSelection{1, 4}},
  }});
  REQUIRE(result.result_code == TextInputResultCode::Ok);
  ui.Pump();

  auto field = ui.Find(UiSelector::Key("office.sheet.editor"));
  auto bounds = field.One().bounds;
  CHECK(office_test::Near(bounds.x, 270));
  CHECK(office_test::Near(bounds.y, 176));
  ui.SendScroll({.position = b4, .delta_y = 88});
  ui.Pump();
  CHECK(office_test::Near(field.One().bounds.y, 88));
  ui.SendScroll({.position = {580, 320}, .delta_y = 220});
  ui.Pump();
  CHECK(session.Spreadsheet().ActiveCellSelection().Address() == "B4");
  CHECK(session.Spreadsheet().ActiveFormulaBarText().empty());
  CHECK(session.Spreadsheet().ActiveFormulaDraft() == "draft");
  ui.SendScroll({.position = {580, 320}, .delta_y = -308});
  ui.Pump();
  CHECK(office_test::Near(field.One().bounds.y, 176));
  const auto restored = ui.ActiveTextInput();
  REQUIRE(restored);
  CHECK(restored->session_id == input->session_id);
  CHECK(restored->selection == TextSelection{1, 4});
  ui.TapAt({565, 240});
  ui.Pump();
  CHECK(session.Spreadsheet().ActiveCellSelection().Address() == "C5");
  CHECK_FALSE(ui.ActiveTextInput());
  const auto* cell = session.Document()->AsWorkbook()->sheets.front().CellAt(4, 2);
  REQUIRE(cell);
  CHECK(cell->FormulaBarText() == "draft");
  session.Undo();
  CHECK_FALSE(session.Document()->AsWorkbook()->sheets.front().CellAt(4, 2));
}

TEST_CASE("Grid editing shares references with the formula bar", "[ui][spreadsheet][grid_edit]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) editor.Load(OfficeDocument::CreateWorkbook());
    return Column {
      SpreadsheetFormulaBar(editor),
      SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F}),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  });
  UiTest ui(app, {.viewport = {800, 510}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({180, 94});
  ui.PressKey(Key::F2);
  ui.Pump();
  auto input = ui.ActiveTextInput();
  REQUIRE(input);
  ui.SendTextInput({input->session_id, {{.kind = TextInputCommandKind::CommitText, .text = "="}}});
  ui.Pump();
  ui.TapAt({360, 138});
  ui.Pump();
  CHECK(editor.Spreadsheet().ActiveCellSelection().Address() == "A1");
  CHECK(editor.Spreadsheet().ActiveFormulaDraft() == "=B2");
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 3});
  ui.PressKey(Key::Tab);
  ui.Pump();
  CHECK(editor.Spreadsheet().ActiveCellSelection().Address() == "B1");
  const auto* cell = editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(cell);
  CHECK(cell->formula == "B2");
  ui.PressKey(Key::F2);
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput());
  CHECK(editor.Spreadsheet().ActiveCellSelection().Address() == "B1");
  CHECK(editor.Spreadsheet().ActiveFormulaDraft().empty());
}

TEST_CASE("Grid and formula bar edits preserve rich text through recovery and save", "[ui][spreadsheet][rich_cell]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      editor.Load(OfficeDocument::CreateWorkbook());
      editor.Spreadsheet().SetActiveCellRichRuns({{.text = "Alpha", .bold = true}, {.text = "Beta", .italic = true}});
    }
    return Column {
      SpreadsheetFormulaBar(editor),
      SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F}),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  });
  UiTest ui(app, {.viewport = {800, 510}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto sheet = editor.Spreadsheet();
  auto check = [](const OfficeDocument& doc, const std::string& first, const std::string& second) {
    const auto* cell = doc.AsWorkbook()->sheets.front().CellAt(1, 1);
    REQUIRE(cell);
    CHECK(cell->FormulaBarText() == first + second);
    REQUIRE(cell->rich_runs.size() == 2);
    CHECK(cell->rich_runs.front().text == first);
    CHECK(cell->rich_runs.front().bold);
    CHECK(cell->rich_runs.back().text == second);
    CHECK(cell->rich_runs.back().italic);
  };
  auto send = [&](std::vector<TextInputCommand> commands) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, std::move(commands)});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  using Kind = TextInputCommandKind;
  const auto undo = editor.UndoCount();
  ui.TapAt({180, 94});
  ui.PressKey(Key::F2);
  ui.Pump();
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{5, 9}},
        {.kind = Kind::CommitText, .text = "New"}});
  auto bytes = editor.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto snapshot = OfficeDocument::Open(bytes.Value());
  REQUIRE(snapshot.Succeeded());
  check(snapshot.Value(), "Alpha", "New");
  check(*editor.Document(), "Alpha", "Beta");
  CHECK(editor.UndoCount() == undo);
  send({{.kind = Kind::BeginComposition, .target = TextRange{8, 8}},
        {.kind = Kind::UpdateComposition, .text = "ni"}});
  internal::TemporaryFile recovery(File(std::filesystem::temp_directory_path().u8string()), "xlsx");
  REQUIRE(editor.SaveRecoveryDraft(recovery.file).Succeeded());
  auto recovered = OfficeDocument::Open(recovery.file);
  REQUIRE(recovered.Succeeded());
  check(recovered.Value(), "Alpha", "New");
  send({{.kind = Kind::CommitText, .text = "\u4f60"}});
  ui.PressKey(Key::Enter);
  ui.Pump();
  check(*editor.Document(), "Alpha", "New\u4f60");
  REQUIRE(editor.UndoCount() == undo + 1);
  REQUIRE(editor.Undo());
  check(*editor.Document(), "Alpha", "Beta");
  REQUIRE(editor.Redo());
  check(*editor.Document(), "Alpha", "New\u4f60");
  sheet.SelectCell(1, 1);
  ui.Pump();
  ui.Find(UiSelector::Key("office.sheet.formula")).Tap();
  ui.Pump();
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{5, 0}},
        {.kind = Kind::CommitText, .text = "\U0001F600"}});
  REQUIRE(editor.Save(recovery.file).Succeeded());
  auto saved = OfficeDocument::Open(recovery.file);
  REQUIRE(saved.Succeeded());
  check(saved.Value(), "\U0001F600", "New\u4f60");
  CHECK_FALSE(editor.IsDirty());
}

TEST_CASE("Type-to-replace removes run formatting and Escape restores it", "[ui][spreadsheet][rich_cell]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      editor.Load(OfficeDocument::CreateWorkbook());
      editor.SetThemeMode(OfficeThemeMode::Dark);
      editor.Spreadsheet().SetActiveCellRichRuns({{.text = "5", .bold = true}});
      editor.Spreadsheet().SetActiveCellFillColor("336699");
    }
    return SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F});
  });
  UiTest ui(app, {.viewport = {400, 420}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({180, 66});
  auto type = [&] {
    ui.SendKey(KeyEvent{.type = KeyEventType::Down, .key = Key::Digit5, .text = "5"});
    ui.Pump();
    REQUIRE(ui.ActiveTextInput());
  };
  auto cell = [&]() -> const OfficeCell& { return *editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1); };
  const auto undo = editor.UndoCount();
  type();
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK(cell().rich_runs.size() == 1);
  CHECK(editor.UndoCount() == undo);
  type();
  ui.PressKey(Key::Tab);
  ui.Pump();
  CHECK(cell().rich_runs.empty());
  CHECK(cell().numeric_value == 5);
  CHECK(cell().fill_rgb == "336699");
  REQUIRE(editor.Undo());
  CHECK(cell().type == CellValueType::String);
  CHECK(cell().rich_runs.size() == 1);
}

TEST_CASE("Grid copy and paste preserve the original rich cell", "[ui][spreadsheet][rich_cell]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      editor.Load(OfficeDocument::CreateWorkbook());
      editor.Spreadsheet().SetActiveCellRichRuns({{.text = "Alpha", .bold = true}, {.text = "Beta", .italic = true}});
    }
    return SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F});
  });
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({180, 66});
  ui.PressKey(Key::C, {.control = true});
  ui.Pump();
  REQUIRE(editor.HasRichClipboard());
  ui.TapAt({360, 66});
  ui.PressKey(Key::V, {.control = true});
  ui.Pump();
  const auto& sheet = editor.Document()->AsWorkbook()->sheets.front();
  REQUIRE(sheet.CellAt(1, 2));
  CHECK(sheet.CellAt(1, 2)->rich_runs == sheet.CellAt(1, 1)->rich_runs);
  CHECK(sheet.CellAt(1, 2)->raw_value == "AlphaBeta");
}

TEST_CASE("Compact formula edits target the selected occurrence in repeated text", "[ui][spreadsheet][rich_cell]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      editor.Load(OfficeDocument::CreateWorkbook());
      editor.Spreadsheet().SetActiveCellRichRuns({{.text = "A", .bold = true}, {.text = "A", .italic = true}});
    }
    return OfficeView(editor);
  });
  UiTest ui(app, {.viewport = {390, 844}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Find(UiSelector::Key("office.mobile.fx.input")).Tap();
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  using Kind = TextInputCommandKind;
  const auto id = ui.ActiveTextInput()->session_id;
  ui.SendTextInput({id, {{.kind = Kind::SetSelection, .selection_after = TextSelection{0, 1}}}});
  ui.Pump();
  ui.SendTextInput({id, {{.kind = Kind::CommitText, .text = ""}}});
  ui.Pump();
  ui.Find(UiSelector::Key("office.mobile.fx.commit")).Tap();
  ui.Pump();
  const auto* cell = editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(cell);
  CHECK(cell->raw_value == "A");
  REQUIRE(cell->rich_runs.size() == 1);
  CHECK(cell->rich_runs.front().italic);
  CHECK_FALSE(cell->rich_runs.front().bold);
}

TEST_CASE("Workbook tabs resume independent grid and formula edits", "[ui][spreadsheet][grid_edit]") {
  static std::function<void()> switch_tab;
  Application app([]() -> View {
    auto second = UseState(false);
    auto a = UseOfficeController();
    auto b = UseOfficeController();
    if (!a.Document()) a.Load(OfficeDocument::CreateWorkbook());
    if (!b.Document()) b.Load(OfficeDocument::CreateWorkbook());
    switch_tab = [second] { second = !static_cast<bool>(second); };
    editor = second ? b : a;
    return Column {
      SpreadsheetFormulaBar(editor),
      SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F}),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  });
  UiTest ui(app, {.viewport = {800, 510}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({180, 94});
  ui.PressKey(Key::F2);
  ui.Pump();
  auto edit = [&](std::string text, TextSelection selection) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, {
        {.kind = TextInputCommandKind::CommitText, .text = std::move(text)},
        {.kind = TextInputCommandKind::SetSelection, .selection_after = selection},
    }});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
    CHECK(editor.IsDirty());
    CHECK_FALSE(editor.CanUndo());
  };
  edit("first", {1, 4});
  switch_tab();
  ui.Pump();
  CHECK_FALSE(editor.IsDirty());
  CHECK(editor.Spreadsheet().ActiveFormulaDraft().empty());
  ui.Find(UiSelector::Key("office.sheet.formula")).Tap();
  ui.Pump();
  edit("second", {3, 3});
  switch_tab();
  ui.Pump();
  CHECK(editor.Spreadsheet().ActiveFormulaDraft() == "first");
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection == TextSelection{1, 4});
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(editor.IsDirty());
  CHECK_FALSE(editor.CanUndo());
  switch_tab();
  ui.Pump();
  switch_tab = {};
  CHECK(editor.Spreadsheet().ActiveFormulaDraft() == "second");
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 3});
  ui.PressKey(Key::Tab);
  ui.Pump();
  CHECK(editor.Spreadsheet().ActiveCellSelection().Address() == "B1");
  const auto* cell = editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(cell);
  CHECK(cell->FormulaBarText() == "second");
}

TEST_CASE("Cell snapshots exclude preedit and saves commit one multiline edit", "[ui][spreadsheet][grid_edit][save]") {
  static TaskScope tasks;
  Application app([]() -> View {
    tasks = UseTaskScope();
    editor = UseOfficeController();
    if (!editor.Document()) editor.Load(OfficeDocument::CreateWorkbook());
    return SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F});
  });
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({360, 198});
  ui.PressKey(Key::F2);
  ui.Pump();
  using Kind = TextInputCommandKind;
  auto send = [&](std::vector<TextInputCommand> commands) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, std::move(commands)});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  send({{.kind = Kind::CommitText, .text = "first"}});
  ui.PressKey(Key::Enter, {.alt = true});
  ui.Pump();
  send({{.kind = Kind::CommitText, .text = "second"}});
  send({{.kind = Kind::BeginComposition, .target = TextRange{12, 12}},
        {.kind = Kind::UpdateComposition, .text = "ni"}});
  const File directory(std::filesystem::temp_directory_path().u8string());
  internal::TemporaryFile recovery(directory, "xlsx");
  internal::TemporaryFile destination(directory, "xlsx");
  auto check_cell = [](const OfficeResult<OfficeDocument>& doc, const std::string& text) {
    REQUIRE(doc.Succeeded());
    const auto* cell = doc->AsWorkbook()->sheets.front().CellAt(4, 2);
    REQUIRE(cell);
    CHECK(cell->FormulaBarText() == text);
  };
  const auto bytes = editor.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  check_cell(OfficeDocument::Open(bytes.Value()), "first\nsecond");
  REQUIRE(editor.SaveRecoveryDraft(recovery.file).Succeeded());
  check_cell(OfficeDocument::Open(recovery.file), "first\nsecond");
  CHECK_FALSE(editor.Save(destination.file).Succeeded());
  CHECK_FALSE(destination.file.Exists());
  CHECK(editor.IsDirty());
  CHECK_FALSE(editor.CanUndo());
  CHECK(editor.Spreadsheet().ActiveFormulaBarText().empty());
  CHECK(editor.Spreadsheet().ActiveFormulaDraft() == "first\nsecondni");
  send({{.kind = Kind::CommitText, .text = "\u4f60"}});
  std::optional<OfficeResult<void>> result;
  tasks.Launch([&]() -> Task<void> {
    result = co_await editor.SaveAsync(destination.file);
  });
  ui.PumpUntil([&] {
    if (!result) std::this_thread::sleep_for(std::chrono::milliseconds(1));
    return result.has_value();
  }, {.timeout = std::chrono::seconds(10), .step = std::chrono::milliseconds(2)});
  REQUIRE(result->Succeeded());
  check_cell(OfficeDocument::Open(destination.file), "first\nsecond\u4f60");
  CHECK_FALSE(editor.IsDirty());
  CHECK(editor.Spreadsheet().ActiveFormulaDraft().empty());
  REQUIRE(editor.UndoCount() == 1);
  REQUIRE(editor.Undo());
  CHECK(editor.Document()->AsWorkbook()->sheets.front().rows.empty());
  CHECK(editor.IsDirty());
  REQUIRE(editor.Redo());
  CHECK_FALSE(editor.IsDirty());
}

TEST_CASE("Touch panning and scrollbars keep an edit on its original worksheet", "[ui][spreadsheet][grid_edit]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      editor.Load(OfficeDocument::CreateWorkbook());
      editor.Spreadsheet().AddSheet("Extras");
      editor.Spreadsheet().SetActiveSheet(0);
    }
    return Column {
      SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F}),
      SpreadsheetTabBar(editor),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  });
  UiTest ui(app, {.viewport = {800, 510}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({180, 66});
  ui.SendKey(KeyEvent{.type = KeyEventType::Down, .key = Key::Digit5, .text = "5"});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  ui.Drag({520, 340}, {520, 160}, {.segments = 5, .pointer = {.device_kind = PointerDeviceKind::Touch}});
  ui.Pump();
  CHECK(editor.Spreadsheet().ActiveFormulaDraft() == "5");
  CHECK(editor.Spreadsheet().ActiveFormulaBarText().empty());
  ui.TapAt({794, 310});
  ui.Pump();
  CHECK(editor.Spreadsheet().ActiveFormulaDraft() == "5");
  CHECK(editor.Spreadsheet().ActiveFormulaBarText().empty());
  ui.Find(UiSelector::Text("Extras")).Tap();
  ui.Pump();
  CHECK(editor.Spreadsheet().ActiveSheetIndex() == 1);
  CHECK(editor.Spreadsheet().ActiveFormulaDraft().empty());
  CHECK(editor.Spreadsheet().ActiveFormulaBarText().empty());
  const auto* cell = editor.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(cell);
  CHECK(cell->FormulaBarText() == "5");
}

TEST_CASE("A merged cell editor stays in its frozen pane at different zooms", "[ui][spreadsheet][grid_edit]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      auto book = OfficeDocument::CreateWorkbook();
      auto& sheet = book.AsWorkbook()->sheets.front();
      sheet.merged_ranges.push_back({"A1:B2", 1, 1, 2, 2});
      sheet.frozen_cols = 2;
      sheet.frozen_rows = 2;
      sheet.col_widths_pt[1] = 120;
      sheet.rows.push_back({.row_index = 1, .height_pt = 45});
      editor.Load(std::move(book));
    }
    return SpreadsheetGridView(editor, {.row_height = 44.0F, .default_col_width = 180.0F, .row_header_width = 90.0F});
  });
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({300, 120});
  ui.PressKey(Key::F2);
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  const auto field = ui.Find(UiSelector::Key("office.sheet.editor"));
  auto check = [&](float zoom) {
    const auto rect = field.One().bounds;
    CHECK(office_test::Near(rect.x, 90 * zoom));
    CHECK(office_test::Near(rect.y, 44 * zoom));
    CHECK(office_test::Near(rect.width, 300 * zoom));
    CHECK(office_test::Near(rect.height, 104 * zoom));
  };
  check(1);
  ui.SendScroll({.position = {560, 330}, .delta_y = 160});
  ui.SendScroll({.position = {560, 330}, .delta_x = 200});
  ui.Pump();
  check(1);
  ui.SendScroll({.position = {170, 90}, .delta_y = -120, .modifiers = {.control = true}});
  ui.Pump();
  REQUIRE(editor.Zoom() > 1);
  check(editor.Zoom());
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput());
}

TEST_CASE("An invalid cell draft survives a click away and can be corrected", "[ui][spreadsheet][grid_edit]") {
  auto book = OfficeDocument::CreateWorkbook();
  book.AsWorkbook()->sheets.front().validations.push_back({.allowed_values = {"Yes", "No"}});
  session.Load(std::move(book));
  session.ResetZoom();
  Application app(CustomGrid);
  UiTest ui(app, {.viewport = {800, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({180, 66});
  ui.PressKey(Key::F2);
  ui.Pump();
  auto input = ui.ActiveTextInput();
  REQUIRE(input);
  ui.SendTextInput({input->session_id, {{.kind = TextInputCommandKind::CommitText, .text = "Maybe"}}});
  ui.Pump();
  ui.TapAt({565, 240});
  ui.Pump();
  CHECK(session.Spreadsheet().ActiveCellSelection().Address() == "A1");
  CHECK(session.Spreadsheet().ActiveFormulaDraft() == "Maybe");
  CHECK(session.IsDirty());
  CHECK_FALSE(session.SaveToBytes().Succeeded());
  internal::TemporaryFile destination(File(std::filesystem::temp_directory_path().u8string()), "xlsx");
  REQUIRE(destination.file.WriteString("original"));
  CHECK_FALSE(session.Save(destination.file).Succeeded());
  CHECK_FALSE(session.SaveRecoveryDraft(destination.file).Succeeded());
  CHECK(destination.file.ReadString().Value() == "original");
  session.Spreadsheet().SelectCell(3, 2);
  CHECK(session.Spreadsheet().ActiveCellSelection().Address() == "A1");
  CHECK(session.Spreadsheet().ActiveFormulaBarText().empty());
  REQUIRE(ui.ActiveTextInput());
  ui.Find(UiSelector::Text("Yes")).Tap();
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput());
  const auto* cell = session.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
  REQUIRE(cell);
  CHECK(cell->FormulaBarText() == "Yes");
}

void TestScrollZoom() {
  for (auto doc : {OfficeDocument::CreateWord(), OfficeDocument::CreateWorkbook(), OfficeDocument::CreatePresentation()}) {
    session.Load(std::move(doc));
    session.ResetZoom();
    Application app(Workspace);
    UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.SendScroll({.position = {480, 320}, .delta_y = -120, .modifiers = {.control = true}});
    EXPECT(session.Zoom() > 1.0F);
    ui.SendScroll({.position = {480, 320}, .delta_y = 120, .modifiers = {.control = true}});
    EXPECT(office_test::Near(session.Zoom(), 1.0));
    ui.SendScroll({.position = {480, 320}, .modifiers = {.control = true},
                   .kind = ScrollInputKind::Gesture, .phase = ScrollPhase::Begin});
    ui.SendScroll({.position = {480, 320}, .delta_y = -120, .modifiers = {.control = true},
                   .kind = ScrollInputKind::Gesture, .phase = ScrollPhase::Cancel});
    EXPECT(office_test::Near(session.Zoom(), 1.0));
    ui.SendScroll({.position = {480, 320}, .modifiers = {.control = true},
                   .kind = ScrollInputKind::Gesture, .phase = ScrollPhase::Begin});
    ui.SendScroll({.position = {480, 320}, .modifiers = {.control = true},
                   .kind = ScrollInputKind::Gesture, .phase = ScrollPhase::End,
                   .platform_momentum = true});
    ui.SendScroll({.position = {480, 320}, .delta_y = -120, .modifiers = {.control = true},
                   .kind = ScrollInputKind::Momentum, .phase = ScrollPhase::Begin});
    EXPECT(office_test::Near(session.Zoom(), 1.0));
  }
}

View SearchBar() {
  return OfficeSearchBar(session);
}

void TestCommentToggle() {
  auto doc = OfficeDocument::CreateWord("Title");
  doc.AsWord()->comments.push_back({.text = "Search marker"});
  session.Load(std::move(doc));
  session.SetSearchQuery("marker", {.search_formulas = false, .search_notes = false, .max_matches = 7});
  Application app(SearchBar);
  UiTest ui(app, {.viewport = {1200, 120}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Find(UiSelector::Text("Comments")).Tap();
  ui.Pump();
  EXPECT(session.SearchMatches().size() == 1);
  ui.Find(UiSelector::Text("Aa")).Tap();
  ui.Pump();
  const auto options = session.ActiveSearchOptions();
  EXPECT(options.case_sensitive && options.search_comments && options.max_matches == 7);
  EXPECT(!options.search_notes && !options.search_formulas);
  ui.Find(UiSelector::Text("Comments")).Tap();
  EXPECT(session.SearchMatches().empty());
  session.SetSearchQuery("");
}

TEST_CASE("Only committed edits and history steps emit document changes",
          "[ui][events][scenario][C06-01][C06-02]") {
  internal::TemporaryFile target(File(std::filesystem::temp_directory_path().u8string()), "xlsx");
  events.clear();
  session = OfficeController(OfficeDocument::CreateWorkbook());
  Application app(Workspace);
  UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  session.Load(OfficeDocument::CreateWorkbook("Reloaded"));
  session.ZoomIn();
  session.SetSearchQuery("pending");
  REQUIRE(session.Save(target.file).Succeeded());
  ui.Pump();
  CHECK(events.empty());
  const auto sheet = session.Spreadsheet();
  sheet.SelectCell(3, 2);
  REQUIRE(sheet.CommitFormulaBar("=1+2"));
  CHECK((events == std::vector<std::string>{"B3", "edited", "B3 =1+2"}));
  events.clear();
  REQUIRE(session.PasteTextAtSelection("a\tb\nc\td"));
  CHECK((events == std::vector<std::string>{"B3:C4", "edited"}));
  events.clear();
  REQUIRE(session.Save(target.file).Succeeded());
  REQUIRE(session.Undo());
  REQUIRE(session.Redo());
  CHECK_FALSE(session.IsDirty());
  CHECK((events == std::vector<std::string>{"edited", "edited"}));
  events.clear();
}

TEST_CASE("Read-only canvases reject editing keys and drag mutations",
          "[ui][scenario][C06-05]") {
  for (auto format : {DocumentFormat::Docx, DocumentFormat::Xlsx, DocumentFormat::Pptx}) {
    CAPTURE(format);
    static OfficeController read_only;
    read_only = OfficeController{};
    if (format == DocumentFormat::Docx) {
      read_only.Load(OfficeDocument::CreateWord("Keep"));
    } else if (format == DocumentFormat::Xlsx) {
      read_only.Load(OfficeDocument::CreateWorkbook());
      REQUIRE(read_only.Spreadsheet().SetActiveCellRichRuns({{.text = "Keep", .bold = true}}));
      read_only.Load(*read_only.Document());
    } else {
      read_only.Load(OfficeDocument::CreatePresentation());
      REQUIRE(read_only.Presentation().AddTextBox("Keep"));
      read_only.Load(*read_only.Document());
    }
    Application app([]() -> View {
      if (read_only.Format() == DocumentFormat::Docx) return WordCanvasView(read_only, {.editable = false});
      if (read_only.Format() == DocumentFormat::Xlsx) return SpreadsheetGridView(read_only, {.editable = false});
      return SlideStageView(read_only, false);
    });
    UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.TapAt({120, 45});
    if (format == DocumentFormat::Docx) {
      read_only.Word().SetSelection(0, 0, 4);
      CHECK(read_only.CopySelectionText() == "Keep");
    } else if (format == DocumentFormat::Xlsx) {
      ui.PressKey(Key::C, {.control = true});
      REQUIRE(read_only.HasRichClipboard());
      CHECK(read_only.CopySelectionText() == "Keep");
    } else {
      read_only.Presentation().SelectElement(0);
      REQUIRE(read_only.Presentation().SelectedElementIndex() == 0);
    }
    for (auto key : {Key::X, Key::V, Key::B, Key::D}) ui.PressKey(key, {.control = true});
    ui.PressKey(Key::Delete);
    ui.PressKey(Key::A);
    ui.Drag({220, 150}, {360, 235}, {.segments = 4, .pointer = {.device_kind = PointerDeviceKind::Mouse}});
    ui.Pump();
    CHECK_FALSE(read_only.IsDirty());
    CHECK_FALSE(read_only.CanUndo());
    if (format == DocumentFormat::Docx) {
      CHECK(read_only.Document()->AsWord()->blocks.front().paragraph.PlainText() == "Keep");
    } else if (format == DocumentFormat::Xlsx) {
      const auto* cell = read_only.Document()->AsWorkbook()->sheets.front().CellAt(1, 1);
      REQUIRE(cell);
      CHECK(cell->raw_value == "Keep");
    } else {
      CHECK(read_only.Document()->AsPresentation()->slides.front().elements.size() == 1);
    }
  }
}

void TestSessionEvents() {
  events.clear();
  auto book = OfficeDocument::CreateWorkbook();
  book.AddWorksheet("Other");
  session.Load(std::move(book));
  const auto sheet = session.Spreadsheet();
  {
    Application app(Workspace);
    UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
    EXPECT(events.empty());
    sheet.SetActiveSheet(1);
    sheet.SetActiveSheet(1);
    sheet.SelectRange({{2, 2}, {4, 3}});
    sheet.SelectRange({{2, 2}, {4, 3}});
    EXPECT(!sheet.EditCell(0, 2, "invalid"));
    EXPECT(sheet.CommitFormulaBar("=1+2"));
    EXPECT((events == std::vector<std::string>{"sheet 1", "B2:C4", "edited", "B2 =1+2"}));
    events.clear();
    session.ZoomIn();
    EXPECT(session.Undo());
    EXPECT(session.Redo());
    ui.Pump();
    EXPECT((events == std::vector<std::string>{"edited", "edited"}));
    events.clear();
    EXPECT(!session.RunTransaction([&] {
      EXPECT(sheet.EditCell(1, 1, "rollback"));
      return false;
    }));
    EXPECT(events.empty());
    EXPECT(session.RunTransaction([&] {
      EXPECT(sheet.EditCell(1, 1, "one"));
      EXPECT(!session.RunTransaction([&] {
        EXPECT(sheet.EditCell(1, 2, "rollback"));
        return false;
      }));
      EXPECT(sheet.EditCell(1, 3, "three"));
      EXPECT(events.empty());
      return true;
    }));
    EXPECT((events == std::vector<std::string>{"edited", "A1 one", "C1 three"}));
    events.clear();
    EXPECT(sheet.AddSheet("More") == 2);
    EXPECT(session.Undo());
    EXPECT(sheet.ActiveSheetIndex() == 1);
    EXPECT((events == std::vector<std::string>{"sheet 2", "A1", "edited", "sheet 1", "edited"}));
  }
  events.clear();
  sheet.SelectCell(5, 6);
  EXPECT(events.empty());

  auto deck = OfficeDocument::CreatePresentation();
  deck.AddSlide("Second");
  session.Load(std::move(deck));
  Application app(Workspace);
  UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  session.Presentation().NextSlide();
  session.Presentation().NextSlide();
  session.Presentation().PrevSlide();
  EXPECT((events == std::vector<std::string>{"slide 1", "slide 0"}));
}

void TestOutline() {
  events.clear();
  auto doc = OfficeDocument::CreateWord("Title");
  doc.AppendParagraph("Overview", 2);
  session.Load(std::move(doc));
  Application app(Outline);
  UiTest ui(app, {.viewport = {480, 480}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Find(UiSelector::Text("Overview")).Tap();
  EXPECT(session.Word().SelectedBlockIndex() == 1);
  EXPECT((events == std::vector<std::string>{"heading 1"}));
}

void TestSlideLink() {
  events.clear();
  auto deck = OfficeDocument::CreatePresentation("Links");
  deck.AddSlide("Next");
  auto& pres = *deck.AsPresentation();
  SlideElement box;
  box.kind = SlideElementKind::TextBox;
  box.width_pt = pres.slide_width_pt;
  box.height_pt = pres.slide_height_pt;
  box.align = ParagraphAlign::Center;
  box.font_size_pt = 52.0;
  box.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Open guide", .hyperlink = "#guide"}}});
  pres.slides.front().elements.push_back(std::move(box));
  session.Load(std::move(deck));
  session.Presentation().SetPresenting(true);
  Application app(Workspace);
  UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.TapAt({480, 288});
  EXPECT((events == std::vector<std::string>{"#guide"}));
  EXPECT(session.Presentation().ActiveSlideIndex() == 0);
  ui.TapAt({100, 120});
  EXPECT(session.Presentation().ActiveSlideIndex() == 1);
  session.Presentation().SetPresenting(false);
}

void TestGridLink() {
  events.clear();
  auto doc = OfficeDocument::CreateWorkbook();
  doc.SetCellInput(0, 1, 1, "Guide");
  doc.AsWorkbook()->sheets.front().MutableCellAt(1, 1)->hyperlink = "https://example.com/guide";
  session.Load(std::move(doc));
  Application app(Grid);
  UiTest ui(app, {.viewport = {960, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.SendPointer({.type = PointerEventType::Down, .pointer_id = 1, .position = {84, 46},
                  .changed_button = PointerButton::Primary, .pressed_buttons = PointerButton::Primary,
                  .modifiers = {.control = true}});
  ui.SendPointer({.type = PointerEventType::Up, .pointer_id = 1, .position = {84, 46},
                  .changed_button = PointerButton::Primary});
  ui.Pump();
  EXPECT((events == std::vector<std::string>{"https://example.com/guide"}));
}

View Phase2Workspace() {
  return Column {
    OfficeRibbonView(session),
    Row {
      OfficeView(session),
      OfficeInspectorView(session),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

void TestPhase2UiPrintPreviewRibbonAndFormatPane() {
  session.Load(OfficeController::CreateDocumentFromTemplate(DocumentTemplate::PitchDeck));
  session.Presentation().SelectElement(0);
  session.SetSearchQuery("HuxerUI");
  Application app(Phase2Workspace);
  UiTest ui(app, {.viewport = {1200, 760}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  EXPECT(!ui.CaptureSnapshot().ToString().empty());

  // Toggle Ribbon collapse and Print Preview across all 3 formats
  session.SetRibbonCollapsed(true);
  ui.Pump();
  EXPECT(session.RibbonCollapsed());
  session.SetPrintPreviewOpen(true);
  ui.Pump();
  EXPECT(session.PrintPreviewOpen());
  EXPECT(!ui.CaptureSnapshot().ToString().empty());
  session.SetPrintPreviewOpen(false);
  session.SetRibbonCollapsed(false);

  session.Load(OfficeController::CreateDocumentFromTemplate(DocumentTemplate::BudgetSheet));
  session.SetSearchQuery("Budget");
  ui.Pump();
  EXPECT(!ui.CaptureSnapshot().ToString().empty());
  session.SetPrintPreviewOpen(true);
  ui.Pump();
  session.SetPrintPreviewOpen(false);
}

TEST_CASE("Slide text geometry maps list markers, rotated links and line breaks to UTF-16", "[ui][presentation][slide_text]") {
  auto measurer = TextMeasurer::Create();
  REQUIRE(measurer);
  const Rect box{50, 60, 360, 240};
  const auto object = internal::SlideTransform(box, 27, true);
  const auto orientation = internal::SlideTransform(box, 90);
  std::vector<OfficeParagraph> paragraphs(2);
  paragraphs[0].runs = {{.text = "A\U0001F600", .bold = true}, {.text = " guide", .hyperlink = "#link"}};
  paragraphs[0].list = ListInfo{.is_ordered = true};
  paragraphs[0].align = ParagraphAlign::Center;
  paragraphs[1].runs = {{.text = "ab\ncd"}};
  paragraphs[1].line_spacing = 1.5;
  internal::SlideTextLayout layout(*measurer,
      {box, {110, 0, 240, 360}, {Font::System(22), Color::Black()},
       {.vertical_align = TextVerticalAlign::Center}, 1, 1, orientation}, paragraphs, object);
  CHECK(layout.Length() == 15);
  CHECK(layout.AdjacentOffset(1, true) == 3);
  CHECK(layout.AdjacentOffset(3, false) == 1);
  CHECK(layout.LineRange({14}).start == 13);
  for (TextOffset offset : {0, 1, 3, 7, 10, 14}) {
    const Rect caret = layout.ToStage(layout.CaretRect({offset}));
    const Point center{caret.x + caret.width / 2, caret.y + caret.height / 2};
    CHECK(layout.HitTest(center).offset == offset);
    if (offset == 7) REQUIRE(layout.LinkAt(center));
  }
}

View RichSlideStage() {
  editor = UseOfficeController();
  if (!editor.Document()) {
    auto deck = OfficeDocument::CreatePresentation();
    auto& slide = deck.AsPresentation()->slides.front();
    slide.elements.clear();
    SlideElement el;
    el.kind = SlideElementKind::Title;
    el.x_pt = 80;
    el.y_pt = 100;
    el.width_pt = 640;
    el.height_pt = 220;
    el.font_size_pt = 32;
    el.align = ParagraphAlign::Left;
    el.paragraphs = {{.runs = {{.text = "Alpha ", .bold = true, .color_rgb = "115599"},
                               {.text = "Beta", .italic = true, .hyperlink = "#guide"}}}};
    slide.title = el.PlainText();
    slide.elements.push_back(std::move(el));
    editor.Load(std::move(deck));
  }
  return SlideStageView(editor);
}

TEST_CASE("In-place slide editing preserves runs, IME state and undo selection", "[ui][presentation][slide_text]") {
  Application app(RichSlideStage);
  UiTest ui(app, {.viewport = {1020, 620}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto bounds = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
  auto point = [&](float x) {
    const float scale = bounds.width / static_cast<float>(editor.Document()->AsPresentation()->slide_width_pt);
    return Point{bounds.x + x * scale, bounds.y + 210 * scale};
  };
  auto slide = []() -> const Slide& { return editor.Document()->AsPresentation()->slides.front(); };
  const auto original = slide().elements.front().paragraphs;
  INFO("Stage " << bounds.width << "x" << bounds.height << " at " << bounds.x << "," << bounds.y);
  ui.TapAt(point(91), {.device_kind = PointerDeviceKind::Mouse});
  ui.TapAt(point(91), {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  auto input = ui.ActiveTextInput();
  INFO("selected " << editor.Presentation().SelectedElementIndex().has_value() << ", editing " << internal::ControllerAccess::SlideEdit(editor).has_value());
  REQUIRE(input);
  CHECK(input->selection.active == 0);
  CHECK_FALSE(ui.Find(UiSelector::Type<TextField>()).Exists());
  ui.TapAt(point(500));
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection.active == 10);
  ui.Drag(point(92), point(520), {.segments = 4, .pointer = {.device_kind = PointerDeviceKind::Mouse}});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection.Range() == TextRange{0, 10});
  auto send = [&](TextInputCommand command) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, {std::move(command)}});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  send({.kind = TextInputCommandKind::BeginComposition});
  send({.kind = TextInputCommandKind::UpdateComposition, .text = "zhong"});
  CHECK(slide().elements.front().paragraphs == original);
  CHECK_FALSE(editor.CanUndo());
  send({.kind = TextInputCommandKind::CancelComposition});
  CHECK(slide().elements.front().paragraphs == original);
  send({.kind = TextInputCommandKind::SetSelection, .selection_after = TextSelection{2, 2}});
  send({.kind = TextInputCommandKind::BeginComposition});
  send({.kind = TextInputCommandKind::UpdateComposition, .text = "zh"});
  send({.kind = TextInputCommandKind::CommitText, .text = "\u4e2d"});
  CHECK(slide().title == "Al\u4e2dpha Beta");
  CHECK(slide().elements.front().paragraphs.front().runs.back().hyperlink == "#guide");
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection.active == 2);
  CHECK(slide().elements.front().paragraphs == original);
  ui.PressKey(Key::Y, {.control = true});
  ui.Pump();
  CHECK(ui.ActiveTextInput()->selection.active == 3);
  send({.kind = TextInputCommandKind::CommitText, .text = "\U0001F600"});
  ui.PressKey(Key::Backspace);
  ui.Pump();
  CHECK(slide().title == "Al\u4e2dpha Beta");
  ui.PressKey(Key::Enter, {.shift = true});
  ui.Pump();
  CHECK(slide().elements.front().paragraphs.size() == 1);
  ui.PressKey(Key::Enter);
  ui.Pump();
  CHECK(slide().elements.front().paragraphs.size() == 2);
  ui.PressKey(Key::Escape);
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput());
  REQUIRE(editor.Presentation().SelectedElementIndex() == 0);
  ui.PressKey(Key::Delete);
  ui.Pump();
  CHECK(slide().elements.empty());
}

TEST_CASE("Slide run formatting follows the selection and rich clipboard", "[ui][presentation][slide_text]") {
  Application app(RichSlideStage);
  UiTest ui(app, {.viewport = {1020, 620}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto bounds = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
  const float scale = bounds.width / static_cast<float>(editor.Document()->AsPresentation()->slide_width_pt);
  ui.TapAt({bounds.x + 370 * scale, bounds.y + 210 * scale}, {.device_kind = PointerDeviceKind::Mouse});
  ui.PressKey(Key::F2);
  ui.Pump();
  auto select = [&](TextSelection selection) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id,
        {{.kind = TextInputCommandKind::SetSelection, .selection_after = selection}}});
    REQUIRE(result.result_code == TextInputResultCode::Ok);
    ui.Pump();
  };
  auto paragraph = []() -> const OfficeParagraph& {
    return editor.Document()->AsPresentation()->slides.front().elements.front().paragraphs.front();
  };
  select({6, 6});
  CHECK(internal::ControllerAccess::ActiveSlideStyle(editor).run.bold);
  select({7, 6});
  CHECK_FALSE(internal::ControllerAccess::ActiveSlideStyle(editor).run.bold);
  REQUIRE(editor.PasteTextAtSelection("x"));
  CHECK(paragraph().runs.back().text == "xeta");
  CHECK(paragraph().runs.back().italic);
  REQUIRE(editor.Undo());
  ui.Pump();
  select({4, 1});
  ui.PressKey(Key::U, {.control = true});
  ui.Pump();
  REQUIRE(paragraph().runs.size() == 4);
  CHECK_FALSE(paragraph().runs.front().underline);
  CHECK(paragraph().runs[1].underline);
  CHECK(paragraph().runs[1].text == "lph");
  CHECK_FALSE(paragraph().runs[2].underline);
  CHECK(paragraph().runs.back().hyperlink == "#guide");
  CHECK(editor.CopySelectionText() == "lph");
  select({10, 10});
  REQUIRE(editor.PasteRichAtSelection("lph", false));
  ui.Pump();
  CHECK(paragraph().runs.back().underline);
  CHECK(paragraph().runs.back().bold);
  CHECK(paragraph().runs.back().hyperlink.empty());
  select({10, 13});
  CHECK(editor.CutSelectionText() == "lph");
  ui.Pump();
  CHECK(paragraph().PlainText() == "Alpha Beta");
  select({0, 0});
  ui.PressKey(Key::I, {.control = true});
  ui.Pump();
  CHECK_FALSE(paragraph().runs.front().italic);
  REQUIRE(editor.PasteTextAtSelection("A"));
  ui.Pump();
  CHECK(paragraph().runs.front().italic);
  CHECK(paragraph().runs.front().text == "A");
  CHECK(paragraph().runs.back().hyperlink == "#guide");
}

TEST_CASE("Merged slide cells edit in place without flattening runs", "[ui][presentation][slide_text]") {
  Application app([]() -> View {
    editor = UseOfficeController();
    if (!editor.Document()) {
      auto deck = OfficeDocument::CreatePresentation();
      auto& slide = deck.AsPresentation()->slides.front();
      SlideElement table;
      table.kind = SlideElementKind::Table;
      table.x_pt = 80;
      table.y_pt = 100;
      table.width_pt = 640;
      table.height_pt = 220;
      auto& rows = table.table.emplace().rows;
      rows.resize(2);
      for (auto& row : rows) {
        row.min_height_pt = 110;
        row.cells.resize(2);
      }
      rows[0].cells[0].col_span = 2;
      rows[0].cells[0].paragraphs = {{.runs = {{.text = "One", .bold = true}, {.text = " Two", .italic = true}}}};
      rows[0].cells[1].is_merged_continuation = true;
      rows[1].cells[1].paragraphs = {{.runs = {{.text = "Keep"}}}};
      slide.elements = {std::move(table)};
      editor.Load(std::move(deck));
    }
    return SlideStageView(editor);
  });
  UiTest ui(app, {.viewport = {1020, 620}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto bounds = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
  const float scale = bounds.width / static_cast<float>(editor.Document()->AsPresentation()->slide_width_pt);
  const Point point{bounds.x + 600 * scale, bounds.y + 155 * scale};
  ui.TapAt(point, {.device_kind = PointerDeviceKind::Mouse});
  ui.TapAt(point, {.device_kind = PointerDeviceKind::Mouse});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK_FALSE(ui.Find(UiSelector::Type<TextField>()).Exists());
  CHECK(ui.ActiveTextInput()->selection.active == 7);
  REQUIRE(editor.PasteTextAtSelection("!"));
  ui.Pump();
  ui.PressKey(Key::Enter);
  ui.Pump();
  REQUIRE(editor.PasteTextAtSelection("More"));
  ui.Pump();
  auto table = []() -> const OfficeTable& {
    return *editor.Document()->AsPresentation()->slides.front().elements.front().table;
  };
  const auto& cell = table().rows.front().cells.front();
  REQUIRE(cell.paragraphs.size() == 2);
  CHECK(cell.paragraphs.front().PlainText() == "One Two!");
  CHECK(cell.paragraphs.front().runs.front().bold);
  CHECK(cell.paragraphs.front().runs.back().italic);
  CHECK(cell.paragraphs.back().PlainText() == "More");
  CHECK(table().rows[1].cells[1].PlainText() == "Keep");
  CHECK(table().rows[0].cells[1].is_merged_continuation);
  const auto bytes = editor.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  const auto& elements = reopened->AsPresentation()->slides.front().elements;
  auto it = std::find_if(elements.begin(), elements.end(), [](const auto& el) { return el.table.has_value(); });
  REQUIRE(it != elements.end());
  const auto& restored = it->table->rows.front().cells.front();
  CHECK(restored.col_span == 2);
  REQUIRE(restored.paragraphs.size() == 2);
  CHECK(restored.paragraphs.front().PlainText() == "One Two!");
  CHECK(restored.paragraphs.front().runs.front().bold);
  CHECK(restored.paragraphs.front().runs.back().italic);
  CHECK(restored.paragraphs.back().PlainText() == "More");
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK(table().rows.front().cells.front().paragraphs.back().PlainText().empty());
}

TEST_CASE("Touch editing near resize handles survives pan and zoom", "[ui][presentation][slide_text]") {
  Application app(RichSlideStage);
  UiTest ui(app, {.viewport = {440, 360}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  editor.SetThemeMode(OfficeThemeMode::Dark);
  ui.Pump();
  auto point = [&](float x) {
    const auto bounds = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
    const auto scale = bounds.width / static_cast<float>(editor.Document()->AsPresentation()->slide_width_pt);
    return Point{bounds.x + x * scale, bounds.y + 210 * scale};
  };
  auto tap = [&](float x) {
    INFO("Touch at " << point(x).x << ", " << point(x).y);
    ui.TapAt(point(x), {.device_kind = PointerDeviceKind::Touch});
    ui.Pump();
  };
  tap(91);
  tap(91);
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection.active == 0);
  tap(500);
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection.active == 10);
  editor.SetZoom(1.4F);
  ui.Pump();
  // The viewport applies its scroll anchor once the resized stage has been measured.
  ui.Pump(std::chrono::milliseconds(16));
  REQUIRE(ui.ActiveTextInput());
  CHECK(ui.ActiveTextInput()->selection.active == 10);
  tap(118);
  REQUIRE(ui.ActiveTextInput());
  const auto first_tap = ui.ActiveTextInput()->selection;
  CHECK(first_tap.active > 0);
  CHECK(first_tap.active < 5);
  tap(118);
  REQUIRE(ui.ActiveTextInput());
  CAPTURE(first_tap.anchor, first_tap.active, ui.ActiveTextInput()->selection.anchor, ui.ActiveTextInput()->selection.active);
  CHECK(ui.ActiveTextInput()->selection.Range() == TextRange{0, 5});
  const auto before_pan = point(400);
  ui.Drag(point(400), point(200), {.segments = 5, .pointer = {.device_kind = PointerDeviceKind::Touch}});
  ui.Pump();
  REQUIRE(ui.ActiveTextInput());
  CHECK_FALSE(editor.CanUndo());
  CHECK(point(400).x < before_pan.x);
  CHECK(editor.Document()->AsPresentation()->slides.front().elements.front().x_pt == 80);
  CHECK_FALSE(ui.CaptureSnapshot().ToString().empty());
  editor.Presentation().SetPresenting(true);
  ui.Pump();
  CHECK_FALSE(ui.ActiveTextInput());
}

TEST_CASE("Slide input batches preserve scalar boundaries, composition and history", "[ui][presentation][slide_text]") {
  Application app(RichSlideStage);
  UiTest ui(app, {.viewport = {1020, 620}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const auto bounds = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
  const float scale = bounds.width / static_cast<float>(editor.Document()->AsPresentation()->slide_width_pt);
  ui.TapAt({bounds.x + 200 * scale, bounds.y + 210 * scale});
  ui.PressKey(Key::F2);
  ui.Pump();
  auto title = [] { return editor.Document()->AsPresentation()->slides.front().title; };
  auto send = [&](std::vector<TextInputCommand> commands, TextInputResultCode expected = TextInputResultCode::Ok) {
    REQUIRE(ui.ActiveTextInput());
    const auto result = ui.SendTextInput({ui.ActiveTextInput()->session_id, std::move(commands)});
    REQUIRE(result.result_code == expected);
    ui.Pump();
  };
  using Kind = TextInputCommandKind;
  send({{.kind = Kind::CommitText, .text = "invalid"},
        {.kind = Kind::SetSelection, .selection_after = TextSelection{99, 99}}}, TextInputResultCode::Rejected);
  CHECK(title() == "Alpha Beta");
  CHECK_FALSE(editor.CanUndo());
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{2, 2}},
        {.kind = Kind::CommitText, .text = "\U0001F600"}});
  CHECK(title() == "Al\U0001F600pha Beta");
  send({{.kind = Kind::DeleteSurrounding, .delete_before = 1}}, TextInputResultCode::Rejected);
  CHECK(title() == "Al\U0001F600pha Beta");
  send({{.kind = Kind::DeleteSurrounding, .delete_before = 1, .delete_unit = TextInputUnit::UnicodeCodePoint}});
  CHECK(title() == "Alpha Beta");
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  send({{.kind = Kind::DeleteSurrounding, .delete_before = 2}});
  CHECK(title() == "Alpha Beta");
  send({{.kind = Kind::SetSelection, .selection_after = TextSelection{4, 2}},
        {.kind = Kind::DeleteSurrounding, .delete_before = 1, .delete_after = 1}});
  CHECK(title() == "Aph Beta");
  CHECK(ui.ActiveTextInput()->selection == TextSelection{3, 1});
  ui.PressKey(Key::Z, {.control = true});
  ui.Pump();
  CHECK(title() == "Alpha Beta");
  send({{.kind = Kind::UpdateComposition, .target = TextRange{0, 5}, .text = "zhong"}});
  CHECK(title() == "Alpha Beta");
  send({{.kind = Kind::UpdateComposition, .coordinate_space = TextInputCoordinateSpace::Composition,
         .target = TextRange{0, 5}, .text = "\u4e2d"},
        {.kind = Kind::FinishComposition}});
  CHECK(title() == "\u4e2d Beta");
  REQUIRE(editor.PasteTextAtSelection("A"));
  ui.Pump();
  ui.PressKey(Key::Enter, {.shift = true});
  ui.Pump();
  REQUIRE(internal::ControllerAccess::FormatSlideText(editor, internal::SlideTextToggle::Bullets));
  REQUIRE(internal::ControllerAccess::FormatSlideText(editor, internal::SlideTextToggle::None,
                                                       {.align = ParagraphAlign::Right}));
  ui.Pump();
  const auto bytes = editor.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  REQUIRE(reopened->AsPresentation());
  const auto& slide = reopened->AsPresentation()->slides.front();
  REQUIRE_FALSE(slide.elements.empty());
  const auto& paragraphs = slide.elements.front().paragraphs;
  REQUIRE(paragraphs.size() == 1);
  CHECK(paragraphs.front().PlainText() == "\u4e2dA\n Beta");
  CHECK(paragraphs.front().list.has_value());
  CHECK(paragraphs.front().align == ParagraphAlign::Right);
  REQUIRE_FALSE(paragraphs.front().runs.empty());
  CHECK(paragraphs.front().runs.front().bold);
  CHECK(paragraphs.front().runs.front().color_rgb == "115599");
  CHECK(paragraphs.front().runs.back().italic);
  CHECK(paragraphs.front().runs.back().hyperlink == "#guide");
}

void TestPptInlineEditCaretClickAndTypingRegression() {
  auto deck = OfficeDocument::CreatePresentation("InlineDeck");
  auto& pres = *deck.AsPresentation();
  pres.slides.front().elements.clear();
  SlideElement box;
  box.kind = SlideElementKind::TextBox;
  box.name = "EditableBox";
  box.x_pt = 120.0;
  box.y_pt = 120.0;
  box.width_pt = 560.0;
  box.height_pt = 180.0;
  box.font_size_pt = 28.0;
  box.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Hello Slide World"}}});
  pres.slides.front().elements.push_back(std::move(box));

  session.Load(std::move(deck));
  session.ResetZoom();
  Application app(Workspace);
  UiTest ui(app, {.viewport = {1200, 760}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();

  const auto stage = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
  const Point box_center{
      stage.x + stage.width * static_cast<float>((120.0 + 280.0) / pres.slide_width_pt),
      stage.y + stage.height * static_cast<float>((120.0 + 90.0) / pres.slide_height_pt),
  };

  ui.TapAt(box_center);
  ui.TapAt(box_center);
  ui.Pump();
  auto input = ui.ActiveTextInput();
  EXPECT(input.has_value());
  if (!input) return;

  ui.TapAt({box_center.x - 40.0F, box_center.y});
  ui.Pump();
  auto after_click = ui.ActiveTextInput();
  EXPECT(after_click.has_value());
  if (!after_click) return;

  // Typing inside the active inline editor updates the slide text without closing the editor
  const auto res = ui.SendTextInput({after_click->session_id,
                                     {TextInputCommand{.kind = TextInputCommandKind::CommitText, .text = "!"}}});
  EXPECT(res.result_code == TextInputResultCode::Ok);
  ui.Pump();
  EXPECT(ui.ActiveTextInput().has_value());
  EXPECT(session.Document()->AsPresentation()->slides.front().elements.front().PlainText().find('!') !=
         std::string::npos);

  // Clicking outside the element closes inline editing cleanly
  ui.TapAt({stage.x + 20.0F, stage.y + stage.height - 20.0F});
  ui.Pump();
  EXPECT(!ui.ActiveTextInput().has_value());
}

void TestWordEquationClickEditAndRibbonStability() {
  auto doc = OfficeDocument::CreateWord("Formula Stability");
  doc.AppendParagraph("Paragraph before equation");
  session.Load(std::move(doc));
  session.ResetZoom();
  session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  EXPECT(session.Word().InsertEquation(R"(\frac{-b \pm \sqrt{b^2 - 4ac}}{2a})").has_value());
  EXPECT(session.Word().InsertEquation(R"(\sum_{i=1}^{n} x_i^2 = \int_0^1 f(t)\,dt)").has_value());
  EXPECT(session.Word().InsertTable(2, 2).has_value());

  Application app(Phase2Workspace);
  UiTest ui(app, {.viewport = {1280, 820}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();

  // Repeatedly click across page regions (equations, text, table, blank margin) + edit + undo/redo
  const std::vector<Point> pts = {
      {420, 260}, {460, 310}, {480, 360}, {420, 420}, {500, 480},
      {380, 280}, {520, 350}, {320, 520}, {450, 300},
  };
  for (const Point& p : pts) {
    ui.TapAt(p);
    ui.Pump();
  }

  // Mutate equations & document (forcing COW detach), then exercise Ribbon buttons that previously captured raw doc*
  EXPECT(session.Word().EditEquation(2, 0, R"(E = mc^2 + \alpha\beta)"));
  ui.Pump();
  auto tap_first_text = [&](std::string_view label) {
    const auto matches = ui.Find(UiSelector::Text(std::string(label))).All();
    if (!matches.empty()) {
      const Rect b = matches.front().bounds;
      ui.TapAt({b.x + b.width * 0.5F, b.y + b.height * 0.5F});
      ui.Pump();
    }
  };
  tap_first_text("Insert");
  tap_first_text("Header/Footer");
  ui.PressKey(Key::Escape);
  ui.Pump();
  tap_first_text("Home");
  tap_first_text("1st Line");
  EXPECT(session.Undo());
  ui.Pump();
  EXPECT(session.Redo());
  ui.Pump();
  EXPECT(!ui.CaptureSnapshot().ToString().empty());
}

void TestExcelFormulaPickFreezeAndRibbonPopups() {
  auto book = OfficeDocument::CreateWorkbook("GridStability");
  book.SetCellInput(0, 1, 1, "Item");
  book.SetCellInput(0, 1, 2, "Value");
  book.SetCellInput(0, 2, 1, "A");
  book.SetCellInput(0, 2, 2, "100");
  book.SetCellInput(0, 3, 1, "B");
  book.SetCellInput(0, 3, 2, "250");
  session.Load(std::move(book));
  session.ResetZoom();

  Application app(Phase2Workspace);
  UiTest ui(app, {.viewport = {1280, 820}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();

  auto tap_first_text = [&](std::string_view label) {
    const auto matches = ui.Find(UiSelector::Text(std::string(label))).All();
    if (!matches.empty()) {
      const Rect b = matches.front().bounds;
      ui.TapAt({b.x + b.width * 0.5F, b.y + b.height * 0.5F});
      ui.Pump();
    }
  };

  // Switch to Data tab and open Cond. Format & Freeze popups (previously crashed via Tr() inside OnClick)
  tap_first_text("Data");
  tap_first_text("Cond. Format");
  ui.PressKey(Key::Escape);
  ui.Pump();
  tap_first_text("Freeze");
  ui.PressKey(Key::Escape);
  ui.Pump();

  // Freeze panes + scroll + formula reference pick & clean cancellation
  session.Spreadsheet().SelectCell(3, 2);
  EXPECT(session.Spreadsheet().FreezeAtActiveCell());
  ui.Pump();
  ui.SendScroll({.position = {400, 420}, .delta_x = 120, .delta_y = 160});
  ui.Pump();

  session.Spreadsheet().SetFormulaEditingDraft(true, "=SUM(");
  EXPECT(session.Spreadsheet().IsFormulaReferencePickActive());
  EXPECT(session.Spreadsheet().AppendFormulaReference("B2:B3"));
  EXPECT(session.Spreadsheet().ActiveFormulaDraft() == "=SUM(B2:B3");
  session.Spreadsheet().SetFormulaEditingDraft(false, {});
  session.Spreadsheet().SelectCell(4, 2);
  ui.Pump();
  EXPECT(!session.Spreadsheet().IsFormulaReferencePickActive());
  EXPECT(session.Spreadsheet().ActiveFormulaDraft().empty());
}

OfficeController pivot_ctrl;

View PivotWorkspace() {
  pivot_ctrl = UseOfficeController();
  if (!pivot_ctrl.Document()) {
    auto wb = OfficeDocument::CreateWorkbook("Analytics");
    wb.SetCellInput(0, 1, 1, "Region");
    wb.SetCellInput(0, 1, 2, "Revenue");
    wb.SetCellInput(0, 1, 3, "Margin");
    wb.SetCellInput(0, 2, 1, "APAC"); wb.SetCellInput(0, 2, 2, "1200"); wb.SetCellInput(0, 2, 3, "22.5");
    wb.SetCellInput(0, 3, 1, "EMEA"); wb.SetCellInput(0, 3, 2, "950");  wb.SetCellInput(0, 3, 3, "19.0");
    wb.SetCellInput(0, 4, 1, "APAC"); wb.SetCellInput(0, 4, 2, "800");  wb.SetCellInput(0, 4, 3, "24.0");
    pivot_ctrl.Load(std::move(wb));
    pivot_ctrl.Spreadsheet().SelectRange({{1, 1}, {4, 3}});
    pivot_ctrl.Spreadsheet().InsertChartFromSelection(ChartKind::Combo);
  }
  return Column {
    OfficeRibbonView(pivot_ctrl),
    Row {
      OfficeView(pivot_ctrl),
      OfficeInspectorView(pivot_ctrl),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

void TestExcelPivotFieldPanelAndComboChartInspectorUi() {
  pivot_ctrl = OfficeController{};
  Application app(PivotWorkspace);
  UiTest ui(app, {.viewport = {1280, 820}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const std::string snap1 = ui.CaptureSnapshot().ToString();
  EXPECT(snap1.find("PivotTable Fields") != std::string::npos);
  EXPECT(snap1.find("2nd Axis") != std::string::npos);

  // Click Insert PivotTable button in Inspector and verify Field Panel renders live controls
  ui.Find(UiSelector::Text("Insert PivotTable")).Tap();
  ui.Pump();
  EXPECT(pivot_ctrl.Spreadsheet().ActiveSheetIndex() == 1);
  const std::string snap2 = ui.CaptureSnapshot().ToString();
  EXPECT(snap2.find("SUM") != std::string::npos);
  EXPECT(snap2.find("Slicer Filter") != std::string::npos);

  // Tap SUM aggregation pill in PivotTable Field Panel -> cycles to CNT
  ui.Find(UiSelector::Text("SUM")).Tap();
  ui.Pump();
  EXPECT(pivot_ctrl.Document()->AsWorkbook()->sheets[1].pivot_tables[0].value_fields[0].aggregation ==
         PivotAggregation::Count);
  const std::string snap3 = ui.CaptureSnapshot().ToString();
  EXPECT(snap3.find("CNT") != std::string::npos);
}

OfficeController ppt_phase3_ctrl;

View PptPhase3Workspace() {
  ppt_phase3_ctrl = UseOfficeController();
  if (!ppt_phase3_ctrl.Document()) {
    auto deck = OfficeDocument::CreatePresentation("SmartArtAnim");
    ppt_phase3_ctrl.Load(std::move(deck));
    auto sa = ppt_phase3_ctrl.Presentation().AddSmartArt(SmartArtLayout::Process, {"Ideate", "Build"});
    if (sa) {
      ppt_phase3_ctrl.Presentation().SelectElement(*sa);
      ppt_phase3_ctrl.Presentation().SetSelectedElementAnimation(EntranceAnimation::Fade);
    }
  }
  return Column {
    OfficeRibbonView(ppt_phase3_ctrl),
    Row {
      OfficeView(ppt_phase3_ctrl),
      OfficeInspectorView(ppt_phase3_ctrl),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

void TestPptSmartArtInspectorAndAnimationPreviewUi() {
  ppt_phase3_ctrl = OfficeController{};
  Application app(PptPhase3Workspace);
  UiTest ui(app, {.viewport = {1280, 860}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const std::string snap1 = ui.CaptureSnapshot().ToString();
  EXPECT(snap1.find("SmartArt Nodes") != std::string::npos);
  EXPECT(snap1.find("Ideate") != std::string::npos);
  EXPECT(snap1.find("Preview") != std::string::npos);

  // Add a SmartArt node interactively via Inspector button
  ui.Find(UiSelector::Text("+ Add Node")).Tap();
  ui.Pump();
  const auto& els = ppt_phase3_ctrl.Document()->AsPresentation()->slides[0].elements;
  EXPECT(!els.empty() && els[0].smart_art.has_value() && els[0].smart_art->nodes.size() == 3);

  // Start & stop animation preview directly from the Animation Timeline Pane
  ui.Find(UiSelector::Text("Preview")).Tap();
  ui.Pump();
  EXPECT(ppt_phase3_ctrl.Presentation().IsAnimationPreviewPlaying());
  ui.Find(UiSelector::Text("Stop")).Tap();
  ui.Pump();
  EXPECT(!ppt_phase3_ctrl.Presentation().IsAnimationPreviewPlaying());
}

OfficeController word_phase4_ctrl;

[[huxerui::composable]]
View WordPhase4Workspace() {
  word_phase4_ctrl = UseOfficeController();
  if (!word_phase4_ctrl.Document()) {
    OfficeDocument doc = OfficeDocument::CreateWord("ColumnsAndNotesUI");
    doc.AppendParagraph("Column one body text with a multi-line footnote anchor.");
    doc.AppendParagraph("Column two body text after explicit column break.");
    word_phase4_ctrl.Load(std::move(doc));
    auto w = word_phase4_ctrl.Word();
    w.SelectBlock(1);
    w.SetColumnLayout(2, 20.0, true, {150.0, 240.0});
    w.InsertFootnote("Footnote note one");
    w.InsertColumnBreak();
    w.SelectBlock(word_phase4_ctrl.Document()->AsWord()->blocks.size() - 1);
    w.InsertEndnote("Endnote note one");
    w.SelectBlock(0);
  }
  return Column {
    OfficeRibbonView(word_phase4_ctrl),
    Row {
      OfficeView(word_phase4_ctrl),
      OfficeInspectorView(word_phase4_ctrl),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

void TestWordMultiColumnAndFootnotesEndnotesUi() {
  word_phase4_ctrl = OfficeController{};
  Application app(WordPhase4Workspace);
  UiTest ui(app, {.viewport = {1280, 860}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const std::string snap = ui.CaptureSnapshot().ToString();
  EXPECT(snap.find("Footnotes & Endnotes") != std::string::npos);
  EXPECT(snap.find("[1] Footnote note one") != std::string::npos);
  EXPECT(snap.find("E[1] Endnote note one") != std::string::npos);

  // Clicking footnote in Inspector jumps selection to its anchor block (1)
  ui.Find(UiSelector::Text("[1] Footnote note one")).Tap();
  ui.Pump();
  EXPECT(word_phase4_ctrl.Word().SelectedBlockIndex() == 1);
}

OfficeController excel_phase6_ctrl;

[[huxerui::composable]]
View ExcelPhase6Workspace() {
  excel_phase6_ctrl = UseOfficeController();
  if (!excel_phase6_ctrl.Document()) {
    OfficeDocument doc = OfficeDocument::CreateWorkbook("OutlineFilterUI");
    excel_phase6_ctrl.Load(std::move(doc));
    auto sh = excel_phase6_ctrl.Spreadsheet();
    sh.EditCell(1, 1, "Region"); sh.EditCell(1, 2, "Sales");
    sh.EditCell(2, 1, "East");   sh.EditCell(2, 2, "100");
    sh.EditCell(3, 1, "West");   sh.EditCell(3, 2, "200");
    sh.EditCell(4, 1, "North");  sh.EditCell(4, 2, "300");
    sh.SelectCell(2, 1);
  }
  return Column {
    OfficeRibbonView(excel_phase6_ctrl),
    OfficeView(excel_phase6_ctrl),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

void TestExcelOutlineGroupingAndMultiValueFilterUi() {
  excel_phase6_ctrl = OfficeController{};
  Application app(ExcelPhase6Workspace);
  UiTest ui(app, {.viewport = {1280, 860}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  ui.Find(UiSelector::Text("Data")).Tap();
  ui.Pump();
  const std::string snap1 = ui.CaptureSnapshot().ToString();
  EXPECT(snap1.find("Filter Values") != std::string::npos);
  EXPECT(snap1.find("Outline") != std::string::npos);

  // Open multi-value column filter checklist popover, uncheck "West", and Apply
  ui.Find(UiSelector::Text("Filter Values")).Tap();
  ui.Pump();
  const std::string snap2 = ui.CaptureSnapshot().ToString();
  EXPECT(snap2.find("East") != std::string::npos);
  EXPECT(snap2.find("West") != std::string::npos);
  EXPECT(snap2.find("North") != std::string::npos);
  ui.Find(UiSelector::Text("West")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Apply")).Tap();
  ui.Pump();

  const auto& ws = excel_phase6_ctrl.Document()->AsWorkbook()->sheets[0];
  EXPECT(ws.active_column_filters.contains(1));
  EXPECT(ws.active_column_filters.at(1).size() == 2);
  bool west_hidden = false;
  for (const auto& r : ws.rows) {
    if (r.row_index == 3) west_hidden = r.hidden;
  }
  EXPECT(west_hidden);
}

OfficeController ppt_media_ctrl;

[[huxerui::composable]]
View PptSlideshowMediaWorkspace() {
  ppt_media_ctrl = UseOfficeController();
  if (!ppt_media_ctrl.Document()) {
    OfficeDocument doc = OfficeDocument::CreatePresentation("SlideshowMediaUI");
    ppt_media_ctrl.Load(std::move(doc));
    auto ppt = ppt_media_ctrl.Presentation();
    ppt.AddVideo("Live Keynote Clip", "keynote_demo.mp4", "01:20");
    const std::size_t vid_idx = ppt_media_ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;
    ppt.SetElementBounds(vid_idx, {220.0, 120.0, 520.0, 300.0});
    ppt.AddSlide("Slide 2", "After video");
    ppt.SetActiveSlide(0);
    ppt.SetPresenting(true);
  }
  return OfficeView(ppt_media_ctrl);
}

void TestPptSlideshowLiveMediaPlaybackUi() {
  ppt_media_ctrl = OfficeController{};
  Application app(PptSlideshowMediaWorkspace, {.application_hooks = {huxerui::office::Install}});
  UiTest ui(app, {.viewport = {1200, 760}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  EXPECT(ppt_media_ctrl.Presentation().IsPresenting());
  EXPECT(ppt_media_ctrl.Presentation().ActiveSlideIndex() == 0);

  // Tapping directly on the video region in slideshow opens the Lib-Media player popover without advancing slides
  ui.TapAt({600.0F, 340.0F});
  ui.Pump();
  EXPECT(ppt_media_ctrl.Presentation().ActiveSlideIndex() == 0);
  const std::string snap = ui.CaptureSnapshot().ToString();
  EXPECT(snap.find("Live Keynote Clip") != std::string::npos);

  // Dismiss popover with Escape, then tap an empty corner -> advances to slide 2
  ui.PressKey(Key::Escape);
  ui.PumpUntil([&] { return !ui.Find(UiSelector::Text("Live Keynote Clip")).Exists(); });
  ui.TapAt({80.0F, 80.0F});
  ui.Pump();
  EXPECT(ppt_media_ctrl.Presentation().ActiveSlideIndex() == 1);
}

OfficeController phase57_ui_ctrl;

[[huxerui::composable]]
View Phase57UiWorkspace() {
  phase57_ui_ctrl = UseOfficeController();
  return Column {
    OfficeRibbonView(phase57_ui_ctrl),
    Row {
      OfficeView(phase57_ui_ctrl),
      OfficeInspectorView(phase57_ui_ctrl),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

void TestPhase57RibbonAndInspectorControlsUi() {
  phase57_ui_ctrl = OfficeController{};
  Application app(Phase57UiWorkspace);
  UiTest ui(app, {.viewport = {1600, 860}, .resource_provider = std::make_shared<OfficeResources>()});

  // 1. Word: Insert Content Control & Floating Shape + Numbering Style via Ribbon
  phase57_ui_ctrl.Load(OfficeDocument::CreateWord("ControlsAndShapes"));
  phase57_ui_ctrl.Word().SelectBlock(0);
  ui.Pump();
  ui.Find(UiSelector::Text("1.1")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("I. II. III. (Roman)")).Tap();
  ui.PumpAndSettle();
  EXPECT(phase57_ui_ctrl.Document()->AsWord()->blocks[0].paragraph.list.has_value());
  EXPECT(phase57_ui_ctrl.Document()->AsWord()->blocks[0].paragraph.list->format == "upperRoman");

  ui.Find(UiSelector::Text("Insert")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Controls")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Check Box Control")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Shape")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Floating Callout")).Tap();
  ui.PumpAndSettle();
  bool has_cc = false, has_shape = false;
  for (const auto& blk : phase57_ui_ctrl.Document()->AsWord()->blocks) {
    if (blk.kind == BlockKind::ContentControl) has_cc = true;
    if (blk.kind == BlockKind::Shape && blk.shape.wrap == ImageWrapMode::SquareRight) has_shape = true;
  }
  EXPECT(has_cc && has_shape);

  // 2. Excel: Chart Labels, Trendline, Doughnut/Radar controls in Inspector
  auto wb = OfficeDocument::CreateWorkbook("ChartControls");
  wb.SetCellInput(0, 1, 1, "Q"); wb.SetCellInput(0, 1, 2, "V");
  wb.SetCellInput(0, 2, 1, "Q1"); wb.SetCellInput(0, 2, 2, "10");
  wb.SetCellInput(0, 3, 1, "Q2"); wb.SetCellInput(0, 3, 2, "25");
  phase57_ui_ctrl.Load(std::move(wb));
  phase57_ui_ctrl.Spreadsheet().SelectRange({{1, 1}, {3, 2}});
  phase57_ui_ctrl.Spreadsheet().InsertChartFromSelection(ChartKind::Bar);
  ui.Pump();
  ui.Find(UiSelector::Text("Labels")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Trendline")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Radar")).Tap();
  ui.Pump();
  const auto& ch = phase57_ui_ctrl.Document()->AsWorkbook()->sheets[0].charts[0];
  EXPECT(ch.show_data_labels && ch.show_trendline && ch.kind == ChartKind::Radar);

  // 3. PPT: Gradient angle & Connect button in Ribbon/Inspector
  phase57_ui_ctrl.Load(OfficeDocument::CreatePresentation("GradConnectUi"));
  phase57_ui_ctrl.Presentation().AddShape(SlideShapeKind::Rectangle, "A");
  phase57_ui_ctrl.Presentation().AddShape(SlideShapeKind::RoundedRect, "B");
  const auto n = phase57_ui_ctrl.Document()->AsPresentation()->slides[0].elements.size();
  phase57_ui_ctrl.Presentation().SetSelectedElements({n - 2, n - 1});
  ui.Pump();
  ui.Find(UiSelector::Text("135\xC2\xB0")).Tap();
  ui.Pump();
  EXPECT(std::fabs(phase57_ui_ctrl.Document()->AsPresentation()->slides[0].elements[n - 1].gradient_angle_deg - 135.0) < 0.01);
  ui.Find(UiSelector::Text("Connect")).Tap();
  ui.Pump();
  const auto& last_el = phase57_ui_ctrl.Document()->AsPresentation()->slides[0].elements.back();
  EXPECT(last_el.shape_kind == SlideShapeKind::Connector && last_el.connect_start_element.has_value());
}

OfficeController ppt_phase8_ctrl;

[[huxerui::composable]]
View PptPhase8SlideshowWorkspace() {
  ppt_phase8_ctrl = UseOfficeController();
  if (!ppt_phase8_ctrl.Document()) {
    OfficeDocument doc = OfficeDocument::CreatePresentation("MorphAndAudio");
    ppt_phase8_ctrl.Load(std::move(doc));
    auto ppt = ppt_phase8_ctrl.Presentation();
    OfficeAudio bg;
    bg.title = "Ambient Theme";
    bg.duration_text = "03:00";
    bg.auto_play = true;
    bg.play_across_slides = true;
    bg.loop = true;
    ppt.AddAudio(bg);
    ppt.AddSlide("Morph Target", "Smoothly interpolated");
    ppt.SetTransition(SlideTransitionEffect::Morph);
    ppt.SetActiveSlide(0);
    ppt.SetPresenting(true);
  }
  return OfficeView(ppt_phase8_ctrl);
}

void TestPptSlideshowMorphAndCrossSlideAudioHudUi() {
  ppt_phase8_ctrl = OfficeController{};
  Application app(PptPhase8SlideshowWorkspace);
  UiTest ui(app, {.viewport = {1200, 760}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();
  const std::string snap1 = ui.CaptureSnapshot().ToString();
  EXPECT(snap1.find("Ambient Theme") != std::string::npos);

  // Advance to Slide 2 (Morph transition): cross-slide audio HUD indicator persists across slides!
  ui.PressKey(Key::ArrowRight);
  ui.Pump();
  EXPECT(ppt_phase8_ctrl.Presentation().ActiveSlideIndex() == 1);
  const std::string snap2 = ui.CaptureSnapshot().ToString();
  EXPECT(snap2.find("Ambient Theme") != std::string::npos);
}

OfficeController excel_single_char_ctrl;

View ExcelSingleCharWorkspace() {
  excel_single_char_ctrl = UseOfficeController();
  if (!excel_single_char_ctrl.Document()) {
    OfficeDocument wb = OfficeDocument::CreateWorkbook("TypeEdit");
    excel_single_char_ctrl.Load(std::move(wb));
  }
  return OfficeView(excel_single_char_ctrl);
}

void TestExcelSingleCharTypeToEditRegression() {
  excel_single_char_ctrl = OfficeController{};
  Application app(ExcelSingleCharWorkspace);
  UiTest ui(app, {.viewport = {1000, 640}, .resource_provider = std::make_shared<OfficeResources>()});
  ui.Pump();

  // Click cell A1 inside the spreadsheet grid to focus it, then type a single digit "5" and press Enter
  ui.TapAt({100, 120});
  ui.Pump();
  const auto sel = excel_single_char_ctrl.Spreadsheet().ActiveCellSelection();
  ui.SendKey(KeyEvent{.type = KeyEventType::Down, .key = Key::Digit5, .text = "5"});
  ui.Pump();
  ui.PressKey(Key::Enter);
  ui.Pump();

  const OfficeCell* c = excel_single_char_ctrl.Document()->AsWorkbook()->sheets[0].CellAt(sel.anchor_row, sel.anchor_col);
  EXPECT(c != nullptr && c->DisplayText() == "5");
}

OfficeController phase810_ui_ctrl;

[[huxerui::composable]]
View Phase8to10UiWorkspace() {
  phase810_ui_ctrl = UseOfficeController();
  return Column {
    OfficeRibbonView(phase810_ui_ctrl),
    Row {
      OfficeView(phase810_ui_ctrl),
      OfficeInspectorView(phase810_ui_ctrl),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

void TestPhase8to10RibbonAndInspectorUi() {
  phase810_ui_ctrl = OfficeController{};
  Application app(Phase8to10UiWorkspace);
  UiTest ui(app, {.viewport = {1600, 860}, .resource_provider = std::make_shared<OfficeResources>()});

  // 1. Word: Insert -> Fields dropdown (Merge Field, Dynamic Field, Figure Caption, Update All Fields)
  auto wdoc = OfficeDocument::CreateWord("Quarterly Spec");
  wdoc.AppendParagraph("Dear ");
  phase810_ui_ctrl.Load(std::move(wdoc));
  phase810_ui_ctrl.Word().SelectBlock(0);
  ui.Pump();
  ui.Find(UiSelector::Text("Insert")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Fields")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Insert Merge Field (\xC2\xAB" "CustomerName\xC2\xBB)")).Tap();
  ui.PumpAndSettle();
  const auto fields = WordController::ExtractMergeFields(*phase810_ui_ctrl.Document());
  EXPECT(std::find(fields.begin(), fields.end(), "CustomerName") != fields.end());

  ui.Find(UiSelector::Text("Fields")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Dynamic Field: Title")).Tap();
  ui.PumpAndSettle();

  ui.Find(UiSelector::Text("Fields")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Insert Figure Caption")).Tap();
  ui.PumpAndSettle();
  bool has_caption = false;
  for (const auto& blk : phase810_ui_ctrl.Document()->AsWord()->blocks) {
    if (blk.kind == BlockKind::Paragraph && blk.paragraph.PlainText().find("Figure 1:") != std::string::npos) {
      has_caption = true;
    }
  }
  EXPECT(has_caption);

  ui.Find(UiSelector::Text("Fields")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Update All Fields")).Tap();
  ui.PumpAndSettle();

  // 2. Excel: Structured Table Inspector (Totals Row + Convert to Range) & Cond. Format TopN
  auto wb = OfficeDocument::CreateWorkbook("SalesSheet");
  wb.SetCellInput(0, 1, 1, "Item"); wb.SetCellInput(0, 1, 2, "Amount");
  wb.SetCellInput(0, 2, 1, "A");    wb.SetCellInput(0, 2, 2, "100");
  wb.SetCellInput(0, 3, 1, "B");    wb.SetCellInput(0, 3, 2, "250");
  phase810_ui_ctrl.Load(std::move(wb));
  phase810_ui_ctrl.Spreadsheet().SelectRange({{1, 1}, {3, 2}});
  ui.Pump();
  ui.Find(UiSelector::Text("Insert")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Table")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsWorkbook()->sheets[0].tables.size() == 1);

  ui.Find(UiSelector::Text("Totals")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsWorkbook()->sheets[0].tables[0].totals == true);
  EXPECT(phase810_ui_ctrl.Document()->AsWorkbook()->sheets[0].CellAt(4, 2) != nullptr);
  EXPECT(phase810_ui_ctrl.Document()->AsWorkbook()->sheets[0].CellAt(4, 2)->DisplayText() == "350");

  ui.Find(UiSelector::Text("Data")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Cond. Format")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Top 3 Values")).Tap();
  ui.PumpAndSettle();
  bool has_topn = false;
  for (const auto& rule : phase810_ui_ctrl.Document()->AsWorkbook()->sheets[0].conditional_rules) {
    if (rule.kind == ConditionalRuleKind::TopN) has_topn = true;
  }
  EXPECT(has_topn);

  ui.Find(UiSelector::Text("To Range")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsWorkbook()->sheets[0].tables.empty());

  // Formula Auditing Ribbon: Trace Cell & Clear Arrows
  phase810_ui_ctrl.Spreadsheet().SelectCell(4, 2);
  ui.Pump();
  ui.Find(UiSelector::Text("Formulas")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Trace Cell")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Spreadsheet().FormulaTraceCell() == std::optional<CellPosition>({4, 2}));
  ui.Find(UiSelector::Text("Clear Arrows")).Tap();
  ui.Pump();
  EXPECT(!phase810_ui_ctrl.Spreadsheet().FormulaTraceCell().has_value());

  // 3. PPT: Morph Transition, Snapped Connector Anchor Dots Paint, & Master Layouts Inspector
  phase810_ui_ctrl.Load(OfficeDocument::CreatePresentation("MasterDeck"));
  phase810_ui_ctrl.Presentation().AddShape(SlideShapeKind::Rectangle, "NodeA");
  phase810_ui_ctrl.Presentation().AddShape(SlideShapeKind::RoundedRect, "NodeB");
  const auto cnt = phase810_ui_ctrl.Document()->AsPresentation()->slides[0].elements.size();
  phase810_ui_ctrl.Presentation().ConnectElements(cnt - 2, cnt - 1);
  phase810_ui_ctrl.Presentation().SelectElement(cnt);
  ui.Pump();

  ui.Find(UiSelector::Text("Transitions")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Morph")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsPresentation()->slides[0].transition == SlideTransitionEffect::Morph);

  ui.Find(UiSelector::Text("+ Layout")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsPresentation()->master.layouts.size() == 1);
  ui.Find(UiSelector::Text("Apply")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsPresentation()->slides[0].layout_name == "Layout 1");
}

void TestExcelFormulaReferenceHighlightsAndAutocompleteUi() {
  phase810_ui_ctrl = OfficeController{};
  Application app(Phase8to10UiWorkspace);
  UiTest ui(app, {.viewport = {1440, 820}, .resource_provider = std::make_shared<OfficeResources>()});

  auto wb = OfficeDocument::CreateWorkbook("FormulaRefHighlight");
  wb.SetCellInput(0, 1, 1, "10"); wb.SetCellInput(0, 1, 2, "20");
  wb.SetCellInput(0, 2, 1, "30"); wb.SetCellInput(0, 2, 2, "40");
  wb.SetCellInput(0, 3, 1, "Order #A-2026");
  phase810_ui_ctrl.Load(std::move(wb));
  EXPECT(phase810_ui_ctrl.Spreadsheet().DefineNamedRange("Inputs", "A1:B2"));
  EXPECT(phase810_ui_ctrl.Spreadsheet().SelectCellByAddress("Inputs"));
  const auto sel = phase810_ui_ctrl.Spreadsheet().ActiveCellSelection();
  EXPECT(sel.anchor_row == 1 && sel.anchor_col == 1 && sel.end_row == 2 && sel.end_col == 2);

  // Trigger colored formula reference highlight overlay across Light & Dark themes
  phase810_ui_ctrl.Spreadsheet().SetFormulaEditingDraft(true, "=SUM(A1:B2)+A3");
  ui.Pump();
  phase810_ui_ctrl.SetThemeMode(OfficeThemeMode::Dark);
  ui.Pump();
  EXPECT(!ui.CaptureSnapshot().ToString().empty());

  // Formula bar autocomplete strip suggests modern REGEX functions
  phase810_ui_ctrl.Spreadsheet().SetFormulaEditingDraft(true, "=REGEX");
  ui.Pump();
  const std::string snap = ui.CaptureSnapshot().ToString();
  EXPECT(snap.find("REGEXMATCH(") != std::string::npos);
  EXPECT(snap.find("REGEXEXTRACT(") != std::string::npos);
  EXPECT(snap.find("REGEXREPLACE(") != std::string::npos);
  phase810_ui_ctrl.Spreadsheet().SetFormulaEditingDraft(false, {});
  phase810_ui_ctrl.SetThemeMode(OfficeThemeMode::Light);
  ui.Pump();
}

void TestPptPresenterViewScrollNotesAndPictureCropUi() {
  phase810_ui_ctrl = OfficeController{};
  Application app(Phase8to10UiWorkspace);
  UiTest ui(app, {.viewport = {1440, 820}, .resource_provider = std::make_shared<OfficeResources>()});

  phase810_ui_ctrl.Load(OfficeDocument::CreatePresentation("CropAndPresenter"));
  const std::vector<std::byte> png_stub = {std::byte{0x89}, std::byte{0x50}, std::byte{0x4E}, std::byte{0x47}};
  EXPECT(phase810_ui_ctrl.Presentation().AddImage(png_stub, "pic.png", "Diagram"));
  const std::size_t img_i = phase810_ui_ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;
  phase810_ui_ctrl.Presentation().SelectElement(img_i);
  phase810_ui_ctrl.Presentation().EditActiveSlideNotes("Key presenter talking point for Q4 launch.");
  phase810_ui_ctrl.Presentation().AddSlide("Next Slide", "Upcoming topic");
  phase810_ui_ctrl.Presentation().SetActiveSlide(0);
  phase810_ui_ctrl.Presentation().SelectElement(img_i);
  ui.Pump();

  // Picture Crop controls in Inspector
  ui.Find(UiSelector::Text("10%")).Tap();
  ui.Pump();
  EXPECT(std::fabs(phase810_ui_ctrl.Document()->AsPresentation()->slides[0].elements[img_i].crop.left - 0.10) < 0.01);
  ui.Find(UiSelector::Text("Reset")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsPresentation()->slides[0].elements[img_i].crop.left < 0.001);

  // Presenter View with scrollable Speaker Notes + A+/A- zoom
  phase810_ui_ctrl.Presentation().SetPresenterViewMode(true);
  phase810_ui_ctrl.Presentation().SetPresenting(true);
  ui.Pump();
  const std::string snap = ui.CaptureSnapshot().ToString();
  EXPECT(snap.find("Key presenter talking point for Q4 launch.") != std::string::npos);
  const auto plus_btns = ui.Find(UiSelector::Text("A+")).All();
  EXPECT(!plus_btns.empty());
  if (!plus_btns.empty()) {
    const Rect b = plus_btns.back().bounds;
    ui.TapAt({b.x + b.width * 0.5F, b.y + b.height * 0.5F});
    ui.Pump();
  }
  const auto minus_btns = ui.Find(UiSelector::Text("A-")).All();
  EXPECT(!minus_btns.empty());
  if (!minus_btns.empty()) {
    const Rect b = minus_btns.back().bounds;
    ui.TapAt({b.x + b.width * 0.5F, b.y + b.height * 0.5F});
    ui.Pump();
  }
  phase810_ui_ctrl.Presentation().SetPresenting(false);
}

void TestP2RibbonAndInspectorExposuresUi() {
  phase810_ui_ctrl = OfficeController{};
  Application app(Phase8to10UiWorkspace);
  UiTest ui(app, {.viewport = {1600, 860}, .resource_provider = std::make_shared<OfficeResources>()});

  // 1. Word: Cross-Reference in Fields dropdown + Nested Table in Table Tools
  auto wdoc = OfficeDocument::CreateWord("P2WordUi");
  phase810_ui_ctrl.Load(std::move(wdoc));
  phase810_ui_ctrl.Word().SelectBlock(0);
  ui.Pump();
  ui.Find(UiSelector::Text("Insert")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Fields")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Insert Figure Caption")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Fields")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Insert Cross-Reference")).Tap();
  ui.PumpAndSettle();
  bool has_xref = false;
  for (const auto& blk : phase810_ui_ctrl.Document()->AsWord()->blocks) {
    if (blk.cross_ref_target == "_Ref_Figure_1") has_xref = true;
  }
  EXPECT(has_xref);

  auto tbl_idx = phase810_ui_ctrl.Word().InsertTable(2, 2);
  EXPECT(tbl_idx.has_value());
  phase810_ui_ctrl.Word().SelectBlock(*tbl_idx);
  ui.Pump();
  ui.Find(UiSelector::Text("Table Tools")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Nested Table")).Tap();
  ui.Pump();
  EXPECT(!phase810_ui_ctrl.Document()->AsWord()->blocks[*tbl_idx].table.rows[0].cells[0].nested_tables.empty());

  // 2. Excel: Sparkline dropdown + Define Name + Inspector Defined Names card
  auto wb = OfficeDocument::CreateWorkbook("P2ExcelUi");
  wb.SetCellInput(0, 1, 1, "10"); wb.SetCellInput(0, 1, 2, "25"); wb.SetCellInput(0, 1, 3, "18");
  phase810_ui_ctrl.Load(std::move(wb));
  phase810_ui_ctrl.Spreadsheet().SelectRange({{1, 1}, {1, 3}});
  ui.Pump();
  ui.Find(UiSelector::Text("Insert")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Sparkline")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Line Sparkline")).Tap();
  ui.PumpAndSettle();
  EXPECT(phase810_ui_ctrl.Document()->AsWorkbook()->sheets[0].sparklines.size() == 1);

  ui.Find(UiSelector::Text("Formulas")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Define Name")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsWorkbook()->defined_names.size() == 1);
  EXPECT(ui.CaptureSnapshot().ToString().find("Range_1") != std::string::npos);

  // 3. PPT: Audio dropdown, Slide Master toggle, & MotionPath Inspector button
  phase810_ui_ctrl.Load(OfficeDocument::CreatePresentation("P2PptUi"));
  phase810_ui_ctrl.Presentation().AddShape(SlideShapeKind::RoundedRect, "HeroBox");
  const auto el_i = phase810_ui_ctrl.Document()->AsPresentation()->slides[0].elements.size() - 1;
  phase810_ui_ctrl.Presentation().SelectElement(el_i);
  ui.Pump();
  ui.Find(UiSelector::Text("Path")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Document()->AsPresentation()->slides[0].elements[el_i].entrance_animation ==
         EntranceAnimation::MotionPath);

  ui.Find(UiSelector::Text("Insert")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Audio")).Tap();
  ui.PumpAndSettle();
  ui.Find(UiSelector::Text("Insert Background Audio (Across Slides)")).Tap();
  ui.PumpAndSettle();
  bool has_audio = false;
  for (const auto& el : phase810_ui_ctrl.Document()->AsPresentation()->slides[0].elements) {
    if (el.kind == SlideElementKind::Audio && el.audio && el.audio->play_across_slides) has_audio = true;
  }
  EXPECT(has_audio);

  ui.Find(UiSelector::Text("View")).Tap();
  ui.Pump();
  ui.Find(UiSelector::Text("Slide Master")).Tap();
  ui.Pump();
  EXPECT(phase810_ui_ctrl.Presentation().SlideMasterEditMode());
}

OfficeController responsive_ui_ctrl;
bool responsive_inspector_open_observed = false;

View ResponsiveUiWorkspace() {
  responsive_ui_ctrl = UseOfficeController();
  auto search_open = UseState(false);
  auto inspector_open = UseState(false);
  responsive_inspector_open_observed = inspector_open;

  OfficeViewOptions opts;
  opts.presentation.show_thumbnails = true;
  opts.word.show_ruler = true;

  auto close_search = [search_open] { search_open = false; };

  Views rows;
  rows.Add(Row {
    Row { Text("Find") }.Key("test.toggle_search")
        .With(Frame{.height = 22.0F}, Padding(EdgeInsets::Symmetric(6.0F, 0.0F)))
        .OnClick([search_open] { search_open = !search_open; }),
    Row { Text("Insp") }.Key("test.toggle_inspector")
        .With(Frame{.height = 22.0F}, Padding(EdgeInsets::Symmetric(6.0F, 0.0F)))
        .OnClick([inspector_open] { inspector_open = !inspector_open; }),
  }.With(Frame{.height = 24.0F}, Spacing(6.0F)));
  rows.Add(OfficeRibbonView(responsive_ui_ctrl));
  if (search_open) {
    rows.Add(OfficeSearchBar(responsive_ui_ctrl, close_search).Key("search"));
  }
  rows.Add(
      DrawerLayout(
          OfficeView(responsive_ui_ctrl, opts),
          EndDrawer(OfficeInspectorView(responsive_ui_ctrl))
              .Open(inspector_open)
              .OnOpenChanged([inspector_open](bool open) { inspector_open = open; }))
          .Key("workspace")
          .With(Grow()));
  rows.Add(OfficeStatusBar(responsive_ui_ctrl));
  return Column { std::move(rows) }
      .With(Grow(), CrossAlign(CrossAxisAlignment::Stretch))
      .On<ViewEvents::KeyIntercept>([search_open, inspector_open](const KeyEvent& ev) {
        if (ev.type != KeyEventType::Down) return false;
        if (ev.key == Key::Escape) {
          if (search_open) {
            responsive_ui_ctrl.SetSearchQuery("", responsive_ui_ctrl.ActiveSearchOptions());
            search_open = false;
            return true;
          }
          if (inspector_open) {
            inspector_open = false;
            return true;
          }
        }
        return false;
      });
}

void TestResponsiveExpandedMediumCompactWordUi() {
  responsive_ui_ctrl = OfficeController{};
  Application app(ResponsiveUiWorkspace, {.show_debug_overlay = false});
  UiTest ui(app, {.viewport = {1200, 800}, .resource_provider = std::make_shared<OfficeResources>()});

  auto doc = OfficeDocument::CreateWord("ResponsiveWord");
  doc.AsWord()->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Chapter One"}}, .heading_level = 1}});
  doc.AsWord()->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Mobile responsive layout test body."}}}});
  responsive_ui_ctrl.Load(std::move(doc));
  ui.Pump();

  // 1. Expanded (1200x800): untouched desktop Ribbon & StatusBar
  EXPECT(ui.Find(UiSelector::Text("Home")).Exists());
  EXPECT(ui.Find(UiSelector::Text("Layout")).Exists());
  EXPECT(!ui.Find(UiSelector::Key("office.ribbon.medium")).Exists());
  EXPECT(!ui.Find(UiSelector::Key("office.ribbon.compact")).Exists());
  EXPECT(!ui.Find(UiSelector::Key("office.statusbar.compact")).Exists());

  // 2. Medium (720x800): single-row Tablet toolbar + compact status bar
  ui.SetWindowMetrics({.viewport = {720, 800}});
  ui.Pump();
  EXPECT(ui.Find(UiSelector::Key("office.ribbon.medium")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.statusbar.medium")).Exists());
  EXPECT(!ui.Find(UiSelector::Key("office.ribbon.compact")).Exists());

  // 3. Compact (390x844): default directly editable (no Edit lock), auto-WebFlow reflow, permanent Undo/Redo, native BottomSheet
  ui.SetWindowMetrics({.viewport = {390, 844}});
  ui.PumpAndSettle();
  EXPECT(ui.Find(UiSelector::Key("office.ribbon.compact")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.statusbar.compact")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.view.word.compact")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.top.undo_redo")).Exists());
  EXPECT(!ui.Find(UiSelector::Key("office.mobile.top.edit_toggle")).Exists());
  EXPECT(responsive_ui_ctrl.CompactEditMode());
  EXPECT(responsive_ui_ctrl.Word().LayoutMode() == WordLayoutMode::WebFlow);

  // Tap Mobile Reflow pill -> toggles WordLayoutMode::WebFlow <-> PageLayout with SceneTransition
  ui.Find(UiSelector::Key("office.mobile.top.reflow")).Tap();
  ui.PumpAndSettle();
  EXPECT(responsive_ui_ctrl.Word().LayoutMode() == WordLayoutMode::PageLayout);

  // Tap Bottom Format button -> opens native UseBottomSheet() with live reactive composable body
  ui.Find(UiSelector::Key("office.mobile.bottom.format")).Tap();
  ui.PumpAndSettle();
  EXPECT(ui.Find(UiSelector::Text("Font Size")).Exists());
  ui.PressKey(Key::Escape);
  ui.PumpAndSettle();
  EXPECT(!ui.Find(UiSelector::Text("Font Size")).Exists());

  // Tap Bottom View button -> opens native BottomSheet and switches Dark theme live
  ui.Find(UiSelector::Key("office.mobile.bottom.view")).Tap();
  ui.PumpAndSettle();
  EXPECT(ui.Find(UiSelector::Text("Dark")).Exists());
  ui.Find(UiSelector::Text("Dark")).Tap();
  ui.Pump();
  EXPECT(responsive_ui_ctrl.ThemeMode() == OfficeThemeMode::Dark);
  responsive_ui_ctrl.SetThemeMode(OfficeThemeMode::Light);
  ui.PressKey(Key::Escape);
  ui.PumpAndSettle();

  // 4. Compact SearchBar + Back/Escape dismisses SearchBar, clears query, and closes DrawerLayout
  ui.Find(UiSelector::Key("test.toggle_search")).Tap();
  responsive_ui_ctrl.SetSearchQuery("Mobile");
  ui.Pump(std::chrono::milliseconds(300));
  EXPECT(ui.Find(UiSelector::Key("office.search.compact")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.search.back")).Exists());
  EXPECT(!responsive_ui_ctrl.SearchQuery().empty());

  // Pressing Escape hides search bar and clears search query
  ui.PressKey(Key::Escape);
  ui.Pump(std::chrono::milliseconds(300));
  EXPECT(!ui.Find(UiSelector::Key("office.search.compact")).Exists());
  EXPECT(responsive_ui_ctrl.SearchQuery().empty());

  // Opening search again and tapping the mobile back arrow also closes search cleanly
  ui.Find(UiSelector::Key("test.toggle_search")).Tap();
  responsive_ui_ctrl.SetSearchQuery("Chapter");
  ui.Pump(std::chrono::milliseconds(300));
  EXPECT(ui.Find(UiSelector::Key("office.search.compact")).Exists());
  ui.Find(UiSelector::Key("office.mobile.search.back")).Tap();
  ui.Pump(std::chrono::milliseconds(300));
  EXPECT(!ui.Find(UiSelector::Key("office.search.compact")).Exists());
  EXPECT(responsive_ui_ctrl.SearchQuery().empty());

  // Opening EndDrawer (Inspector) and pressing Escape closes the drawer smoothly
  ui.Find(UiSelector::Key("test.toggle_inspector")).Tap();
  ui.PumpAndSettle();
  EXPECT(responsive_inspector_open_observed);
  EXPECT(ui.Find(UiSelector::Text("Markdown")).Exists());
  ui.PressKey(Key::Escape);
  ui.PumpAndSettle();
  EXPECT(!responsive_inspector_open_observed);

  // 5. Explicit OfficeLayoutMode::Expanded override forces desktop UI even at 390x844
  responsive_ui_ctrl.SetLayoutMode(OfficeLayoutMode::Expanded);
  ui.Pump();
  EXPECT(!ui.Find(UiSelector::Key("office.ribbon.compact")).Exists());
  EXPECT(ui.Find(UiSelector::Text("Home")).Exists());
  EXPECT(ui.Find(UiSelector::Text("Insert")).Exists());

  // Restore Auto -> returns to Compact
  responsive_ui_ctrl.SetLayoutMode(OfficeLayoutMode::Auto);
  ui.Pump();
  EXPECT(ui.Find(UiSelector::Key("office.ribbon.compact")).Exists());
}

void TestResponsiveCompactExcelAndPptTouchUi() {
  responsive_ui_ctrl = OfficeController{};
  Application app(ResponsiveUiWorkspace, {.show_debug_overlay = false});
  UiTest ui(app, {.viewport = {390, 844}, .resource_provider = std::make_shared<OfficeResources>()});

  // 1. Excel Compact: default editable; minimal 1-row formula bar initially hides chips until focused
  auto wb = OfficeDocument::CreateWorkbook("MobileSheet");
  wb.SetCellInput(0, 1, 1, "10");
  wb.SetCellInput(0, 2, 1, "20");
  responsive_ui_ctrl.Load(std::move(wb));
  responsive_ui_ctrl.Spreadsheet().SelectCell(3, 1);
  ui.Pump();

  EXPECT(ui.Find(UiSelector::Key("office.view.sheet.compact")).Exists());
  EXPECT(responsive_ui_ctrl.CompactEditMode());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.formula_bar")).Exists());
  EXPECT(!ui.Find(UiSelector::Key("office.mobile.fx.chips")).Exists());

  // Tapping formula input focuses it and expands quick formula chips smoothly
  ui.Find(UiSelector::Key("office.mobile.fx.input")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  EXPECT(ui.Find(UiSelector::Key("office.mobile.fx.chips")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.fx.chip.SUM(")).Exists());

  ui.Find(UiSelector::Key("office.mobile.fx.chip.SUM(")).Tap();
  ui.Pump();
  EXPECT(responsive_ui_ctrl.Spreadsheet().ActiveFormulaDraft() == "=SUM(");

  // Pressing Escape cancels formula draft and collapses chips
  ui.PressKey(Key::Escape);
  ui.Pump(std::chrono::milliseconds(250));
  EXPECT(!responsive_ui_ctrl.Spreadsheet().IsFormulaReferencePickActive());
  EXPECT(!ui.Find(UiSelector::Key("office.mobile.fx.chips")).Exists());

  // 2. PPT Compact: animated horizontal bottom filmstrip replaces left thumbnail sidebar; tapping thumbnail & "+" works
  responsive_ui_ctrl.Load(OfficeDocument::CreatePresentation("MobileDeck"));
  responsive_ui_ctrl.Presentation().AddSlide("Second Slide", "Details");
  responsive_ui_ctrl.Presentation().SetActiveSlide(0);
  ui.PumpAndSettle();

  EXPECT(ui.Find(UiSelector::Key("office.view.slide.compact")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.slide.filmstrip")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.slide.filmstrip.0")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.slide.filmstrip.1")).Exists());

  ui.Find(UiSelector::Key("office.slide.filmstrip.1")).Tap();
  ui.PumpAndSettle();
  EXPECT(responsive_ui_ctrl.Presentation().ActiveSlideIndex() == 1);

  const std::size_t before_slides = responsive_ui_ctrl.Document()->AsPresentation()->slides.size();
  ui.Find(UiSelector::Key("office.slide.filmstrip.add")).Tap();
  ui.PumpAndSettle();
  EXPECT(responsive_ui_ctrl.Document()->AsPresentation()->slides.size() == before_slides + 1);
}

void TestMobileStageBGesturesHudLongPressAndSlideshowUi() {
  responsive_ui_ctrl = OfficeController{};
  Application app(ResponsiveUiWorkspace, {.show_debug_overlay = false});
  UiTest ui(app, {.viewport = {390, 844}, .resource_provider = std::make_shared<OfficeResources>()});

  // 1. Word Compact: smooth GPU pinch preview shows Zoom HUD & commits once on End; A4 PageLayout supports horizontal scroll
  auto word_doc = OfficeDocument::CreateWord("TouchWord");
  for (int pi = 0; pi < 24; ++pi) {
    word_doc.AsWord()->blocks.push_back(DocumentBlock{
        .kind = BlockKind::Paragraph,
        .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Pinch zoom, horizontal A4 scroll, and stable tap paragraph " + std::to_string(pi) + "."}}}});
  }
  responsive_ui_ctrl.Load(std::move(word_doc));
  responsive_ui_ctrl.ResetZoom();
  ui.PumpAndSettle();

  const Rect surface_box = ui.Find(UiSelector::Key("office.mobile.gesture_surface")).One().bounds;
  const Point center{surface_box.x + surface_box.width * 0.5F, surface_box.y + surface_box.height * 0.5F};

  EXPECT(ui.SendTransform({.phase = TransformInputPhase::Begin, .position = center}));
  EXPECT(ui.SendTransform({.phase = TransformInputPhase::Update, .position = center, .scale = 1.25F}));
  ui.Pump(std::chrono::milliseconds(100));
  EXPECT(ui.Find(UiSelector::Key("office.mobile.zoom_hud")).Exists());
  EXPECT(ui.Find(UiSelector::Text("125%")).Exists());

  EXPECT(ui.SendTransform({.phase = TransformInputPhase::End, .position = center}));
  ui.Pump();
  EXPECT(responsive_ui_ctrl.Zoom() > 1.20F);
  ui.Pump(std::chrono::milliseconds(1000));
  ui.Pump();
  EXPECT(!ui.Find(UiSelector::Key("office.mobile.zoom_hud")).Exists());

  // Switch to A4 PageLayout on 390px phone -> horizontal scrolling across A4 width must work
  responsive_ui_ctrl.ResetZoom();
  responsive_ui_ctrl.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  ui.PumpAndSettle();
  const Point h_consumed = ui.SendScroll({.position = center, .delta_x = 120.0F});
  ui.Pump();
  EXPECT(h_consumed.x > 10.0F);
  // Return to WebFlow for subsequent tests
  responsive_ui_ctrl.Word().SetLayoutMode(WordLayoutMode::WebFlow);
  ui.PumpAndSettle();

  // 2. Excel Compact: 1-finger touch drag pans instead of creating a multi-cell range; 2-finger touch pinch zooms;
  //    and LongPress opens the mobile context action BottomSheet
  auto wb = OfficeDocument::CreateWorkbook("TouchSheet");
  for (std::uint32_t r = 1; r <= 40; ++r) {
    wb.SetCellInput(0, r, 1, "R" + std::to_string(r));
    wb.SetCellInput(0, r, 2, std::to_string(r * 10));
  }
  responsive_ui_ctrl.Load(std::move(wb));
  responsive_ui_ctrl.ResetZoom();
  responsive_ui_ctrl.Spreadsheet().SelectCell(1, 1);
  ui.PumpAndSettle();

  const Rect grid_box = ui.Find(UiSelector::Key("office.mobile.gesture_surface")).One().bounds;
  const Point g_center{grid_box.x + grid_box.width * 0.5F, grid_box.y + grid_box.height * 0.5F};

  // Single-finger touch drag pans without extending cell selection into a multi-cell range
  ui.Drag({g_center.x, g_center.y + 80.0F}, {g_center.x - 40.0F, g_center.y - 80.0F},
          {.duration = std::chrono::milliseconds(180), .segments = 8,
           .pointer = {.device_kind = PointerDeviceKind::Touch, .pointer_id = 11}});
  ui.Pump();
  const CellSelection after_pan = responsive_ui_ctrl.Spreadsheet().ActiveCellSelection();
  EXPECT(after_pan.anchor_row == after_pan.end_row);
  EXPECT(after_pan.anchor_col == after_pan.end_col);

  // Two-finger raw touch pinch on the Excel grid is NOT blocked by single-pointer cell capture
  const Point p1_start{g_center.x - 30.0F, g_center.y};
  const Point p2_start{g_center.x + 30.0F, g_center.y};
  ui.SendPointer({.type = PointerEventType::Down, .pointer_id = 21, .position = p1_start,
                  .device_kind = PointerDeviceKind::Touch, .changed_button = PointerButton::Primary,
                  .pressed_buttons = PointerButton::Primary});
  ui.SendPointer({.type = PointerEventType::Down, .pointer_id = 22, .position = p2_start,
                  .device_kind = PointerDeviceKind::Touch, .changed_button = PointerButton::Primary,
                  .pressed_buttons = PointerButton::Primary});
  ui.Pump();
  ui.SendPointer({.type = PointerEventType::Move, .pointer_id = 21, .position = {g_center.x - 65.0F, g_center.y},
                  .device_kind = PointerDeviceKind::Touch, .pressed_buttons = PointerButton::Primary});
  ui.SendPointer({.type = PointerEventType::Move, .pointer_id = 22, .position = {g_center.x + 65.0F, g_center.y},
                  .device_kind = PointerDeviceKind::Touch, .pressed_buttons = PointerButton::Primary});
  ui.Pump(std::chrono::milliseconds(80));
  EXPECT(ui.Find(UiSelector::Key("office.mobile.zoom_hud")).Exists());
  ui.SendPointer({.type = PointerEventType::Up, .pointer_id = 21, .position = {g_center.x - 65.0F, g_center.y},
                  .device_kind = PointerDeviceKind::Touch, .changed_button = PointerButton::Primary});
  ui.SendPointer({.type = PointerEventType::Up, .pointer_id = 22, .position = {g_center.x + 65.0F, g_center.y},
                  .device_kind = PointerDeviceKind::Touch, .changed_button = PointerButton::Primary});
  ui.Pump();
  EXPECT(responsive_ui_ctrl.Zoom() > 1.25F);
  ui.Pump(std::chrono::milliseconds(1000));
  ui.Pump();

  // Regression: after 2-finger pinch zoom (even when TransformGesture steals pointers), single-finger touch tap MUST still select cells!
  const CellSelection before_tap = responsive_ui_ctrl.Spreadsheet().ActiveCellSelection();
  ui.TapAt({grid_box.x + 180.0F, grid_box.y + 180.0F},
           {.device_kind = PointerDeviceKind::Touch, .pointer_id = 25});
  ui.PumpAndSettle();
  const CellSelection after_tap = responsive_ui_ctrl.Spreadsheet().ActiveCellSelection();
  EXPECT(after_tap.anchor_row != before_tap.anchor_row || after_tap.anchor_col != before_tap.anchor_col);

  // LongPressGesture (hold 600ms) opens mobile floating context pill (not a BottomSheet) and Escape dismisses it
  ui.SendPointer({.type = PointerEventType::Down, .pointer_id = 31, .position = g_center,
                  .device_kind = PointerDeviceKind::Touch, .changed_button = PointerButton::Primary,
                  .pressed_buttons = PointerButton::Primary});
  ui.Pump();
  ui.Pump(std::chrono::milliseconds(600));
  ui.PumpAndSettle();
  EXPECT(ui.Find(UiSelector::Key("office.mobile.floating_context")).Exists());
  ui.SendPointer({.type = PointerEventType::Up, .pointer_id = 31, .position = g_center,
                  .device_kind = PointerDeviceKind::Touch, .changed_button = PointerButton::Primary});
  ui.PumpAndSettle();
  ui.PressKey(Key::Escape);
  ui.PumpAndSettle();
  EXPECT(!ui.Find(UiSelector::Key("office.mobile.floating_context")).Exists());

  // 3. PPT Compact: horizontal swipe on blank stage switches slides; slideshow tap zones & swipe-down exit work
  auto deck = OfficeDocument::CreatePresentation("TouchDeck");
  deck.AsPresentation()->slides.front().elements.clear();
  responsive_ui_ctrl.Load(std::move(deck));
  responsive_ui_ctrl.ResetZoom();
  responsive_ui_ctrl.Presentation().AddSlide("Slide Two", "Swipe target");
  responsive_ui_ctrl.Presentation().SetActiveSlide(0);
  ui.PumpAndSettle();

  const Rect stage_box = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
  const float sy = stage_box.y + stage_box.height - 16.0F;
  ui.Drag({stage_box.x + stage_box.width - 24.0F, sy}, {stage_box.x + 24.0F, sy},
          {.duration = std::chrono::milliseconds(160), .segments = 6,
           .pointer = {.device_kind = PointerDeviceKind::Touch, .pointer_id = 41}});
  ui.PumpAndSettle();
  EXPECT(responsive_ui_ctrl.Presentation().ActiveSlideIndex() == 1);

  ui.Drag({stage_box.x + 24.0F, sy}, {stage_box.x + stage_box.width - 24.0F, sy},
          {.duration = std::chrono::milliseconds(160), .segments = 6,
           .pointer = {.device_kind = PointerDeviceKind::Touch, .pointer_id = 42}});
  ui.PumpAndSettle();
  EXPECT(responsive_ui_ctrl.Presentation().ActiveSlideIndex() == 0);

  // Enter slideshow: compact HUD renders, right-zone tap advances, left-30% tap goes back, swipe-down exits
  responsive_ui_ctrl.Presentation().SetPresenting(true);
  ui.Pump(std::chrono::milliseconds(200));
  EXPECT(ui.Find(UiSelector::Key("office.slideshow.hud.compact")).Exists());

  ui.TapAt({310.0F, 360.0F}, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 51});
  ui.Pump(std::chrono::milliseconds(500));
  EXPECT(responsive_ui_ctrl.Presentation().ActiveSlideIndex() == 1);

  ui.TapAt({40.0F, 360.0F}, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 52});
  ui.Pump(std::chrono::milliseconds(500));
  EXPECT(responsive_ui_ctrl.Presentation().ActiveSlideIndex() == 0);

  ui.Drag({195.0F, 240.0F}, {195.0F, 420.0F},
          {.duration = std::chrono::milliseconds(160), .segments = 6,
           .pointer = {.device_kind = PointerDeviceKind::Touch, .pointer_id = 53}});
  ui.PumpAndSettle();
  EXPECT(!responsive_ui_ctrl.Presentation().IsPresenting());
}

void TestMobileKeyboardAccessoryBarAndDrawerSwitchUi() {
  responsive_ui_ctrl = OfficeController{};
  auto drawer_workspace = []() -> View {
    auto ctrl = UseOfficeController();
    responsive_ui_ctrl = ctrl;
    auto outline_open = UseState(false);
    auto inspector_open = UseState(false);
    const DocumentFormat fmt = ctrl.Format();
    View start_content = (fmt == DocumentFormat::Docx)
                             ? (static_cast<bool>(outline_open)
                                    ? WordOutlineView(ctrl)
                                    : View(Column {}.Key("test.drawer.start.idle").With(Frame{.width = 240.0F})))
                             : View{};
    View end_content = static_cast<bool>(inspector_open)
                           ? OfficeInspectorView(ctrl)
                           : View(Column {}.Key("test.drawer.end.idle").With(Frame{.width = 280.0F}));
    View body = DrawerLayout(
                    OfficeView(ctrl),
                    StartDrawer(std::move(start_content))
                        .Open(outline_open)
                        .OnOpenChanged([outline_open](bool o) { outline_open = o; }),
                    EndDrawer(std::move(end_content))
                        .Open(inspector_open)
                        .OnOpenChanged([inspector_open](bool o) { inspector_open = o; }))
                    .Key("test.ws.drawer")
                    .With(Grow());
    return Column {
      OfficeRibbonView(ctrl),
      std::move(body),
      OfficeStatusBar(ctrl),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
  };

  Application app(drawer_workspace, {.show_debug_overlay = false});
  UiTest ui(app, {.viewport = {390, 844}, .resource_provider = std::make_shared<OfficeResources>()});

  // 1. Load Word -> verify PreventFocusChange keeps editor focus across bottom IME bar, anchored Popups, and top Undo bar
  auto word_doc = OfficeDocument::CreateWord("ImeDoc");
  word_doc.AsWord()->blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = "Hello world"}}}});
  responsive_ui_ctrl.Load(std::move(word_doc));
  ui.PumpAndSettle();

  const Rect word_box = ui.Find(UiSelector::Key("office.mobile.gesture_surface")).One().bounds;
  ui.TapAt({word_box.x + 80.0F, word_box.y + 40.0F}, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 71});
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(ui.ActiveTextInput().has_value());

  // Show keyboard -> Keyboard Accessory Bar renders in OfficeStatusBar with PreventFocusChange{}
  ui.SetWindowMetrics(WindowMetrics{.viewport = {390.0F, 540.0F}, .keyboard_bounds = Rect{0.0F, 540.0F, 390.0F, 304.0F}});
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime_bar")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime.bold")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime.format")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime.insert")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime.dismiss")).Exists());

  // Tapping Bold on the IME accessory bar applies formatting WITHOUT losing focus / ending TextInput!
  const bool was_bold = responsive_ui_ctrl.Word().ActiveRunStyle().bold;
  ui.Find(UiSelector::Key("office.mobile.ime.bold")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(responsive_ui_ctrl.Word().ActiveRunStyle().bold != was_bold);
  EXPECT(ui.ActiveTextInput().has_value());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime_bar")).Exists());

  // Tapping Bullet list mutates document and pushes Undo; tapping Top Bar Undo (PreventFocusChange{}) reverts WITHOUT losing focus!
  ui.Find(UiSelector::Key("office.mobile.ime.bullet")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(responsive_ui_ctrl.CanUndo());
  EXPECT(ui.ActiveTextInput().has_value());
  const Rect undo_redo_box = ui.Find(UiSelector::Key("office.mobile.top.undo_redo")).One().bounds;
  ui.TapAt({undo_redo_box.x + 18.0F, undo_redo_box.y + undo_redo_box.height * 0.5F},
           {.device_kind = PointerDeviceKind::Touch, .pointer_id = 72});
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(!responsive_ui_ctrl.CanUndo());
  EXPECT(ui.ActiveTextInput().has_value());

  // Tapping leftmost Format button (inside default 24dp drawer edge zone!) opens Popup AND tapping inside it preserves focus!
  ui.Find(UiSelector::Key("office.mobile.ime.format")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(ui.Find(UiSelector::Key("office.mobile.popup.format")).Exists());
  EXPECT(ui.ActiveTextInput().has_value());
  const double pt_before = responsive_ui_ctrl.Word().ActiveRunStyle().font_size_pt.value_or(11.0);
  ui.Find(UiSelector::Text("+")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(responsive_ui_ctrl.Word().ActiveRunStyle().font_size_pt.value_or(11.0) > pt_before);
  EXPECT(ui.ActiveTextInput().has_value());
  ui.PressKey(Key::Escape);
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();

  ui.Find(UiSelector::Key("office.mobile.ime.insert")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(ui.Find(UiSelector::Key("office.mobile.popup.insert")).Exists());
  EXPECT(ui.ActiveTextInput().has_value());
  ui.PressKey(Key::Escape);
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();

  // 2. Switch to Excel and PPT cleanly in single DrawerLayout with StartDrawer(View{}) omission
  auto wb = OfficeDocument::CreateWorkbook("SwitchSheet");
  wb.SetCellInput(0, 1, 1, "100");
  responsive_ui_ctrl.Load(std::move(wb));
  ui.PumpAndSettle();
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime_bar")).Exists());
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime.autosum")).Exists());

  // Focusing Excel's formula TextField and tapping IME Bold preserves TextField focus via PreventFocusChange{}!
  ui.Find(UiSelector::Key("office.mobile.fx.input")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(ui.Find(UiSelector::Key("office.mobile.fx.chips")).Exists());
  EXPECT(ui.ActiveTextInput().has_value());
  ui.Find(UiSelector::Key("office.mobile.ime.bold")).Tap();
  ui.Pump(std::chrono::milliseconds(250));
  ui.Pump();
  EXPECT(ui.ActiveTextInput().has_value());

  auto deck = OfficeDocument::CreatePresentation("SwitchDeck");
  responsive_ui_ctrl.Load(std::move(deck));
  ui.PumpAndSettle();
  EXPECT(ui.Find(UiSelector::Key("office.mobile.ime_bar")).Exists());

  // Hide keyboard -> regular 5-tab bottom bar returns
  ui.SetWindowMetrics(WindowMetrics{.viewport = {390.0F, 844.0F}});
  ui.PumpAndSettle();
  EXPECT(ui.Find(UiSelector::Key("office.statusbar.compact")).Exists());
}

void TestZoomPreservesViewportAnchorAcrossWordExcelAndPptUi() {
  responsive_ui_ctrl = OfficeController{};
  Application app(ResponsiveUiWorkspace, {.show_debug_overlay = false});
  UiTest ui(app, {.viewport = {390, 844}, .resource_provider = std::make_shared<OfficeResources>()});

  auto settle_frame = [&]() {
    ui.Pump();
    ui.Pump(std::chrono::milliseconds(160));
    ui.Pump();
  };
  auto pinch_zoom = [&](Point center, float scale) {
    EXPECT(ui.SendTransform({.phase = TransformInputPhase::Begin, .position = center}));
    EXPECT(ui.SendTransform({.phase = TransformInputPhase::Update, .position = center, .scale = scale}));
    EXPECT(ui.SendTransform({.phase = TransformInputPhase::End, .position = center}));
    settle_frame();
  };

  // 1. Word Compact (WebFlow + PageLayout): scrolling to a later section and pinching 2x keeps that exact section centered!
  auto word_doc = OfficeDocument::CreateWord("ZoomAnchorWord");
  for (int i = 1; i <= 24; ++i) {
    word_doc.AsWord()->blocks.push_back(DocumentBlock{
        .kind = BlockKind::Paragraph,
        .paragraph = OfficeParagraph{
            .runs = {OfficeRun{.text = "Section " + std::to_string(i) +
                                       ": Detailed mobile reflow paragraph content for viewport center anchor testing."}}}});
  }
  responsive_ui_ctrl.Load(std::move(word_doc));
  responsive_ui_ctrl.ResetZoom();
  settle_frame();

  const Rect word_box = ui.Find(UiSelector::Key("office.mobile.gesture_surface")).One().bounds;
  const Point word_center{word_box.x + word_box.width * 0.5F, word_box.y + word_box.height * 0.5F};
  for (int step = 0; step < 6; ++step) {
    (void)ui.SendScroll({.position = word_center, .delta_y = 220.0F});
    ui.Pump();
  }
  settle_frame();

  ui.TapAt(word_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 81});
  settle_frame();
  const std::size_t word_blk_before = responsive_ui_ctrl.Word().SelectedBlockIndex();
  EXPECT(word_blk_before >= 10U);

  pinch_zoom(word_center, 2.0F);
  EXPECT(responsive_ui_ctrl.Zoom() > 1.9F);
  ui.TapAt(word_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 82});
  settle_frame();
  const std::size_t word_blk_zoomed = responsive_ui_ctrl.Word().SelectedBlockIndex();
  const std::size_t word_diff_in = (word_blk_zoomed > word_blk_before)
                                       ? (word_blk_zoomed - word_blk_before)
                                       : (word_blk_before - word_blk_zoomed);
  EXPECT(word_diff_in <= 1U);

  // Zooming back out to 1.0x also stays on the same section!
  pinch_zoom(word_center, 0.5F);
  EXPECT(responsive_ui_ctrl.Zoom() < 1.1F);
  ui.TapAt(word_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 83});
  settle_frame();
  const std::size_t word_blk_out = responsive_ui_ctrl.Word().SelectedBlockIndex();
  const std::size_t word_diff_out = (word_blk_out > word_blk_before)
                                        ? (word_blk_out - word_blk_before)
                                        : (word_blk_before - word_blk_out);
  EXPECT(word_diff_out <= 1U);

  // Switching WebFlow -> A4 PageLayout and pinching 1.8x also preserves the visible section!
  responsive_ui_ctrl.Word().SetLayoutMode(WordLayoutMode::PageLayout);
  settle_frame();
  ui.TapAt(word_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 84});
  settle_frame();
  const std::size_t word_a4_before = responsive_ui_ctrl.Word().SelectedBlockIndex();
  EXPECT(word_a4_before >= 8U);
  pinch_zoom(word_center, 1.8F);
  ui.TapAt(word_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 85});
  settle_frame();
  const std::size_t word_a4_after = responsive_ui_ctrl.Word().SelectedBlockIndex();
  const std::size_t word_a4_diff = (word_a4_after > word_a4_before)
                                       ? (word_a4_after - word_a4_before)
                                       : (word_a4_before - word_a4_after);
  EXPECT(word_a4_diff <= 1U);

  // 2. Excel Compact: scrolling deep into rows/cols and pinching 2x keeps the same cell centered!
  auto wb = OfficeDocument::CreateWorkbook("ZoomAnchorSheet");
  for (std::uint32_t r = 1; r <= 90; ++r) {
    for (std::uint32_t c = 1; c <= 14; ++c) {
      wb.SetCellInput(0, r, c, "R" + std::to_string(r) + "C" + std::to_string(c));
    }
  }
  responsive_ui_ctrl.Load(std::move(wb));
  responsive_ui_ctrl.ResetZoom();
  settle_frame();

  const Rect grid_box = ui.Find(UiSelector::Key("office.mobile.gesture_surface")).One().bounds;
  const Point grid_center{grid_box.x + grid_box.width * 0.5F, grid_box.y + grid_box.height * 0.5F};
  for (int step = 0; step < 6; ++step) {
    (void)ui.SendScroll({.position = grid_center, .delta_y = 260.0F});
    ui.Pump();
  }
  (void)ui.SendScroll({.position = grid_center, .delta_x = 320.0F});
  settle_frame();

  ui.TapAt(grid_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 86});
  settle_frame();
  const CellSelection xl_before = responsive_ui_ctrl.Spreadsheet().ActiveCellSelection();
  EXPECT(xl_before.anchor_row >= 25U);
  EXPECT(xl_before.anchor_col >= 4U);

  pinch_zoom(grid_center, 2.0F);
  EXPECT(responsive_ui_ctrl.Zoom() > 1.9F);
  ui.TapAt(grid_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 87});
  settle_frame();
  const CellSelection xl_after = responsive_ui_ctrl.Spreadsheet().ActiveCellSelection();
  const std::uint32_t row_diff = (xl_after.anchor_row > xl_before.anchor_row)
                                     ? (xl_after.anchor_row - xl_before.anchor_row)
                                     : (xl_before.anchor_row - xl_after.anchor_row);
  const std::uint32_t col_diff = (xl_after.anchor_col > xl_before.anchor_col)
                                     ? (xl_after.anchor_col - xl_before.anchor_col)
                                     : (xl_before.anchor_col - xl_after.anchor_col);
  EXPECT(row_diff <= 1U);
  EXPECT(col_diff <= 1U);

  // 3. PPT Compact: pinching 2x keeps the slide center centered instead of snapping to the top-left corner!
  auto deck = OfficeDocument::CreatePresentation("ZoomAnchorDeck");
  auto& slide = deck.AsPresentation()->slides.front();
  slide.elements.clear();
  SlideElement corner_box;
  corner_box.kind = SlideElementKind::Shape;
  corner_box.shape_kind = SlideShapeKind::Rectangle;
  corner_box.x_pt = 16.0;
  corner_box.y_pt = 16.0;
  corner_box.width_pt = 120.0;
  corner_box.height_pt = 70.0;
  corner_box.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "TopLeft"}}});
  slide.elements.push_back(corner_box);

  SlideElement center_box;
  center_box.kind = SlideElementKind::Shape;
  center_box.shape_kind = SlideShapeKind::RoundedRect;
  center_box.x_pt = 360.0;
  center_box.y_pt = 200.0;
  center_box.width_pt = 240.0;
  center_box.height_pt = 140.0;
  center_box.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "CenterTarget"}}});
  slide.elements.push_back(center_box);

  responsive_ui_ctrl.Load(std::move(deck));
  responsive_ui_ctrl.ResetZoom();
  responsive_ui_ctrl.Presentation().SelectElement(std::nullopt);
  settle_frame();

  const Rect ppt_box = ui.Find(UiSelector::Key("office.mobile.gesture_surface")).One().bounds;
  const Point ppt_center{ppt_box.x + ppt_box.width * 0.5F, ppt_box.y + ppt_box.height * 0.5F};
  pinch_zoom(ppt_center, 2.2F);
  EXPECT(responsive_ui_ctrl.Zoom() > 2.1F);
  const Rect stage_after = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
  EXPECT(std::fabs((stage_after.x + stage_after.width * 0.5F) - ppt_center.x) <= 2.0F);
  EXPECT(std::fabs((stage_after.y + stage_after.height * 0.5F) - ppt_center.y) <= 2.0F);

  ui.TapAt(ppt_center, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 88});
  settle_frame();
  const auto ppt_sel = responsive_ui_ctrl.Presentation().SelectedElementIndex();
  EXPECT(ppt_sel.has_value());
  if (ppt_sel.has_value()) {
    EXPECT(*ppt_sel == 1U); // Must hit CenterTarget (index 1), NOT TopLeft (index 0) or empty margin!
  }
}

void TestTouchDownCancelNeverTriggersClickAcrossSurfaces() {
  auto send_touch_down_cancel = [](UiTest& ui, Point pt, std::int64_t id) {
    PointerEvent down{};
    down.type = PointerEventType::Down;
    down.pointer_id = id;
    down.position = pt;
    down.changed_button = PointerButton::Primary;
    down.pressed_buttons = PointerButton::Primary;
    down.device_kind = PointerDeviceKind::Touch;
    ui.SendPointer(down);
    ui.Pump();
    PointerEvent cancel{};
    cancel.type = PointerEventType::Cancel;
    cancel.pointer_id = id;
    cancel.position = pt;
    cancel.changed_button = PointerButton::None;
    cancel.pressed_buttons = PointerButton::None;
    cancel.device_kind = PointerDeviceKind::Touch;
    ui.SendPointer(cancel);
    ui.Pump();
  };

  // 1. Word: Touch Down -> Cancel on a checklist/content-control or equation must NOT toggle or focus.
  {
    auto doc = OfficeDocument::CreateWord("TouchCancelWord");
    doc.AsWord()->blocks.clear();
    DocumentBlock first;
    first.kind = BlockKind::Paragraph;
    first.paragraph.runs.push_back(OfficeRun{.text = "First block"});
    doc.AsWord()->blocks.push_back(first);

    DocumentBlock check;
    check.kind = BlockKind::ContentControl;
    check.content_control.kind = ContentControlKind::CheckBox;
    check.content_control.alias = "Confirm";
    check.content_control.checked = false;
    doc.AsWord()->blocks.push_back(check);

    session.Load(std::move(doc));
    session.ResetZoom();
    session.Word().SetLayoutMode(WordLayoutMode::PageLayout);
    EXPECT(session.Word().InsertEquation("E=mc^2").has_value());
    session.Word().SelectBlock(0);

    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 760}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();

    // Send Touch Down -> Cancel across the visual block / equation / paragraph area
    for (float y : {170.0F, 210.0F, 250.0F, 290.0F}) {
      send_touch_down_cancel(ui, {420.0F, y}, static_cast<std::int64_t>(y));
    }
    EXPECT(session.Word().SelectedBlockIndex() == 0U);
    EXPECT(!session.Document()->AsWord()->blocks[1].content_control.checked);
    EXPECT(!ui.ActiveTextInput().has_value());
  }

  // 2. Excel: Touch Down -> Cancel on cells, select-all corner, and sheet tabs must NOT change selection or active sheet;
  //           Touch Down -> Up DOES select cell and switch sheet.
  {
    auto book = OfficeDocument::CreateWorkbook("TouchCancelBook");
    book.SetCellInput(0, 1, 1, "A1");
    book.SetCellInput(0, 3, 2, "B3");
    book.AddWorksheet("SecondSheet");
    session.Load(std::move(book));
    session.ResetZoom();
    session.Spreadsheet().SelectCell(1, 1);

    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 760}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();

    // Touch Down -> Cancel on B3 cell area & top-left select-all corner
    send_touch_down_cancel(ui, {260.0F, 180.0F}, 201);
    send_touch_down_cancel(ui, {20.0F, 60.0F}, 202);
    const auto sel_after_cancel = session.Spreadsheet().ActiveCellSelection();
    EXPECT(sel_after_cancel.anchor_row == 1U && sel_after_cancel.anchor_col == 1U);
    EXPECT(sel_after_cancel.end_row == 1U && sel_after_cancel.end_col == 1U);
    EXPECT(session.Spreadsheet().ActiveSheetIndex() == 0U);

    // Touch Down -> Cancel on "SecondSheet" tab must NOT switch active sheet
    const auto tab_matches = ui.Find(UiSelector::Text("SecondSheet")).All();
    EXPECT(!tab_matches.empty());
    if (!tab_matches.empty()) {
      const Rect tb = tab_matches.front().bounds;
      const Point tab_pt{tb.x + tb.width * 0.5F, tb.y + tb.height * 0.5F};
      send_touch_down_cancel(ui, tab_pt, 203);
      EXPECT(session.Spreadsheet().ActiveSheetIndex() == 0U);

      // Clean Touch Down -> Up on "SecondSheet" tab MUST switch active sheet
      ui.TapAt(tab_pt, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 204});
      ui.Pump();
      EXPECT(session.Spreadsheet().ActiveSheetIndex() == 1U);
    }
  }

  // 3. PPT: Touch Down -> Cancel on element, blank canvas, and slide thumbnail must NOT alter selection or active slide;
  //         Touch Down -> Up DOES select element, deselect on blank canvas, and switch slide thumbnail.
  {
    auto deck = OfficeDocument::CreatePresentation("TouchCancelDeck");
    auto& pres = *deck.AsPresentation();
    pres.slides.front().elements.clear();
    SlideElement box;
    box.kind = SlideElementKind::TextBox;
    box.name = "CancelTarget";
    box.x_pt = 160.0;
    box.y_pt = 140.0;
    box.width_pt = 420.0;
    box.height_pt = 160.0;
    box.paragraphs.push_back(OfficeParagraph{.runs = {OfficeRun{.text = "Stay Unselected"}}});
    pres.slides.front().elements.push_back(std::move(box));
    pres.slides.push_back(Slide{.title = "SlideTwo"});

    session.Load(std::move(deck));
    session.ResetZoom();
    session.Presentation().SelectElement(std::nullopt);

    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 760}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();

    const Rect stage = ui.Find(UiSelector::Key("office.slide.stage")).One().bounds;
    const Point box_pt{
        stage.x + stage.width * static_cast<float>((160.0 + 210.0) / pres.slide_width_pt),
        stage.y + stage.height * static_cast<float>((140.0 + 80.0) / pres.slide_height_pt),
    };
    const Point blank_pt{stage.x + 20.0F, stage.y + stage.height - 20.0F};

    // Touch Down -> Cancel on element must NOT select it
    send_touch_down_cancel(ui, box_pt, 301);
    EXPECT(!session.Presentation().SelectedElementIndex().has_value());

    // Clean Touch Down -> Up on element MUST select it
    ui.TapAt(box_pt, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 302});
    ui.Pump();
    EXPECT(session.Presentation().SelectedElementIndex() == std::optional<std::size_t>(0U));

    // Touch Down -> Cancel on blank canvas must NOT deselect the currently selected element
    send_touch_down_cancel(ui, blank_pt, 303);
    EXPECT(session.Presentation().SelectedElementIndex() == std::optional<std::size_t>(0U));

    // Touch Down -> Cancel on Slide 2 thumbnail ("2") must NOT switch active slide
    const auto thumb_matches = ui.Find(UiSelector::Text("2")).All();
    if (!thumb_matches.empty()) {
      const Rect thb = thumb_matches.front().bounds;
      const Point thumb_pt{thb.x + 40.0F, thb.y + 12.0F};
      send_touch_down_cancel(ui, thumb_pt, 304);
      EXPECT(session.Presentation().ActiveSlideIndex() == 0U);

      // Clean Touch Down -> Up on Slide 2 thumbnail MUST switch active slide
      ui.TapAt(thumb_pt, {.device_kind = PointerDeviceKind::Touch, .pointer_id = 305});
      ui.Pump();
      EXPECT(session.Presentation().ActiveSlideIndex() == 1U);
    }
  }
}

void AssertMenuDescendantsInsideShell(UiTest& ui, const char* shell_key, float max_expected_width) {
  const auto shell_q = ui.Find(UiSelector::Key(shell_key));
  REQUIRE(shell_q.Exists());
  const Rect shell = shell_q.One().bounds;
  CAPTURE(shell_key, shell.x, shell.y, shell.width, shell.height);
  CHECK(shell.width > 100.0F);
  CHECK(shell.width <= max_expected_width);
  CHECK(shell.height <= 560.0F);
  const auto descendants = shell_q.Find(UiSelector::Enabled(true)).All();
  REQUIRE(!descendants.empty());
  for (const UiNodeInfo& node : descendants) {
    if (!node.participates_in_layout || node.bounds.width <= 0.0F || node.bounds.height <= 0.0F) continue;
    CAPTURE(node.type, node.bounds.x, node.bounds.y, node.bounds.width, node.bounds.height);
    // Every laid-out child (including mini-toolbar hover targets) must stay strictly inside the 1px border horizontally.
    CHECK(node.bounds.x >= shell.x + 1.0F - 0.05F);
    CHECK(node.bounds.x + node.bounds.width <= shell.x + shell.width - 1.0F + 0.05F);
  }
}

void SendRightClickAt(UiTest& ui, Point pt) {
  ui.SendPointer({.type = PointerEventType::Down,
                  .pointer_id = 1,
                  .position = pt,
                  .changed_button = PointerButton::Secondary,
                  .pressed_buttons = PointerButton::Secondary});
  ui.SendPointer({.type = PointerEventType::Up,
                  .pointer_id = 1,
                  .position = pt,
                  .changed_button = PointerButton::Secondary});
  ui.PumpAndSettle();
}

void TestContextMenuBoundsContainmentAcrossFormats() {
  // 1. Word paragraph context menu (10-button mini-toolbar must never overflow right border)
  {
    auto doc = OfficeDocument::CreateWord("Paragraph context menu layout verification");
    session.Load(std::move(doc));
    session.ResetZoom();
    REQUIRE(session.Word().InsertParagraphAfter(0));
    REQUIRE(session.Word().EditParagraphText(1, "Second paragraph for right-click target."));
    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 820}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    SendRightClickAt(ui, {540.0F, 300.0F});
    AssertMenuDescendantsInsideShell(ui, "office.context_menu", 340.0F);
    // Also verify the mini-toolbar actually caused adaptive expansion (>= 280dp) instead of clipping at 266dp.
    const Rect shell = ui.Find(UiSelector::Key("office.context_menu")).One().bounds;
    CHECK(shell.width >= 280.0F);
    ui.PressKey(Key::Escape);
    ui.Pump();
  }

  // 2. Word table cell context menu
  {
    auto doc = OfficeDocument::CreateWord("Table context menu test");
    session.Load(std::move(doc));
    session.ResetZoom();
    REQUIRE(session.Word().InsertTable(2, 2));
    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 820}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    SendRightClickAt(ui, {460.0F, 360.0F});
    AssertMenuDescendantsInsideShell(ui, "office.context_menu", 340.0F);
    ui.PressKey(Key::Escape);
    ui.Pump();
  }

  // 3. Excel cell context menu
  {
    auto doc = OfficeDocument::CreateWorkbook("Sheet1");
    session.Load(std::move(doc));
    session.ResetZoom();
    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 820}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    SendRightClickAt(ui, {300.0F, 320.0F});
    AssertMenuDescendantsInsideShell(ui, "office.context_menu", 320.0F);
    ui.PressKey(Key::Escape);
    ui.Pump();
  }

  // 4. Presentation stage element context menu
  {
    auto doc = OfficeDocument::CreatePresentation("StageMenu");
    session.Load(std::move(doc));
    session.ResetZoom();
    Application app(Workspace);
    UiTest ui(app, {.viewport = {1200, 820}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    SendRightClickAt(ui, {620.0F, 360.0F});
    AssertMenuDescendantsInsideShell(ui, "office.context_menu", 320.0F);
    ui.PressKey(Key::Escape);
    ui.Pump();
  }
}

void TestChromeRibbonInspectorBackstageBoundsRegression() {
  // 1. Expanded search bar and status bar at minimum Expanded width (840dp) stay strictly inside viewport
  {
    auto doc = OfficeDocument::CreateWorkbook("Sheet1");
    session.Load(std::move(doc));
    REQUIRE(session.Spreadsheet().EditCell(1, 1, "125000.5"));
    REQUIRE(session.Spreadsheet().EditCell(1, 2, "250000.75"));
    REQUIRE(session.Spreadsheet().EditCell(1, 3, "375000.25"));
    session.Spreadsheet().SelectRange(CellRange{1, 1, 1, 3});
    Application app([]() -> View {
      return Column {
        OfficeSearchBar(session, [] {}),
        OfficeView(session),
        OfficeStatusBar(session),
      }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
    });
    UiTest ui(app, {.viewport = {840, 700}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto close_btn = ui.Find(UiSelector::Key("office.search.close"));
    REQUIRE(close_btn.Exists());
    CHECK(close_btn.One().bounds.x + close_btn.One().bounds.width <= 840.0F - 4.0F);
    const auto status_bar = ui.Find(UiSelector::Key("office.status.bar"));
    REQUIRE(status_bar.Exists());
    const auto zoom_lbl = status_bar.Find(UiSelector::Text("100%"));
    REQUIRE(zoom_lbl.Exists());
    CHECK(zoom_lbl.One().bounds.x + zoom_lbl.One().bounds.width <= 840.0F);
  }

  // 2. Backstage template cards flow cleanly inside Medium 760dp viewport without horizontal clipping
  {
    session.Load(OfficeDocument::CreateWord("Backstage Flow Test"));
    session.SetBackstageOpen(true);
    Application app(Workspace);
    UiTest ui(app, {.viewport = {760, 700}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto tpl = ui.Find(UiSelector::Key("office.backstage.templates"));
    REQUIRE(tpl.Exists());
    const Rect tb = tpl.One().bounds;
    CHECK(tb.x + tb.width <= 760.0F);
    for (const UiNodeInfo& node : tpl.Find(UiSelector::Enabled(true)).All()) {
      if (!node.participates_in_layout || node.bounds.width <= 0.0F) continue;
      CHECK(node.bounds.x + node.bounds.width <= 760.0F + 0.5F);
    }
    session.SetBackstageOpen(false);
  }

  // 3. Excel Inspector with 4 PivotTables & Chart stays strictly inside 284px panel bounds
  {
    auto doc = OfficeDocument::CreateWorkbook("Analytics");
    auto* sheet = &doc.AsWorkbook()->sheets.front();
    for (int i = 0; i < 4; ++i) {
      auto& pt = sheet->pivot_tables.emplace_back();
      pt.name = "PivotTable" + std::to_string(i + 1);
      pt.source_range = "A1:C5";
    }
    OfficeChart ch;
    ch.title = "Revenue Trend";
    ch.kind = ChartKind::Combo;
    sheet->charts.push_back(std::move(ch));
    session.Load(std::move(doc));
    Application app([]() -> View {
      return Row {
        OfficeView(session),
        OfficeInspectorView(session),
      }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
    });
    UiTest ui(app, {.viewport = {1200, 800}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto insp = ui.Find(UiSelector::Key("office.inspector"));
    REQUIRE(insp.Exists());
    const Rect ib = insp.One().bounds;
    CHECK(ib.width <= 284.5F);
    // All non-scrolled quick control rows must stay inside the inspector horizontal bounds
    const auto combo_btn = insp.Find(UiSelector::Text("Combo"));
    if (combo_btn.Exists()) {
      CHECK(combo_btn.One().bounds.x + combo_btn.One().bounds.width <= ib.x + ib.width + 0.5F);
    }
  }
}

void TestWordAndExcelEditorUiFixesRegression() {
  // 1. Excel SpreadsheetTabBar with 12 sheets at 390px keeps Add (+) button strictly inside viewport
  {
    auto doc = OfficeDocument::CreateWorkbook("Sheet1");
    session.Load(std::move(doc));
    for (int i = 2; i <= 12; ++i) session.Spreadsheet().AddSheet("Sheet" + std::to_string(i));
    Application app(Workspace);
    UiTest ui(app, {.viewport = {390, 700}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto add_btn = ui.Find(UiSelector::Key("office.sheet.add_tab"));
    REQUIRE(add_btn.Exists());
    CHECK(add_btn.One().bounds.x + add_btn.One().bounds.width <= 390.0F - 2.0F);
  }

  // 2. Excel unselected floating chart top-right corner click selects chart instead of deleting it
  {
    auto doc = OfficeDocument::CreateWorkbook("Charts");
    OfficeChart ch;
    ch.title = "Sales";
    ch.anchor_x_pt = 60.0;
    ch.anchor_y_pt = 40.0;
    ch.width_pt = 260.0;
    ch.height_pt = 160.0;
    doc.AsWorkbook()->sheets.front().charts.push_back(std::move(ch));
    session.Load(std::move(doc));
    session.ResetZoom();
    Application app([]() -> View {
      return SpreadsheetGridView(session).With(Grow());
    });
    UiTest ui(app, {.viewport = {900, 600}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    REQUIRE(session.Document()->AsWorkbook()->sheets.front().charts.size() == 1);
    // Compute exact close button coordinate using ChartCardRect's /0.75 pt->px scale
    const float cr_x = 44.0F + static_cast<float>(60.0 / 0.75);
    const float cr_y = 26.0F + static_cast<float>(40.0 / 0.75);
    const float cr_w = static_cast<float>(260.0 / 0.75);
    const Point close_pt{cr_x + cr_w - 15.0F, cr_y + 14.0F};
    auto click_at = [&](Point pt) {
      ui.SendPointer({.type = PointerEventType::Down, .pointer_id = 1, .position = pt,
                      .changed_button = PointerButton::Primary, .pressed_buttons = PointerButton::Primary});
      ui.SendPointer({.type = PointerEventType::Up, .pointer_id = 1, .position = pt,
                      .changed_button = PointerButton::Primary});
      ui.Pump();
    };
    // First click on unselected chart's invisible close spot MUST NOT delete the chart!
    click_at(close_pt);
    CHECK(session.Document()->AsWorkbook()->sheets.front().charts.size() == 1);
    // Second click now that chart IS selected deletes it!
    click_at(close_pt);
    CHECK(session.Document()->AsWorkbook()->sheets.front().charts.empty());
  }
}

void TestPptAndMobileUiFixesRegression() {
  // 1. PPT Slide Sorter flows cleanly inside 700px Medium viewport without horizontal overflow
  {
    auto doc = OfficeDocument::CreatePresentation("Deck");
    session.Load(std::move(doc));
    for (int i = 0; i < 4; ++i) session.Presentation().AddSlide("Slide " + std::to_string(i + 2));
    session.Presentation().SetSlideSorterMode(true);
    Application app(Workspace);
    UiTest ui(app, {.viewport = {700, 640}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto grid = ui.Find(UiSelector::Key("office.ppt.sorter.grid"));
    REQUIRE(grid.Exists());
    for (const UiNodeInfo& node : grid.Find(UiSelector::Enabled(true)).All()) {
      if (!node.participates_in_layout || node.bounds.width <= 0.0F) continue;
      CHECK(node.bounds.x + node.bounds.width <= 700.0F + 0.5F);
    }
    session.Presentation().SetSlideSorterMode(false);
  }

  // 2. PPT Slideshow HUD at 600px Medium with transition + background audio keeps Exit button visible & clickable
  {
    auto doc = OfficeDocument::CreatePresentation("AudioDeck");
    auto* pres = doc.AsPresentation();
    pres->slides.front().transition = SlideTransitionEffect::Morph;
    SlideElement audio_el;
    audio_el.kind = SlideElementKind::Audio;
    audio_el.name = "Keynote Ambient Track";
    audio_el.audio = OfficeAudio{.title = "Keynote Ambient Track", .play_across_slides = true};
    pres->slides.front().elements.push_back(std::move(audio_el));
    session.Load(std::move(doc));
    session.Presentation().SetPresenting(true);
    Application app([]() -> View { return OfficeView(session).With(Grow()); });
    UiTest ui(app, {.viewport = {600, 600}, .resource_provider = std::make_shared<OfficeResources>()});
    ui.Pump();
    const auto exit_btn = ui.Find(UiSelector::Key("office.slideshow.hud.exit"));
    REQUIRE(exit_btn.Exists());
    const Rect eb = exit_btn.One().bounds;
    CHECK(eb.x >= 0.0F);
    CHECK(eb.x + eb.width <= 600.0F + 0.5F);
    exit_btn.Tap();
    ui.Pump();
    CHECK_FALSE(session.Presentation().IsPresenting());
  }
}

} // namespace

TEST_CASE("UI: Search comment toggle and options", "[ui][search]") { TestCommentToggle(); }
TEST_CASE("UI: Session events across sheets and slides", "[ui][events][scenario][C06-03]") { TestSessionEvents(); }
TEST_CASE("UI: Word outline click selection", "[ui][word]") { TestOutline(); }
TEST_CASE("UI: Word undo/redo caret and surrogate selection", "[ui][word]") { TestWordUndoCaret(); }
TEST_CASE("UI: Word ruler indent, margin, tab stops, fit width, and dual page", "[ui][word]") { TestWordRuler(); }
TEST_CASE("UI: Word tall paragraph and table row page overflow", "[ui][word]") { TestWordOverflow(); }
TEST_CASE("UI: Embedded charts across Word, Excel, and PPT", "[ui][charts]") { TestEmbeddedCharts(); }
TEST_CASE("UI: Spreadsheet grid custom dimensions and cell hit-testing", "[ui][spreadsheet]") { TestGridDimensions(); }
TEST_CASE("UI: Spreadsheet grid scrolling and Shift horizontal wheel", "[ui][spreadsheet]") { TestGridScroll(); }
TEST_CASE("UI: Ctrl+Wheel zoom across Word, Excel, and PPT", "[ui][zoom]") { TestScrollZoom(); }
TEST_CASE("UI: Spreadsheet Ctrl+Click hyperlink activation", "[ui][spreadsheet]") { TestGridLink(); }
TEST_CASE("UI: Presentation slide link activation in presentation mode", "[ui][presentation]") { TestSlideLink(); }
TEST_CASE("UI: Presentation slide stage aspect fit and zoom", "[ui][presentation]") { TestSlideStageFit(); }
TEST_CASE("UI: Office runtime locale switching (zh-CN / en-US)", "[ui][i18n]") { TestOfficeLocalization(); }
TEST_CASE("UI: Localized canvas labels for charts and TOC", "[ui][i18n]") { TestLocalizedCanvasLabels(); }
TEST_CASE("UI: Ribbon collapse, print preview, and inspector across formats", "[ui][ribbon]") { TestPhase2UiPrintPreviewRibbonAndFormatPane(); }
TEST_CASE("UI: PPT inline edit caret click and typing regression", "[ui][presentation][regression]") { TestPptInlineEditCaretClickAndTypingRegression(); }
TEST_CASE("UI: Word equation click, edit, and Ribbon stability", "[ui][word][regression]") { TestWordEquationClickEditAndRibbonStability(); }
TEST_CASE("UI: Excel formula pick, freeze panes, and Ribbon popups", "[ui][spreadsheet][regression]") { TestExcelFormulaPickFreezeAndRibbonPopups(); }
TEST_CASE("UI: Excel PivotTable field panel and combo chart inspector", "[ui][spreadsheet][pivot]") { TestExcelPivotFieldPanelAndComboChartInspectorUi(); }
TEST_CASE("UI: PPT SmartArt node inspector and animation preview", "[ui][presentation][smartart]") { TestPptSmartArtInspectorAndAnimationPreviewUi(); }
TEST_CASE("UI: Word multi-column layout and footnotes/endnotes inspector", "[ui][word][footnotes]") { TestWordMultiColumnAndFootnotesEndnotesUi(); }
TEST_CASE("UI: Excel outline grouping and multi-value filter checklist", "[ui][spreadsheet][filter]") { TestExcelOutlineGroupingAndMultiValueFilterUi(); }
TEST_CASE("UI: PPT slideshow live media playback popover", "[ui][presentation][media]") { TestPptSlideshowLiveMediaPlaybackUi(); }
TEST_CASE("UI: Phase 5-7 Ribbon and Inspector controls across Word, Excel, and PPT", "[ui][ribbon][inspector]") { TestPhase57RibbonAndInspectorControlsUi(); }
TEST_CASE("UI: PPT slideshow Morph transition and cross-slide audio HUD", "[ui][presentation][morph][audio]") { TestPptSlideshowMorphAndCrossSlideAudioHudUi(); }
TEST_CASE("UI: Excel single-character type-to-edit commits on Enter", "[ui][spreadsheet][regression]") { TestExcelSingleCharTypeToEditRegression(); }
TEST_CASE("UI: Phase 8-10 Ribbon, Inspector, and SlideStage controls", "[ui][ribbon][inspector]") { TestPhase8to10RibbonAndInspectorUi(); }
TEST_CASE("UI: Excel live colored formula reference highlights and REGEX autocomplete", "[ui][spreadsheet][formula]") { TestExcelFormulaReferenceHighlightsAndAutocompleteUi(); }
TEST_CASE("UI: PPT Presenter View notes zoom and Picture Crop Inspector", "[ui][presentation][crop]") { TestPptPresenterViewScrollNotesAndPictureCropUi(); }
TEST_CASE("UI: P2 Ribbon and Inspector exposures (CrossRef, NestedTable, Sparkline, Name, Audio, Master, Path)", "[ui][ribbon][inspector]") { TestP2RibbonAndInspectorExposuresUi(); }
TEST_CASE("UI: Responsive Expanded, Medium, Compact, bottom sheets, and OfficeLayoutMode override", "[ui][responsive]") { TestResponsiveExpandedMediumCompactWordUi(); }
TEST_CASE("UI: Responsive Compact Excel formula chips and PPT horizontal filmstrip", "[ui][responsive]") { TestResponsiveCompactExcelAndPptTouchUi(); }
TEST_CASE("UI: Mobile Stage B pinch-zoom HUD, touch pan, LongPress floating pill, and PPT swipe/slideshow", "[ui][responsive][gestures]") { TestMobileStageBGesturesHudLongPressAndSlideshowUi(); }
TEST_CASE("UI: Mobile keyboard accessory bar, anchored popups, and Compact DrawerLayout format switching", "[ui][responsive][ime]") { TestMobileKeyboardAccessoryBarAndDrawerSwitchUi(); }
TEST_CASE("UI: Pinch zoom preserves viewport center anchor across Word, Excel, and PPT", "[ui][responsive][zoom_anchor]") { TestZoomPreservesViewportAnchorAcrossWordExcelAndPptUi(); }
TEST_CASE("UI: Touch Down->Cancel never triggers clicks across Word, Excel, PPT, tabs, and thumbnails", "[ui][gestures][regression]") { TestTouchDownCancelNeverTriggersClickAcrossSurfaces(); }
TEST_CASE("UI: Context menu children stay strictly inside adaptive shell bounds across Word, Excel, and PPT", "[ui][menu][regression]") { TestContextMenuBoundsContainmentAcrossFormats(); }
TEST_CASE("UI: Search bar, status bar, Backstage templates, and Inspector stay strictly bounded", "[ui][layout][batch2][regression]") { TestChromeRibbonInspectorBackstageBoundsRegression(); }
TEST_CASE("UI: Word ruler, Excel sheet tabs, and unselected chart protection regression", "[ui][layout][batch3][regression]") { TestWordAndExcelEditorUiFixesRegression(); }
TEST_CASE("UI: PPT slide sorter flow, slideshow HUD exit visibility, and mobile layout regression", "[ui][layout][batch4][regression]") { TestPptAndMobileUiFixesRegression(); }
